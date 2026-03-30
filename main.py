import csv
import datetime
import email
import json
import logging
import os
import re
import smtplib
import tempfile
import threading
import time
from email.header import decode_header
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.utils import parsedate_to_datetime
from urllib.parse import urlparse

import anthropic
import docx
import gspread
import imaplib2
import PyPDF2
import requests
import yaml
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from googleapiclient.http import MediaFileUpload

# Set up logging
logging.basicConfig(
    level=logging.INFO, format="%(asctime)s - %(levelname)s - %(message)s"
)
logger = logging.getLogger(__name__)

DEFAULT_BASE_PROMPT = """Analyze this bookkeeping email and its documents.
Return line items as JSON only."""


def load_config():
    """Load configuration from YAML file."""
    config_path = os.environ.get("CONFIG_PATH", "./config.yaml")
    try:
        with open(config_path, "r") as config_file:
            config = yaml.safe_load(config_file)
        logger.info(f"Configuration loaded from {config_path}")
        return config
    except Exception as e:
        logger.error(f"Error loading configuration: {e}")
        raise


class InvoiceProcessor:
    def __init__(self):
        self.config = load_config()

        self.transactions_worksheet_name = self.config.get(
            "transactions_worksheet_name", self.config.get("worksheet_name", "Transactions")
        )
        self.cost_centres_worksheet_name = self.config.get(
            "cost_centres_worksheet_name", "CostCentres"
        )
        self.accounts_worksheet_name = self.config.get(
            "accounts_worksheet_name", "Accounts"
        )
        self.prompt_config_worksheet_name = self.config.get(
            "prompt_config_worksheet_name", "PromptConfig"
        )
        self.unassigned_cost_centre = self.config.get(
            "unassigned_cost_centre", "Unassigned"
        )
        self.default_currency = self.config.get("default_currency", "AUD")

        self.drive_root_folder_id = self.config.get("drive_root_folder_id")
        if not self.drive_root_folder_id:
            raise ValueError("Missing required config key: drive_root_folder_id")

        # Set up Google Sheets + Drive access via service account
        scopes = [
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive",
        ]
        self.credentials = service_account.Credentials.from_service_account_file(
            self.config["service_account_file"],
            scopes=scopes,
        )

        self.gc = gspread.authorize(self.credentials)
        self.spreadsheet = self.gc.open_by_key(self.config["spreadsheet_id"])
        self.transactions_worksheet = self.spreadsheet.worksheet(
            self.transactions_worksheet_name
        )
        self.cost_centres_worksheet = self.spreadsheet.worksheet(
            self.cost_centres_worksheet_name
        )
        self.accounts_worksheet = self.spreadsheet.worksheet(
            self.accounts_worksheet_name
        )
        self.prompt_config_worksheet = None
        try:
            self.prompt_config_worksheet = self.spreadsheet.worksheet(
                self.prompt_config_worksheet_name
            )
        except gspread.WorksheetNotFound:
            logger.warning(
                "Prompt config worksheet '%s' not found; falling back to config prompts.",
                self.prompt_config_worksheet_name,
            )

        self.drive_service = build(
            "drive", "v3", credentials=self.credentials, cache_discovery=False
        )
        self.sheets_service = build(
            "sheets", "v4", credentials=self.credentials, cache_discovery=False
        )

        # Set up Anthropic client
        self.anthropic_client = anthropic.Anthropic(
            api_key=self.config["anthropic_api_key"]
        )

        # IMAP connection
        self.mail = None
        self.idle_event = threading.Event()

        self.validate_drive_root_folder_access()
        self.ensure_all_worksheet_formatting()

    def connect_to_gmail(self):
        """Connect to Gmail via IMAP."""
        try:
            mail = imaplib2.IMAP4_SSL(self.config["gmail_imap_server"])
            mail.login(self.config["gmail_email"], self.config["gmail_app_password"])
            return mail
        except Exception as e:
            logger.error(f"Error connecting to Gmail: {e}")
            return None

    def validate_drive_root_folder_access(self):
        """Ensure the configured Drive root folder exists and is accessible."""
        placeholder = "GOOGLE_DRIVE_FOLDER_ID"
        if self.drive_root_folder_id == placeholder:
            raise ValueError(
                "drive_root_folder_id is still set to the placeholder value "
                "'GOOGLE_DRIVE_FOLDER_ID'. Replace it with a real Google Drive "
                "folder ID from the folder URL."
            )

        try:
            self.drive_service.files().get(
                fileId=self.drive_root_folder_id,
                fields="id, name, mimeType",
            ).execute()
        except HttpError as e:
            status_code = getattr(e.resp, "status", None)
            if status_code == 404:
                raise ValueError(
                    "drive_root_folder_id is invalid or the folder is not shared "
                    "with the service account. Share the folder with the service "
                    "account as Editor, then retry."
                ) from e
            raise

    def apply_worksheet_formatting(self, worksheet):
        """Apply plain text formatting to data rows and bold/underline to header row."""
        requests = [
            {
                "repeatCell": {
                    "range": {
                        "sheetId": worksheet.id,
                        "startRowIndex": 0,
                        "endRowIndex": worksheet.row_count,
                        "startColumnIndex": 0,
                        "endColumnIndex": worksheet.col_count,
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "textFormat": {
                                "bold": False,
                                "italic": False,
                                "underline": False,
                                "strikethrough": False,
                            }
                        }
                    },
                    "fields": "userEnteredFormat.textFormat",
                }
            },
            {
                "repeatCell": {
                    "range": {
                        "sheetId": worksheet.id,
                        "startRowIndex": 0,
                        "endRowIndex": 1,
                        "startColumnIndex": 0,
                        "endColumnIndex": worksheet.col_count,
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "textFormat": {
                                "bold": True,
                                "italic": False,
                                "underline": True,
                                "strikethrough": False,
                            }
                        }
                    },
                    "fields": "userEnteredFormat.textFormat",
                }
            },
        ]

        self.sheets_service.spreadsheets().batchUpdate(
            spreadsheetId=self.config["spreadsheet_id"],
            body={"requests": requests},
        ).execute()

    def ensure_all_worksheet_formatting(self):
        """Normalize formatting across managed worksheets."""
        worksheets = [
            self.transactions_worksheet,
            self.cost_centres_worksheet,
            self.accounts_worksheet,
        ]
        if self.prompt_config_worksheet:
            worksheets.append(self.prompt_config_worksheet)

        for worksheet in worksheets:
            try:
                self.apply_worksheet_formatting(worksheet)
            except Exception as e:
                logger.warning(
                    "Could not apply formatting to worksheet '%s': %s",
                    worksheet.title,
                    e,
                )

    def process_new_message(self, message_id):
        """Process a single new email message."""
        logger.info(f"Processing email ID: {message_id}")

        email_content = None
        llm_error = None
        drive_folder_link = None
        added_rows = []
        added_accounts = []
        errors = []

        try:
            email_content = self.get_email_content(self.mail, message_id)
            if not email_content:
                return

            # Do all parsing/classification before external writes.
            cost_centres = self.load_reference_items(
                self.cost_centres_worksheet,
                name_keys=["cost_centre_name", "cost centre", "name"],
            )
            accounts = self.load_reference_items(
                self.accounts_worksheet,
                name_keys=["account_name", "account", "name"],
            )
            prompt_settings = self.load_prompt_settings()

            line_items, llm_error = self.analyze_with_anthropic(
                email_content, cost_centres, accounts, prompt_settings
            )
            if llm_error and not line_items:
                raise RuntimeError(llm_error)

            normalized_items, normalize_errors, new_accounts = self.normalize_line_items(
                line_items, cost_centres, accounts
            )
            errors.extend(normalize_errors)

            # External writes start here.
            drive_result = self.persist_email_to_drive(email_content)
            drive_folder_link = drive_result["folder_link"]

            added_accounts, account_errors = self.add_new_accounts(new_accounts, accounts)
            errors.extend(account_errors)

            added_rows, sheet_errors = self.add_transactions_to_spreadsheet(
                normalized_items,
                drive_folder_link,
                drive_result["source_links"],
            )
            errors.extend(sheet_errors)

            self.send_summary_email(
                email_data=email_content,
                added_rows=added_rows,
                errors=errors,
                llm_error=llm_error,
                drive_folder_link=drive_folder_link,
                added_accounts=added_accounts,
            )
            logger.info(f"Completed processing email ID: {email_content['id']}")

        except Exception as e:
            failure_msg = f"Fatal processing error: {e}"
            logger.error(failure_msg)
            errors.append(failure_msg)

            if email_content:
                self.send_summary_email(
                    email_data=email_content,
                    added_rows=added_rows,
                    errors=errors,
                    llm_error=llm_error,
                    drive_folder_link=drive_folder_link,
                    added_accounts=added_accounts,
                )

        finally:
            if email_content:
                for attachment in email_content.get("attachments", []):
                    try:
                        os.unlink(attachment["path"])
                    except Exception as e:
                        logger.error(
                            f"Error deleting temporary file {attachment['path']}: {e}"
                        )

    def get_unread_emails(self):
        """Retrieve unread emails from Gmail."""
        if not self.mail:
            return []

        try:
            self.mail.select("inbox")
            status, messages = self.mail.search(None, "UNSEEN")

            if status != "OK":
                logger.error("Error searching for emails")
                return []

            message_ids = messages[0].split()
            count = len(message_ids)
            if count > 0:
                logger.info(f"Found {count} unread emails.")

            return message_ids
        except Exception as e:
            logger.error(f"Error retrieving emails: {e}")
            return []

    def decode_email_header(self, header):
        """Decode email header."""
        decoded_header = decode_header(header)
        header_parts = []
        for content, encoding in decoded_header:
            if isinstance(content, bytes):
                if encoding:
                    header_parts.append(content.decode(encoding))
                else:
                    header_parts.append(content.decode("utf-8", errors="replace"))
            else:
                header_parts.append(content)
        return "".join(header_parts)

    def _slugify(self, text, max_len=80):
        text = (text or "").strip().lower()
        text = re.sub(r"[^a-z0-9]+", "-", text)
        text = text.strip("-")
        if not text:
            text = "no-subject"
        return text[:max_len]

    def _safe_filename(self, filename):
        filename = filename or "unnamed"
        filename = filename.replace("/", "_").replace("\\", "_")
        filename = re.sub(r"[\x00-\x1f\x7f]", "", filename)
        return filename

    def _is_supported_download_url(self, url):
        parsed = urlparse(url)
        return parsed.scheme in {"http", "https"}

    def _normalize_value(self, value):
        return re.sub(r"\s+", " ", str(value or "").strip().lower())

    def _parse_synonyms(self, value):
        return [
            part.strip()
            for part in str(value or "").split(",")
            if part and part.strip()
        ]

    def _get_record_value(self, record, keys):
        lowered = {str(k).strip().lower(): v for k, v in record.items()}
        for key in keys:
            if key.lower() in lowered:
                return lowered[key.lower()]
        return ""

    def find_document_urls(self, text):
        """Find likely document URLs in email text, including HTML links."""
        urls = []

        href_pattern = (
            r'<a[^>]+href=["\']([^"\']+)["\'][^>]*>'
            r'([^<]*(?:\.pdf|invoice|statement|receipt|document)[^<]*)</a>'
        )
        html_matches = re.findall(href_pattern, text, re.IGNORECASE)
        for url, link_text in html_matches:
            logger.info(f"Found HTML link: '{link_text}' -> {url}")
            urls.append(url)

        simple_href_pattern = r'href=["\']([^"\']+)["\']'
        href_urls = re.findall(simple_href_pattern, text, re.IGNORECASE)
        for url in href_urls:
            if any(
                keyword in url.lower()
                for keyword in [
                    "document",
                    "statement",
                    "invoice",
                    "receipt",
                    "download",
                    "file",
                    "attachment",
                    "pdf",
                ]
            ):
                urls.append(url)

        direct_url_patterns = [
            r'https?://[^\s<>"\']+\.pdf(?:\?[^\s<>"\']*)?',
            r'https?://[^\s<>"\']*(?:document|statement|invoice|receipt|download|file|attachment)[^\s<>"\']*',
        ]

        for pattern in direct_url_patterns:
            urls.extend(re.findall(pattern, text, re.IGNORECASE))

        unique_urls = []
        for url in urls:
            if not self._is_supported_download_url(url):
                logger.info(f"Skipping unsupported document URL: {url}")
                continue
            if url not in unique_urls:
                unique_urls.append(url)

        logger.info(f"All detected document URLs: {unique_urls}")
        return unique_urls

    def download_document_from_url(self, url):
        """Download a document from URL and save to temporary file."""
        try:
            if not self._is_supported_download_url(url):
                logger.info(f"Skipping non-downloadable URL: {url}")
                return None

            logger.info(f"Downloading document from URL: {url}")
            headers = {
                "User-Agent": (
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/91.0.4472.124 Safari/537.36"
                )
            }

            response = requests.get(url, headers=headers, timeout=30, stream=True)
            response.raise_for_status()

            content_type = response.headers.get("content-type", "").lower()
            content_length = response.headers.get("content-length", "0")
            logger.info(
                f"Downloaded content: type={content_type}, length={content_length} bytes"
            )

            if "html" in content_type and int(content_length or 0) < 10000:
                logger.warning(
                    f"URL {url} returned small HTML content, likely not a direct document link"
                )
                return None

            guessed_ext = ".pdf"
            if "csv" in content_type:
                guessed_ext = ".csv"
            elif "text/plain" in content_type:
                guessed_ext = ".txt"
            elif "word" in content_type:
                guessed_ext = ".docx"

            parsed_url = urlparse(url)
            filename = os.path.basename(parsed_url.path)
            if not filename:
                filename = f"downloaded_document_{int(time.time())}{guessed_ext}"

            if "." not in filename:
                filename += guessed_ext

            temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=os.path.splitext(filename)[1])
            for chunk in response.iter_content(chunk_size=8192):
                if chunk:
                    temp_file.write(chunk)
            temp_file.close()

            return {
                "filename": self._safe_filename(filename),
                "path": temp_file.name,
                "mime_type": content_type or "application/octet-stream",
                "source_url": url,
                "source_type": "download",
            }

        except requests.exceptions.RequestException as e:
            logger.error(f"Error downloading document from {url}: {e}")
            return None
        except Exception as e:
            logger.error(f"Unexpected error downloading document from {url}: {e}")
            return None

    def extract_text_from_attachment(self, file_path, mime_type):
        """Extract text from various file types."""
        try:
            text = ""

            if mime_type == "application/pdf" or file_path.lower().endswith(".pdf"):
                with open(file_path, "rb") as pdf_file:
                    pdf_reader = PyPDF2.PdfReader(pdf_file)
                    for page_num in range(len(pdf_reader.pages)):
                        page = pdf_reader.pages[page_num]
                        text += page.extract_text() + "\n\n"

            elif (
                mime_type
                == "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                or file_path.lower().endswith(".docx")
            ):
                doc = docx.Document(file_path)
                for para in doc.paragraphs:
                    text += para.text + "\n"

            elif mime_type == "text/plain" or file_path.lower().endswith(".txt"):
                with open(file_path, "r", errors="replace") as txt_file:
                    text = txt_file.read()

            elif mime_type == "text/csv" or file_path.lower().endswith(".csv"):
                with open(file_path, "r", errors="replace") as csv_file:
                    csv_reader = csv.reader(csv_file)
                    for row in csv_reader:
                        text += ", ".join(row) + "\n"

            elif mime_type.startswith("image/"):
                text = "[This is an image attachment]"

            else:
                text = f"[Attachment of type {mime_type}]"

            return text
        except Exception as e:
            logger.error(f"Error extracting text from attachment: {e}")
            return f"[Error extracting text: {str(e)}]"

    def get_email_content(self, mail, message_id):
        """Get the content of an email, including attachments and raw bytes."""
        try:
            status, message_data = mail.fetch(message_id, "(RFC822)")
            if status != "OK":
                logger.error(f"Error fetching email with ID {message_id}")
                return None

            raw_email_bytes = message_data[0][1]
            email_message = email.message_from_bytes(raw_email_bytes)

            subject = self.decode_email_header(email_message.get("Subject") or "No Subject")
            sender = self.decode_email_header(email_message.get("From") or "Unknown Sender")
            date_header = self.decode_email_header(email_message.get("Date") or "")
            internet_message_id = self.decode_email_header(
                email_message.get("Message-ID") or ""
            )

            body_content = ""
            attachments = []

            if email_message.is_multipart():
                for part in email_message.walk():
                    content_type = part.get_content_type()
                    content_disposition = str(part.get("Content-Disposition") or "")

                    if (
                        content_type in ["text/plain", "text/html"]
                        and "attachment" not in content_disposition.lower()
                    ):
                        try:
                            body = part.get_payload(decode=True)
                            if body is None:
                                continue
                            charset = part.get_content_charset() or "utf-8"
                            decoded_body = body.decode(charset, errors="replace")
                            body_content += decoded_body + "\n\n"
                        except Exception as e:
                            logger.error(f"Error decoding email body: {e}")

                    elif "attachment" in content_disposition.lower() or part.get_filename():
                        filename = part.get_filename()
                        if not filename:
                            continue

                        filename = self.decode_email_header(filename)
                        attachment_data = part.get_payload(decode=True)
                        if attachment_data is None:
                            continue

                        with tempfile.NamedTemporaryFile(
                            delete=False, suffix=os.path.splitext(filename)[1]
                        ) as temp:
                            temp.write(attachment_data)
                            attachments.append(
                                {
                                    "filename": self._safe_filename(filename),
                                    "path": temp.name,
                                    "mime_type": part.get_content_type(),
                                    "source_type": "attachment",
                                }
                            )
            else:
                try:
                    body = email_message.get_payload(decode=True)
                    if body:
                        charset = email_message.get_content_charset() or "utf-8"
                        body_content = body.decode(charset, errors="replace")
                except Exception as e:
                    logger.error(f"Error decoding email body: {e}")

            if body_content:
                document_urls = self.find_document_urls(body_content)
                for url in document_urls:
                    downloaded_document = self.download_document_from_url(url)
                    if downloaded_document:
                        attachments.append(downloaded_document)

            # Mark message as read
            mail.store(message_id, "+FLAGS", "\\Seen")

            email_data = {
                "id": message_id.decode() if isinstance(message_id, bytes) else message_id,
                "subject": subject,
                "sender": sender,
                "date": date_header,
                "body": body_content,
                "attachments": attachments,
                "raw_email_bytes": raw_email_bytes,
                "internet_message_id": internet_message_id,
            }

            if "References" in email_message:
                email_data["references"] = email_message["References"]

            return email_data
        except Exception as e:
            logger.error(f"Error processing email {message_id}: {e}")
            return None

    def load_reference_items(self, worksheet, name_keys):
        """Load canonical values with synonyms and notes from a worksheet."""
        items = []
        records = worksheet.get_all_records()
        for record in records:
            name = str(self._get_record_value(record, name_keys)).strip()
            if not name:
                continue

            synonyms_raw = self._get_record_value(record, ["synonyms", "aliases"])
            notes = str(self._get_record_value(record, ["notes", "note"]))
            items.append(
                {
                    "name": name,
                    "synonyms": self._parse_synonyms(synonyms_raw),
                    "notes": notes.strip(),
                }
            )
        return items

    def load_prompt_settings(self):
        """Load prompt overrides from the optional PromptConfig worksheet."""
        prompt_settings = {
            "system_prompt": self.config.get("system_prompt", ""),
            "base_prompt": self.config.get("base_prompt", DEFAULT_BASE_PROMPT),
            "additional_prompt": self.config.get("additional_prompt", ""),
        }

        if not self.prompt_config_worksheet:
            try:
                self.prompt_config_worksheet = self.spreadsheet.worksheet(
                    self.prompt_config_worksheet_name
                )
                self.apply_worksheet_formatting(self.prompt_config_worksheet)
            except gspread.WorksheetNotFound:
                return prompt_settings

        try:
            rows = self.prompt_config_worksheet.get_all_values()
        except Exception as e:
            logger.warning(
                "Failed to read prompt config worksheet '%s': %s. Using config prompts.",
                self.prompt_config_worksheet_name,
                e,
            )
            return prompt_settings

        for row in rows:
            if not row:
                continue
            key = str(row[0]).strip()
            if not key:
                continue

            lowered_key = key.lower()
            if lowered_key in {"key", "name", "setting"}:
                continue

            value = row[1] if len(row) > 1 else ""
            if lowered_key in prompt_settings and str(value).strip():
                prompt_settings[lowered_key] = value

        return prompt_settings

    def _build_reference_lookup(self, items):
        lookup = {}
        for item in items:
            canonical = item["name"]
            lookup[self._normalize_value(canonical)] = canonical
            for synonym in item.get("synonyms", []):
                lookup[self._normalize_value(synonym)] = canonical
        return lookup

    def _resolve_reference(self, value, lookup):
        normalized = self._normalize_value(value)
        if not normalized:
            return None

        if normalized in lookup:
            return lookup[normalized]

        for key, canonical in lookup.items():
            if key and (key in normalized or normalized in key):
                return canonical
        return None

    def _parse_anthropic_response(self, response_text):
        """Parse Anthropic text response and extract line items as JSON."""
        json_match = re.search(r"\[\s*\{.*?\}\s*\]", response_text, re.DOTALL)
        if not json_match:
            error_msg = (
                f"No JSON data found in Anthropic response. Raw response: {response_text}"
            )
            logger.error(error_msg)
            return [], error_msg

        try:
            line_items = json.loads(json_match.group(0))
            if not isinstance(line_items, list):
                return [], "Anthropic response JSON is not a list"
            return line_items, None
        except json.JSONDecodeError:
            error_msg = (
                "Could not parse JSON from Anthropic response. "
                f"Raw response: {response_text}"
            )
            logger.error(error_msg)
            return [], error_msg

    def _get_model_candidates(self):
        """Return de-duplicated list of configured Anthropic model IDs."""
        candidates = []

        primary_model = self.config.get("anthropic_model", "")
        if isinstance(primary_model, str) and primary_model.strip():
            candidates.append(primary_model.strip())

        fallback_models = self.config.get("anthropic_model_fallbacks", [])
        if isinstance(fallback_models, str):
            fallback_models = [fallback_models]

        if isinstance(fallback_models, list):
            for model in fallback_models:
                if isinstance(model, str) and model.strip():
                    candidates.append(model.strip())

        return list(dict.fromkeys(candidates))

    def _discover_latest_model_for_family(self, family):
        endpoint = self.config.get(
            "anthropic_models_endpoint", "https://api.anthropic.com/v1/models"
        )
        api_version = self.config.get("anthropic_api_version", "2023-06-01")

        headers = {
            "x-api-key": self.config["anthropic_api_key"],
            "anthropic-version": api_version,
        }

        try:
            response = requests.get(endpoint, headers=headers, timeout=30)
            response.raise_for_status()
            payload = response.json()
            models = payload.get("data", [])

            family_token = f"-{family.lower()}-"
            matching = []
            for model in models:
                model_id = model.get("id")
                if isinstance(model_id, str) and family_token in model_id.lower():
                    matching.append(model)

            if not matching:
                logger.warning(
                    f"No Anthropic models found for family '{family}' via {endpoint}"
                )
                return None

            def sort_key(model):
                model_id = model.get("id", "")
                created_at = model.get("created_at")
                created_ts = -1.0
                if isinstance(created_at, str):
                    try:
                        created_ts = datetime.datetime.fromisoformat(
                            created_at.replace("Z", "+00:00")
                        ).timestamp()
                    except ValueError:
                        pass
                return (created_ts, model_id)

            latest_model = sorted(matching, key=sort_key, reverse=True)[0].get("id")
            logger.info(
                f"Auto-discovered latest '{family}' model from Anthropic: {latest_model}"
            )
            return latest_model
        except Exception as e:
            logger.warning(
                f"Could not auto-discover Anthropic model for family '{family}': {e}"
            )
            return None

    def _format_reference_lines(self, items):
        lines = []
        for item in items:
            synonyms = ", ".join(item.get("synonyms", [])) or "none"
            notes = item.get("notes") or "none"
            lines.append(f"- {item['name']} | synonyms: {synonyms} | notes: {notes}")
        return "\n".join(lines) if lines else "- none"

    def analyze_with_anthropic(self, email_content, cost_centres, accounts, prompt_settings):
        """Send email content and extracted text to Anthropic for bookkeeping extraction."""
        try:
            attachment_texts = []
            for attachment in email_content["attachments"]:
                extracted_text = self.extract_text_from_attachment(
                    attachment["path"], attachment["mime_type"]
                )
                attachment_texts.append(
                    {
                        "filename": attachment["filename"],
                        "content": extracted_text,
                        "source_type": attachment.get("source_type", "attachment"),
                    }
                )

            system_prompt = prompt_settings.get("system_prompt", "")
            base_prompt = prompt_settings.get("base_prompt", DEFAULT_BASE_PROMPT)
            additional_prompt = prompt_settings.get("additional_prompt", "")

            prompt = f"""
{base_prompt}

EMAIL SUBJECT: {email_content['subject']}
EMAIL DATE: {email_content['date']}
EMAIL FROM: {email_content['sender']}
EMAIL BODY:
{email_content['body']}

KNOWN COST CENTRES:
{self._format_reference_lines(cost_centres)}

KNOWN ACCOUNTS:
{self._format_reference_lines(accounts)}

Rules:
1. Use known cost centres/accounts where possible.
2. Use notes/synonyms as matching guidance.
3. If the email body explicitly specifies a cost centre or account, prefer that.
4. If no cost centre fits, use "{self.unassigned_cost_centre}".
5. If no account fits, invent a concise new account name.
6. source_filename must be exactly one of the attachment filenames below, or "email.eml".

ATTACHMENTS:
"""

            if attachment_texts:
                for attachment in attachment_texts:
                    prompt += (
                        f"\nATTACHMENT: {attachment['filename']}"
                        f"\nSOURCE TYPE: {attachment['source_type']}"
                        f"\nCONTENT:\n{attachment['content']}\n"
                    )
            else:
                prompt += "\n(no attachments)\n"

            prompt += f"""

JSON schema:
[
  {{
    "date": "YYYY-MM-DD",
    "description": "Line item description",
    "amount": -123.45,
    "currency": "AUD",
    "cost_centre": "Cost centre name",
    "account": "Account name",
    "vendor": "Vendor name or empty",
    "source_filename": "exact attachment filename or email.eml",
    "notes": "Optional notes"
  }}
]

{additional_prompt}
"""

            logger.info(f"Prompt size: {len(prompt)} characters")

            model_candidates = self._get_model_candidates()
            if not model_candidates:
                error_msg = (
                    "No Anthropic model configured. Set anthropic_model in config.yaml."
                )
                logger.error(error_msg)
                return [], error_msg

            attempted_models = []
            for model in model_candidates:
                attempted_models.append(model)
                try:
                    logger.info(f"Calling Anthropic with model: {model}")
                    response = self.anthropic_client.messages.create(
                        model=model,
                        max_tokens=self.config["max_tokens"],
                        temperature=self.config["temperature"],
                        system=system_prompt,
                        messages=[{"role": "user", "content": prompt}],
                    )
                    return self._parse_anthropic_response(response.content[0].text)
                except anthropic.NotFoundError as e:
                    logger.warning(
                        f"Configured Anthropic model not found ({model}). Trying next candidate. Error: {e}"
                    )
                    continue

            family = self.config.get("anthropic_model_family")
            if isinstance(family, str) and family.strip():
                discovered_model = self._discover_latest_model_for_family(
                    family.strip().lower()
                )
                if discovered_model and discovered_model not in attempted_models:
                    try:
                        logger.info(
                            f"Retrying with auto-discovered Anthropic model: {discovered_model}"
                        )
                        response = self.anthropic_client.messages.create(
                            model=discovered_model,
                            max_tokens=self.config["max_tokens"],
                            temperature=self.config["temperature"],
                            system=system_prompt,
                            messages=[{"role": "user", "content": prompt}],
                        )
                        return self._parse_anthropic_response(response.content[0].text)
                    except Exception as e:
                        error_msg = (
                            "Error analyzing with Anthropic after auto-discovery "
                            f"({discovered_model}): {e}"
                        )
                        logger.error(error_msg)
                        return [], error_msg

            error_msg = (
                "Error analyzing with Anthropic: no configured model was available. "
                f"Tried: {', '.join(attempted_models)}"
            )
            logger.error(error_msg)
            return [], error_msg

        except Exception as e:
            error_msg = f"Error analyzing with Anthropic: {e}"
            logger.error(error_msg)
            return [], error_msg

    def _parse_date(self, date_value):
        date_value = str(date_value or "").strip()
        if not date_value:
            return None
        try:
            return datetime.datetime.strptime(date_value, "%Y-%m-%d").strftime("%Y-%m-%d")
        except ValueError:
            return None

    def _fallback_email_date(self, email_content):
        try:
            parsed = parsedate_to_datetime(email_content.get("date", ""))
            if parsed:
                return parsed.strftime("%Y-%m-%d")
        except Exception:
            pass
        return datetime.datetime.utcnow().strftime("%Y-%m-%d")

    def normalize_line_items(self, line_items, cost_centres, accounts):
        """Validate and normalize line items to final schema fields."""
        normalized_items = []
        errors = []

        cost_centre_lookup = self._build_reference_lookup(cost_centres)
        account_lookup = self._build_reference_lookup(accounts)
        known_account_canonical = {item["name"] for item in accounts}
        new_accounts = []

        for item in line_items:
            try:
                formatted_date = self._parse_date(item.get("date"))
                if not formatted_date:
                    formatted_date = datetime.datetime.utcnow().strftime("%Y-%m-%d")

                amount = float(item.get("amount", 0))
                description = str(item.get("description", "")).strip()
                if not description:
                    raise ValueError("Missing description")

                currency = str(item.get("currency", self.default_currency)).strip() or self.default_currency
                vendor = str(item.get("vendor", "")).strip()
                notes = str(item.get("notes", "")).strip()
                source_filename = str(item.get("source_filename", "email.eml")).strip() or "email.eml"

                raw_cost_centre = str(item.get("cost_centre", "")).strip()
                resolved_cost_centre = self._resolve_reference(raw_cost_centre, cost_centre_lookup)
                if not resolved_cost_centre:
                    resolved_cost_centre = self.unassigned_cost_centre

                raw_account = str(item.get("account", "")).strip()
                resolved_account = self._resolve_reference(raw_account, account_lookup)

                if not resolved_account:
                    candidate_account = raw_account or "Uncategorized"
                    resolved_account = candidate_account.strip()
                    if (
                        resolved_account
                        and resolved_account not in known_account_canonical
                        and resolved_account not in new_accounts
                    ):
                        new_accounts.append(resolved_account)

                normalized_items.append(
                    {
                        "transaction_date": formatted_date,
                        "description": description,
                        "amount": amount,
                        "currency": currency,
                        "cost_centre": resolved_cost_centre,
                        "account": resolved_account,
                        "vendor": vendor,
                        "source_filename": source_filename,
                        "notes": notes,
                    }
                )
            except Exception as e:
                errors.append(f"Error normalizing item {item}: {e}")

        return normalized_items, errors, new_accounts

    def _upload_drive_file(self, local_path, filename, mime_type, parent_id):
        metadata = {"name": filename, "parents": [parent_id]}
        media = MediaFileUpload(local_path, mimetype=mime_type, resumable=False)
        created = (
            self.drive_service.files()
            .create(body=metadata, media_body=media, fields="id, webViewLink")
            .execute()
        )
        return created

    def _create_drive_folder(self, folder_name, parent_id):
        metadata = {
            "name": folder_name,
            "mimeType": "application/vnd.google-apps.folder",
            "parents": [parent_id],
        }
        created = (
            self.drive_service.files()
            .create(body=metadata, fields="id, webViewLink")
            .execute()
        )
        return created

    def persist_email_to_drive(self, email_content):
        """Create an email folder and upload email.eml + source files to Drive."""
        try:
            try:
                parsed_dt = parsedate_to_datetime(email_content.get("date", ""))
                date_prefix = parsed_dt.strftime("%Y-%m-%d") if parsed_dt else datetime.datetime.utcnow().strftime("%Y-%m-%d")
            except Exception:
                date_prefix = datetime.datetime.utcnow().strftime("%Y-%m-%d")

            subject_slug = self._slugify(email_content.get("subject", ""))
            uid = self._slugify(str(email_content.get("id", "")), max_len=32)
            folder_name = f"{date_prefix}__{subject_slug}__{uid}"

            created_folder = self._create_drive_folder(folder_name, self.drive_root_folder_id)
            folder_id = created_folder["id"]
            folder_link = created_folder.get(
                "webViewLink", f"https://drive.google.com/drive/folders/{folder_id}"
            )

            source_links = {}

            # Upload raw email as email.eml
            raw_temp = tempfile.NamedTemporaryFile(delete=False, suffix=".eml")
            raw_temp.write(email_content["raw_email_bytes"])
            raw_temp.close()
            try:
                raw_file = self._upload_drive_file(
                    raw_temp.name,
                    "email.eml",
                    "message/rfc822",
                    folder_id,
                )
                source_links[self._normalize_value("email.eml")] = raw_file.get(
                    "webViewLink", f"https://drive.google.com/file/d/{raw_file['id']}/view"
                )
            finally:
                os.unlink(raw_temp.name)

            for attachment in email_content.get("attachments", []):
                original_filename = attachment["filename"]
                prefix = (
                    "download_"
                    if attachment.get("source_type") == "download"
                    else "attachment_"
                )
                upload_filename = self._safe_filename(f"{prefix}{original_filename}")
                mime_type = attachment.get("mime_type") or "application/octet-stream"

                uploaded = self._upload_drive_file(
                    attachment["path"], upload_filename, mime_type, folder_id
                )
                link = uploaded.get(
                    "webViewLink", f"https://drive.google.com/file/d/{uploaded['id']}/view"
                )
                source_links[self._normalize_value(original_filename)] = link

            return {
                "folder_id": folder_id,
                "folder_link": folder_link,
                "source_links": source_links,
            }
        except Exception as e:
            raise RuntimeError(f"Drive persistence failed: {e}") from e

    def add_new_accounts(self, new_accounts, existing_accounts):
        """Append newly discovered accounts to Accounts sheet."""
        added = []
        errors = []

        existing_names = {item["name"] for item in existing_accounts}
        rows_to_add = []

        for account in new_accounts:
            account = str(account).strip()
            if not account or account in existing_names:
                continue
            rows_to_add.append([account, "", "Auto-created during email processing"])
            existing_names.add(account)
            added.append(account)

        if not rows_to_add:
            return added, errors

        try:
            self.accounts_worksheet.append_rows(rows_to_add, value_input_option="USER_ENTERED")
            self.apply_worksheet_formatting(self.accounts_worksheet)
        except Exception as e:
            errors.append(f"Error adding new accounts: {e}")

        return added, errors

    def add_transactions_to_spreadsheet(self, items, source_folder_link, source_links):
        """Append normalized transactions to Transactions sheet."""
        added_rows = []
        errors = []

        rows = []
        for item in items:
            try:
                source_key = self._normalize_value(item.get("source_filename", "email.eml"))
                source_file_link = source_links.get(
                    source_key, source_links.get(self._normalize_value("email.eml"), "")
                )

                row = [
                    item["transaction_date"],
                    item["description"],
                    float(item["amount"]),
                    item["currency"],
                    item["cost_centre"],
                    item["account"],
                    item.get("vendor", ""),
                    source_folder_link or "",
                    source_file_link,
                    item.get("notes", ""),
                ]
                rows.append(row)
                added_rows.append(row)
            except Exception as e:
                errors.append(f"Error preparing row {item}: {e}")

        if not rows:
            return [], errors

        try:
            self.transactions_worksheet.append_rows(rows, value_input_option="USER_ENTERED")
            self.apply_worksheet_formatting(self.transactions_worksheet)
            return added_rows, errors
        except Exception as e:
            errors.append(f"Error updating transactions sheet: {e}")
            return [], errors

    def send_summary_email(
        self,
        email_data,
        added_rows,
        errors,
        llm_error=None,
        drive_folder_link=None,
        added_accounts=None,
    ):
        """Send a detailed success/failure summary email."""
        added_accounts = added_accounts or []

        try:
            server = smtplib.SMTP(
                self.config["gmail_smtp_server"], self.config["gmail_smtp_port"]
            )
            server.starttls()
            server.login(self.config["gmail_email"], self.config["gmail_app_password"])

            msg = MIMEMultipart()
            msg["To"] = self.config["forwarding_email"]
            msg["From"] = self.config["gmail_email"]
            if not email_data["subject"].startswith("Re: "):
                msg["Subject"] = f"Re: {email_data['subject']}"
            else:
                msg["Subject"] = email_data["subject"]
            msg["In-Reply-To"] = email_data["id"]

            if "references" in email_data:
                msg["References"] = f"{email_data['references']} {email_data['id']}"
            else:
                msg["References"] = email_data["id"]

            email_body = "<html><body>"

            if drive_folder_link:
                email_body += (
                    f"<p>📁 Drive folder: <a href='{drive_folder_link}'>{drive_folder_link}</a></p>"
                )

            if added_rows:
                email_body += (
                    f"<h3>✅ Added {len(added_rows)} transaction(s) to "
                    f"<a href='https://docs.google.com/spreadsheets/d/{self.config['spreadsheet_id']}'>Google Sheet</a> "
                    f"(worksheet: {self.transactions_worksheet_name})</h3>"
                )
                email_body += "<table border='1' cellpadding='5'>"
                email_body += (
                    "<tr><th>Transaction Date</th><th>Description</th><th>Amount</th>"
                    "<th>Currency</th><th>Cost Centre</th><th>Account</th>"
                    "<th>Vendor</th><th>Source Folder</th><th>Source File</th><th>Notes</th></tr>"
                )

                for row in added_rows:
                    email_body += (
                        f"<tr><td>{row[0]}</td><td>{row[1]}</td><td>{row[2]}</td>"
                        f"<td>{row[3]}</td><td>{row[4]}</td><td>{row[5]}</td>"
                        f"<td>{row[6]}</td><td><a href='{row[7]}'>Folder</a></td>"
                        f"<td><a href='{row[8]}'>File</a></td><td>{row[9]}</td></tr>"
                    )

                email_body += "</table>"
            else:
                email_body += "<p>🤔 No transactions were added.</p>"

            if added_accounts:
                email_body += "<h3>🆕 New accounts created</h3><ul>"
                for account in added_accounts:
                    email_body += f"<li>{account}</li>"
                email_body += "</ul>"

            if llm_error:
                email_body += "<h3>📝 LLM message</h3>"
                email_body += (
                    "<pre style='background-color: #f5f5f5; padding: 10px; "
                    "border-radius: 5px; white-space: pre-wrap;'>"
                    f"{llm_error}</pre>"
                )

            if errors:
                email_body += "<h3>🚨 Errors</h3><ul>"
                for error in errors:
                    email_body += f"<li>{error}</li>"
                email_body += "</ul>"

            email_body += "</body></html>"

            msg.attach(MIMEText(email_body, "html"))

            server.sendmail(
                self.config["gmail_email"],
                self.config["forwarding_email"],
                msg.as_string(),
            )
            server.quit()

            logger.info(f"Summary email sent to {self.config['forwarding_email']}")

        except Exception as e:
            logger.error(f"Error sending summary email: {e}")

    def process_pending_emails(self):
        """Process any pending unread emails."""
        message_ids = self.get_unread_emails()
        if not message_ids:
            return

        for message_id in message_ids:
            self.process_new_message(message_id)

    def idle_callback(self, args):
        """Callback function for IMAP IDLE events."""
        response, data, error = args
        if response == "OK" and data[0].endswith(b"EXISTS"):
            logger.info("New email notification received via IDLE")
            return True
        return False

    def listen_for_emails(self):
        """
        Listen for new emails using IMAP IDLE with imaplib2.
        This method runs indefinitely, processing emails as they arrive.
        """
        reconnect_attempts = 0

        while reconnect_attempts < self.config["max_reconnect_attempts"]:
            try:
                logger.info("Connecting to Gmail IMAP server...")
                self.mail = self.connect_to_gmail()

                if not self.mail:
                    logger.error("Failed to connect to Gmail. Retrying...")
                    reconnect_attempts += 1
                    time.sleep(self.config["reconnect_delay"])
                    continue

                reconnect_attempts = 0
                self.mail.select("inbox")

                self.process_pending_emails()
                logger.info("Starting IMAP IDLE mode, waiting for new emails...")

                self.idle_event.clear()

                while not self.idle_event.is_set():
                    self.mail.idle(
                        callback=self.idle_callback, timeout=self.config["idle_timeout"]
                    )
                    self.process_pending_emails()

                    status, data = self.mail.noop()
                    if status != "OK":
                        logger.warning("NOOP failed, reconnecting...")
                        self.cleanup_connection()
                        break

            except Exception as e:
                logger.error(f"Unexpected error in IDLE loop: {e}")
                self.cleanup_connection()
                reconnect_attempts += 1
                time.sleep(self.config["reconnect_delay"])

        logger.critical(
            f"Failed to reconnect after {self.config['max_reconnect_attempts']} attempts. Exiting."
        )

    def cleanup_connection(self):
        """Clean up IMAP connection if it exists."""
        if self.mail:
            try:
                self.mail.close()
                self.mail.logout()
            except Exception:
                pass
            self.mail = None


if __name__ == "__main__":
    processor = InvoiceProcessor()

    try:
        logger.info("Starting Invoice Processor with IMAP IDLE monitoring")
        processor.listen_for_emails()
    except KeyboardInterrupt:
        logger.info("Received keyboard interrupt, shutting down...")
        processor.cleanup_connection()
        logger.info("Invoice Processor shut down gracefully")
    except Exception as e:
        logger.critical(f"Fatal error: {e}")
        processor.cleanup_connection()
