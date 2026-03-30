# ai-receipts

This app automates bookkeeping from forwarded emails:
it extracts transactions with an LLM, stores source artifacts in Google Drive,
and writes structured rows into Google Sheets.

- Reads emails from an IMAP endpoint (presently Google)
- Processes attachments and email content
- Sends these to the Anthropic API for extraction/classification
- Stores `email.eml` + document files in Google Drive
- Adds extracted line items to a Google Sheet (`Transactions` tab)
- Replies to the emails with exact inserted rows and any errors/new accounts

Classification uses two levels:

- `cost_centre` (for example `Personal`, `Rental Properties`, `47 Market St Strata`)
- `account` (for example `Repairs and Maintenance`, `Capital Works`, `Software Subscriptions`)

The `Transactions` tab should have the following columns:

- `Transaction Date`
- `Description`
- `Amount`
- `Currency`
- `Cost Centre`
- `Account`
- `Vendor`
- `Source Folder Link`
- `Source File Link`
- `Notes`

The spreadsheet should also include:

- `CostCentres` tab with columns: `cost_centre_name`, `synonyms`, `notes`
- `Accounts` tab with columns: `account_name`, `synonyms`, `notes`

For a blank-sheet setup guide, see [SHEET_SETUP.md](/Users/paul/development/ai-receipts/SHEET_SETUP.md).

## Requirements

Apart from Python on your local machine, you'll need three external services to
run this app:

- **A Gmail account**: you'll forward emails to this account for processing
    - You'll need an *app password* from Google for IMAP. There's plenty of guides online for this.
    - Any other IMAP account will also work, it doesn't need to be Google.
- **A Google Cloud Service Account**: this provides programmatic access to Google Sheets and Google Drive
    - It needs access to both the Google Sheet and the Google Drive folder you want the app to write into
    - See below for setup details.
- **An Anthropic API Key**: This provides access to the Anthropic/Claude API.
    - Using this API will cost credits. Setting up this entire app and
      processing 14 invoices has cost me US$0.17 so far.
    - Use the Anthropic Console to generate an API key.

### Setting Up a Google Service Account

Follow these steps to setup a Google service account with access to the Google
Sheets API and Google Drive API (you'll need both to run the app):

1. **Create a Google Cloud Project**
   - Go to the [Google Cloud Console](https://console.cloud.google.com/)
   - Click on "New Project" and give it a name
   - Create the project and select it

2. **Enable the Google Sheets API and Google Drive API**
   - Navigate to "APIs & Services" > "Library"
   - Search for "Google Sheets API"
   - Select it and click "Enable"

3. **Create a Service Account**
   - Go to "APIs & Services" > "Credentials"
   - Click "Create Credentials" > "Service Account"
   - Fill in a name, ID, and description for your service account
   - Click "Create and Continue"
   - Assign the role "Editor" (or a more specific role depending on your needs)
   - Click "Continue" and then "Done"

4. **Generate a Key for the Service Account**
   - Find your service account in the list and click on it
   - Go to the "Keys" tab
   - Click "Add Key" > "Create new key"
   - Choose JSON format
   - Click "Create" to download the key file

5. **Share Your Google Sheets**
   - Open the Google Sheet you want to access
   - Click the "Share" button
   - Add the email address of your service account (found in the downloaded JSON file)
   - Give it `Editor` access

6. **Create a Drive Folder for Uploads**
   - In your personal Google Drive, create a folder for receipt uploads
   - Open the folder and click "Share"
   - Add the service account email address
   - Give it `Editor` access
   - Copy the folder ID from the URL:
     - `https://drive.google.com/drive/folders/FOLDER_ID`

7. **Use the Service Account in Your Code**
   - Store the JSON key file securely
   - Place it in `./config/service-account.json`
   - Set `drive_root_folder_id` in `config.yaml`

Notes:

- This works with a normal personal Gmail / My Drive setup. You do not need Google Workspace.
- The service account must be shared onto both the spreadsheet and the Drive folder.
- The service account only sees files/folders it creates or folders/files you explicitly share with it.
- Sharing the parent Drive folder is enough; permissions inherit to files created inside it.

## Running the App

You can run the app locally with `python main.py`, or use the Docker setup
described below. Running the project locally requires the same `./config`
directory as the Docker setup.

### Running with Docker

Ensure you create and populate a `config` directory, so your project looks like
this:

```
project/
├── main.py                 # Your Python script
├── Dockerfile              # Docker configuration
├── docker-compose.yml      # Docker Compose configuration
├── requirements.txt        # Python dependencies
└── config/                 # Configuration directory (you need to create this)
    ├── config.yaml         # Your configuration file
    └── service-account.json # Google service account credentials
```

### Configuration Files

1. Place your `config.yaml` and `service-account.json` files in the `config/` directory.
2. Use `config.example.yaml` as the basis for `config.yaml`.

### Anthropic Model Configuration

To avoid breakage from retired dated model snapshots:

- Set `anthropic_model` to a rolling alias (for example `claude-sonnet-4-5`).
- Optionally set `anthropic_model_fallbacks` to one or more backup model IDs.
- Optionally set `anthropic_model_family` (`sonnet`, `haiku`, or `opus`) to auto-discover a replacement if all configured models are unavailable.

### Drive + Worksheet Configuration

`config.yaml` should define:

- `transactions_worksheet_name`
- `cost_centres_worksheet_name`
- `accounts_worksheet_name`
- `prompt_config_worksheet_name`
- `drive_root_folder_id`

### Prompt Configuration In Sheets

If you create a `PromptConfig` tab, the app will read prompt overrides from it at processing time.

Use two columns:

- `key`
- `value`

Supported keys:

- `system_prompt`
- `base_prompt`
- `additional_prompt`

If the tab or a key is missing, the app falls back to `config.yaml`.

### Building and Running

#### Startup:

```bash
# Build and start the container
docker-compose up -d
```

#### Managing the application:

```bash
# View logs
docker-compose logs -f

# Stop the application
docker-compose down

# Restart the application
docker-compose restart
```

#### Updating the application:

If you make changes to your code:

```bash
# Rebuild and restart
docker-compose up -d --build
```

### Troubleshooting

- If you encounter permissions issues, ensure your configuration files have appropriate read permissions:
  ```bash
  chmod 644 config/config.yaml config/service-account.json
  ```

- To check if the container is running properly:
  ```bash
  docker ps
  ```

- To execute commands inside the container:
  ```bash
  docker exec -it invoice-processor bash
  ```
