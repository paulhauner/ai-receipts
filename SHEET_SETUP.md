# Google Sheet Setup

Start with a blank Google Sheet and create these tabs:

1. `Transactions`
2. `CostCentres`
3. `Accounts`
4. `PromptConfig` (optional)

## `Transactions`

Put this header row in row 1:

`Transaction Date | Description | Amount | Currency | Cost Centre | Account | Vendor | Source Folder Link | Source File Link | Notes`

## `CostCentres`

Put this header row in row 1:

`cost_centre_name | synonyms | notes`

Add at least one row:

`Unassigned |  | Default fallback cost centre`

Add any other cost centres you want, for example:

`Personal |  |`

`47 Market St Strata | strata, market st strata |`

## `Accounts`

Put this header row in row 1:

`account_name | synonyms | notes`

Add any accounts you already know. Example:

`Repairs and Maintenance | repairs, maintenance | all mowing invoices`

`Capital Works | capital improvements |`

## `PromptConfig` (optional)

Put this header row in row 1:

`key | value`

Optional rows:

`system_prompt | <your system prompt>`

`base_prompt | <your base prompt>`

`additional_prompt | <your extra prompt text>`

If `PromptConfig` is missing, the app uses the prompts from `config.yaml`.
