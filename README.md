# Discord bot for the JOURNAL tab

Small Discord bot that appends a row to `JOURNAL` in `Budget_2025-2026.xlsx` and marks it `À déposer` (by default).

## Setup
- Python 3.10+ available (local Python is 3.14).
- Install deps (use a venv if you prefer):
  ```bash
  pip install -r requirements.txt
  ```
- Copy `.env.example` to `.env` and fill:
  - `DISCORD_TOKEN`: bot token from the Discord developer portal.
  - `WORKBOOK_PATH`: absolute path to the Excel file (use the Nextcloud copy).
  - Optional: `GUILD_ID` to sync commands only to one server for faster updates.
  - Optional: `DEFAULT_STATUS` to change the status written in column I (default `À déposer`).

## Run
```bash
python -m treso_bot
```
Keep the Excel file closed while testing to avoid lock issues. The bot holds a lock so simultaneous Discord calls do not clash.

## Commands
- `/add_transaction`
  - `compte_comptable` (required): number from column A of `PLAN COMPTABLE` (autocomplete; writes combined label in col D).
  - `montant` (required): numeric string, e.g., `42.50`.
  - `type_de_transaction` (required): choice of `Comptant`, `Chèque`, `Virement direct`.
  - `statut_de_la_transaction` (required): choose (defaults in config to `À déposer`).
  - `nom_du_client_ou_fournisseur` (required).
  - `description` (required).
  - `date` (optional): `YYYY-MM-DD`, empty = today.
  - `numero_du_cheque` (optional).
  - Result: adds the next row with formulas preserved:
    - A: existing id if the row was pre-numbered, otherwise next sequence id
    - B: date
    - C: `=LOOKUP(B{row},'HIDDEN DATA'!$A:$B,'HIDDEN DATA'!$C:$C)`
    - D: `<number> - <name>` from `PLAN COMPTABLE`
    - E: `=VLOOKUP(D{row},'PLAN COMPTABLE'!$C:$D,2,0)`
    - F: amount
    - G: transaction type
    - H: cheque number (if provided)
    - I: status
    - J: description
    - K: client/fournisseur
- `/list_accounts`: shows the account numbers and labels from `PLAN COMPTABLE` to help fill the command.

## Notes
- The workbook contains data validations that trigger an `openpyxl` warning when loaded; keep a backup of the file and verify the dropdowns still work after the first write.
- If the bot cannot find the Excel file or the account number, it replies with a clear error message instead of writing anything.
