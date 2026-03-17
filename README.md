# Magento Invoice Missing Auto

Appends daily Magento invoice-missing orders from MariaDB to the
shared SharePoint Excel file.

---

## Output

Rows are appended to one active sheet in the SharePoint file:

| Sheet | SQL File | Columns appended |
|---|---|---|
| `Magento_Invoice_Missing` | `Magento Invoice Missing.sql` | Date \| *(JW NOTE — blank)* \| increment_id \| created_at \| cc_type |

- Column A is set to today's date.
- Column B is left blank for manual notes (JW NOTE).
- Columns C onwards are populated from the SQL query results.

---

## Project Structure

```
03_08.19.25_Magento_Invoice_Missing Auto/
├── 00_SQL Scripts/
│   └── 00_SQL Queries/
│       └── 00_Magento/
│           └── Magento Invoice Missing.sql
├── 01_Outputs/              # Local sample/reference files (git-ignored)
├── config.ini               # DB connection settings (git-ignored, auto-generated)
├── generate_report.py       # Main script
├── store_credentials.py     # One-time DB connection + credential setup
├── schedule_task.py         # Registers the Windows Scheduled Task
└── README.md
```

---

## Setup (first time)

### 1. Install dependencies

```bash
pip install pymysql keyring pywin32 paramiko
```

### 2. Configure connection details and store password

`config.ini` is git-ignored and not included in the repository.
Run the setup script — it prompts for all connection details:

```bash
python store_credentials.py
```

- **host, database, user** are saved to `config.ini`
- **password** is saved to **Windows Credential Manager** (encrypted, never written to disk)
- **SSH tunnel host, username, private key path** are saved to `config.ini`
- **SharePoint file URL** is saved to `config.ini`
- Already-filled values are detected and skipped automatically

`config.ini` structure:
```ini
[magento_db]
host     = ...
port     = 3306
database = ...
user     = ...

[ssh_tunnel]
host        = ...
port        = 22
username    = ...
private_key = C:\Users\...\keyfile

[sharepoint]
file_url = https://lgcns-my.sharepoint.com/...
```

> **Note:** The MariaDB server is not directly reachable from outside the corporate
> network. `generate_report.py` automatically opens an SSH tunnel through the bastion
> host configured in `[ssh_tunnel]` before connecting. Make sure you are on VPN and
> that your private key file is accessible.

> **Tip:** The DB credentials (`[magento_db]` and `[ssh_tunnel]`) are identical to
> the `01_Daily PG Capture & Refund error Auto` project. You can copy `config.ini`
> from that project and only update `[sharepoint] file_url`.

---

## Usage

### Run manually

```bash
python generate_report.py
```

The script will:
1. Connect to the Magento DB via SSH tunnel and run the SQL script
2. Report how many invoice-missing orders were found
3. Ask for confirmation before writing
4. Open the SharePoint file via Excel COM
5. Append new rows to the `Magento_Invoice_Missing` sheet
6. Save and close

### Schedule (every weekday at 08:30)

Run once to register the task in Windows Task Scheduler:

```bash
python schedule_task.py
```

This registers a task that runs:
```
python generate_report.py --scheduled
```

In scheduled mode all prompts are skipped — rows are appended automatically.
If the query returns 0 rows, the Excel file is not opened.

---

## Deduplication

Before appending, the script checks existing `increment_id` values in column C
of the sheet. Rows whose `increment_id` is already present are skipped.
This prevents re-insertion when the script runs while unresolved orders are
still returned by the SQL query.

New resolved orders should be added to the `increment_id NOT IN (...)` exclusion
list in `Magento Invoice Missing.sql` to keep the query clean.

---

## Run Summary

After each run, a timestamped entry is appended to the shared summary file
`../run_summary.txt`:

```
=== YYYY-MM-DD HH:MM:SS | Magento Invoice Missing Auto ===
  Magento_Invoice_Missing                  : N row(s) inserted (M skipped)
```

The `(M skipped)` detail only appears when duplicates were found.
Written at every exit path, including when there is nothing to insert (0 rows).

---

## Updating passwords

If the DB password changes, re-run the setup script — it overwrites the stored value:

```bash
python store_credentials.py
```
