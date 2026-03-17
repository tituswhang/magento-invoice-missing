"""
generate_report.py
Appends daily Magento Invoice Missing orders from MySQL to the shared
SharePoint Excel file.

Usage:
    python generate_report.py              # interactive
    python generate_report.py --scheduled  # non-interactive (Task Scheduler)

Reads DB connection settings from config.ini and the password from Windows
Credential Manager (keyring). Opens the SharePoint file via Excel COM,
appends new rows to the 'Magento_Invoice_Missing' sheet, and saves in place.
"""

import configparser
import datetime
import sys
from pathlib import Path
import socket
import threading

import keyring
import paramiko
import pymysql
import pywintypes
import time
import win32com.client

SCHEDULED = "--scheduled" in sys.argv

BASE_DIR    = Path(__file__).parent
CONFIG_FILE = BASE_DIR / "config.ini"
SQL_DIR     = BASE_DIR / "00_SQL Scripts" / "00_SQL Queries" / "00_Magento"

SQL_FILE     = SQL_DIR / "Magento Invoice Missing.sql"
SHEET_NAME   = "Magento_Invoice_Missing"

SUMMARY_FILE = BASE_DIR.parent / "run_summary.txt"
LOG_DIR      = BASE_DIR / "logs"

XL_UP = -4162  # xlUp constant

# Column positions (1-based)
COL_DATE = 1   # A — run date
COL_SQL  = 3   # C — first SQL column (increment_id)


# ---------------------------------------------------------------------------
# SSH tunnel
# ---------------------------------------------------------------------------

class _SSHTunnel:
    """Minimal SSH port-forward tunnel using paramiko directly."""

    def __init__(self, ssh_host, ssh_port, ssh_username, ssh_pkey_path, remote_host, remote_port):
        self._remote = (remote_host, remote_port)
        self._client = paramiko.SSHClient()
        self._client.set_missing_host_key_policy(paramiko.AutoAddPolicy())
        self._client.connect(
            ssh_host, port=ssh_port, username=ssh_username,
            pkey=self._load_key(ssh_pkey_path),
        )
        self._srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        self._srv.bind(("127.0.0.1", 0))
        self.local_bind_port = self._srv.getsockname()[1]
        self._srv.listen(1)
        threading.Thread(target=self._serve, daemon=True).start()

    @staticmethod
    def _load_key(path):
        for cls in (paramiko.RSAKey, paramiko.Ed25519Key, paramiko.ECDSAKey):
            try:
                return cls.from_private_key_file(path)
            except (paramiko.SSHException, ValueError):
                continue
        raise ValueError(f"Could not load private key: {path}")

    def _serve(self):
        try:
            conn, _ = self._srv.accept()
            chan = self._client.get_transport().open_channel(
                "direct-tcpip", self._remote, ("127.0.0.1", self.local_bind_port)
            )
            def fwd(src, dst):
                try:
                    while chunk := src.recv(4096):
                        dst.sendall(chunk)
                except Exception:
                    pass
            threading.Thread(target=fwd, args=(conn, chan), daemon=True).start()
            threading.Thread(target=fwd, args=(chan, conn), daemon=True).start()
        except Exception:
            pass

    def stop(self):
        self._srv.close()
        self._client.close()


# ---------------------------------------------------------------------------
# Bootstrap
# ---------------------------------------------------------------------------

def ensure_config():
    if not CONFIG_FILE.exists():
        print("ERROR: config.ini not found.")
        print("       Run store_credentials.py first to set up connection details.")
        sys.exit(1)


# ---------------------------------------------------------------------------
# DB helpers
# ---------------------------------------------------------------------------

def read_config():
    cfg = configparser.ConfigParser(interpolation=None)
    cfg.read(CONFIG_FILE)
    return cfg


def db_connect(cfg, host=None, port=None):
    section = "magento_db"
    user = cfg[section]["user"]
    password = keyring.get_password(section, user)
    if password is None:
        print(f"ERROR: No password in Credential Manager for [{section}] / {user}.")
        print("       Run store_credentials.py first.")
        sys.exit(1)
    return pymysql.connect(
        host=host or cfg[section]["host"],
        port=port or int(cfg[section].get("port", "3306")),
        database=cfg[section]["database"],
        user=user,
        password=password,
        cursorclass=pymysql.cursors.Cursor,
    )


def run_sql(conn, sql_path):
    """Execute a SQL file and return all rows."""
    sql = sql_path.read_text(encoding="utf-8")
    with conn.cursor() as cur:
        cur.execute(sql)
        rows = cur.fetchall()
    return rows


# ---------------------------------------------------------------------------
# Excel helpers
# ---------------------------------------------------------------------------

def last_data_row(ws):
    """Return the last row index that has a value in column C (increment_id)."""
    return ws.Cells(ws.Rows.Count, COL_SQL).End(XL_UP).Row


def existing_increment_ids(ws):
    """Return a set of increment_id strings already in the sheet (col C, rows 3+)."""
    last = last_data_row(ws)
    if last < 3:
        return set()
    id_range = ws.Range(ws.Cells(3, COL_SQL), ws.Cells(last, COL_SQL)).Value
    if id_range is None:
        return set()
    if not isinstance(id_range, tuple):
        id_range = ((id_range,),)
    result = set()
    for v in id_range:
        val = v[0] if isinstance(v, tuple) else v
        if val is not None:
            s = str(val)
            result.add(s[:-2] if s.endswith(".0") else s)
    return result


def append_rows(ws, rows, today):
    """Append SQL result rows starting after the last data row.

    Layout:
        Col A (1) — run date
        Col B (2) — blank (manual JW NOTE)
        Col C (3) — increment_id  (SQL col 1)
        Col D (4) — created_at    (SQL col 2)
        Col E (5) — cc_type       (SQL col 3)
    """
    start = last_data_row(ws) + 1
    for i, row in enumerate(rows):
        r = start + i
        ws.Cells(r, COL_DATE).Value = today
        # Col B left blank for manual notes
        for j, val in enumerate(row):
            ws.Cells(r, COL_SQL + j).Value = val


# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------

class _Tee:
    """Mirror writes to both the original stream and a log file."""
    def __init__(self, stream, log_file):
        self._stream = stream
        self._log = log_file
    def write(self, data):
        self._stream.write(data)
        self._log.write(data)
    def flush(self):
        self._stream.flush()
        self._log.flush()
    def fileno(self):
        return self._stream.fileno()
    def isatty(self):
        return self._stream.isatty()


# ---------------------------------------------------------------------------
# Summary logging
# ---------------------------------------------------------------------------

def _write_summary(project_name, entries):
    """Append a run summary to the shared daily summary file.

    Each entry is (sheet, count) or (sheet, count, detail_str).
    """
    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    lines = [f"\n=== {now} | {project_name} ===\n"]
    for entry in entries:
        sheet, count = entry[0], entry[1]
        detail = entry[2] if len(entry) > 2 else ""
        suffix = f" ({detail})" if detail else ""
        lines.append(f"  {sheet:<45}: {count} row(s) inserted{suffix}\n")
    with open(SUMMARY_FILE, "a", encoding="utf-8") as f:
        f.writelines(lines)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    ensure_config()
    cfg = read_config()

    # --- Run SQL query ---
    print("Connecting to Magento DB ...")
    tunnel = None
    if cfg.has_section("ssh_tunnel"):
        ssh = cfg["ssh_tunnel"]
        tunnel = _SSHTunnel(
            ssh_host=ssh["host"],
            ssh_port=int(ssh.get("port", "22")),
            ssh_username=ssh["username"],
            ssh_pkey_path=ssh["private_key"],
            remote_host=cfg["magento_db"]["host"],
            remote_port=int(cfg["magento_db"].get("port", "3306")),
        )
        conn = db_connect(cfg, host="127.0.0.1", port=tunnel.local_bind_port)
    else:
        conn = db_connect(cfg)

    try:
        print(f"  Running {SQL_FILE.name} ...", end=" ", flush=True)
        rows = run_sql(conn, SQL_FILE)
        print(f"{len(rows)} rows")
    finally:
        conn.close()
        if tunnel:
            tunnel.stop()

    if not rows:
        print("\nNo invoice-missing orders found. Nothing to write.")
        _write_summary("Magento Invoice Missing Auto", [(SHEET_NAME, 0)])
        return

    # --- Confirm in interactive mode ---
    if not SCHEDULED:
        print(f"\n  {len(rows)} invoice-missing order(s) found")
        answer = input("\nAppend to SharePoint file? [y/N]: ").strip().lower()
        if answer != "y":
            print("Aborted.")
            return

    # --- Open SharePoint file via Excel COM and append ---
    file_url = cfg["sharepoint"]["file_url"]
    today = datetime.date.today()

    _EXCEL_RETRIES = 5
    _EXCEL_RETRY_DELAY = 10  # seconds between retries

    for _attempt in range(_EXCEL_RETRIES):
        print("\nOpening SharePoint file via Excel ...")
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        _retry = False
        try:
            wb = excel.Workbooks.Open(file_url)

            sheet_names = [wb.Sheets(i + 1).Name for i in range(wb.Sheets.Count)]
            print(f"  Sheets found: {sheet_names}")

            ws = wb.Sheets(SHEET_NAME)

            # Filter out increment_ids already present in the sheet.
            existing = existing_increment_ids(ws)
            new_rows = [r for r in rows if str(r[0]) not in existing]
            skipped  = len(rows) - len(new_rows)
            if skipped:
                print(f"  Skipping {skipped} row(s) already in the sheet.")

            if not new_rows:
                print("  No new rows to insert.")
                _write_summary("Magento Invoice Missing Auto", [(SHEET_NAME, 0)])
                wb.Close(False)
                return

            append_rows(ws, new_rows, today)
            print(f"  Appended {len(new_rows)} row(s) to '{SHEET_NAME}'.")

            wb.Save()
            wb.Close(False)
            print("\nSaved successfully.")
            _write_summary("Magento Invoice Missing Auto", [(SHEET_NAME, len(new_rows), f"{skipped} skipped" if skipped else "")])

        except pywintypes.com_error as e:
            if e.args[0] == -2147418111 and _attempt < _EXCEL_RETRIES - 1:
                print(f"\nExcel busy, retrying in {_EXCEL_RETRY_DELAY}s (attempt {_attempt + 1}/{_EXCEL_RETRIES}) ...")
                _retry = True
            else:
                print(f"\nERROR writing to Excel: {e}")
                raise
        except Exception as e:
            print(f"\nERROR writing to Excel: {e}")
            raise
        finally:
            try:
                excel.Quit()
            except Exception:
                pass
        if _retry:
            time.sleep(_EXCEL_RETRY_DELAY)
            continue
        break


if __name__ == "__main__":
    LOG_DIR.mkdir(exist_ok=True)
    _log_path = LOG_DIR / f"{datetime.date.today().strftime('%Y%m%d')}.log"
    _orig_out, _orig_err = sys.stdout, sys.stderr
    with open(_log_path, "a", encoding="utf-8") as _lf:
        _lf.write(f"\n{'='*60}\n{datetime.datetime.now():%Y-%m-%d %H:%M:%S} START\n{'='*60}\n")
        sys.stdout = _Tee(_orig_out, _lf)
        sys.stderr = _Tee(_orig_err, _lf)
        try:
            main()
            sys.stdout.write(f"\n{datetime.datetime.now():%Y-%m-%d %H:%M:%S} DONE\n")
        except Exception:
            import traceback
            traceback.print_exc()
            raise
        finally:
            sys.stdout = _orig_out
            sys.stderr = _orig_err
