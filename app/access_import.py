"""One-time import of historical HMV register rows from Access MDB/ACCDB/ACCDE.

Requires the Microsoft Access Database Engine (ACE) ODBC driver on Windows and
pyodbc in the application. ACCDE files are supported when their tables are
accessible through ACE (a compiled ACCDE is not necessarily encrypted).
"""
import hashlib
import hmac
from pathlib import Path

from . import hmv
from .utils import clean, parse_date, to_float

# PBKDF2 hash of the user-supplied unlock passcode. This is a local-use gate,
# not a substitute for Windows account/file permissions or database encryption.
_UNLOCK_SALT = bytes.fromhex(
    "4b41564153555f484d565f4143434553535f494d504f52545f32303236"
)
_UNLOCK_HASH = bytes.fromhex(
    "c2924d0a2721d0b13a6405077dbaa367fa933a27bdce427d1f776466a205d651"
)
_UNLOCK_ITERATIONS = 240000

def verify_unlock_passcode(value):
    candidate = hashlib.pbkdf2_hmac(
        "sha256", str(value or "").encode("utf-8"), _UNLOCK_SALT,
        _UNLOCK_ITERATIONS
    )
    return hmac.compare_digest(candidate, _UNLOCK_HASH)


def import_completed(con):
    row = con.execute(
        "SELECT completed FROM hmv_access_import_control WHERE id=1"
    ).fetchone()
    return bool(row and row[0])


def mark_import_completed(con):
    con.execute(
        "UPDATE hmv_access_import_control SET completed=1, updated_at=CURRENT_TIMESTAMP WHERE id=1"
    )
    con.commit()


def reset_import_lock(con):
    con.execute(
        "UPDATE hmv_access_import_control SET completed=0, updated_at=CURRENT_TIMESTAMP WHERE id=1"
    )
    con.commit()


def _pyodbc():
    try:
        import pyodbc
        return pyodbc
    except ImportError as exc:
        raise RuntimeError(
            "Access import support is not installed. Install the application update "
            "containing pyodbc, and ensure Microsoft Access Database Engine (ACE) "
            "ODBC driver is installed."
        ) from exc


def _connection_string(path, driver):
    return "DRIVER={%s};DBQ=%s;" % (driver, str(Path(path).resolve()))


def _open_access(path):
    pyodbc = _pyodbc()
    drivers = [d for d in pyodbc.drivers() if "access" in d.lower()]
    if not drivers:
        raise RuntimeError(
            "Microsoft Access ODBC driver was not found. Install the Microsoft "
            "Access Database Engine matching this application's 32-bit/64-bit "
            "architecture, then restart the application."
        )
    errors = []
    for driver in drivers:
        try:
            return pyodbc.connect(_connection_string(path, driver), timeout=15), pyodbc
        except Exception as exc:
            errors.append("%s: %s" % (driver, exc))
    raise RuntimeError(
        "Could not open the Access file. It may be password-protected, damaged, "
        "or require a different ACE driver. Details: " + " | ".join(errors)
    )


def list_access_tables(path):
    """Return user table names and column names from an MDB/ACCDB/ACCDE."""
    con, _ = _open_access(path)
    try:
        cur = con.cursor()
        names = []
        for row in cur.tables():
            table_type = str(getattr(row, "table_type", "") or "").upper()
            name = str(getattr(row, "table_name", "") or "")
            if name and not name.startswith("MSys") and table_type in ("TABLE", "VIEW"):
                names.append(name)
        result = []
        for name in sorted(set(names), key=str.lower):
            escaped = name.replace("]", "]]" )
            cur.execute("SELECT * FROM [%s] WHERE 1=0" % escaped)
            columns = [d[0] for d in cur.description or []]
            result.append((name, columns))
        return result
    finally:
        con.close()


def _norm(name):
    return "".join(ch.lower() for ch in str(name or "") if ch.isalnum())


# Access field aliases based on the supplied K_HMV table export/field list.
_FIELD_ALIASES = {
    "today_date": ("TodayDate", "Today_Date", "MemoDate"),
    "txn_date": ("Date", "TxnDate", "TransactionDate"),
    "txn_id": ("TransID", "TransactionID", "Trans_ID"),
    "account_no": ("AccountNo", "AccountNumber", "AcNo"),
    "bo_name": ("BOName", "BranchOffice", "BO"),
    "amount": ("Amount", "WithdrawalAmount"),
    "to_whom": ("ToWhomMemoIsSent", "ToWhom", "Subdivision"),
    "signature_pm": ("Signature_PM", "SignaturePM"),
    "receipt_date": ("DateOfReceiptBackMemo", "ReceiptDate"),
    "result": ("Result", "VerificationResult"),
    "initial_pm": ("InitialOfPM", "InitialPM"),
    "reminder_date": ("ReminderIssuedDate", "ReminderDate"),
    "remarks": ("Remarks", "RLNumber", "RLNo"),
    "name": ("Name", "DepositorName", "CustomerName"),
    "address": ("Address", "DepositorAddress"),
    "so_name": ("SOName", "OfficeName"),
    "so_lid": ("SOLID", "SOLId", "SOL_ID"),
    "fy_serial": ("Ser", "SerialNo", "MemoNo", "SNo"),
    "seq": ("sEQ", "Seq", "Sequence", "UniqueKey"),
}


def _mapped_row(source, column_map):
    by_name = {_norm(k): v for k, v in source.items()}
    out = {}
    for target, aliases in _FIELD_ALIASES.items():
        value = None
        for alias in aliases:
            key = _norm(alias)
            if key in by_name:
                value = by_name[key]
                break
        out[target] = value
    return out


def _date(value):
    return parse_date(value) or ""


def import_hmv_table(con, access_path, table_name):
    """Import an Access table into hmv_register. Existing rows are never overwritten.

    The source `Ser` is preserved as the displayed FY serial where possible. The
    internal SQLite `ser` remains an independent primary key. Duplicate `sEQ`
    values (or generated date/account/transaction keys) are skipped.
    """
    path = Path(access_path)
    if path.suffix.lower() not in (".mdb", ".accdb", ".accde"):
        raise ValueError("Choose an Access .mdb, .accdb or .accde file.")
    access_con, _ = _open_access(path)
    try:
        escaped = str(table_name).replace("]", "]]" )
        cur = access_con.cursor()
        cur.execute("SELECT * FROM [%s]" % escaped)
        column_names = [d[0] for d in cur.description or []]
        if not column_names:
            raise ValueError("The selected Access table has no readable columns.")
        raw_rows = cur.fetchall()
        records = [dict(zip(column_names, tuple(row))) for row in raw_rows]
    finally:
        access_con.close()

    if not records:
        raise ValueError("The selected Access table contains no records.")

    available = {_norm(name) for name in column_names}
    required_aliases = {
        "txn_date": ("Date", "TxnDate", "TransactionDate"),
        "txn_id": ("TransID", "TransactionID", "Trans_ID"),
        "account_no": ("AccountNo", "AccountNumber", "AcNo"),
        "amount": ("Amount", "WithdrawalAmount"),
    }
    missing = [target for target, aliases in required_aliases.items()
               if not any(_norm(alias) in available for alias in aliases)]
    if missing:
        raise ValueError(
            "The selected table does not look like the HMV register. Required fields "
            "not found: " + ", ".join(missing) + ". Select the table containing Date, "
            "TransID, AccountNo and Amount."
        )

    added = duplicates = invalid = 0
    con.execute("BEGIN")
    try:
        for source in records:
            row = _mapped_row(source, column_names)
            txn_date = _date(row["txn_date"])
            if not txn_date or not clean(row["txn_id"]) or not clean(row["account_no"]):
                invalid += 1
                continue
            # Annual memo numbering follows the memo-generation date (TodayDate),
            # not the underlying withdrawal date. Older Access tables contain both.
            memo_date = _date(row["today_date"]) or txn_date
            fy = hmv.financial_year_for(memo_date)
            seq = clean(row["seq"])
            if not seq:
                seq = "%s|%s|%s" % (txn_date, clean(row["account_no"]), clean(row["txn_id"]))
            if con.execute("SELECT 1 FROM hmv_register WHERE seq=?", (seq,)).fetchone():
                duplicates += 1
                continue

            requested_serial = row["fy_serial"]
            try:
                requested_serial = int(requested_serial) if requested_serial not in (None, "") else None
            except (TypeError, ValueError):
                requested_serial = None
            if requested_serial is None or requested_serial < 1 or con.execute(
                    "SELECT 1 FROM hmv_register WHERE financial_year=? AND fy_serial=?",
                    (fy, requested_serial)).fetchone():
                requested_serial = con.execute(
                    "SELECT COALESCE(MAX(fy_serial),0)+1 FROM hmv_register WHERE financial_year=?",
                    (fy,)
                ).fetchone()[0]

            amount = to_float(row["amount"])
            con.execute(
                "INSERT INTO hmv_register(financial_year,fy_serial,today_date,txn_date,txn_id,"
                "account_no,bo_name,amount,to_whom,signature_pm,receipt_date,result,initial_pm,"
                "reminder_date,remarks,name,address,so_name,so_lid,seq) "
                "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (fy, requested_serial, memo_date, txn_date,
                 clean(row["txn_id"]), clean(row["account_no"]), clean(row["bo_name"]), amount,
                 clean(row["to_whom"]), clean(row["signature_pm"]), _date(row["receipt_date"]) or None,
                 clean(row["result"]), clean(row["initial_pm"]), _date(row["reminder_date"]) or None,
                 clean(row["remarks"]), clean(row["name"]), clean(row["address"]),
                 clean(row["so_name"]), clean(row["so_lid"]), seq)
            )
            added += 1
        con.commit()
    except Exception:
        con.rollback()
        raise
    return {"read": len(records), "added": added, "duplicates": duplicates,
            "invalid": invalid, "table": table_name, "file": path.name}
