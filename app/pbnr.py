"""PBNR - Interest Addition to SB and SSA accounts: data and logic.

Rebuilt from the Access form "Interest addition" (Fetch Account / Post). One table, ``AddInt``,
holds one row per account per interest financial year:

    AddInt column         meaning
    --------------------  ----------------------------------------------------------------
    account_no            Account No. - linked to the central master (hmv_index.account_number)
    dlt                   Date of last transaction, copied from the central master
    balance               Balance, picked from the balance text file (only while interest
                          has not been added)
    pb_called_date        PB (passbook) Called Date
    pb_received_date      PB Received Date
    int_added_date        Int Added Date - can be written once; later changes are locked
    remarks               Remarks
    fy                    Interest financial year = the LAST financial year, e.g. 2025-26.
                          Passbooks are received 1 April - 30 June of the following year.
    pb_returned_date      Date of PB Returned to BO
    scheme                Only schemes starting with SB or SSA are allowed (also a CHECK)
    bo_name               BO name from the central master
    rl_number             RL number the passbook was returned under
    pm_initial            Initial of PM

Two more tables feed the account screen, which shows an INNER JOIN of all three:

    hmv_index (central master)  ->  Name, Scheme, BO Name
    FY                          ->  interest amount per financial year, 2022-23 ... 2029-30,
                                    filled by Tools > Interest Upload from the rows whose remark
                                    is "Consolidated" (the row's date decides the FY column)
    BalanceText                 ->  the last balance text file (Tools > Balance), one row per
                                    SB / SSA account

"Interest Posted" writes today's date into AddInt.int_added_date (once; then locked).

The central master is the account list uploaded once from the Main Menu; PBNR never has its
own account import. Dates are stored as ISO text (YYYY-MM-DD).
"""
import hashlib
import hmac
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from . import db, hmv
from .utils import clean, fmt_date, parse_date, to_float

FY_LIST = tuple("%d-%02d" % (y, (y + 1) % 100) for y in range(2022, 2030))   # 2022-23 ... 2029-30


def fy_column(fy: str) -> str:
    """Column of table FY for a financial year: '2022-23' -> fy_2022_23."""
    return "fy_" + fy.replace("-", "_")


_FY_COLUMNS_SQL = ",\n".join("    %s REAL" % fy_column(f) for f in FY_LIST)

SCHEMA = """
CREATE TABLE IF NOT EXISTS AddInt (
    id               INTEGER PRIMARY KEY AUTOINCREMENT,
    account_no       TEXT NOT NULL REFERENCES hmv_index(account_number),
    acct_key         TEXT,                        -- account number without leading zeros
    dlt              TEXT,                        -- date of last transaction (from central)
    balance          REAL,                        -- from the balance text file
    pb_called_date   TEXT,
    pb_received_date TEXT,
    int_added_date   TEXT,
    remarks          TEXT DEFAULT '',
    fy               TEXT NOT NULL,               -- interest year, e.g. 2025-26
    pb_returned_date TEXT,
    scheme           TEXT NOT NULL
                     CHECK (upper(scheme) LIKE 'SB%' OR upper(scheme) LIKE 'SSA%'),
    bo_name          TEXT DEFAULT '',
    rl_number        TEXT DEFAULT '',
    pm_initial       TEXT DEFAULT '',
    created_at       TEXT DEFAULT CURRENT_TIMESTAMP,
    UNIQUE (account_no, fy)
);
CREATE INDEX IF NOT EXISTS idx_addint_key ON AddInt(acct_key, fy);
CREATE INDEX IF NOT EXISTS idx_addint_fy ON AddInt(fy);

CREATE TABLE IF NOT EXISTS BalanceText (
    account_number TEXT PRIMARY KEY REFERENCES hmv_index(account_number),
    balance        REAL,
    scheme         TEXT DEFAULT '',
    report_date    TEXT,                          -- "Balancing Report For dd-mm-yyyy"
    source_file    TEXT DEFAULT '',
    uploaded_at    TEXT DEFAULT CURRENT_TIMESTAMP
);
""" + """
CREATE TABLE IF NOT EXISTS FY (
    account_number TEXT PRIMARY KEY REFERENCES hmv_index(account_number),
""" + _FY_COLUMNS_SQL + """,
    updated_at     TEXT DEFAULT CURRENT_TIMESTAMP
);
"""

DATE_FIELDS = {
    "called": ("pb_called_date", "PB called"),
    "received": ("pb_received_date", "PB received"),
    "int_added": ("int_added_date", "Interest added"),
    "returned": ("pb_returned_date", "PB returned to BO"),
}

STAGES = {   # filter name -> (label, SQL condition on AddInt a)
    "all": ("All entries", "1=1"),
    "notcalled": ("PB not yet called",
                  "a.pb_called_date IS NULL AND a.pb_received_date IS NULL"),
    "called": ("Called - PB awaited",
               "a.pb_called_date IS NOT NULL AND a.pb_received_date IS NULL"),
    "notreceived": ("PB not received (called or not)", "a.pb_received_date IS NULL"),
    "allreceived": ("PB received (any later step)", "a.pb_received_date IS NOT NULL"),
    "received": ("PB received - interest not added",
                 "a.pb_received_date IS NOT NULL AND a.int_added_date IS NULL"),
    "posted": ("Interest added - PB not returned",
               "a.int_added_date IS NOT NULL AND a.pb_returned_date IS NULL"),
    "intadded": ("Interest added (including PBs returned to BO)",
                 "a.int_added_date IS NOT NULL"),
    "returned": ("PB returned to BO", "a.pb_returned_date IS NOT NULL"),
}


class PbnrError(ValueError):
    """A rule of the PBNR work-flow was not met; the message is meant for the user."""


def today() -> date:
    return date.today()


def ensure_schema(con):
    con.executescript(SCHEMA)
    con.commit()


# ---- financial year rules --------------------------------------------------------

def fy_label(start_year: int) -> str:
    return f"{start_year}-{(start_year + 1) % 100:02d}"


def fy_start_year(fy: str) -> int:
    m = re.fullmatch(r"\s*(\d{4})-(\d{2})\s*", fy or "")
    if not m or (int(m.group(1)) + 1) % 100 != int(m.group(2)):
        raise PbnrError(f"'{fy}' is not a financial year such as 2025-26.")
    return int(m.group(1))


def last_fy(on=None) -> str:
    """The LAST financial year: the one before the financial year containing `on`
    (today by default). 28-Nov-2026 -> 2025-26; 15-May-2026 -> 2025-26; 15-Feb-2026 -> 2024-25."""
    current = hmv.financial_year_for(on or today())
    return fy_label(fy_start_year(current) - 1)


def receipt_window(fy: str):
    """(start, end) ISO dates in which passbooks for interest year `fy` are normally received:
    1 April to 30 June of the following year."""
    y = fy_start_year(fy) + 1
    return f"{y}-04-01", f"{y}-06-30"


def in_receipt_window(fy: str, iso: str) -> bool:
    start, end = receipt_window(fy)
    return bool(iso) and start <= iso <= end


def window_warning(fy: str, iso: str) -> str:
    """Text to show when a PB received date falls outside 1 April - 30 June; '' when inside."""
    if in_receipt_window(fy, iso):
        return ""
    start, end = receipt_window(fy)
    return (f"{fmt_date(iso)} is outside the normal receipt period for FY {fy} "
            f"({fmt_date(start)} to {fmt_date(end)}).")


def fy_choices(con):
    """Financial years for the selector: the last FY, every FY already in AddInt, newest first."""
    found = {r[0] for r in con.execute("SELECT DISTINCT fy FROM AddInt")}
    found.add(last_fy())
    return sorted(found, reverse=True)


# ---- scheme rule -------------------------------------------------------------------

def is_allowed_scheme(scheme) -> bool:
    """Only schemes that start with SB or SSA take part in interest addition."""
    return (scheme or "").strip().upper().startswith(("SB", "SSA"))


# ---- lookups -----------------------------------------------------------------------

def find_central(con, account_no):
    """The central-master row for an account number (leading zeros do not matter)."""
    return hmv.find_index(con, (account_no or "").strip())


def get_row(con, account_no, fy):
    central = find_central(con, account_no)
    if not central:
        return None
    return con.execute("SELECT * FROM AddInt WHERE account_no = ? AND fy = ?",
                       (central["account_number"], fy)).fetchone()


def lookup(con, account_no, fy):
    """Everything the account screen shows: (central row or None, AddInt row or None)."""
    central = find_central(con, account_no)
    row = None
    if central:
        row = con.execute("SELECT * FROM AddInt WHERE account_no = ? AND fy = ?",
                          (central["account_number"], fy)).fetchone()
    return central, row


def ensure_row(con, account_no, fy, balance=None, commit=True):
    """The AddInt row for (account, FY); created from the central master when missing.
    Refuses accounts that are not in the central master or are not SB / SSA."""
    fy_start_year(fy)
    account_no = (account_no or "").strip()
    if not account_no:
        raise PbnrError("Enter the account number.")
    central = find_central(con, account_no)
    if not central:
        raise PbnrError(f"Account {account_no} is not in the central master. "
                        "Upload the shared account master from the Main Menu first.")
    if not (central["bo_name"] or "").strip():
        raise PbnrError(f"Account {central['account_number']} has no BO name in the account index. "
                        "Accounts without a BO name are excluded from PBNR.")
    if not is_allowed_scheme(central["scheme"]):
        raise PbnrError(f"Account {central['account_number']} has scheme "
                        f"'{central['scheme'] or 'blank'}'. Interest addition is only for "
                        "schemes starting with SB or SSA.")
    row = con.execute("SELECT * FROM AddInt WHERE account_no = ? AND fy = ?",
                      (central["account_number"], fy)).fetchone()
    if row:
        return row
    con.execute(
        "INSERT INTO AddInt(account_no, acct_key, dlt, balance, fy, scheme, bo_name) "
        "VALUES (?,?,?,?,?,?,?)",
        (central["account_number"], hmv.acct_key(central["account_number"]),
         _central_dlt(central), balance, fy, central["scheme"], central["bo_name"] or ""))
    if commit:
        con.commit()
    return con.execute("SELECT * FROM AddInt WHERE account_no = ? AND fy = ?",
                       (central["account_number"], fy)).fetchone()


def _central_dlt(central):
    try:
        return central["last_txn_date"]
    except (IndexError, KeyError):
        return None


def sync_from_central(con) -> int:
    """Refresh DLT, scheme and BO name from the central master on rows whose interest has
    not been added yet (a new upload may have changed them). A scheme that is no longer
    SB / SSA is not copied. Returns the number of rows looked at."""
    cur = con.execute(
        "UPDATE AddInt SET "
        "bo_name = COALESCE((SELECT h.bo_name FROM hmv_index h "
        "                    WHERE h.account_number = AddInt.account_no), bo_name), "
        "dlt = COALESCE((SELECT h.last_txn_date FROM hmv_index h "
        "                WHERE h.account_number = AddInt.account_no), dlt), "
        "scheme = COALESCE((SELECT h.scheme FROM hmv_index h "
        "                   WHERE h.account_number = AddInt.account_no "
        "                   AND (upper(h.scheme) LIKE 'SB%' OR upper(h.scheme) LIKE 'SSA%')), scheme) "
        "WHERE int_added_date IS NULL AND EXISTS (SELECT 1 FROM hmv_index h "
        "WHERE h.account_number = AddInt.account_no AND TRIM(COALESCE(h.bo_name,'')) <> '')")
    con.commit()
    return cur.rowcount


# ---- the activities, one account at a time -----------------------------------------

def _need_date(on_date) -> str:
    iso = parse_date(on_date)
    if not iso:
        raise PbnrError("Enter the date as dd-mm-yyyy.")
    if iso > today().isoformat():
        raise PbnrError("The date cannot be in the future.")
    return iso


def _fresh(con, row_id):
    return con.execute("SELECT * FROM AddInt WHERE id = ?", (row_id,)).fetchone()


def mark_called(con, account_no, fy, on_date):
    """PB Called Date: the passbook has been called from the BO."""
    iso = _need_date(on_date)
    row = ensure_row(con, account_no, fy)
    if row["pb_called_date"]:
        raise PbnrError(f"The passbook was already called on {fmt_date(row['pb_called_date'])}.")
    if row["pb_received_date"]:
        raise PbnrError("The passbook is already received; it cannot be marked as called.")
    con.execute("UPDATE AddInt SET pb_called_date = ? WHERE id = ?", (iso, row["id"]))
    con.commit()
    return _fresh(con, row["id"])


def mark_received(con, account_no, fy, on_date):
    """PB Received Date: the passbook has come back from the BO for interest addition."""
    iso = _need_date(on_date)
    row = ensure_row(con, account_no, fy)
    if row["pb_received_date"]:
        raise PbnrError(f"The passbook was already received on "
                        f"{fmt_date(row['pb_received_date'])}.")
    if row["pb_called_date"] and iso < row["pb_called_date"]:
        raise PbnrError(f"The passbook cannot be received before it was called "
                        f"({fmt_date(row['pb_called_date'])}).")
    con.execute("UPDATE AddInt SET pb_received_date = ? WHERE id = ?", (iso, row["id"]))
    con.commit()
    return _fresh(con, row["id"])


def post_interest(con, account_no, fy, on_date, require_received=True):
    """Int Added Date - written once; a second posting, or any later change, is refused (the
    Access rule "cannot be posted or edited a second time"). With require_received the PB
    received date must exist first; the account screen's "Interest Posted" passes False."""
    iso = _need_date(on_date)
    row = ensure_row(con, account_no, fy)
    if row["int_added_date"]:
        raise PbnrError(f"Interest was already added on {fmt_date(row['int_added_date'])}. "
                        "It cannot be posted or edited a second time.")
    if require_received and not row["pb_received_date"]:
        raise PbnrError("Record the PB received date first; interest is added in the passbook.")
    if row["pb_received_date"] and iso < row["pb_received_date"]:
        raise PbnrError("Interest cannot be added before the passbook was received "
                        f"({fmt_date(row['pb_received_date'])}).")
    n = con.execute("UPDATE AddInt SET int_added_date = ? WHERE id = ? "
                    "AND int_added_date IS NULL", (iso, row["id"])).rowcount
    con.commit()
    if not n:                                   # lost a race with another posting
        raise PbnrError("Interest was already added. It cannot be posted a second time.")
    return _fresh(con, row["id"])


def mark_returned(con, account_no, fy, on_date, rl_number="", pm_initial=""):
    """Date of PB Returned to BO, with the RL number and the PM's initial."""
    iso = _need_date(on_date)
    row = ensure_row(con, account_no, fy)
    if row["pb_returned_date"]:
        raise PbnrError(f"The passbook was already returned on "
                        f"{fmt_date(row['pb_returned_date'])}.")
    if not row["pb_received_date"]:
        raise PbnrError("The passbook has not been received, so it cannot be returned.")
    if iso < row["pb_received_date"]:
        raise PbnrError("The passbook cannot be returned before it was received "
                        f"({fmt_date(row['pb_received_date'])}).")
    con.execute("UPDATE AddInt SET pb_returned_date = ?, rl_number = ?, pm_initial = ? "
                "WHERE id = ?",
                (iso, (rl_number or "").strip(), (pm_initial or "").strip(), row["id"]))
    con.commit()
    return _fresh(con, row["id"])


def save_remarks(con, account_no, fy, text):
    row = ensure_row(con, account_no, fy)
    con.execute("UPDATE AddInt SET remarks = ? WHERE id = ?", ((text or "").strip(), row["id"]))
    con.commit()
    return _fresh(con, row["id"])


def clear_date(con, account_no, fy, which):
    """Take back one step ('called', 'received', 'returned', 'int_added'). The UI asks for the
    owner passcode before 'int_added'. A step cannot be taken back while a later one stands."""
    if which not in DATE_FIELDS:
        raise PbnrError("Unknown step.")
    row = get_row(con, account_no, fy)
    if not row:
        raise PbnrError("There is no PBNR entry for this account and year.")
    column, label = DATE_FIELDS[which]
    if not row[column]:
        raise PbnrError(f"'{label}' has no date to clear.")
    if which == "called" and row["pb_received_date"]:
        raise PbnrError("The passbook is already received; clear the later steps first.")
    if which == "received" and (row["int_added_date"] or row["pb_returned_date"]):
        raise PbnrError("Interest is added or the passbook returned; clear those steps first.")
    if which == "int_added" and row["pb_returned_date"]:
        raise PbnrError("The passbook is already returned; clear that step first.")
    extra = ", rl_number = '', pm_initial = ''" if which == "returned" else ""
    con.execute(f"UPDATE AddInt SET {column} = NULL{extra} WHERE id = ?", (row["id"],))
    con.commit()
    return _fresh(con, row["id"])


# ---- bulk steps ----------------------------------------------------------------------

def mark_called_bulk(con, ids, on_date) -> int:
    """Stamp PB Called Date on the listed entries that have no called / received date."""
    iso = _need_date(on_date)
    ids = list(ids)
    n = 0
    for i in range(0, len(ids), 500):
        chunk = ids[i:i + 500]
        n += con.execute(
            f"UPDATE AddInt SET pb_called_date = ? WHERE id IN ({','.join('?' * len(chunk))}) "
            "AND pb_called_date IS NULL AND pb_received_date IS NULL", [iso, *chunk]).rowcount
    con.commit()
    return n


def called_update_opens(fy: str) -> str:
    """First ISO date on which PB Called Date may be updated for interest year `fy`:
    1 July of the following year (the receipt period ends on 30 June)."""
    return f"{fy_start_year(fy) + 1}-07-01"


def called_update_closes(fy: str) -> str:
    """Last ISO date of the PB Called Date update period: 14 July of the following year."""
    return f"{fy_start_year(fy) + 1}-07-14"


def called_update_open(fy: str, on=None) -> bool:
    """True only from 1 July to 14 July (both included) of the year following `fy`."""
    on = on or today()
    iso = on.strftime("%Y-%m-%d")
    return called_update_opens(fy) <= iso <= called_update_closes(fy)


def update_called_for_ledger(con, fy: str) -> int:
    """PBNR Ledger button: stamp today's date as PB Called Date on every entry of `fy` whose
    passbook is neither called nor received. Allowed only from 1 July to 14 July of the year
    following the financial year. Returns the number of entries updated."""
    if not called_update_open(fy):
        raise PbnrError(f"PB Called Date can be updated for FY {fy} only from "
                        f"{fmt_date(called_update_opens(fy))} to {fmt_date(called_update_closes(fy))}.")
    ids = [r["id"] for r in list_rows(con, fy, "notcalled")]
    if not ids:
        return 0
    return mark_called_bulk(con, ids, today().strftime("%d-%m-%Y"))


# ---- reset / delete of table data (always after a restorable backup) -------------------------

def verify_reset_passcode(value) -> bool:
    """Reset / delete passcode - the same passcode as every other Delete option."""
    from . import security
    return security.verify_delete_passcode(value)


def fy_table_count(con) -> int:
    return con.execute("SELECT COUNT(*) FROM FY").fetchone()[0]


def delete_fy_table_data(con, backup_dir=None):
    """File > Delete FY table data: a restorable backup of the whole database is made first
    (File > Restore from backup brings the data back), then every row of table FY is deleted.
    Returns (rows deleted, backup path)."""
    from . import backup
    n = fy_table_count(con)
    saved = backup.backup_db(con, backup_dir, tag="BeforeFYDelete")
    con.execute("DELETE FROM FY")
    con.commit()
    return n, saved


def reset_all_except_fy(con, passcode, backup_dir=None):
    """Delete the data of EVERY table except table FY (fresh initialisation). Needs the reset
    passcode. A restorable backup is made first. Returns ({table: rows deleted}, backup path)."""
    if not verify_reset_passcode(passcode):
        raise PbnrError("The passcode is incorrect. No data was deleted.")
    from . import backup
    saved = backup.backup_db(con, backup_dir, tag="BeforeResetExceptFY")
    tables = [r[0] for r in con.execute(
        "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' "
        "AND upper(name) <> 'FY'")]
    removed = {}
    try:
        for table in tables:
            removed[table] = con.execute(f'SELECT COUNT(*) FROM "{table}"').fetchone()[0]
            con.execute(f'DELETE FROM "{table}"')
        try:
            con.execute("DELETE FROM sqlite_sequence")
        except Exception:
            pass
        con.commit()
    except Exception:
        con.rollback()
        raise
    db.ensure_schema(con)          # blank office-settings row and the memo wording, as on a new install
    return removed, saved


def set_rl_number(con, fy, rl_number, pm_initial="", returned_on=None) -> int:
    """After posting the returned passbooks: write the RL number (and the PM's initial) on every
    returned passbook of `fy` that has no RL number yet - optionally only those returned on a date."""
    rl_number = (rl_number or "").strip()
    if not rl_number:
        raise PbnrError("Enter the RL number.")
    sql = ("UPDATE AddInt SET rl_number = ?, pm_initial = CASE WHEN ? <> '' THEN ? ELSE pm_initial END "
           "WHERE fy = ? AND pb_returned_date IS NOT NULL AND TRIM(COALESCE(rl_number,'')) = ''")
    pm = (pm_initial or "").strip()
    args = [rl_number, pm, pm, fy]
    if returned_on:
        sql += " AND pb_returned_date = ?"
        args.append(returned_on)
    n = con.execute(sql, args).rowcount
    con.commit()
    return n


def get_pm_initial(con) -> str:
    return db.get_meta(con, "pbnr_pm_initial")


def save_pm_initial(con, value):
    db.set_meta(con, "pbnr_pm_initial", (value or "").strip())


# ---- lists, counts, stage ----------------------------------------------------------------

def stage_of(row) -> str:
    """Where an entry stands, in words."""
    if row["pb_returned_date"]:
        return "PB returned to BO"
    if row["int_added_date"]:
        return "Interest added"
    if row["pb_received_date"]:
        return "PB received"
    if row["pb_called_date"]:
        return "PB called"
    return "Not called"


def is_late(row) -> bool:
    """True when the passbook was received outside 1 April - 30 June."""
    return bool(row["pb_received_date"]) and not in_receipt_window(row["fy"],
                                                                   row["pb_received_date"])


def list_rows(con, fy, stage="all", bo=None, text=None, limit=None, returned_on=None):
    """Return PBNR rows for one interest FY, enriched with central-master details and FY interest.

    `stage` is a key of STAGES; `bo` filters by BO name; `text` searches account number,
    depositor name, remarks and RL number. `returned_on` optionally restricts the result
    to passbooks returned to the BO on one ISO date (YYYY-MM-DD).
    """
    if stage not in STAGES:
        raise PbnrError("Unknown filter.")

    where, args = ["a.fy = ?", STAGES[stage][1]], [fy]

    if bo:
        where.append("a.bo_name = ? COLLATE NOCASE")
        args.append(bo)

    if returned_on:
        # Validate the date format and ensure the filter is a real calendar date.
        parsed_returned_on = parse_date(returned_on)
        if not parsed_returned_on:
            raise PbnrError("Enter the returned date as dd-mm-yyyy or yyyy-mm-dd.")
        where.append("a.pb_returned_date = ?")
        args.append(parsed_returned_on)

    if text:
        like = f"%{text}%"
        where.append("(a.account_no LIKE ? OR h.name LIKE ? OR a.remarks LIKE ? "
                     "OR a.rl_number LIKE ?)")
        args += [like] * 4

    # The interest for this AddInt financial year is stored in the matching FY column.
    # FY_LIST is bounded (2022-23 through 2029-30); for other valid years return NULL.
    interest_column = fy_column(fy) if fy in FY_LIST else None
    interest_select = f"f.{interest_column} AS fy_interest" if interest_column else (
        "NULL AS fy_interest"
    )

    sql = (
        "SELECT a.*, h.name AS name, h.address AS address, h.status AS central_status, "
        "h.bo_name AS current_bo_name, h.scheme AS current_scheme, "
        f"{interest_select} "
        "FROM AddInt a "
        "JOIN hmv_index h ON h.account_number = a.account_no "
        "LEFT JOIN FY f ON f.account_number = a.account_no "
        "WHERE TRIM(COALESCE(h.bo_name,'')) <> '' AND " + " AND ".join(where) +
        " ORDER BY a.bo_name, a.account_no"
    )
    if limit:
        sql += f" LIMIT {int(limit)}"
    return con.execute(sql, args).fetchall()


def counts(con, fy) -> dict:
    """Number of entries at each stage for the year."""
    out = {}
    for key, (_label, cond) in STAGES.items():
        out[key] = con.execute(f"SELECT COUNT(*) FROM AddInt a WHERE a.fy = ? AND {cond}",
                               (fy,)).fetchone()[0]
    return out


def distinct_bos(con, fy):
    return [r[0] for r in con.execute(
        "SELECT DISTINCT bo_name FROM AddInt WHERE fy = ? AND bo_name <> '' ORDER BY bo_name",
        (fy,))]


# ---- the account screen: Central + FY + BalanceText, inner joined -------------------------------

_JOIN_SQL = ("SELECT f.*, h.name AS name, h.scheme AS scheme, h.bo_name AS bo_name, "
             "b.balance AS balance, b.report_date AS report_date "
             "FROM hmv_index h "
             "JOIN FY f ON f.account_number = h.account_number "
             "JOIN BalanceText b ON b.account_number = h.account_number "
             "WHERE h.account_number = ?")


def fy_lookup(con, account_no):
    """Look an account up in the central master, table FY and table BalanceText.
    Returns {"central", "joined", "missing", "balance_row"}: `joined` is the INNER JOIN of the three
    (None unless the account is in all of them); `missing` names the tables it is not in;
    `balance_row` is the uploaded balance (balance, report_date) whenever the account is in table
    BalanceText - even if it is not in table FY - so the screen can always show the balance."""
    central = find_central(con, account_no)
    out = {"central": central, "joined": None, "missing": [], "balance_row": None}
    if central is None:
        out["missing"] = ["the central master"]
        return out
    acct = central["account_number"]
    out["balance_row"] = con.execute(
        "SELECT balance, report_date FROM BalanceText WHERE account_number = ?", (acct,)).fetchone()
    if not (central["bo_name"] or "").strip():
        out["missing"] = ["a BO name in the account index"]
        return out
    if not con.execute("SELECT 1 FROM FY WHERE account_number = ?", (acct,)).fetchone():
        out["missing"].append("the FY interest table (Tools > Interest Upload)")
    if not con.execute("SELECT 1 FROM BalanceText WHERE account_number = ?", (acct,)).fetchone():
        out["missing"].append("the uploaded balance (Tools > Balance)")
    if not out["missing"]:
        out["joined"] = con.execute(_JOIN_SQL, (acct,)).fetchone()
    return out


def missing_message(account_no, look) -> str:
    return (f"Account {(account_no or '').strip()} is not in " + " and not in ".join(look["missing"])
            + ".")


def fy_amounts(joined):
    """[(financial year, interest amount or None)] for 2022-23 ... 2029-30."""
    return [(fy, joined[fy_column(fy)]) for fy in FY_LIST]


def post_interest_today(con, account_no, fy):
    """The "Interest Posted" button: today's date goes into Int Added Date of (account, FY).
    The account must be in the central master, table FY and table BalanceText (and be SB / SSA);
    the balance of the uploaded text is copied on the PBNR entry. Written once; then locked."""
    fy_start_year(fy)
    look = fy_lookup(con, account_no)
    if look["joined"] is None:
        raise PbnrError(missing_message(account_no, look))
    joined = look["joined"]
    row = ensure_row(con, look["central"]["account_number"], fy, balance=joined["balance"])
    if row["int_added_date"]:
        raise PbnrError(f"Interest was already added on {fmt_date(row['int_added_date'])}. "
                        "It cannot be posted or edited a second time.")
    if row["balance"] is None:
        con.execute("UPDATE AddInt SET balance = ? WHERE id = ? AND int_added_date IS NULL",
                    (joined["balance"], row["id"]))
        con.commit()
    return post_interest(con, row["account_no"], fy, today().strftime("%d-%m-%Y"),
                         require_received=False)


# ---- interest upload: rows whose remark is "Consolidated" -> table FY --------------------------------

_CONSOLIDATED = re.compile(r"consolidated", re.I)
_ACCT_HEADER = re.compile(r"(?:a/c|acct|account|foracid)[^0-9\n]{0,25}(\d{6,20})", re.I)
_MONEY = re.compile(r"-?\d[\d,]*\.\d{1,3}")


def parse_interest_line(line, current_account=""):
    """(entry, reason) for one line. entry = (account, ISO date, amount) for a row whose remark
    holds "Consolidated"; (None, "") for any other line; (None, reason) when the row lacks a
    date, an account number or an amount.

    A Finacle transaction row (Txn date, Value date, GL date, Txn id, A/c id, CCY, type,
    Particulars, Amt ...) is read column by column. Any other layout is read by looking for
    a date, a 6-20 digit account number (else the 'Account ...' heading above the row) and the
    first amount with decimals after the word Consolidated."""
    if not _CONSOLIDATED.search(line):
        return None, ""
    p = hmv.parse_line(line)
    if p is not None and p.txn_date:
        return (p.account_no, p.txn_date, round(p.amount, 2)), ""
    toks = [t for t in re.split(r"[\t|;\s]+", line.replace('"', " ").strip()) if t]
    iso = next((d for d in (parse_date(t) for t in toks if re.search(r"\d", t) and
                            re.fullmatch(r"[\d/.\-A-Za-z]{8,11}", t) and not t.isdigit()) if d), None)
    if not iso:
        return None, "no date on the row"
    acct = next((t for t in toks if _ACCT_TOKEN.fullmatch(t)), "") or current_account
    if not acct:
        return None, "no account number on or above the row"
    at = next((i for i, t in enumerate(toks) if _CONSOLIDATED.search(t)), 0)
    money = [t for t in toks[at:] if _MONEY.fullmatch(t)] or [t for t in toks if _MONEY.fullmatch(t)]
    if not money:
        return None, "no amount on the row"
    return (acct, iso, round(to_float(money[0]), 2)), ""


def parse_interest_text(text):
    """(entries, problems, rows) of an interest text. rows = lines with "Consolidated";
    entries = [(account, ISO date, amount)] without exact repeats (same account, date and amount)."""
    entries, problems, seen, rows, current = [], [], set(), 0, ""
    for n, line in enumerate((text or "").splitlines(), 1):
        if not _CONSOLIDATED.search(line):
            m = _ACCT_HEADER.search(line)
            if m:
                current = m.group(1)
            continue
        rows += 1
        entry, reason = parse_interest_line(line, current)
        if entry is None:
            problems.append(f"Line {n}: {reason}")
            continue
        key = (hmv.acct_key(entry[0]), entry[1], entry[2])
        if key in seen:
            problems.append(f"Line {n}: the same row (account {entry[0]}, {fmt_date(entry[1])}, "
                            f"{entry[2]:,.2f}) appears again; counted once")
            continue
        seen.add(key)
        entries.append(entry)
    return entries, problems, rows


@dataclass
class InterestResult:
    file_name: str = ""
    rows: int = 0                # lines with "Consolidated"
    accounts: int = 0            # accounts written to table FY
    cells: int = 0               # (account, FY) amounts written
    by_fy: dict = field(default_factory=dict)          # FY -> number of accounts written
    out_of_range: int = 0        # dated outside 2022-23 ... 2029-30
    not_in_central: list = field(default_factory=list)
    not_allowed: list = field(default_factory=list)    # scheme is not SB / SSA
    problems: list = field(default_factory=list)


def import_interest(con, source) -> InterestResult:
    """Tools > Interest Upload. For every row whose remark holds "Consolidated" the amount is
    added into the FY column of the row's date (a financial year runs 1 April - 31 March), per
    account. Amounts of the same account and year inside the file are added together. A column
    is REPLACED by what the file holds for it, so uploading the same file twice changes
    nothing; columns the file has no row for are left alone. Accounts must be in the central
    master and SB / SSA."""
    res = InterestResult()
    if isinstance(source, Path):
        res.file_name = source.name
        text = read_balance_file(source)
    else:
        text = source or ""
    entries, res.problems, res.rows = parse_interest_text(text)
    if not res.rows:
        raise PbnrError('No row with the remark "Consolidated" was found in the file.')
    sums, missing, other = {}, set(), set()
    for acct, iso, amount in entries:
        fy = hmv.financial_year_for(date.fromisoformat(iso))
        if fy not in FY_LIST:
            res.out_of_range += 1
            continue
        central = find_central(con, acct)
        if not central:
            missing.add(acct)
            continue
        if not (central["bo_name"] or "").strip():
            missing.add(acct)  # excluded from PBNR because the BO name is absent in the index
            continue
        if not is_allowed_scheme(central["scheme"]):
            other.add(acct)
            continue
        key = (central["account_number"], fy)
        sums[key] = round(sums.get(key, 0.0) + amount, 2)
    res.not_in_central, res.not_allowed = sorted(missing), sorted(other)
    done = set()
    for (acct, fy), amount in sums.items():
        con.execute("INSERT OR IGNORE INTO FY(account_number) VALUES (?)", (acct,))
        con.execute(f"UPDATE FY SET {fy_column(fy)} = ?, updated_at = CURRENT_TIMESTAMP "
                    "WHERE account_number = ?", (amount, acct))
        done.add(acct)
        res.cells += 1
        res.by_fy[fy] = res.by_fy.get(fy, 0) + 1
    res.accounts = len(done)
    con.commit()
    return res


# ---- balance text file -----------------------------------------------------------------------

_ACCT_TOKEN = re.compile(r"\d{6,20}")
_AMOUNT = re.compile(r"(-?\d[\d,]*(?:\.\d+)?)(Cr|Dr)?", re.I)
_GROUPED = re.compile(r"-?(?:\d{1,2}(?:,\d{2})*,\d{3}|\d{1,3}(?:,\d{3})+)(?:\.\d+)?(?:Cr|Dr)?", re.I)
_EXCEL_SUFFIXES = (".xls", ".xlsx", ".xlsm", ".xlsb", ".ods")


def _tokens(line):
    """Split a line on tabs, pipes, semicolons, spaces and commas. A number written with
    thousands separators (1,23,456.00 or 123,456.00) stays whole."""
    out = []
    for part in re.split(r"[\t|;\s]+", line.replace('"', " ").replace("'", " ").strip()):
        part = part.strip().lstrip("₹").strip()
        if not part:
            continue
        if "," in part and not _GROUPED.fullmatch(part):
            out.extend(p for p in part.split(",") if p)
        else:
            out.append(part)
    return out


def _amount(token):
    m = _AMOUNT.fullmatch(token)
    if not m:
        return None
    value = to_float(m.group(1))
    if value is None:
        return None
    return -value if (m.group(2) or "").lower() == "dr" else value


def parse_balance_line(line):
    """('account', balance) from one line; (None, None) when the line holds no account number
    (heading, blank, total ...); ('account', None) when the balance is missing."""
    toks = _tokens(line)
    idx = next((i for i, t in enumerate(toks) if _ACCT_TOKEN.fullmatch(t)), None)
    if idx is None:
        return None, None
    acct = toks[idx]
    after = toks[idx + 1:]
    bal = None
    i = len(after) - 1
    while i >= 0 and bal is None:             # last amount on the line wins ("... 1500.50 Cr")
        tok = after[i]
        if tok.lower() in ("cr", "dr"):
            i -= 1
            continue
        value = _amount(tok)
        if value is not None:
            bal = value
            if i + 1 < len(after) and after[i + 1].lower() == "dr":
                bal = -abs(bal)
        i -= 1
    if bal is None:                            # balance written before the account number
        for tok in reversed(toks[:idx]):
            value = _amount(tok)
            if value is not None:
                bal = value
                break
    return acct, (round(bal, 2) if bal is not None else None)


def parse_balance_text(text):
    """Pick Account No. and Balance from the text of a balance file. Returns
    (entries, problems): entries is a list of (account, balance); a repeated account keeps
    its LAST balance and is reported."""
    entries, problems = {}, []
    for n, line in enumerate((text or "").splitlines(), 1):
        if not line.strip():
            continue
        acct, bal = parse_balance_line(line)
        if acct is None:
            continue
        if bal is None:
            problems.append(f"Line {n}: no balance found for account {acct}")
            continue
        key = hmv.acct_key(acct)
        if key in entries:
            problems.append(f"Line {n}: account {acct} appears again; the last balance is used")
        entries[key] = (acct, bal)
    return list(entries.values()), problems


_REPORT_HEAD = re.compile(r"Acct\s+Debit\s+Amt\s+Acct\s+Credit\s+Amt", re.I)
_REPORT_SCHEME = re.compile(r"^\s+Scheme\s*:\s*(\S+)\s*$")
_AMT = r"(-?\d[\d,]*(?:\.\d+)?)"
_REPORT_LINE = re.compile(r"^(\d{6,20})\s+(.*?)\s+" + _AMT + r"\s+" + _AMT + r"\s*$")
_REPORT_TOTAL = re.compile(r"^\s+Total for Scheme\s+(\S+)\s+" + _AMT + r"\s+" + _AMT + r"\s*$")


def _report_date(text):
    m = re.search(r"Balancing Report For\s+(\d{2}-\d{2}-\d{4})", text or "", re.I)
    return parse_date(m.group(1)) if m else None


def is_balancing_report(text) -> bool:
    """True for the Finacle 'Balancing Report' (columns Account Id, Description,
    Acct Debit Amt, Acct Credit Amt, grouped under 'Scheme : XXXX' headings)."""
    return bool(_REPORT_HEAD.search(text or ""))


def parse_balancing_report(text):
    """(entries, problems) from the Finacle Balancing Report. Each entry is
    (account, balance, scheme): balance = Acct Credit Amt - Acct Debit Amt, scheme is the
    'Scheme :' heading the line sits under. The report's own 'Total for Scheme' lines are used
    to check that every balance of a scheme was picked up."""
    entries, problems, scheme = {}, [], ""
    sums, totals = {}, {}
    for n, line in enumerate((text or "").splitlines(), 1):
        m = _REPORT_SCHEME.match(line)
        if m:
            scheme = m.group(1).upper()
            continue
        m = _REPORT_TOTAL.match(line)
        if m:
            totals[m.group(1).upper()] = round(to_float(m.group(3)) - to_float(m.group(2)), 2)
            continue
        m = _REPORT_LINE.match(line)
        if not m:
            continue
        acct = m.group(1)
        bal = round(to_float(m.group(4)) - to_float(m.group(3)), 2)
        key = hmv.acct_key(acct)
        if key in entries:
            problems.append(f"Line {n}: account {acct} appears again; the last balance is used")
            old = entries[key]
            sums[old[2]] = sums.get(old[2], 0.0) - old[1]
        entries[key] = (acct, bal, scheme)
        sums[scheme] = sums.get(scheme, 0.0) + bal
    for sch, total in totals.items():
        got = round(sums.get(sch, 0.0), 2)
        if abs(got - total) > 0.01:
            problems.append(f"Scheme {sch}: the balances read add up to {got:,.2f} but the report "
                            f"total is {total:,.2f}")
    return list(entries.values()), problems


def read_balance_file(path) -> str:
    """Text of a balance file (utf-8, windows-1252 or latin-1; an Excel sheet is flattened to lines)."""
    path = Path(path)
    if path.suffix.lower() in _EXCEL_SUFFIXES:
        from . import importer
        lines = []
        for sheet in importer._read_sheets(path):
            for row in sheet:
                cells = [clean(c) for c in row]
                if any(cells):
                    lines.append(" ".join(c for c in cells if c))
        return "\n".join(lines)
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "cp1252"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1")


@dataclass
class BalanceResult:
    file_name: str = ""
    fy: str = ""
    found: int = 0               # accounts picked from the file
    updated: int = 0             # balance written on an existing AddInt row
    added: int = 0               # new AddInt rows (only when add_missing)
    locked: int = 0              # skipped: Int Added Date already present
    not_in_addint: int = 0       # skipped: no AddInt row and add_missing was off
    not_in_central: list = field(default_factory=list)
    not_allowed: list = field(default_factory=list)   # scheme is not SB / SSA (central master)
    other_scheme: int = 0        # skipped: under a non SB / SSA heading of a Balancing Report
    report_format: bool = False  # the file was the Finacle Balancing Report
    report_date: str = None      # "Balancing Report For dd-mm-yyyy" (ISO), when the file has it
    snapshot: int = 0            # accounts now in table BalanceText
    problems: list = field(default_factory=list)


def import_balances(con, source, fy, add_missing=False) -> BalanceResult:
    """Pick Account No. and Balance from a text file (a Path) or from text (a str) and write the
    balance on the matching AddInt rows of `fy` - ONLY where Int Added Date is empty. Rows whose
    interest was added keep their balance. With add_missing, SB / SSA accounts of the central
    master that have no AddInt row yet are added with this balance."""
    fy_start_year(fy)
    res = BalanceResult(fy=fy)
    if isinstance(source, Path):               # a file; a str is the text itself
        res.file_name = source.name
        text = read_balance_file(source)
    else:
        text = source or ""
    if is_balancing_report(text):
        res.report_format = True
        entries, res.problems = parse_balancing_report(text)
        kept = []
        for acct, bal, scheme in entries:      # RD / TD / MIS / GL heads are not part of PBNR
            if is_allowed_scheme(scheme):
                kept.append((acct, bal))
            else:
                res.other_scheme += 1
        entries = kept
    else:
        entries, res.problems = parse_balance_text(text)
    res.found = len(entries)
    res.report_date = _report_date(text)
    snapshot = []
    if not entries:
        raise PbnrError("No account number and balance could be read from the file.\n"
                        "Each line needs an account number (6 or more digits) and the balance.")
    for acct, bal in entries:
        central = find_central(con, acct)
        if not central:
            res.not_in_central.append(acct)
            continue
        if not (central["bo_name"] or "").strip():
            res.not_in_addint += 1
            continue
        row = con.execute("SELECT * FROM AddInt WHERE account_no = ? AND fy = ?",
                          (central["account_number"], fy)).fetchone()
        if not is_allowed_scheme(central["scheme"]):
            if add_missing:
                res.not_allowed.append(acct)
            else:
                res.not_in_addint += 1
            continue
        if row is not None and row["int_added_date"]:
            # Freeze both the PBNR balance and the displayed HBR balance after interest posting.
            res.locked += 1
            continue
        if row is not None:
            con.execute("UPDATE AddInt SET balance = ? WHERE id = ? AND int_added_date IS NULL",
                        (bal, row["id"]))
            res.updated += 1
        elif add_missing:
            ensure_row(con, central["account_number"], fy, balance=bal, commit=False)
            res.added += 1
        else:
            res.not_in_addint += 1
        # BalanceText is the HBR balance source. Upsert only eligible (not already posted)
        # accounts; do not delete locked balances when a later HBR file is uploaded.
        snapshot.append((central["account_number"], bal, central["scheme"]))
    # A new HBR upload replaces the prior unlocked snapshot. Preserve only accounts whose
    # selected-FY Int Added Date is already present; their posted balance is immutable.
    con.execute(
        "DELETE FROM BalanceText WHERE account_number NOT IN "
        "(SELECT account_no FROM AddInt WHERE fy = ? AND int_added_date IS NOT NULL)",
        (fy,))
    if snapshot:
        con.executemany(
            "INSERT INTO BalanceText(account_number, balance, scheme, report_date, source_file) "
            "VALUES (?,?,?,?,?) ON CONFLICT(account_number) DO UPDATE SET "
            "balance=excluded.balance, scheme=excluded.scheme, report_date=excluded.report_date, "
            "source_file=excluded.source_file, uploaded_at=CURRENT_TIMESTAMP",
            [(a, b, sch, res.report_date, res.file_name) for a, b, sch in snapshot])
    res.snapshot = len(snapshot)
    con.commit()
    return res
