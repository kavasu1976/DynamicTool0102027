"""Half Margin Memo (HMM) Generator - data and logic.

Rebuilt from the K_HMV Access database. Table / query map:

    Access                          here
    ------------------------------  ------------------------------------------
    K_HMV (linked text file)        hmv_import_text   (+ hmv_import_batch)
    Index / AllExnlDateInto...      hmv_index         (account list from Excel)
    BranchCode                      hmv_branch
    Office + YourOffice             hmv_setting
    Memo                            hmv_phrase        (memo wording)
    Ledger  (8QryFetchCombined)     hmv_ledger
    HMVRegister (QryHMVMemoTable)   hmv_register
    HMVReportTbl (9QryInsert...)    built on the fly by memo_text()
    UpdateRL / QryReminder /        set_rl_number / issue_reminders /
    QryHMVReturned                  mark_returned

Everything lives in the application's SQLite file, in tables that start with
``hmv_``. Dates are stored as ISO text (YYYY-MM-DD).
"""
import re
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path

from . import importer
from .utils import clean, parse_date

SCHEMA = """
CREATE TABLE IF NOT EXISTS hmv_setting (
    id          INTEGER PRIMARY KEY CHECK (id = 1),
    so_name     TEXT DEFAULT '',     -- your office, e.g. Boovanahalli S.O
    so_lid      TEXT DEFAULT '',     -- SOL id, e.g. 57322601 (read from the text header)
    pincode     TEXT DEFAULT '',
    subdivision TEXT DEFAULT '',     -- "To whom memo is sent"
    division    TEXT DEFAULT '',     -- Divisional Head (copy of reminder letters)
    signature_image  TEXT DEFAULT '',   -- Postmaster's signature picture (base64)
    signature_height INTEGER DEFAULT 12 -- printed height in mm
);

CREATE TABLE IF NOT EXISTS hmv_signature (       -- one row per official, with validity period
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    signatory_name TEXT DEFAULT '',
    image         TEXT DEFAULT '',           -- signature picture (base64)
    height        INTEGER DEFAULT 12,        -- printed height in mm on memos and letters
    valid_from    TEXT,                      -- ISO; NULL = no start limit
    valid_to      TEXT                       -- ISO; NULL = until changed
);

CREATE TABLE IF NOT EXISTS hmv_signature_log (   -- why an official was changed or removed
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    changed_at TEXT DEFAULT (datetime('now', 'localtime')),
    old_name   TEXT DEFAULT '',
    new_name   TEXT DEFAULT '',
    reason     TEXT DEFAULT ''
);

CREATE TABLE IF NOT EXISTS hmv_branch (          -- BO code -> BO name
    bo_code TEXT PRIMARY KEY,
    bo_name TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS hmv_phrase (          -- wording of the memo
    key        TEXT PRIMARY KEY,
    text       TEXT DEFAULT '',
    sort_order INTEGER DEFAULT 0
);

CREATE TABLE IF NOT EXISTS hmv_index (           -- account list (name / address / BO), ALL statuses
    account_number TEXT PRIMARY KEY,
    acct_key       TEXT,                         -- account number without leading zeros
    customer_id    TEXT DEFAULT '',
    name           TEXT DEFAULT '',
    address        TEXT DEFAULT '',
    bo_name        TEXT DEFAULT '',
    status         TEXT DEFAULT '',
    scheme         TEXT DEFAULT '',
    last_txn_date  TEXT,                         -- DLT: date of last transaction (ISO), used by PBNR
    imported_at    TEXT DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS idx_hmv_index_key ON hmv_index(acct_key);

CREATE TABLE IF NOT EXISTS hmv_import_batch (    -- one row per text file / paste
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    imported_at TEXT DEFAULT CURRENT_TIMESTAMP,
    source      TEXT DEFAULT '',
    report_date TEXT,
    user_id     TEXT DEFAULT '',
    sol_id      TEXT DEFAULT '',
    lines_read  INTEGER DEFAULT 0,
    lines_used  INTEGER DEFAULT 0
);

CREATE TABLE IF NOT EXISTS hmv_import_text (     -- the imported text, one row per transaction line
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    batch_id     INTEGER,
    line_no      INTEGER,
    raw_line     TEXT,
    txn_date     TEXT,
    value_date   TEXT,
    gl_date      TEXT,
    txn_id       TEXT,                           -- as printed, e.g. S51502626/1
    account_no   TEXT,
    ccy          TEXT,
    txn_type     TEXT,
    particulars  TEXT,
    amount       REAL,
    dr_cr        TEXT,
    fin_status   TEXT,
    bo_code      TEXT DEFAULT '',
    seq          TEXT,                           -- date + account + txn id (unique key of a transaction)
    state        TEXT DEFAULT 'NEW',             -- NEW, NO_INDEX, REGISTER, DUPLICATE, SKIPPED
    note         TEXT DEFAULT ''
);
CREATE INDEX IF NOT EXISTS idx_hmv_text_state ON hmv_import_text(state);
CREATE INDEX IF NOT EXISTS idx_hmv_text_seq ON hmv_import_text(seq);

CREATE TABLE IF NOT EXISTS hmv_ledger (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    today       TEXT,
    txn_date    TEXT,
    txn_id      TEXT,                            -- without the trailing /1
    account_no  TEXT,
    name        TEXT DEFAULT '',
    cif         TEXT DEFAULT '',
    address     TEXT DEFAULT '',
    index_bo    TEXT DEFAULT '',                 -- BO name as in the account list
    seq         TEXT UNIQUE,
    bo_code     TEXT DEFAULT '',
    amount      REAL
);

CREATE TABLE IF NOT EXISTS hmv_register (
    ser            INTEGER PRIMARY KEY AUTOINCREMENT, -- permanent internal row ID
    financial_year TEXT DEFAULT '',                  -- e.g. 2026-27
    fy_serial      INTEGER,                          -- displayed memo number; resets each 1 April
    today_date     TEXT,
    txn_date       TEXT,
    txn_id         TEXT,
    account_no     TEXT,
    bo_name        TEXT DEFAULT '',
    amount         REAL,
    to_whom        TEXT DEFAULT '',              -- ToWhomMemoIsSent
    signature_pm   TEXT DEFAULT '',
    receipt_date   TEXT,                         -- DateOfReceiptBackMemo
    result         TEXT DEFAULT '',
    initial_pm     TEXT DEFAULT '',
    reminder_date  TEXT,                         -- ReminderIssuedDate
    remarks        TEXT DEFAULT '',              -- RL number the memo was sent under
    printed        INTEGER NOT NULL DEFAULT 0,   -- memo has been printed
    memo_date      TEXT,                         -- date the memo was actually printed
    name           TEXT DEFAULT '',
    address        TEXT DEFAULT '',
    so_name        TEXT DEFAULT '',
    so_lid         TEXT DEFAULT '',
    seq            TEXT UNIQUE
);
CREATE INDEX IF NOT EXISTS idx_hmv_reg_date ON hmv_register(txn_date);

CREATE TABLE IF NOT EXISTS hmv_access_import_control (
    id        INTEGER PRIMARY KEY CHECK (id = 1),
    completed INTEGER NOT NULL DEFAULT 0,
    updated_at TEXT DEFAULT CURRENT_TIMESTAMP
);
INSERT OR IGNORE INTO hmv_access_import_control(id, completed) VALUES (1, 0);
"""

# Wording of the memo, exactly as in the Access table "Memo" (A, B, BB, C, D, E, Z, G, F, H).
DEFAULT_PHRASES = (
    ("A", "A withdrawal Activity for Rs."),
    ("B", "has been effected in Savings Account No"),
    ("BB", "vide TransID"),
    ("C", "Standing at"),
    ("D", "in account with"),
    ("E", "on"),
    ("Z", "."),
    ("G", "Kindly verify the genuineness of the withdrawal by contacting the "
          "depositor and intimate result within 10/30 Days."),
    ("F", "The Name and address of the depositor is :"),
    ("H", "The result of verification of the withdrawal particularised in the margin "
          "has been found satisfactory / not satisfactory /Investigation has been taken up."),
)
PHRASE_LABELS = {
    "A": "Opening (before the amount)", "B": "Before the account number",
    "BB": "Before the transaction id", "C": "Before the BO name",
    "D": "Before your office name", "E": "Before the date", "Z": "Full stop after the date",
    "G": "Request to verify", "F": "Before name and address of the depositor",
    "H": "Reply text printed at the foot of the memo",
}


def ensure_schema(con):
    """Create the hmv_ tables and fill the memo wording on first use."""
    con.executescript(SCHEMA)
    # Upgrade existing installations without changing their permanent `ser` IDs.
    index_cols = {row[1] for row in con.execute("PRAGMA table_info(hmv_index)")}
    if "last_txn_date" not in index_cols:
        con.execute("ALTER TABLE hmv_index ADD COLUMN last_txn_date TEXT")
    setting_cols = {row[1] for row in con.execute("PRAGMA table_info(hmv_setting)")}
    if "division" not in setting_cols:
        con.execute("ALTER TABLE hmv_setting ADD COLUMN division TEXT DEFAULT ''")
    if "signature_image" not in setting_cols:
        con.execute("ALTER TABLE hmv_setting ADD COLUMN signature_image TEXT DEFAULT ''")
    if "signature_height" not in setting_cols:
        con.execute("ALTER TABLE hmv_setting ADD COLUMN signature_height INTEGER DEFAULT 12")
    columns = {row[1] for row in con.execute("PRAGMA table_info(hmv_register)")}
    if "financial_year" not in columns:
        con.execute("ALTER TABLE hmv_register ADD COLUMN financial_year TEXT DEFAULT ''")
    if "fy_serial" not in columns:
        con.execute("ALTER TABLE hmv_register ADD COLUMN fy_serial INTEGER")
    if "printed" not in columns:
        con.execute("ALTER TABLE hmv_register ADD COLUMN printed INTEGER NOT NULL DEFAULT 0")
    if "memo_date" not in columns:
        con.execute("ALTER TABLE hmv_register ADD COLUMN memo_date TEXT")
    if _fy_migration_needed(con):          # a full pass over the register only when required
        _migrate_financial_year_numbers(con)
    con.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_hmv_register_fy_serial "
                "ON hmv_register(financial_year, fy_serial)")
    con.execute("INSERT OR IGNORE INTO hmv_setting(id) VALUES (1)")
    if not con.execute("SELECT 1 FROM hmv_phrase LIMIT 1").fetchone():
        con.executemany("INSERT INTO hmv_phrase(key, text, sort_order) VALUES (?,?,?)",
                        [(k, t, i) for i, (k, t) in enumerate(DEFAULT_PHRASES)])
    _migrate_signature(con)
    con.commit()


def _migrate_signature(con):
    """Move a signature saved by an earlier version into hmv_signature (no date limits).
    The old columns are then emptied so that a deleted signature does not come back."""
    if con.execute("SELECT 1 FROM hmv_signature LIMIT 1").fetchone():
        return
    own = con.execute("SELECT signature_image, signature_height FROM hmv_setting "
                      "WHERE id = 1").fetchone()
    image, height = (own[0], own[1]) if own else ("", 12)
    name = ""
    has_office = con.execute("SELECT 1 FROM sqlite_master WHERE type='table' "
                             "AND name='office_settings'").fetchone()
    if has_office:
        old = con.execute("SELECT signatory_name, signature_image, signature_height, "
                          "show_signature FROM office_settings WHERE id = 1").fetchone()
        if old:
            name = old[0] or ""
            if not image and old[1] and old[3] != 0:
                image, height = old[1], old[2]
    if not image:
        return
    con.execute("INSERT INTO hmv_signature(signatory_name, image, height) VALUES (?,?,?)",
                (name, image, height or 12))
    con.execute("UPDATE hmv_setting SET signature_image = '' WHERE id = 1")
    if has_office:
        con.execute("UPDATE office_settings SET signature_image = '' WHERE id = 1")


def financial_year_for(value=None) -> str:
    """Return Indian financial year label (1 April through 31 March), e.g. 2026-27."""
    if value is None:
        d = date.today()
    elif isinstance(value, datetime):
        d = value.date()
    elif isinstance(value, date):
        d = value
    else:
        raw = str(value).strip()
        try:
            d = date.fromisoformat(raw[:10])
        except ValueError:
            d = date.today()
    start_year = d.year if d.month >= 4 else d.year - 1
    return f"{start_year}-{(start_year + 1) % 100:02d}"


def _fy_migration_needed(con) -> bool:
    """True when some register row has no financial year / serial, or a serial is repeated
    within its financial year (cheap queries; the migration itself rewrites every row)."""
    if con.execute("SELECT 1 FROM hmv_register WHERE financial_year IS NULL "
                   "OR TRIM(financial_year) = '' OR fy_serial IS NULL OR fy_serial < 1 "
                   "LIMIT 1").fetchone():
        return True
    return bool(con.execute("SELECT 1 FROM hmv_register GROUP BY financial_year, fy_serial "
                            "HAVING COUNT(*) > 1 LIMIT 1").fetchone())


def _migrate_financial_year_numbers(con):
    """Assign unique displayed serials within each FY, preserving stable row IDs.

    Existing positive serials are retained when unique in their FY. Missing or
    duplicate serials are assigned after the highest existing serial for that FY.
    Serial numbers may repeat in different financial years because the counter
    intentionally restarts on 1 April.
    """
    rows = con.execute(
        "SELECT ser, financial_year, fy_serial, today_date, txn_date "
        "FROM hmv_register ORDER BY ser"
    ).fetchall()

    resolved = []
    maxima = {}
    original = {r["ser"]: ((r["financial_year"] or "").strip(), r["fy_serial"]) for r in rows}
    for row in rows:
        fy = (row["financial_year"] or "").strip()
        if not fy:
            source_date = row["today_date"] or row["txn_date"]
            fy = financial_year_for(source_date)
        try:
            serial = int(row["fy_serial"]) if row["fy_serial"] is not None else None
        except (TypeError, ValueError):
            serial = None
        if serial is not None and serial > 0:
            maxima[fy] = max(maxima.get(fy, 0), serial)
        resolved.append((row["ser"], fy, serial))

    used = {}
    next_values = {}
    for row_id, fy, serial in resolved:
        fy_used = used.setdefault(fy, set())
        if serial is None or serial < 1 or serial in fy_used:
            candidate = max(maxima.get(fy, 0), next_values.get(fy, 0)) + 1
            while candidate in fy_used:
                candidate += 1
            serial = candidate
            next_values[fy] = candidate
        fy_used.add(serial)
        if (fy, int(serial)) != original.get(row_id):       # write only the rows that change
            con.execute(
                "UPDATE hmv_register SET financial_year=?, fy_serial=? WHERE ser=?",
                (fy, int(serial), row_id),
            )


# ---- settings (YourOffice + Office) --------------------------------------------

def get_settings(con) -> dict:
    """so_name / so_lid / pincode / subdivision. A blank office name or pincode falls back
    to what was read from the account-list sheet."""
    from . import db
    row = con.execute("SELECT * FROM hmv_setting WHERE id = 1").fetchone()
    out = {k: (row[k] or "") if row else "" for k in
           ("so_name", "so_lid", "pincode", "subdivision", "division")}
    if not out["so_name"]:
        out["so_name"] = db.own_office_name(con)
    if not out["pincode"]:
        out["pincode"] = db.get_meta(con, "data_pincode")
    return out


def save_settings(con, so_name, so_lid, pincode, subdivision, division=None):
    """division (the Divisional Head who gets a copy of reminder letters) is left as it is
    when None."""
    so_lid = (so_lid or "").strip()
    if so_lid and not so_lid.isdigit():
        raise ValueError("The SOL id must be digits only.")
    con.execute("INSERT OR IGNORE INTO hmv_setting(id) VALUES (1)")
    con.execute("UPDATE hmv_setting SET so_name=?, so_lid=?, pincode=?, subdivision=? WHERE id=1",
                ((so_name or "").strip(), so_lid, (pincode or "").strip(),
                 (subdivision or "").strip()))
    if division is not None:
        con.execute("UPDATE hmv_setting SET division=? WHERE id=1", (division.strip(),))
    con.commit()


# ---- signatures with validity period -----------------------------------------------

def list_signatures(con):
    return con.execute("SELECT * FROM hmv_signature "
                       "ORDER BY COALESCE(valid_from, ''), id").fetchall()


def signature_for(con, day=None):
    """The signature valid on `day` (ISO, default today), or None."""
    day = str(day or date.today().isoformat())[:10]
    return con.execute(
        "SELECT * FROM hmv_signature WHERE (valid_from IS NULL OR valid_from <= ?) "
        "AND (valid_to IS NULL OR valid_to >= ?) "
        "ORDER BY COALESCE(valid_from, '') DESC, id DESC LIMIT 1", (day, day)).fetchone()


def signatory_name(con, day=None) -> str:
    """Name of the official on `day`. Once signatures are recorded, only the one valid on
    that day is used, so a transferred official's name is not printed."""
    from . import db
    row = signature_for(con, day)
    if row:
        return row["signatory_name"] or ""
    if list_signatures(con):
        return ""
    return db.get_office_settings(con)["signatory_name"]


def _same_name(a, b) -> bool:
    return " ".join((a or "").split()).casefold() == " ".join((b or "").split()).casefold()


def replaced_official(con, name, signature_id=None):
    """The entry whose official `name` would replace, or None when the name is unchanged.
    For a new entry (signature_id=None) that is the latest one recorded."""
    rows = list_signatures(con)
    if signature_id is not None:
        rows = [r for r in rows if r["id"] == signature_id]
    if rows and not _same_name(rows[-1]["signatory_name"], name):
        return rows[-1]
    return None


def signature_history(con):
    return con.execute("SELECT * FROM hmv_signature_log ORDER BY id DESC").fetchall()


def save_signature(con, name, image_b64, valid_from, valid_to=None, height_mm=12,
                   signature_id=None, reason="") -> int:
    """Add (signature_id=None) or change one signature. Dates are ISO text; valid_to None
    means "until changed". Adding a new official closes the previous open-ended entry on
    the day before the new one starts. Periods may not overlap."""
    name, image_b64 = (name or "").strip(), image_b64 or ""
    if not name and not image_b64:
        raise ValueError("Enter the name of the official or upload the signature.")
    if not valid_from:
        raise ValueError("Enter the 'Valid from' date.")
    if valid_to and valid_to < valid_from:
        raise ValueError("'Valid to' cannot be earlier than 'Valid from'.")
    previous = replaced_official(con, name, signature_id)
    reason = (reason or "").strip()
    if previous is not None:
        if not image_b64 or image_b64 == previous["image"]:
            raise ValueError("The name of the official has changed. Upload the signature "
                             "of the new official.")
        if not reason:
            raise ValueError("Enter the reason for changing the name of the official.")
    close = []
    for row in list_signatures(con):
        if row["id"] == signature_id:
            continue
        start, end = row["valid_from"] or "", row["valid_to"]
        if signature_id is None and end is None and start < valid_from:
            close.append(row["id"])
            continue
        if start <= (valid_to or "9999-12-31") and valid_from <= (end or "9999-12-31"):
            raise ValueError(
                "This period overlaps the signature of "
                f"{row['signatory_name'] or 'another official'} "
                f"({iso_to_display(start) or 'start'} to {iso_to_display(end) or 'open'}). "
                "Correct the dates of that entry first.")
    last_day = (date.fromisoformat(valid_from) - timedelta(days=1)).isoformat()
    for old_id in close:
        con.execute("UPDATE hmv_signature SET valid_to = ? WHERE id = ?", (last_day, old_id))
    values = (name, image_b64, int(height_mm), valid_from, valid_to or None)
    if signature_id is None:
        signature_id = con.execute(
            "INSERT INTO hmv_signature(signatory_name, image, height, valid_from, valid_to) "
            "VALUES (?,?,?,?,?)", values).lastrowid
    else:
        con.execute("UPDATE hmv_signature SET signatory_name=?, image=?, height=?, "
                    "valid_from=?, valid_to=? WHERE id=?", values + (signature_id,))
    if previous is not None:
        con.execute("INSERT INTO hmv_signature_log(old_name, new_name, reason) VALUES (?,?,?)",
                    (previous["signatory_name"], name, reason))
    con.commit()
    return signature_id


def delete_signature(con, signature_id):
    """An entry with validity dates can be deleted only after a later entry records a
    different official (which needs a reason and a new signature)."""
    rows = list_signatures(con)
    row = next((r for r in rows if r["id"] == signature_id), None)
    if row is None:
        return
    if row["valid_from"] or row["valid_to"]:
        start = row["valid_from"] or ""
        if not any((r["valid_from"] or "") > start
                   and not _same_name(r["signatory_name"], row["signatory_name"])
                   for r in rows):
            raise ValueError(
                "This entry has validity dates and cannot be deleted until the name of the "
                "official is changed. Add the new official first, with the reason and the "
                "new signature.")
        con.execute("INSERT INTO hmv_signature_log(old_name, reason) VALUES (?,?)",
                    (row["signatory_name"], "Old entry deleted after the official changed"))
    con.execute("DELETE FROM hmv_signature WHERE id = ?", (signature_id,))
    con.commit()


def list_branches(con):
    return con.execute("SELECT bo_code, bo_name FROM hmv_branch ORDER BY bo_name").fetchall()


def branches_text(con) -> str:
    return "\n".join(f"{r['bo_code']}, {r['bo_name']}" for r in list_branches(con))


def save_branches_text(con, text) -> int:
    """Replace the BO list. One BO per line:  BO21303237004, Gadenahalli B.O"""
    pairs = {}
    for n, line in enumerate((text or "").splitlines(), 1):
        if not line.strip():
            continue
        code, sep, name = line.partition(",")
        code, name = code.strip().upper(), name.strip()
        if not sep or not code or not name:
            raise ValueError(f"Line {n}: write the BO code, a comma, then the BO name.")
        pairs[code] = name
    con.execute("DELETE FROM hmv_branch")
    con.executemany("INSERT INTO hmv_branch(bo_code, bo_name) VALUES (?,?)", pairs.items())
    con.commit()
    return len(pairs)


def get_phrases(con) -> dict:
    return {r["key"]: r["text"] for r in
            con.execute("SELECT key, text FROM hmv_phrase ORDER BY sort_order")}


def save_phrases(con, phrases: dict):
    for key, text in phrases.items():
        con.execute("UPDATE hmv_phrase SET text = ? WHERE key = ?", (text.strip(), key))
    con.commit()


def reset_phrases(con):
    con.execute("DELETE FROM hmv_phrase")
    con.commit()
    ensure_schema(con)


# ---- account list (the Excel "Index") ---------------------------------------------

def acct_key(number) -> str:
    return (number or "").strip().lstrip("0")


@dataclass
class IndexResult:
    file_name: str = ""
    added: int = 0
    updated: int = 0
    skipped: int = 0
    problems: list = field(default_factory=list)


def import_index_file(con, file_path) -> IndexResult:
    """Load the account list from the Excel / CSV report. Accounts of every status are
    kept, because a withdrawal can be made from any live account. Existing accounts are
    updated. The office name and pincode printed in the sheet are remembered."""
    path = Path(file_path)
    res = IndexResult(file_name=path.name)
    sheets = importer._read_sheets(path)
    if not any(importer._header_mapping(r) for sh in sheets for r in sh):
        raise ValueError("Could not find the column headings in this file.\n"
                         "It needs a heading row with Account Number plus at least one "
                         "more heading such as Name, Address, Status or BO Name.")
    existing = {r[0] for r in con.execute("SELECT account_number FROM hmv_index")}
    seen = set()
    for sheet in sheets:
        mapping, ctx = None, {"scheme": ""}
        for idx, row in enumerate(sheet):
            head = importer._header_mapping(row)
            if head:
                mapping = head
                continue
            label = next((importer._CONTEXT[importer._norm(c)] for c in row[:8]
                          if importer._norm(c) in importer._CONTEXT), None)
            if label:
                if label == "scheme":
                    col = next(i for i, c in enumerate(row[:8])
                               if importer._norm(c) in importer._CONTEXT)
                    ctx["scheme"] = importer._value_right_of(row, col)
                continue
            if not mapping:
                continue

            def cell(key):
                col = mapping.get(key)
                return row[col] if col is not None and col < len(row) else None

            acct = clean(cell("account_number"))
            if not importer._ACCT_RE.fullmatch(acct):
                if sum(1 for c in row if clean(c)) >= 4:
                    res.skipped += 1
                    res.problems.append(f"Row {idx + 1}: no valid account number ({acct or 'blank'})")
                continue
            if acct in seen:
                res.skipped += 1
                continue
            seen.add(acct)
            scheme = (clean(cell("scheme")) or ctx["scheme"]).upper().split(" ")[0]
            con.execute(
                "INSERT INTO hmv_index(account_number, acct_key, customer_id, name, address, "
                "bo_name, status, scheme, last_txn_date, imported_at) "
                "VALUES (?,?,?,?,?,?,?,?,?,CURRENT_TIMESTAMP) "
                "ON CONFLICT(account_number) DO UPDATE SET customer_id=excluded.customer_id, "
                "name=excluded.name, address=excluded.address, bo_name=excluded.bo_name, "
                "status=excluded.status, scheme=excluded.scheme, "
                "last_txn_date=COALESCE(excluded.last_txn_date, last_txn_date), "
                "imported_at=CURRENT_TIMESTAMP",
                (acct, acct_key(acct), clean(cell("customer_id")), clean(cell("name")),
                 clean(cell("address")), clean(cell("office_name")),
                 importer.normalise_status(cell("status")), scheme,
                 parse_date(cell("last_updated"))))
            if acct in existing:
                res.updated += 1
            else:
                res.added += 1
    if not seen:
        raise ValueError("The column headings were found, but there are no account rows below them.")
    con.commit()
    from . import db
    report_rows = next((sh for sh in sheets if any(importer._header_mapping(r) for r in sh)), None)
    office, pincode = importer.data_office_info(report_rows)
    if office:
        db.set_meta(con, "data_office", office)
    if pincode:
        db.set_meta(con, "data_pincode", pincode)
    return res


def index_count(con) -> int:
    return con.execute("SELECT COUNT(*) FROM hmv_index").fetchone()[0]


def data_dates(con):
    """(date the account index was last updated, latest TransDate in the register);
    ISO text, or None when there is no data."""
    updated = con.execute(
        "SELECT date(MAX(imported_at), 'localtime') FROM hmv_index").fetchone()[0]
    last_txn = con.execute("SELECT MAX(txn_date) FROM hmv_register").fetchone()[0]
    return updated, last_txn


def index_by_bo(con):
    """Account index grouped by BO: [(BO name, [(account number, name, scheme), ...]), ...],
    BOs in name order and the accounts of each BO in account number order. Accounts
    without a BO come under your own office, e.g. 'Bhuvanahalli S.O 573226'. SSA accounts
    are left out, so they are not counted either."""
    from . import db
    own = db.office_line(con)                  # office + pincode of the imported sheet
    if not own:
        st = get_settings(con)
        own = " ".join(p for p in (st["so_name"], st["pincode"]) if p)
    groups = {}
    for r in con.execute("SELECT bo_name, account_number, name, scheme FROM hmv_index "
                         "WHERE UPPER(COALESCE(scheme, '')) NOT LIKE '%SSA%' "
                         "ORDER BY CAST(acct_key AS INTEGER), account_number"):
        bo = " ".join((r["bo_name"] or "").split())
        bo = bo or own or "(BO not recorded)"
        head = groups.setdefault(bo.casefold(), (bo, []))
        head[1].append((r["account_number"], r["name"], r["scheme"]))
    return [groups[key] for key in sorted(groups)]


def find_index(con, account_no):
    """Account list row for a transaction's account number (leading zeros do not matter)."""
    account_no = (account_no or "").strip()
    row = con.execute("SELECT * FROM hmv_index WHERE account_number = ?", (account_no,)).fetchone()
    if row or not acct_key(account_no):
        return row
    return con.execute("SELECT * FROM hmv_index WHERE acct_key = ? ORDER BY account_number LIMIT 1",
                       (acct_key(account_no),)).fetchone()


# ---- the text report (Finacle "Financial Transactions Inquiry") -------------------

_DATE_RE = re.compile(r"^\d{2}-\d{2}-\d{4}$")
_AMOUNT_RE = re.compile(r"^-?\d[\d,]*\.\d{1,3}$")
_CCY_RE = re.compile(r"^[A-Z]{3}$")
_HEADER_RE = re.compile(r"(\d{1,2}\s+[A-Za-z]+,?\s+\d{4})\s*\|\s*User\s+(\S+)\s*\|\s*(\d+)", re.I)
_BO_RE = re.compile(r"(BO\d{8,})", re.I)


@dataclass
class TextLine:
    line_no: int
    raw: str
    txn_date: str
    value_date: str
    gl_date: str
    txn_id: str
    account_no: str
    ccy: str
    txn_type: str
    particulars: str
    amount: float
    dr_cr: str
    fin_status: str

    @property
    def txn_short(self) -> str:                 # S51502626/1 -> S51502626
        return self.txn_id.split("/")[0]

    @property
    def bo_code(self) -> str:
        m = _BO_RE.search(self.particulars)
        if m:
            return m.group(1).upper()
        return self.particulars[4:17].strip().upper() if self.particulars.upper().startswith("SDP_") else ""

    @property
    def seq(self) -> str:                       # "05-09-2026 0010743140 S51502626/1"
        return f"{iso_to_display(self.txn_date)} {self.account_no} {self.txn_id}"


def iso_to_display(iso) -> str:
    try:
        return datetime.strptime(iso, "%Y-%m-%d").strftime("%d-%m-%Y")
    except (TypeError, ValueError):
        return iso or ""


def parse_line(line, line_no=0):
    """One transaction row of the report, or None for headings / blank lines.

    Columns: Transaction Date, Value Date, General Ledger Date, Transaction ID, A/c. ID,
    [Master/Multi CCY A/c. ID], CCY, Transaction Type, Particulars, Amt., Status (D/C),
    Verified ... Separated by tabs or spaces; Particulars may itself contain a space
    (for example 'SDP_BO..._BY CASH_P')."""
    tokens = [t for t in re.split(r"\s+", line.strip()) if t]
    if len(tokens) < 9 or not all(_DATE_RE.match(t) for t in tokens[:3]):
        return None
    rest = tokens[5:]
    ci = next((i for i, t in enumerate(rest[:2]) if _CCY_RE.match(t)), None)
    if ci is None or ci + 2 >= len(rest):
        return None
    ai = next((i for i in range(ci + 2, len(rest)) if _AMOUNT_RE.match(rest[i])), None)
    if ai is None:
        return None
    amount = float(rest[ai].replace(",", ""))
    tail = rest[ai + 1:]
    dr_cr = tail[0].upper() if tail and tail[0].upper() in ("D", "C") else ""
    fin_status = " ".join(tail[1:] if dr_cr else tail)
    return TextLine(
        line_no=line_no, raw=line.strip(),
        txn_date=parse_date(tokens[0]) or "", value_date=parse_date(tokens[1]) or "",
        gl_date=parse_date(tokens[2]) or "", txn_id=tokens[3], account_no=tokens[4],
        ccy=rest[ci], txn_type=rest[ci + 1], particulars=" ".join(rest[ci + 2:ai]),
        amount=amount, dr_cr=dr_cr, fin_status=fin_status)


def parse_header(text):
    """(report date ISO, user id, SOL id) from the line '12 September, 2026 | User 1006 | 57322601 |'."""
    m = _HEADER_RE.search(text or "")
    if not m:
        return None, "", ""
    day = None
    for fmt in ("%d %B, %Y", "%d %B %Y", "%d %b, %Y", "%d %b %Y"):
        try:
            day = datetime.strptime(" ".join(m.group(1).split()), fmt).date().isoformat()
            break
        except ValueError:
            continue
    return day, m.group(2), m.group(3)


@dataclass
class TextImportResult:
    batch_id: int = 0
    lines_read: int = 0
    added: int = 0
    duplicates: int = 0
    ignored: int = 0
    sol_id: str = ""
    report_date: str = ""


def import_text(con, text, source="pasted text") -> TextImportResult:
    """Store the report text in hmv_import_text. A transaction already imported before
    (same date, account and transaction id) is stored as DUPLICATE and never processed twice.
    When the report header carries the SOL id and your SOL id is not saved yet, it is saved."""
    text = text or ""
    report_date, user_id, sol_id = parse_header(text)
    lines = text.splitlines()
    res = TextImportResult(lines_read=len(lines), sol_id=sol_id, report_date=report_date or "")
    parsed = [(i, parse_line(l, i)) for i, l in enumerate(lines, 1)]
    used = [(i, p) for i, p in parsed if p]
    if not used:
        raise ValueError("No transaction lines were found in this text.\n"
                         "Each line must start with three dates (dd-mm-yyyy) followed by the "
                         "Transaction ID and Account ID, as in the Financial Transactions Inquiry.")
    res.ignored = len(lines) - len(used)
    known = {r[0] for r in con.execute(
        "SELECT seq FROM hmv_import_text WHERE state NOT IN ('DUPLICATE', 'CLEARED')")}
    known |= {r[0] for r in con.execute("SELECT seq FROM hmv_register")}
    cur = con.execute("INSERT INTO hmv_import_batch(source, report_date, user_id, sol_id, "
                      "lines_read, lines_used) VALUES (?,?,?,?,?,?)",
                      (source, report_date, user_id, sol_id, len(lines), len(used)))
    res.batch_id = cur.lastrowid
    for i, p in used:
        dup = p.seq in known
        known.add(p.seq)
        con.execute(
            "INSERT INTO hmv_import_text(batch_id, line_no, raw_line, txn_date, value_date, gl_date, "
            "txn_id, account_no, ccy, txn_type, particulars, amount, dr_cr, fin_status, bo_code, "
            "seq, state, note) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (res.batch_id, i, p.raw, p.txn_date, p.value_date, p.gl_date, p.txn_id, p.account_no,
             p.ccy, p.txn_type, p.particulars, p.amount, p.dr_cr, p.fin_status, p.bo_code, p.seq,
             "DUPLICATE" if dup else "NEW", "Already imported earlier" if dup else ""))
        if dup:
            res.duplicates += 1
        else:
            res.added += 1
    if sol_id:
        row = con.execute("SELECT so_lid FROM hmv_setting WHERE id = 1").fetchone()
        if not row or not row[0]:
            con.execute("UPDATE hmv_setting SET so_lid = ? WHERE id = 1", (sol_id,))
    con.commit()
    return res


def import_text_file(con, file_path) -> TextImportResult:
    raw = Path(file_path).read_bytes()
    for enc in ("utf-8-sig", "utf-16", "cp1252"):
        try:
            text = raw.decode(enc)
            break
        except (UnicodeDecodeError, UnicodeError):
            continue
    return import_text(con, text, source=Path(file_path).name)


def unknown_accounts(con, batch_id) -> list:
    """Account numbers of one imported text that are not stored in the account list."""
    rows = con.execute("SELECT account_no FROM hmv_import_text WHERE batch_id = ? "
                       "ORDER BY id", (batch_id,)).fetchall()
    return [a for a in dict.fromkeys(r["account_no"] for r in rows) if not find_index(con, a)]


def text_counts(con) -> dict:
    out = {"NEW": 0, "NO_INDEX": 0, "REGISTER": 0, "DUPLICATE": 0, "SKIPPED": 0, "CLEARED": 0}
    for r in con.execute("SELECT state, COUNT(*) c FROM hmv_import_text GROUP BY state"):
        out[r["state"]] = r["c"]
    return out


# ---- text -> ledger -> register -------------------------------------------------

@dataclass
class ProcessResult:
    new_in_register: int = 0
    no_index: int = 0            # account not in the account list - load the Excel, run again
    credits_skipped: int = 0     # credit entries are not withdrawals
    unknown_bo: list = field(default_factory=list)   # BO codes missing from the BO list
    unknown_accounts: list = field(default_factory=list)  # accounts behind `no_index`


def process_imported(con, today=None) -> ProcessResult:
    """8QryFetchCombined + QryHMVMemoTable: match each new text line with the account list,
    write it to the Ledger and add it to the Register (numbered in date / transaction order).
    Lines whose account is not in the account list wait (state NO_INDEX) and are picked up
    the next time this runs."""
    res = ProcessResult()
    today = today or datetime.now().isoformat(sep=" ", timespec="seconds")
    st = get_settings(con)
    branch = {r["bo_code"]: r["bo_name"] for r in list_branches(con)}
    unknown = set()

    rows = con.execute("SELECT * FROM hmv_import_text WHERE state IN ('NEW','NO_INDEX') "
                       "ORDER BY txn_date, txn_id, id").fetchall()
    for r in rows:
        if r["dr_cr"] == "C":
            con.execute("UPDATE hmv_import_text SET state='SKIPPED', note=? WHERE id=?",
                        ("Credit entry - not a withdrawal", r["id"]))
            res.credits_skipped += 1
            continue
        acct = find_index(con, r["account_no"])
        if not acct:
            con.execute("UPDATE hmv_import_text SET state='NO_INDEX', note=? WHERE id=?",
                        ("Account not in the account list", r["id"]))
            res.no_index += 1
            if r["account_no"] not in res.unknown_accounts:
                res.unknown_accounts.append(r["account_no"])
            continue
        if con.execute("SELECT 1 FROM hmv_ledger WHERE seq = ?", (r["seq"],)).fetchone():
            con.execute("UPDATE hmv_import_text SET state='DUPLICATE', note=? WHERE id=?",
                        ("Already in the ledger", r["id"]))
            continue
        con.execute(
            "INSERT INTO hmv_ledger(today, txn_date, txn_id, account_no, name, cif, address, "
            "index_bo, seq, bo_code, amount) VALUES (?,?,?,?,?,?,?,?,?,?,?)",
            (today, r["txn_date"], r["txn_id"].split("/")[0], r["account_no"], acct["name"],
             acct["customer_id"], acct["address"], acct["bo_name"], r["seq"], r["bo_code"],
             r["amount"]))
        con.execute("UPDATE hmv_import_text SET state='REGISTER', note='' WHERE id=?", (r["id"],))

    ledger = con.execute(
        "SELECT * FROM hmv_ledger WHERE seq NOT IN (SELECT seq FROM hmv_register) "
        "ORDER BY txn_date, txn_id").fetchall()
    for l in ledger:
        bo_name = branch.get(l["bo_code"]) or l["index_bo"] or l["bo_code"]
        if l["bo_code"] and l["bo_code"] not in branch:
            unknown.add(l["bo_code"])
        fy = financial_year_for(today)
        next_number = (con.execute(
            "SELECT COALESCE(MAX(fy_serial),0)+1 FROM hmv_register WHERE financial_year=?",
            (fy,),
        ).fetchone()[0])
        con.execute(
            "INSERT INTO hmv_register(financial_year, fy_serial, today_date, txn_date, txn_id, "
            "account_no, bo_name, amount, to_whom, name, address, so_name, so_lid, seq) "
            "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (fy, next_number, today, l["txn_date"], l["txn_id"], l["account_no"], bo_name,
             l["amount"], st["subdivision"], l["name"], l["address"], st["so_name"],
             st["so_lid"], l["seq"]))
        res.new_in_register += 1
    res.unknown_bo = sorted(unknown)
    con.commit()
    return res


# ---- the register -----------------------------------------------------------------

def fmt_amount(value) -> str:
    """15000.0 -> '15000'; 15000.5 -> '15000.50' (the memo prints whole rupees plainly)."""
    if value is None:
        return ""
    return str(int(value)) if float(value).is_integer() else f"{float(value):.2f}"


def memo_text(row, phrases=None) -> str:
    """Return the fixed official Half Margin Memo wording.

    `phrases` is accepted for backward compatibility with callers from older
    versions, but memo wording is no longer user-configurable.
    """
    return (
        f"A withdrawal Activity for Rs. {fmt_amount(row['amount'])} has been effected "
        f"in Savings Account No {row['account_no']} vide TransID {row['txn_id']} "
        f"Standing at {row['bo_name']} in account with {row['so_name']} "
        f"on {iso_to_display(row['txn_date'])}. Kindly verify the genuineness of the "
        "withdrawal by contacting the depositor and intimate result within 10/30 Days. "
        f"The Name and address of the depositor is : {row['name']} {row['address']}"
    )


def register_rows(con, only="all", text=None, financial_year=None):
    """only: 'all', 'pending' (memo not yet sent - no RL number), 'awaiting' (sent, no reply),
    'replied'."""
    where, args = [], []
    if financial_year:
        where.append("financial_year = ?")
        args.append(financial_year)
    if only == "pending":
        where.append("(remarks IS NULL OR TRIM(remarks) = '')")
    elif only == "awaiting":
        where.append("TRIM(COALESCE(remarks,'')) <> '' AND receipt_date IS NULL")
    elif only == "replied":
        where.append("receipt_date IS NOT NULL")
    if text:
        like = f"%{text}%"
        where.append("(account_no LIKE ? OR name LIKE ? OR txn_id LIKE ? OR bo_name LIKE ? OR remarks LIKE ?)")
        args += [like] * 5
    sql = "SELECT * FROM hmv_register"
    if where:
        sql += " WHERE " + " AND ".join(where)
    return con.execute(sql + " ORDER BY ser", args).fetchall()


def memo_print_rows(con, financial_year=None):
    """Current-FY memos eligible for the one-time bulk memo print.

    Only rows with a blank RL number and printed=0 are eligible. Historical
    records and already printed memos remain stored but are not returned.
    """
    fy = financial_year or financial_year_for()
    return con.execute(
        "SELECT * FROM hmv_register WHERE financial_year=? "
        "AND (remarks IS NULL OR TRIM(remarks)='') "
        "AND COALESCE(printed,0)=0 ORDER BY fy_serial, ser", (fy,)
    ).fetchall()


def mark_memos_printed(con, sers, on_date=None):
    """Record the actual print date and mark memos as printed."""
    ids = list(dict.fromkeys(int(x) for x in sers))
    if not ids:
        return 0
    marks = ",".join("?" for _ in ids)
    on_date = on_date or date.today().isoformat()
    n = con.execute(
        f"UPDATE hmv_register SET printed=1, memo_date=COALESCE(memo_date, ?) "
        f"WHERE ser IN ({marks}) AND COALESCE(printed,0)=0", [on_date] + ids
    ).rowcount
    con.commit()
    return n


def set_rl_number(con, rl_number, sers=None) -> int:
    """UpdateRL: write the RL number (article number the memos were posted under) on every
    memo that has none yet - or only on the given serial numbers."""
    rl_number = (rl_number or "").strip()
    if not rl_number:
        raise ValueError("Enter the RL number.")
    sql = "UPDATE hmv_register SET remarks = ? WHERE (remarks IS NULL OR TRIM(remarks) = '')"
    args = [rl_number]
    if sers is not None:
        sers = list(sers)
        if not sers:
            return 0
        sql += f" AND ser IN ({','.join('?' * len(sers))})"
        args += sers
    n = con.execute(sql, args).rowcount
    con.commit()
    return n


def issue_reminders(con, upto_ser, on_date=None, financial_year=None) -> int:
    """Stamp reminders through an annual memo number within the selected FY."""
    on_date = on_date or date.today().isoformat()
    fy = financial_year or financial_year_for(on_date)
    n = con.execute(
        "UPDATE hmv_register SET reminder_date = ? WHERE reminder_date IS NULL "
        "AND financial_year=? AND fy_serial <= ? AND receipt_date IS NULL "
        "AND TRIM(COALESCE(remarks,'')) <> ''",
        (on_date, fy, int(upto_ser))).rowcount
    con.commit()
    return n


def mark_returned(con, upto_txn_date, on_date=None) -> int:
    """QryHMVReturned: memos for transactions up to `upto_txn_date` (inclusive, ISO) have come
    back from the Sub Division - stamp the receipt date."""
    on_date = on_date or date.today().isoformat()
    n = con.execute(
        "UPDATE hmv_register SET receipt_date = ? WHERE receipt_date IS NULL AND txn_date <= ? "
        "AND TRIM(COALESCE(remarks,'')) <> ''", (on_date, upto_txn_date)).rowcount
    con.commit()
    return n


def record_reply(con, ser, receipt_date, result="", initial_pm=""):
    con.execute("UPDATE hmv_register SET receipt_date=?, result=?, initial_pm=? WHERE ser=?",
                (receipt_date, (result or "").strip(), (initial_pm or "").strip(), ser))
    con.commit()


def record_reply_range(con, from_serial, to_serial, receipt_date, result="", initial_pm="",
                       financial_year=None) -> int:
    """Record one received-reply entry for every still-unanswered memo in an FY serial range.

    The displayed serial is ``fy_serial`` (not the permanent database ``ser``). Existing
    replies are deliberately left unchanged so a range operation cannot overwrite them.
    """
    from_serial, to_serial = int(from_serial), int(to_serial)
    if from_serial < 1 or to_serial < 1 or from_serial > to_serial:
        raise ValueError("Enter a valid serial range (From must be less than or equal to To).")
    fy = financial_year or financial_year_for()
    cur = con.execute(
        "UPDATE hmv_register SET receipt_date=?, result=?, initial_pm=? "
        "WHERE financial_year=? AND fy_serial BETWEEN ? AND ? AND receipt_date IS NULL",
        (receipt_date, (result or "").strip(), (initial_pm or "").strip(),
         fy, from_serial, to_serial),
    )
    con.commit()
    return cur.rowcount


def parse_serials(text) -> list:
    """'3, 5-8 12' -> [3, 5, 6, 7, 8, 12] (memo serial numbers of one financial year)."""
    out = []
    for part in re.split(r"[,\s;]+", str(text or "").strip()):
        if not part:
            continue
        m = re.fullmatch(r"(\d+)-(\d+)", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a > b or b - a > 5000:
                raise ValueError(f"'{part}' is not a valid serial range.")
            out.extend(range(a, b + 1))
        elif part.isdigit():
            out.append(int(part))
        else:
            raise ValueError(f"'{part}' is not a serial number. Write them like 3, 5-8, 12.")
    return list(dict.fromkeys(out))


def reminder_rows(con, financial_year, serials):
    """Memos of the financial year whose reply has NOT come back duly verified, for the given
    serial numbers. Returns (rows, skipped) where skipped is a dict:
    not_found / replied / not_sent -> list of serial numbers left out, with the reason."""
    rows, skipped = [], {"not_found": [], "replied": [], "not_sent": []}
    for serial in serials:
        row = con.execute(
            "SELECT * FROM hmv_register WHERE financial_year=? AND fy_serial=?",
            (financial_year, int(serial))).fetchone()
        if not row:
            skipped["not_found"].append(serial)
        elif row["receipt_date"]:
            skipped["replied"].append(serial)
        elif not (row["remarks"] or "").strip():
            skipped["not_sent"].append(serial)
        else:
            rows.append(row)
    return rows, skipped


def mark_reminder_issued(con, sers, on_date=None) -> int:
    """Write today's date as ReminderIssuedDate on the given register rows (ser ids)."""
    on_date = on_date or date.today().isoformat()
    ids = list(dict.fromkeys(int(x) for x in sers))
    if not ids:
        return 0
    n = con.execute(
        f"UPDATE hmv_register SET reminder_date=COALESCE(reminder_date, ?) "
        "WHERE reminder_date IS NULL AND ser IN ({})".format(','.join('?' * len(ids))),
        [on_date] + ids).rowcount
    con.commit()
    return n


def clear_import_text(con) -> int:
    n = con.execute("SELECT COUNT(*) FROM hmv_import_text").fetchone()[0]
    con.execute("DELETE FROM hmv_import_text")
    con.execute("DELETE FROM hmv_import_batch")
    con.commit()
    return n


def clear_register(con) -> int:
    """Empty the Ledger and the Register (the Access macro RefreshOldHMVTable)."""
    n = con.execute("SELECT COUNT(*) FROM hmv_register").fetchone()[0]
    con.execute("DELETE FROM hmv_register")
    con.execute("DELETE FROM hmv_ledger")
    con.execute("UPDATE hmv_import_text SET state='CLEARED', note='Register was cleared' "
                "WHERE state = 'REGISTER'")
    try:
        con.execute("DELETE FROM sqlite_sequence WHERE name IN ('hmv_register','hmv_ledger')")
    except Exception:
        pass
    con.commit()
    return n


def next_ser(con, on_date=None) -> int:
    """Next displayed memo number for the financial year containing `on_date`."""
    fy = financial_year_for(on_date)
    return con.execute(
        "SELECT COALESCE(MAX(fy_serial),0)+1 FROM hmv_register WHERE financial_year=?",
        (fy,),
    ).fetchone()[0]
