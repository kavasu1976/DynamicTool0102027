"""SQLite storage and queries."""
import re
import sqlite3
from pathlib import Path

from . import paths

SCHEMA = """
CREATE TABLE IF NOT EXISTS office_settings (   -- "Your Office Settings": safe from Delete imported data
    id             INTEGER PRIMARY KEY CHECK (id = 1),
    office_name    TEXT DEFAULT '',   -- last office name shown (the live value comes from cell K17)
    designation    TEXT DEFAULT '',   -- Designation of Head of Office
    signatory_name TEXT DEFAULT '',   -- Name of Signatory
    signature_image TEXT DEFAULT '',  -- picture of the signature (PNG / JPEG / GIF), base64
    show_signature  INTEGER DEFAULT 1,  -- 1 = print the signature (older versions)
    signature_height INTEGER DEFAULT 15, -- printed height in mm (10 small, 15 medium, 20 large)
    email          TEXT DEFAULT '',   -- office e-mail ID, printed on reports
    phone          TEXT DEFAULT ''    -- office contact number, up to 13 digits, printed on reports
);

CREATE TABLE IF NOT EXISTS meta (
    key   TEXT PRIMARY KEY,
    value TEXT
);

"""

def ensure_schema(con):
    """Create missing tables and add columns that older databases / backups lack."""
    con.executescript(SCHEMA)
    oscols = {r[1] for r in con.execute("PRAGMA table_info(office_settings)")}
    for col, ddl in (("signature_image", "TEXT DEFAULT ''"),
                     ("show_signature", "INTEGER DEFAULT 1"),
                     ("signature_height", "INTEGER DEFAULT 15"),
                     ("email", "TEXT DEFAULT ''"),
                     ("phone", "TEXT DEFAULT ''")):
        if col not in oscols:
            con.execute(f"ALTER TABLE office_settings ADD COLUMN {col} {ddl}")
    con.commit()
    from . import hmv                # Half Margin Memo tables (hmv_*), created alongside
    hmv.ensure_schema(con)
    from . import pbnr               # PBNR table AddInt (links to hmv_index), created alongside
    pbnr.ensure_schema(con)


_CORE_TABLES = ("office_settings", "hmv_setting", "hmv_signature", "hmv_index", "hmv_register",
                "hmv_import_text", "AddInt")


def _core_tables_present(con) -> bool:
    marks = ",".join("?" * len(_CORE_TABLES))
    found = con.execute(
        f"SELECT COUNT(*) FROM sqlite_master WHERE type='table' AND name IN ({marks})",
        _CORE_TABLES).fetchone()[0]
    return found == len(_CORE_TABLES)


_SCHEMA_READY = set()      # database files already checked in this run (the check is slow)


def connect(db_path=None) -> sqlite3.Connection:
    path = Path(db_path) if db_path else paths.db_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(str(path))
    con.row_factory = sqlite3.Row
    key = str(path.resolve())
    # tables / columns / migrations are checked once per run, not for every window - but
    # always again if a core table has gone missing (a replaced or emptied database file)
    if key not in _SCHEMA_READY or not _core_tables_present(con):
        ensure_schema(con)
        _SCHEMA_READY.add(key)
    return con


# ---- Your Office Settings (table office_settings) ---------------------------------
# Edited in Half Margin Memo > Setup; every backup contains it.

SIGNATURE_SIZES = {"Small (10 mm)": 10, "Medium (15 mm)": 15, "Large (20 mm)": 20}


def sniff_image_mime(raw: bytes) -> str:
    """'image/png', 'image/jpeg' or 'image/gif' from the first bytes; '' for anything else."""
    if raw[:8] == b"\x89PNG\r\n\x1a\n":
        return "image/png"
    if raw[:3] == b"\xff\xd8\xff":
        return "image/jpeg"
    if raw[:4] == b"GIF8":
        return "image/gif"
    return ""


def get_office_settings(con) -> dict:
    row = con.execute("SELECT * FROM office_settings WHERE id = 1").fetchone()
    out = {"office_name": "", "designation": "", "signatory_name": "",
           "signature_image": "", "show_signature": True, "signature_height": 15,
           "email": "", "phone": ""}
    if row:
        for k in ("office_name", "designation", "signatory_name", "signature_image",
                  "email", "phone"):
            out[k] = row[k] or ""
        out["show_signature"] = bool(row["show_signature"] is None or row["show_signature"])
        out["signature_height"] = row["signature_height"] or 15
    return out


_EMAIL_RE = re.compile(r"^[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+$")


def valid_email(value) -> bool:
    """True for an empty value or something that looks like name@domain.tld."""
    value = (value or "").strip()
    return not value or bool(_EMAIL_RE.match(value))


PHONE_MAX_DIGITS = 13


def valid_phone(value) -> bool:
    """True for an empty value or digits only, at most PHONE_MAX_DIGITS (13) of them."""
    value = (value or "").strip()
    return not value or (value.isascii() and value.isdigit() and len(value) <= PHONE_MAX_DIGITS)


def save_office_settings(con, office_name, designation, signatory_name, *,
                         email=None, phone=None):
    """Save the office details. email and phone are left as they are when None. email
    must look like an e-mail address and phone must be at most 13 digits (ValueError)."""
    if email is not None and not valid_email(email):
        raise ValueError("The e-mail ID is not valid.")
    if phone is not None and not valid_phone(phone):
        raise ValueError("The contact number must have digits only, 13 at most.")
    con.execute("INSERT OR IGNORE INTO office_settings(id) VALUES (1)")
    con.execute("UPDATE office_settings SET office_name = ?, designation = ?, "
                "signatory_name = ? WHERE id = 1",
                ((office_name or "").strip(), (designation or "").strip(),
                 (signatory_name or "").strip()))
    if email is not None:
        con.execute("UPDATE office_settings SET email = ? WHERE id = 1", (email.strip(),))
    if phone is not None:
        con.execute("UPDATE office_settings SET phone = ? WHERE id = 1", (phone.strip(),))
    con.commit()


def own_office_name(con, fallback="") -> str:
    """Name of your office: the value read from the imported sheet (cell K17/K18);
    when no sheet is loaded, the name saved in Your Office Settings; then `fallback`."""
    return (get_meta(con, "data_office") or get_office_settings(con)["office_name"]
            or fallback or "")


# ---- office that updated the data (read from the imported sheet) ------------------

def get_meta(con, key, default=""):
    row = con.execute("SELECT value FROM meta WHERE key = ?", (key,)).fetchone()
    return row[0] if row and row[0] is not None else default


def set_meta(con, key, value):
    con.execute("INSERT INTO meta(key, value) VALUES (?, ?) "
                "ON CONFLICT(key) DO UPDATE SET value = excluded.value", (key, value))
    con.commit()


def office_line(con) -> str:
    """'Bhuvanahalli S.O 573226': the office (cell K18) and, after one space, the
    pincode (cell G12 without its last two digits) of the last imported sheet."""
    parts = [get_meta(con, "data_office"), get_meta(con, "data_pincode")]
    return " ".join(p for p in parts if p)


def header_line(con) -> str:
    """Second line of every report header and letterhead:
    'Office of the LSG SPM, Bhuvanahalli S.O 573226' - 'Office of the', the Designation of
    Head of Office saved in Your Office Settings, then the office with its pincode
    (office_line). Without a designation: 'Office of the Bhuvanahalli S.O 573226'.
    Empty when no office is known."""
    office = office_line(con)
    if not office:
        return ""
    designation = get_office_settings(con)["designation"]
    return f"Office of the {designation}, {office}" if designation else f"Office of the {office}"


def contact_line(con) -> str:
    """'Contact No.: 9876543210 | Email: name@example.com' from Your Office Settings
    (only what is saved; '' when neither is). Printed just below header_line()."""
    st = get_office_settings(con)
    parts = []
    if st["phone"]:
        parts.append(f"Contact No.: {st['phone']}")
    if st["email"]:
        parts.append(f"Email: {st['email']}")
    return " | ".join(parts)
