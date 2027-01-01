"""Core logic tests. All data here is made up."""
import os
import sqlite3
import sys
import tempfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
os.environ["SILENT_SB_DATA_DIR"] = tempfile.mkdtemp(prefix="kavasu_test_")  # fake Desktop

from app.utils import safe_filename  # noqa: E402
from app import backup, branding, db, hmv, importer  # noqa: E402
from app.utils import fmt_date, parse_date  # noqa: E402


@pytest.fixture()
def con(tmp_path):
    c = db.connect(tmp_path / "test.db")
    yield c
    c.close()


def test_dates():
    assert parse_date("31-MAR-26") == "2026-03-31"
    assert parse_date("31-03-2026") == "2026-03-31"
    assert parse_date("31/03/2026") == "2026-03-31"
    assert parse_date("garbage") is None
    assert fmt_date("2026-03-31") == "31-03-2026"


def test_restore_rejects_foreign_file(con, tmp_path):
    other = tmp_path / "other.db"
    c = sqlite3.connect(str(other))
    c.execute("CREATE TABLE x(a)")
    c.commit()
    c.close()
    with pytest.raises(ValueError):
        backup.restore_db(con, other)


def test_excel_serial_dates():
    assert parse_date(46112) == "2026-03-31"
    assert parse_date(46112.0) == "2026-03-31"
    assert parse_date(5) is None


def test_pincode_rule():
    assert importer.pincode_from_sol("57322601") == "573226"      # last two digits left off
    assert importer.pincode_from_sol(57322601.0) == "573226"
    assert importer.pincode_from_sol("573226") == "573226"        # already a pincode
    assert importer.pincode_from_sol("123") == ""


def test_office_email_and_phone_are_saved_and_validated(con):
    db.save_office_settings(con, "", "", "", email=" spm@example.com ", phone="9876543210")
    st = db.get_office_settings(con)
    assert (st["email"], st["phone"]) == ("spm@example.com", "9876543210")
    db.save_office_settings(con, "", "LSG SPM", "")                  # left as they are when None
    assert db.get_office_settings(con)["phone"] == "9876543210"
    db.save_office_settings(con, "", "", "", phone="9" * 13)          # 13 digits is allowed
    assert db.get_office_settings(con)["phone"] == "9" * 13
    for bad_phone in ("98765432101234", "98765-4321", "abc"):
        with pytest.raises(ValueError):
            db.save_office_settings(con, "", "", "", phone=bad_phone)
    with pytest.raises(ValueError):
        db.save_office_settings(con, "", "", "", email="not-an-email")
    db.save_office_settings(con, "", "", "", email="", phone="")     # can be cleared
    assert db.get_office_settings(con)["email"] == ""


def test_old_database_gets_email_and_phone_columns(tmp_path):
    p = tmp_path / "old.db"
    raw = sqlite3.connect(str(p))
    raw.execute("CREATE TABLE office_settings (id INTEGER PRIMARY KEY CHECK (id = 1), "
                "office_name TEXT DEFAULT '', designation TEXT DEFAULT '', signatory_name TEXT DEFAULT '')")
    raw.execute("INSERT INTO office_settings(id, designation) VALUES (1, 'SPM')")
    raw.commit()
    raw.close()
    c = db.connect(p)
    st = db.get_office_settings(c)
    assert (st["designation"], st["email"], st["phone"]) == ("SPM", "", "")
    c.close()


def test_version_label():
    from app import branding
    assert branding.VERSION_LABEL == "Version: 1.1  01-01-2027"


def test_backup_and_restore(con, tmp_path):
    hmv.save_settings(con, "Test S.O", "", "573226", "Sub Division")
    saved = backup.backup_db(con, tmp_path / "bk")
    hmv.save_settings(con, "Other S.O", "", "", "")
    backup.restore_db(con, saved)
    assert hmv.get_settings(con)["so_name"] == "Test S.O"


def test_backup_name_and_safe_filename(con, tmp_path):
    db.save_office_settings(con, "Typed S.O", "", "")
    assert backup.backup_db(con, dest_dir=tmp_path).name.startswith("Typed_S.O_")
    assert safe_filename('A/B:C* "D"') == "A_B_C_D" and safe_filename("") == "KAVASU"


def test_account_list_upload_remembers_office_and_pincode(con, tmp_path):
    from openpyxl import Workbook
    ws = Workbook().active
    ws["G12"], ws["K18"] = "57322601", "Testville S.O"
    for col, text in zip("ABC", ("Account Number", "Name", "Status")):
        ws[f"{col}20"] = text
    for col, text in zip("ABC", ("010000378152", "TEST ONE", "Dormant")):
        ws[f"{col}21"] = text
    ws.parent.save(str(tmp_path / "r.xlsx"))
    hmv.import_index_file(con, tmp_path / "r.xlsx")
    assert db.office_line(con) == "Testville S.O 573226"
