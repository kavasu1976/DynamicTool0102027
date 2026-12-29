"""PBNR (Interest Addition) tests. All names / accounts are made up."""
import os
import sqlite3
import sys
import tempfile
from datetime import date
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
os.environ.setdefault("SILENT_SB_DATA_DIR", tempfile.mkdtemp(prefix="kavasu_test_"))

from app import backup, db, hmv, pbnr, pbnr_reports  # noqa: E402

TODAY = date(2026, 11, 28)

ACCOUNTS = [   # account, name, cif, address, status, BO, scheme, last txn
    ("0010743140", "RADHA", "000847438", "1 MAIN ROAD,TESTPURA,573220", "Active", "TESTPURA", "SBGEN", "15-Jan-2024"),
    ("3634414328", "GOURI", "446449521", "2 TEMPLE ST,SAMPLEHALLI,573226", "Active", "SAMPLEHALLI", "SBBAS", "03-Mar-2023"),
    ("010058342027", "KIRAN N", "479866399", "3 CROSS,TESTPURA,573220", "Dormant", "TESTPURA", "SSA", "20-Dec-2022"),
    ("010006236985", "MEERA", "405301771", "4 LANE,DEMOGERE,573226", "Dormant", "DEMOGERE", "RD", "01-Jan-2022"),
    ("5829804651", "SOMA", "405300446", "5 ROAD,TESTPURA,573128", "Active", "TESTPURA", "SBCHQ", ""),
]


@pytest.fixture(autouse=True)
def fixed_today(monkeypatch):
    monkeypatch.setattr(pbnr, "today", lambda: TODAY)


@pytest.fixture()
def con(tmp_path):
    c = db.connect(tmp_path / "t.db")
    yield c
    c.close()


def make_master(path, rows=ACCOUNTS):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(["Account Report"])
    ws.append(["Account Number", "Name", "CIF ID", "Address", "Status", "BO Name",
               "Scheme", "Last Updated"])
    for r in rows:
        ws.append(list(r))
    wb.save(path)
    return path


@pytest.fixture()
def loaded(con, tmp_path):
    hmv.import_index_file(con, make_master(tmp_path / "master.xlsx"))
    return con


FY = "2025-26"


# ---- schema and the link to the central master -----------------------------------------

def test_addint_table_has_every_requested_column(con):
    cols = [r[1] for r in con.execute("PRAGMA table_info(AddInt)")]
    for needed in ("account_no", "dlt", "balance", "pb_called_date", "pb_received_date",
                   "int_added_date", "remarks", "fy", "pb_returned_date", "scheme",
                   "bo_name", "rl_number", "pm_initial"):
        assert needed in cols
    fks = con.execute("PRAGMA foreign_key_list(AddInt)").fetchall()
    assert [(f["table"], f["from"], f["to"]) for f in fks] == [("hmv_index", "account_no", "account_number")]


def test_central_upload_carries_dlt(loaded):
    row = hmv.find_index(loaded, "0010743140")
    assert row["last_txn_date"] == "2024-01-15"
    assert hmv.find_index(loaded, "5829804651")["last_txn_date"] is None


def test_existing_database_without_dlt_column_is_upgraded(tmp_path):
    p = tmp_path / "old.db"
    c = sqlite3.connect(p)
    c.executescript("CREATE TABLE hmv_index (account_number TEXT PRIMARY KEY, acct_key TEXT, "
                    "customer_id TEXT, name TEXT, address TEXT, bo_name TEXT, status TEXT, "
                    "scheme TEXT, imported_at TEXT);")
    c.close()
    c = db.connect(p)
    assert "last_txn_date" in {r[1] for r in c.execute("PRAGMA table_info(hmv_index)")}
    assert c.execute("SELECT COUNT(*) FROM AddInt").fetchone()[0] == 0
    c.close()


# ---- financial year logic ------------------------------------------------------------------

@pytest.mark.parametrize("on,expected", [
    (date(2026, 11, 28), "2025-26"),   # today: current FY 2026-27, last FY 2025-26
    (date(2026, 4, 1), "2025-26"),
    (date(2026, 6, 30), "2025-26"),
    (date(2026, 3, 31), "2024-25"),
    (date(2026, 2, 15), "2024-25"),
])
def test_last_fy(on, expected):
    assert pbnr.last_fy(on) == expected


def test_receipt_window_is_april_to_june_after_the_interest_year():
    assert pbnr.receipt_window("2025-26") == ("2026-04-01", "2026-06-30")
    assert pbnr.in_receipt_window("2025-26", "2026-04-01")
    assert pbnr.in_receipt_window("2025-26", "2026-06-30")
    assert not pbnr.in_receipt_window("2025-26", "2026-03-31")
    assert not pbnr.in_receipt_window("2025-26", "2026-07-01")
    assert pbnr.window_warning("2025-26", "2026-05-10") == ""
    assert "outside the normal receipt period" in pbnr.window_warning("2025-26", "2026-07-02")


def test_bad_fy_is_refused():
    for bad in ("2025", "2025-27", "26-27", ""):
        with pytest.raises(pbnr.PbnrError):
            pbnr.fy_start_year(bad)


# ---- scheme rule: only SB and SSA ----------------------------------------------------------

def test_only_sb_and_ssa_schemes(loaded):
    for ok in ("SBGEN", "sbbas", "SSA", "SSAXX", " SBCHQ"):
        assert pbnr.is_allowed_scheme(ok)
    for bad in ("RD", "TD", "MIS", "KVP", "", None, "ASB"):
        assert not pbnr.is_allowed_scheme(bad)
    with pytest.raises(pbnr.PbnrError, match="SB or SSA"):
        pbnr.ensure_row(loaded, "010006236985", FY)        # RD
    pbnr.ensure_row(loaded, "010058342027", FY)            # SSA
    pbnr.ensure_row(loaded, "0010743140", FY)              # SBGEN


def test_database_itself_rejects_other_schemes(loaded):
    with pytest.raises(sqlite3.IntegrityError):
        loaded.execute("INSERT INTO AddInt(account_no, fy, scheme) VALUES ('010006236985', ?, 'RD')", (FY,))


def test_account_must_be_in_central_master(loaded):
    with pytest.raises(pbnr.PbnrError, match="not in the central master"):
        pbnr.ensure_row(loaded, "99999999", FY)
    with pytest.raises(pbnr.PbnrError, match="Enter the account number"):
        pbnr.ensure_row(loaded, "  ", FY)


# ---- row creation takes everything from central --------------------------------------------

def test_row_copies_dlt_scheme_and_bo_and_ignores_leading_zeros(loaded):
    row = pbnr.ensure_row(loaded, "10743140", FY)          # typed without the leading zeros
    assert row["account_no"] == "0010743140"
    assert (row["dlt"], row["scheme"], row["bo_name"], row["fy"]) == (
        "2024-01-15", "SBGEN", "TESTPURA", FY)
    assert pbnr.ensure_row(loaded, "0010743140", FY)["id"] == row["id"]   # no duplicate
    assert loaded.execute("SELECT COUNT(*) FROM AddInt").fetchone()[0] == 1
    # the same account again for another year is a separate row
    assert pbnr.ensure_row(loaded, "0010743140", "2024-25")["id"] != row["id"]


# ---- the activities ---------------------------------------------------------------------------

def test_full_cycle_called_received_posted_returned(loaded):
    pbnr.mark_called(loaded, "0010743140", FY, "10-04-2026")
    pbnr.mark_received(loaded, "0010743140", FY, "02-05-2026")
    r = pbnr.post_interest(loaded, "0010743140", FY, "03-05-2026")
    assert r["int_added_date"] == "2026-05-03"
    r = pbnr.mark_returned(loaded, "0010743140", FY, "05-05-2026", "RL123", "UHN")
    assert (r["pb_returned_date"], r["rl_number"], r["pm_initial"]) == ("2026-05-05", "RL123", "UHN")
    assert pbnr.stage_of(r) == "PB returned to BO"
    assert not pbnr.is_late(r)


def test_interest_needs_received_passbook_and_cannot_be_posted_twice(loaded):
    pbnr.mark_called(loaded, "0010743140", FY, "10-04-2026")
    with pytest.raises(pbnr.PbnrError, match="received date first"):
        pbnr.post_interest(loaded, "0010743140", FY, "03-05-2026")
    pbnr.mark_received(loaded, "0010743140", FY, "02-05-2026")
    with pytest.raises(pbnr.PbnrError, match="before the passbook was received"):
        pbnr.post_interest(loaded, "0010743140", FY, "01-05-2026")
    pbnr.post_interest(loaded, "0010743140", FY, "03-05-2026")
    with pytest.raises(pbnr.PbnrError, match="second time"):
        pbnr.post_interest(loaded, "0010743140", FY, "04-05-2026")
    assert pbnr.get_row(loaded, "0010743140", FY)["int_added_date"] == "2026-05-03"   # unchanged


def test_dates_are_validated(loaded):
    with pytest.raises(pbnr.PbnrError, match="dd-mm-yyyy"):
        pbnr.mark_called(loaded, "0010743140", FY, "not a date")
    with pytest.raises(pbnr.PbnrError, match="future"):
        pbnr.mark_called(loaded, "0010743140", FY, "29-11-2026")
    assert loaded.execute("SELECT COUNT(*) FROM AddInt").fetchone()[0] == 0   # nothing was created


def test_order_rules(loaded):
    pbnr.mark_called(loaded, "0010743140", FY, "10-04-2026")
    with pytest.raises(pbnr.PbnrError, match="already called"):
        pbnr.mark_called(loaded, "0010743140", FY, "11-04-2026")
    with pytest.raises(pbnr.PbnrError, match="before it was called"):
        pbnr.mark_received(loaded, "0010743140", FY, "09-04-2026")
    with pytest.raises(pbnr.PbnrError, match="not been received"):
        pbnr.mark_returned(loaded, "0010743140", FY, "12-04-2026")
    pbnr.mark_received(loaded, "0010743140", FY, "12-04-2026")
    with pytest.raises(pbnr.PbnrError, match="already received"):
        pbnr.mark_received(loaded, "0010743140", FY, "13-04-2026")
    with pytest.raises(pbnr.PbnrError, match="before it was received"):
        pbnr.mark_returned(loaded, "0010743140", FY, "11-04-2026")
    pbnr.mark_received(loaded, "3634414328", FY, "12-04-2026")     # received without a call
    with pytest.raises(pbnr.PbnrError, match="already received"):
        pbnr.mark_called(loaded, "3634414328", FY, "13-04-2026")


def test_late_receipt_is_flagged(loaded):
    pbnr.mark_received(loaded, "0010743140", FY, "15-07-2026")
    assert pbnr.is_late(pbnr.get_row(loaded, "0010743140", FY))
    pbnr.mark_received(loaded, "3634414328", FY, "15-06-2026")
    assert not pbnr.is_late(pbnr.get_row(loaded, "3634414328", FY))


def test_remarks(loaded):
    pbnr.save_remarks(loaded, "0010743140", FY, "  BO says PB lost  ")
    assert pbnr.get_row(loaded, "0010743140", FY)["remarks"] == "BO says PB lost"


def test_clear_date_respects_later_steps(loaded):
    pbnr.mark_called(loaded, "0010743140", FY, "10-04-2026")
    pbnr.mark_received(loaded, "0010743140", FY, "12-04-2026")
    pbnr.post_interest(loaded, "0010743140", FY, "13-04-2026")
    pbnr.mark_returned(loaded, "0010743140", FY, "14-04-2026", "RL9", "UHN")
    for which in ("called", "received", "int_added"):
        with pytest.raises(pbnr.PbnrError):
            pbnr.clear_date(loaded, "0010743140", FY, which)
    r = pbnr.clear_date(loaded, "0010743140", FY, "returned")
    assert (r["pb_returned_date"], r["rl_number"], r["pm_initial"]) == (None, "", "")
    assert pbnr.clear_date(loaded, "0010743140", FY, "int_added")["int_added_date"] is None
    pbnr.post_interest(loaded, "0010743140", FY, "15-04-2026")       # can be posted again once cleared
    with pytest.raises(pbnr.PbnrError, match="no date to clear"):
        pbnr.clear_date(loaded, "0010743140", FY, "returned")


# ---- bulk steps ----------------------------------------------------------------------------------

def test_bulk_called_skips_those_already_called_or_received(loaded):
    a = pbnr.ensure_row(loaded, "0010743140", FY)
    b = pbnr.ensure_row(loaded, "3634414328", FY)
    c = pbnr.ensure_row(loaded, "010058342027", FY)
    pbnr.mark_called(loaded, "3634414328", FY, "01-04-2026")
    pbnr.mark_received(loaded, "010058342027", FY, "02-04-2026")
    assert pbnr.mark_called_bulk(loaded, [a["id"], b["id"], c["id"]], "05-04-2026") == 1
    assert pbnr.get_row(loaded, "3634414328", FY)["pb_called_date"] == "2026-04-01"


def test_rl_number_only_on_returned_rows_without_one(loaded):
    for acct in ("0010743140", "3634414328"):
        pbnr.mark_received(loaded, acct, FY, "02-05-2026")
    pbnr.mark_returned(loaded, "0010743140", FY, "05-05-2026")
    pbnr.mark_returned(loaded, "3634414328", FY, "06-05-2026", "OLD1", "XYZ")
    assert pbnr.set_rl_number(loaded, FY, "RL555", "UHN") == 1
    assert pbnr.get_row(loaded, "0010743140", FY)["rl_number"] == "RL555"
    assert pbnr.get_row(loaded, "0010743140", FY)["pm_initial"] == "UHN"
    assert pbnr.get_row(loaded, "3634414328", FY)["rl_number"] == "OLD1"
    with pytest.raises(pbnr.PbnrError):
        pbnr.set_rl_number(loaded, FY, " ")


# ---- balance text file -------------------------------------------------------------------------------

@pytest.mark.parametrize("line,expected", [
    ("0010743140 1500.50", ("0010743140", 1500.50)),
    ("0010743140,1500.50", ("0010743140", 1500.50)),
    ("0010743140\t1,500.50", ("0010743140", 1500.50)),
    ("0010743140|RADHA|12,34,567.00", ("0010743140", 1234567.00)),
    ('"0010743140","1,500.50"', ("0010743140", 1500.50)),
    ("1  0010743140  RADHA  1500.50 Cr", ("0010743140", 1500.50)),
    ("0010743140 RADHA 1500.50Cr", ("0010743140", 1500.50)),
    ("0010743140 250.00 Dr", ("0010743140", -250.00)),
    ("0010743140 0", ("0010743140", 0.0)),
    ("0010743140 150000", ("0010743140", 150000.0)),
    ("0010743140", ("0010743140", None)),
    ("Account No  Balance", (None, None)),
    ("", (None, None)),
    ("Total 12", (None, None)),
])
def test_parse_balance_line(line, expected):
    assert pbnr.parse_balance_line(line) == expected


def test_parse_balance_text_reports_problems_and_last_duplicate_wins():
    text = "Account No Balance\n0010743140 100\n3634414328\n10743140 200.5\n\n"
    entries, problems = pbnr.parse_balance_text(text)
    assert entries == [("10743140", 200.5)]          # same account (zeros ignored): last wins
    assert any("no balance" in p for p in problems)
    assert any("appears again" in p for p in problems)


def test_import_updates_only_rows_without_int_added_date(loaded, tmp_path):
    pbnr.ensure_row(loaded, "0010743140", FY)
    pbnr.ensure_row(loaded, "3634414328", FY)
    pbnr.mark_received(loaded, "3634414328", FY, "02-05-2026")
    pbnr.post_interest(loaded, "3634414328", FY, "03-05-2026")
    loaded.execute("UPDATE AddInt SET balance = 999 WHERE account_no = '3634414328'")
    loaded.commit()
    f = tmp_path / "bal.txt"
    f.write_text("Account No Balance\n0010743140 1,500.50\n3634414328 7777.00\n"
                 "010058342027 300\n010006236985 5\n123456789 1\n", encoding="utf-8")
    res = pbnr.import_balances(loaded, f, FY)
    assert (res.found, res.updated, res.locked, res.not_in_addint) == (5, 1, 1, 2)
    assert res.not_in_central == ["123456789"] and res.file_name == "bal.txt"
    assert pbnr.get_row(loaded, "0010743140", FY)["balance"] == 1500.5
    assert pbnr.get_row(loaded, "3634414328", FY)["balance"] == 999          # locked, untouched
    assert pbnr.get_row(loaded, "010058342027", FY) is None                  # not added by default


def test_import_can_add_missing_sb_ssa_accounts(loaded):
    res = pbnr.import_balances(loaded, "0010743140 10\n010058342027 20\n010006236985 30\n", FY,
                               add_missing=True)
    assert (res.added, res.updated) == (2, 0)
    assert res.not_allowed == ["010006236985"]                                # RD is refused
    assert pbnr.get_row(loaded, "010058342027", FY)["balance"] == 20
    assert pbnr.get_row(loaded, "010006236985", FY) is None


def test_import_with_nothing_readable_is_refused(loaded):
    with pytest.raises(pbnr.PbnrError, match="No account number and balance"):
        pbnr.import_balances(loaded, "hello\nworld\n", FY)


def test_import_reads_windows_encoded_and_excel_files(loaded, tmp_path):
    f = tmp_path / "b.txt"
    f.write_bytes("Name\xa0list\r\n0010743140 55.25\r\n".encode("cp1252"))
    assert pbnr.import_balances(loaded, f, FY, add_missing=True).added == 1
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(["Account", "Balance"])
    ws.append(["3634414328", 80.5])
    x = tmp_path / "b.xlsx"
    wb.save(x)
    assert pbnr.import_balances(loaded, x, FY, add_missing=True).added == 1
    assert pbnr.get_row(loaded, "3634414328", FY)["balance"] == 80.5


# ---- central refresh, lists, counts ----------------------------------------------------------------------

def test_sync_from_central_refreshes_unposted_rows_only(loaded, tmp_path):
    pbnr.ensure_row(loaded, "0010743140", FY)
    pbnr.ensure_row(loaded, "3634414328", FY)
    pbnr.mark_received(loaded, "3634414328", FY, "02-05-2026")
    pbnr.post_interest(loaded, "3634414328", FY, "03-05-2026")
    rows = [list(r) for r in ACCOUNTS]
    rows[0][5], rows[0][7] = "NEWBO", "01-Feb-2025"       # BO and last txn date changed
    rows[1][5] = "NEWBO"
    hmv.import_index_file(loaded, make_master(tmp_path / "m2.xlsx", rows))
    pbnr.sync_from_central(loaded)
    a = pbnr.get_row(loaded, "0010743140", FY)
    assert (a["bo_name"], a["dlt"]) == ("NEWBO", "2025-02-01")
    assert pbnr.get_row(loaded, "3634414328", FY)["bo_name"] == "SAMPLEHALLI"   # posted: frozen


def test_sync_never_copies_a_non_sb_ssa_scheme(loaded, tmp_path):
    pbnr.ensure_row(loaded, "0010743140", FY)
    rows = [list(r) for r in ACCOUNTS]
    rows[0][6] = "RD"
    hmv.import_index_file(loaded, make_master(tmp_path / "m2.xlsx", rows))
    pbnr.sync_from_central(loaded)                         # must not violate the CHECK
    assert pbnr.get_row(loaded, "0010743140", FY)["scheme"] == "SBGEN"


def test_lists_and_counts(loaded):
    for acct in ("0010743140", "3634414328", "010058342027", "5829804651"):
        pbnr.ensure_row(loaded, acct, FY)
    pbnr.mark_called(loaded, "3634414328", FY, "01-04-2026")
    pbnr.mark_received(loaded, "010058342027", FY, "02-04-2026")
    pbnr.mark_received(loaded, "5829804651", FY, "02-04-2026")
    pbnr.post_interest(loaded, "5829804651", FY, "03-04-2026")
    c = pbnr.counts(loaded, FY)
    assert (c["all"], c["notcalled"], c["called"], c["notreceived"], c["received"],
            c["posted"], c["returned"]) == (4, 1, 1, 2, 1, 1, 0)
    assert [r["account_no"] for r in pbnr.list_rows(loaded, FY, "called")] == ["3634414328"]
    assert [r["name"] for r in pbnr.list_rows(loaded, FY, "received")] == ["KIRAN N"]
    assert {r["account_no"] for r in pbnr.list_rows(loaded, FY, "all", bo="testpura")} == {
        "0010743140", "010058342027", "5829804651"}
    assert [r["account_no"] for r in pbnr.list_rows(loaded, FY, "all", text="GOURI")] == ["3634414328"]
    assert pbnr.list_rows(loaded, "2024-25") == []
    assert pbnr.distinct_bos(loaded, FY) == ["SAMPLEHALLI", "TESTPURA"]
    assert pbnr.fy_choices(loaded)[0] == FY
    with pytest.raises(pbnr.PbnrError):
        pbnr.list_rows(loaded, FY, "nonsense")


def test_addint_survives_backup_restore(loaded, tmp_path):
    pbnr.mark_called(loaded, "0010743140", FY, "10-04-2026")
    assert loaded.execute("SELECT COUNT(*) FROM AddInt").fetchone()[0] == 1
    out = backup.backup_db(loaded, tmp_path)
    c2 = db.connect(tmp_path / "other.db")
    backup.restore_db(c2, out)
    assert pbnr.get_row(c2, "0010743140", FY)["pb_called_date"] == "2026-04-10"
    c2.close()


def test_pm_initial_is_remembered(con):
    assert pbnr.get_pm_initial(con) == ""
    pbnr.save_pm_initial(con, " UHN ")
    assert pbnr.get_pm_initial(con) == "UHN"


# ---- HTML reports ------------------------------------------------------------------------------------------

@pytest.fixture()
def populated(loaded):
    for acct in ("0010743140", "3634414328", "010058342027", "5829804651"):
        pbnr.ensure_row(loaded, acct, FY)
    pbnr.import_balances(loaded, "0010743140 1500.50\n3634414328 20\n", FY)
    pbnr.mark_called(loaded, "3634414328", FY, "01-04-2026")
    pbnr.mark_received(loaded, "010058342027", FY, "02-04-2026")
    pbnr.mark_received(loaded, "5829804651", FY, "15-07-2026")
    pbnr.post_interest(loaded, "5829804651", FY, "16-07-2026")
    pbnr.mark_returned(loaded, "5829804651", FY, "17-07-2026", "RL77", "UHN")
    return loaded


@pytest.mark.parametrize("kind,present,absent", [
    ("call_list", ["RADHA"], ["GOURI", "KIRAN N", "SOMA"]),
    ("not_received", ["RADHA", "GOURI"], ["KIRAN N", "SOMA"]),
    ("received", ["KIRAN N"], ["RADHA", "SOMA"]),
    ("returned", ["SOMA"], ["RADHA", "KIRAN N"]),
    ("statement_received", ["KIRAN N", "SOMA"], ["RADHA", "GOURI"]),
])
def test_reports_list_the_right_entries(populated, kind, present, absent):
    rows = pbnr_reports.rows_for(populated, kind, FY)
    out = pbnr_reports.build(populated, kind, FY, rows)
    text = ("\n".join(path.read_text(encoding="utf-8") for path in out)
            if isinstance(out, (list, tuple)) else out.read_text(encoding="utf-8"))
    assert "Department of Posts, India" in text
    assert f"FY {FY}" in text
    for name in present:
        assert name in text
    for name in absent:
        assert name not in text


def test_returned_report_marks_late_receipts(populated):
    text = pbnr_reports.build(populated, "statement_received", FY,
                              pbnr_reports.rows_for(populated, "statement_received", FY)
                              ).read_text(encoding="utf-8")
    assert "Late" in text          # SOMA was received on 15-07-2026, after 30 June


def test_reports_escape_html(loaded):
    loaded.execute("UPDATE hmv_index SET name = '<b>X</b>' WHERE account_number = '0010743140'")
    pbnr.ensure_row(loaded, "0010743140", FY)
    text = pbnr_reports.build(loaded, "call_list", FY,
                              pbnr_reports.rows_for(loaded, "call_list", FY)).read_text(encoding="utf-8")
    assert "<b>X</b>" not in text and "&lt;b&gt;X&lt;/b&gt;" in text


# ---- Finacle Balancing Report (made-up data in the real layout) -------------------------------------

REPORT = """28-11-2026 16:44:41     DEPARTMENT OF POST, Test S.O                                         Page 1
Report To:   SPM                            Balancing Report For 28-11-2026

------------------------------------------------------------------------------------------------------------------------------------------
                             Set Id                   : 57322601

                             GL Sub head Code Low     : 30001
28-11-2026 16:44:41     DEPARTMENT OF POST, Test S.O                                         Page 2
  Account Id     Description                     Acct Debit Amt       Acct Credit Amt         Gl Tot Dr bal       Gl Tot Cr bal
------------------------------------------------------------------------------------------------------------------------------------------

                             Scheme : LIABL

                             Ledger 0

573226010341     SB -GEN - WITH CHEQUE BOOK                         0                    0.00

                   Total for Scheme LIABL                           0                    0.00

                             Scheme : SBGEN

                             Ledger 0

0010743140       RADHA                                              0            1,50,000.50
3634414328       GOURI 2                                            0                   67.00

                   Total for Ledger 0                               0            1,50,067.50

                   Total for Scheme SBGEN                           0            1,50,067.50

                             Scheme : SBCHQ

5829804651       SOMA                                           25.00                    0.00

                   Total for Scheme SBCHQ                       25.00                    0.00

                             Scheme : RDIPN

010006236985     MEERA                                              0                  500.00
999999999999     NOBODY                                             0                  100.00

                   Total for Scheme RDIPN                           0                  600.00
Date :   28-11-2026                                                   Signature
"""


def test_report_is_recognised_and_parsed_with_schemes_and_debit_credit():
    assert pbnr.is_balancing_report(REPORT) and not pbnr.is_balancing_report("0010743140 100")
    entries, problems = pbnr.parse_balancing_report(REPORT)
    assert problems == []                                   # scheme totals reconcile
    got = {a: (b, s) for a, b, s in entries}
    assert got["0010743140"] == (150000.50, "SBGEN")
    assert got["3634414328"] == (67.0, "SBGEN")             # a digit in the name does not matter
    assert got["5829804651"] == (-25.0, "SBCHQ")            # debit balance = credit - debit
    assert got["010006236985"] == (500.0, "RDIPN")
    assert "57322601" not in got                            # "Set Id : 57322601" is not an account


def test_report_total_mismatch_is_reported():
    bad = REPORT.replace("Total for Scheme SBGEN                           0            1,50,067.50",
                         "Total for Scheme SBGEN                           0            1,50,000.00")
    _entries, problems = pbnr.parse_balancing_report(bad)
    assert any("SBGEN" in p and "report total" in p for p in problems)


def test_report_import_reads_only_sb_and_ssa_sections(loaded, tmp_path):
    f = tmp_path / "HBR.txt"
    f.write_bytes(REPORT.replace("\n", "\r\n").encode("cp1252"))
    res = pbnr.import_balances(loaded, f, FY, add_missing=True)
    assert res.report_format and res.found == 3 and res.other_scheme == 3    # GL head + 2 RD
    assert (res.added, res.not_in_central, res.not_allowed) == (3, [], [])   # RD never reaches central
    assert pbnr.get_row(loaded, "0010743140", FY)["balance"] == 150000.50
    assert pbnr.get_row(loaded, "5829804651", FY)["balance"] == -25.0
    assert pbnr.get_row(loaded, "010006236985", FY) is None
    assert res.problems == []


# ---- table FY, Interest Upload ("Consolidated"), the three-way join, Interest Posted -----------------------

TXN = ("{d} {d} {d} S{n}/1 {acct} INR Transfer {part} {amt} C Verified")


def txn(acct, d, amt, part="Consolidated Interest", n=1):
    return TXN.format(acct=acct, d=d, amt=amt, part=part, n=n)


def test_fy_table_has_account_number_and_every_year_2022_23_to_2029_30(con):
    cols = [r[1] for r in con.execute("PRAGMA table_info(FY)")]
    assert cols[0] == "account_number"
    assert cols[1:9] == ["fy_2022_23", "fy_2023_24", "fy_2024_25", "fy_2025_26",
                         "fy_2026_27", "fy_2027_28", "fy_2028_29", "fy_2029_30"]
    assert pbnr.FY_LIST[0] == "2022-23" and pbnr.FY_LIST[-1] == "2029-30" and len(pbnr.FY_LIST) == 8
    assert [(f["table"], f["from"], f["to"]) for f in con.execute("PRAGMA foreign_key_list(FY)")] == [
        ("hmv_index", "account_number", "account_number")]


@pytest.mark.parametrize("line,expected", [
    (txn("0010743140", "31-03-2023", "1,234.00"), (("0010743140", "2023-03-31", 1234.0), "")),
    ("Consolidated Int 31-Mar-2024 5829799201 2,240.50 10,000.00",
     (("5829799201", "2024-03-31", 2240.5), "")),                      # first amount after the remark
    ("31/03/2025 CONSOLIDATED INTEREST CREDIT 67.00", (None, "no account number on or above the row")),
    ("Consolidated 5829799201 100.00", (None, "no date on the row")),
    ("31-03-2025 Consolidated 5829799201", (None, "no amount on the row")),
    ("31-03-2025 5829799201 SB interest 10.00", (None, "")),           # no "Consolidated": not a row
])
def test_parse_interest_line(line, expected):
    assert pbnr.parse_interest_line(line) == expected


def test_account_heading_above_the_rows_is_used():
    text = ("Account Id : 3634414328   Name : GOURI\n"
            "31-03-2024  Consolidated Interest  67.00\n"
            "Account Id : 0010743140\n"
            "31-03-2024  CONSOLIDATED INT  12.50\n")
    entries, problems, rows = pbnr.parse_interest_text(text)
    assert rows == 2 and problems == []
    assert entries == [("3634414328", "2024-03-31", 67.0), ("0010743140", "2024-03-31", 12.5)]


def test_exact_repeat_rows_are_counted_once():
    text = txn("0010743140", "31-03-2023", "100.00") + "\n" + txn("10743140", "31-03-2023", "100.00") + "\n"
    entries, problems, rows = pbnr.parse_interest_text(text)
    assert rows == 2 and len(entries) == 1 and "appears again" in problems[0]


def test_interest_goes_into_the_financial_year_column_of_the_rows_date(loaded):
    text = "\n".join([
        txn("0010743140", "31-03-2023", "100.00"),      # last day of 2022-23
        txn("0010743140", "01-04-2023", "200.00"),      # first day of 2023-24
        txn("0010743140", "31-03-2025", "300.50"),      # 2024-25
        txn("0010743140", "31-03-2030", "400.00"),      # last day of 2029-30
        txn("0010743140", "01-04-2030", "500.00"),      # 2030-31: outside the table
        txn("0010743140", "31-03-2022", "600.00"),      # 2021-22: outside the table
        txn("3634414328", "31-03-2024", "67.00"),
        txn("3634414328", "30-09-2023", "3.00"),        # same FY 2023-24 as the 31-03-2024 row
        txn("0010743140", "31-03-2024", "50.00", part="BY CASH"),            # not Consolidated
        txn("010006236985", "31-03-2024", "9.00"),                           # RD
        txn("99999999", "31-03-2024", "9.00"),                               # not in central
    ])
    res = pbnr.import_interest(loaded, text)
    assert (res.rows, res.accounts, res.cells, res.out_of_range) == (10, 2, 5, 2)
    assert res.not_in_central == ["99999999"] and res.not_allowed == ["010006236985"]
    f = loaded.execute("SELECT * FROM FY WHERE account_number = '0010743140'").fetchone()
    assert (f["fy_2022_23"], f["fy_2023_24"], f["fy_2024_25"], f["fy_2029_30"]) == (100.0, 200.0, 300.5, 400.0)
    assert f["fy_2025_26"] is None and f["fy_2026_27"] is None
    g = loaded.execute("SELECT * FROM FY WHERE account_number = '3634414328'").fetchone()
    assert g["fy_2023_24"] == 70.0                         # 67.00 + 3.00 in the same year
    assert loaded.execute("SELECT COUNT(*) FROM FY").fetchone()[0] == 2


def test_interest_upload_twice_changes_nothing_and_leaves_other_columns_alone(loaded):
    first = txn("0010743140", "31-03-2023", "100.00") + "\n" + txn("0010743140", "31-03-2024", "110.00")
    pbnr.import_interest(loaded, first)
    pbnr.import_interest(loaded, first)
    f = loaded.execute("SELECT * FROM FY WHERE account_number = '0010743140'").fetchone()
    assert (f["fy_2022_23"], f["fy_2023_24"]) == (100.0, 110.0)          # not doubled
    pbnr.import_interest(loaded, txn("0010743140", "31-03-2024", "125.00"))
    f = loaded.execute("SELECT * FROM FY WHERE account_number = '0010743140'").fetchone()
    assert (f["fy_2022_23"], f["fy_2023_24"]) == (100.0, 125.0)          # 2023-24 replaced, 2022-23 kept


def test_interest_upload_needs_a_consolidated_row(loaded):
    with pytest.raises(pbnr.PbnrError, match="Consolidated"):
        pbnr.import_interest(loaded, "31-03-2024 0010743140 BY CASH 10.00\n")


def test_interest_upload_reads_a_file(loaded, tmp_path):
    f = tmp_path / "hfti.txt"
    f.write_bytes((txn("0010743140", "31-03-2023", "1,00,000.25") + "\r\n").encode("cp1252"))
    res = pbnr.import_interest(loaded, f)
    assert res.file_name == "hfti.txt" and res.cells == 1
    assert loaded.execute("SELECT fy_2022_23 FROM FY").fetchone()[0] == 100000.25


# ---- BalanceText + the inner join ----------------------------------------------------------------------

def test_balance_upload_fills_balancetext_with_sb_ssa_accounts_only(loaded, tmp_path):
    f = tmp_path / "HBR.txt"
    f.write_bytes(REPORT.replace("\n", "\r\n").encode("cp1252"))
    res = pbnr.import_balances(loaded, f, FY)                 # add_missing is off: BalanceText still filled
    rows = {r["account_number"]: r for r in loaded.execute("SELECT * FROM BalanceText")}
    assert set(rows) == {"0010743140", "3634414328", "5829804651"} and res.snapshot == 3
    assert rows["0010743140"]["balance"] == 150000.50 and rows["0010743140"]["scheme"] == "SBGEN"
    assert rows["0010743140"]["report_date"] == "2026-11-28" and rows["0010743140"]["source_file"] == "HBR.txt"
    assert loaded.execute("SELECT COUNT(*) FROM AddInt").fetchone()[0] == 0
    pbnr.import_balances(loaded, "0010743140 5\n", FY)         # a new upload replaces the whole table
    assert [r["account_number"] for r in loaded.execute("SELECT * FROM BalanceText")] == ["0010743140"]


@pytest.fixture()
def ready(loaded):
    pbnr.import_balances(loaded, "0010743140 1500.50\n3634414328 20\n010058342027 99.5\n", FY)
    pbnr.import_interest(loaded, "\n".join([txn("0010743140", "31-03-2023", "100.00"),
                                            txn("0010743140", "31-03-2025", "300.50"),
                                            txn("3634414328", "31-03-2025", "1.00")]))
    return loaded


def test_lookup_is_an_inner_join_and_names_what_is_missing(ready):
    look = pbnr.fy_lookup(ready, "10743140")                  # leading zeros do not matter
    j = look["joined"]
    assert (j["name"], j["scheme"], j["bo_name"], j["balance"]) == ("RADHA", "SBGEN", "TESTPURA", 1500.5)
    assert dict(pbnr.fy_amounts(j))["2022-23"] == 100.0 and dict(pbnr.fy_amounts(j))["2025-26"] is None
    assert [fy for fy, _ in pbnr.fy_amounts(j)] == list(pbnr.FY_LIST)
    kiran = pbnr.fy_lookup(ready, "010058342027")             # in central + balance, but not in FY
    assert kiran["joined"] is None and kiran["missing"] == ["the FY interest table (Tools > Interest Upload)"]
    soma = pbnr.fy_lookup(ready, "5829804651")                # in central only
    assert len(soma["missing"]) == 2 and "balance" in pbnr.missing_message("5829804651", soma)
    nobody = pbnr.fy_lookup(ready, "123456789")
    assert nobody["central"] is None and nobody["missing"] == ["the central master"]


def test_interest_posted_writes_todays_date_once(ready):
    row = pbnr.post_interest_today(ready, "0010743140", FY)
    assert row["int_added_date"] == "2026-11-28"                          # today (fixed by the fixture)
    assert row["balance"] == 1500.5 and row["scheme"] == "SBGEN" and row["bo_name"] == "TESTPURA"
    assert row["pb_received_date"] is None                                # no PB received step needed
    with pytest.raises(pbnr.PbnrError, match="second time"):
        pbnr.post_interest_today(ready, "0010743140", FY)
    assert pbnr.get_row(ready, "0010743140", FY)["int_added_date"] == "2026-11-28"


def test_interest_posted_refuses_an_account_missing_from_a_table(ready):
    with pytest.raises(pbnr.PbnrError, match="not in the FY interest table"):
        pbnr.post_interest_today(ready, "010058342027", FY)
    with pytest.raises(pbnr.PbnrError, match="not in the central master"):
        pbnr.post_interest_today(ready, "123456789", FY)
    assert ready.execute("SELECT COUNT(*) FROM AddInt").fetchone()[0] == 0


def test_interest_posted_keeps_an_existing_balance_and_fills_a_missing_one(ready):
    pbnr.ensure_row(ready, "3634414328", FY)                  # entry exists without a balance
    assert pbnr.post_interest_today(ready, "3634414328", FY)["balance"] == 20.0


# ---- report buttons: PBNR Ledger, Interest Added, Returned on a date, Report to SDH -----------------------

@pytest.fixture()
def book(loaded):
    """TESTPURA: RADHA (not called), KIRAN N (received only), SOMA (returned 17-07, RL77);
    SAMPLEHALLI: GOURI (called, not received); DEMOGERE: LATHA (not called)."""
    extra = [("5829799298", "LATHA", "000", "addr", "Active", "DEMOGERE", "SBGEN", "")]
    rows = [list(r) for r in ACCOUNTS] + [list(r) for r in extra]
    hmv.import_index_file(loaded, make_master(Path(tempfile.mkdtemp()) / "m.xlsx", rows))
    for acct in ("0010743140", "3634414328", "010058342027", "5829804651", "5829799298"):
        pbnr.ensure_row(loaded, acct, FY)
    pbnr.import_balances(loaded, "0010743140 1500.50\n3634414328 20\n010058342027 900\n"
                                 "5829804651 250\n5829799298 40\n", FY)
    pbnr.import_interest(loaded, "\n".join([txn("0010743140", "31-03-2026", "55.25"),
                                            txn("5829804651", "31-03-2026", "9.00"),
                                            txn("0010743140", "31-03-2025", "40.00")]))
    pbnr.mark_called(loaded, "3634414328", FY, "01-04-2026")
    pbnr.mark_received(loaded, "010058342027", FY, "02-04-2026")
    pbnr.mark_received(loaded, "5829804651", FY, "15-07-2026")
    pbnr.post_interest(loaded, "5829804651", FY, "16-07-2026")
    pbnr.mark_returned(loaded, "5829804651", FY, "17-07-2026", "RL77", "UHN")
    pbnr.mark_received(loaded, "0010743140", FY, "10-05-2026")
    pbnr.post_interest(loaded, "0010743140", FY, "11-05-2026")
    pbnr.mark_returned(loaded, "0010743140", FY, "12-05-2026", "RL12", "UHN")
    return loaded


def html_of(con, kind, **kw):
    rows = pbnr_reports.rows_for(con, kind, FY, **{k: v for k, v in kw.items() if k in ("bo", "on_date")})
    out = pbnr_reports.build(con, kind, FY, rows, **kw)
    if isinstance(out, (list, tuple)):
        return "\\n".join(path.read_text(encoding="utf-8") for path in out)
    return out.read_text(encoding="utf-8")


def test_rows_carry_the_interest_of_the_year_from_table_fy(book):
    by = {r["name"]: r for r in pbnr.list_rows(book, FY)}
    assert by["RADHA"]["fy_interest"] == 55.25 and by["SOMA"]["fy_interest"] == 9.0
    assert by["GOURI"]["fy_interest"] is None                 # nothing uploaded for her
    assert [r["fy_interest"] for r in pbnr.list_rows(book, "2024-25")] == []   # no 2024-25 entries
    assert pbnr.list_rows(book, "2030-31") == []              # a year outside table FY lists fine


def test_ledger_lists_every_entry_bo_wise_with_interest_and_totals(book):
    text = html_of(book, "ledger")
    for name in ("RADHA", "GOURI", "KIRAN N", "SOMA", "LATHA"):
        assert name in text
    for bo in ("TESTPURA", "SAMPLEHALLI", "DEMOGERE"):
        assert f"BO: {bo} -" in text
    assert "PBNR Ledger" in text and "Interest" in text
    assert "55.25" in text and "64.25" in text                # RADHA + SOMA = grand total interest
    assert "Total - 5 passbook(s)" in text and "2,710.50" in text   # total balance


def test_interest_added_accounts_lists_only_posted_entries(book):
    text = html_of(book, "interest_added")
    assert "RADHA" in text and "SOMA" in text               # posted (and later returned)
    for name in ("GOURI", "KIRAN N", "LATHA"):
        assert name not in text
    assert "11-05-2026" in text and "16-07-2026" in text and "Total - 2 passbook(s)" in text


def test_returned_list_for_one_date_only(book):
    one = html_of(book, "returned", on_date="2026-05-12")
    assert "RADHA" in one and "SOMA" not in one
    assert "returned on 12-05-2026" in one and "Total - 1 passbook(s)" in one
    allret = html_of(book, "returned")
    assert "RADHA" in allret and "SOMA" in allret and "returned on" not in allret
    assert pbnr_reports.rows_for(book, "returned", FY, on_date="2026-01-01") == []
    assert pbnr.list_rows(book, FY, "returned", returned_on="2026-07-17")[0]["name"] == "SOMA"


def test_returned_report_for_a_date_gets_its_own_file(book):
    a = pbnr_reports.build(book, "returned", FY, pbnr_reports.rows_for(book, "returned", FY, on_date="2026-05-12"),
                           on_date="2026-05-12")
    b = pbnr_reports.build(book, "returned", FY, pbnr_reports.rows_for(book, "returned", FY), on_date=None)
    assert a != b and a and all("2026-05-12" in path.name for path in a)
    assert len(a) == 1 and len(b) == 1


def test_sdh_report_lists_only_unreceived_passbooks_bo_wise(book):
    hmv.save_settings(book, "Testpura S.O", "57322601", "573226", "Hassan Sub Division")
    text = html_of(book, "sdh")
    assert "The Sub Divisional Head" in text and "Hassan Sub Division" in text
    assert "not been received" in text and f"FY {FY}" in text
    for name in ("GOURI", "LATHA"):                          # not received
        assert name in text
    for name in ("RADHA", "KIRAN N", "SOMA"):                # received (and posted / returned)
        assert name not in text
    # summary: one line per BO with the number not received, then a page per BO
    assert "SAMPLEHALLI" in text and "DEMOGERE" in text and "TESTPURA" not in text
    assert text.count('class="bo-block"') == 2
    assert "Total - 2 BO(s)" in text
    assert "<th>SBA</th>" in text and "<th>SSA</th>" in text
    assert "Of which called -" not in text
    assert "PBs not received" in text and "Balance" not in text
    assert "before 15th July" in text and "special visit" in text
    assert "01-04-2026" in text                              # GOURI was called


def test_sdh_report_with_nothing_pending_still_builds(loaded):
    text = pbnr_reports.build(loaded, "sdh", FY, []).read_text(encoding="utf-8")
    assert "No passbook is pending" in text and "Sub Divisional Head" in text


def test_every_report_kind_builds(book):
    for kind in pbnr_reports.REPORTS:
        assert html_of(book, kind)


def test_topic80_register_uses_prescribed_five_year_date_and_initial_columns(loaded, tmp_path, monkeypatch):
    from app import paths
    monkeypatch.setattr(paths, "reports_dir", lambda: tmp_path)
    pbnr.ensure_row(loaded, "0010743140", FY)
    pbnr.mark_received(loaded, "0010743140", FY, "12-05-2026")
    out = pbnr_reports.build(loaded, "topic80_register", FY, [])
    text = out.read_text(encoding="utf-8")
    assert "Date of receipt of passbook" in text
    assert "Initials of Ledger / Counter Assistant / APM / SPM" in text
    assert "2021-22" in text and "2025-26" in text
    assert "0010743140" in text and "12-05-2026" in text
    assert "20 July" in text


def test_topic80_bpm_account_list_excludes_non_sb_ssa_and_has_certification(loaded, tmp_path, monkeypatch):
    from app import paths
    monkeypatch.setattr(paths, "reports_dir", lambda: tmp_path)
    out = pbnr_reports.build(loaded, "bpm_account_list", FY, [])
    text = out.read_text(encoding="utf-8")
    assert "Savings Account Number" in text
    assert "Signature of GDS BPM" in text
    assert "Signature of PM / SPM" in text
    assert "0010743140" in text and "010006236985" not in text


def test_topic79_register_separates_sb_and_ssa_lists(loaded, tmp_path, monkeypatch):
    from app import paths
    monkeypatch.setattr(paths, "reports_dir", lambda: tmp_path)
    pbnr.ensure_row(loaded, "0010743140", FY)
    pbnr.ensure_row(loaded, "010058342027", FY)
    pbnr.mark_received(loaded, "0010743140", FY, "12-05-2026")
    pbnr.mark_returned(loaded, "0010743140", FY, "15-05-2026")
    out = pbnr_reports.build(loaded, "topic79_register", FY, [])
    text = out.read_text(encoding="utf-8")
    assert "TESTPURA - SB" in text and "TESTPURA - SSA" in text
    assert "Date passbook sent to Account Office" in text
    assert "Date received back from Account Office" in text
    assert "15-05-2026" in text


def test_returned_passbook_reports_are_saved_separately_for_each_bo(book):
    # Add a returned passbook at a second BO; output must be one HTML file per BO.
    pbnr.mark_received(book, "5829799298", FY, "20-05-2026")
    pbnr.post_interest(book, "5829799298", FY, "21-05-2026")
    pbnr.mark_returned(book, "5829799298", FY, "22-05-2026", "RL99", "UHN")
    rows = pbnr_reports.rows_for(book, "returned", FY)
    files = pbnr_reports.build(book, "returned", FY, rows)
    assert len(files) == 2
    contents = [f.read_text(encoding="utf-8") for f in files]
    assert any("RADHA" in text and "SOMA" in text and "LATHA" not in text for text in contents)
    assert any("LATHA" in text and "RADHA" not in text and "SOMA" not in text for text in contents)


def test_null_bo_name_is_excluded_from_pbnr(loaded):
    loaded.execute("UPDATE hmv_index SET bo_name = NULL WHERE account_number = '0010743140'")
    loaded.commit()
    with pytest.raises(pbnr.PbnrError, match="no BO name"):
        pbnr.ensure_row(loaded, "0010743140", FY)
    assert pbnr.list_rows(loaded, FY) == []


def test_returned_report_has_no_rl_number_or_pm_initial_columns(book):
    text = html_of(book, "returned")
    assert "RL No." not in text and "Initial of PM" not in text
    assert "RL12" not in text and "RL77" not in text


def test_fetch_lookup_returns_balance_even_when_account_not_in_fy_table(ready):
    kiran = pbnr.fy_lookup(ready, "010058342027")       # in central + balance, not in FY
    assert kiran["joined"] is None and kiran["balance_row"] is not None
    assert kiran["balance_row"]["balance"] == 99.5
    nobody = pbnr.fy_lookup(ready, "123456789")
    assert nobody["balance_row"] is None


def test_pb_called_date_update_is_open_only_1_to_14_july_after_the_fy(book, monkeypatch):
    assert pbnr.called_update_opens(FY) == "2026-07-01"
    assert pbnr.called_update_closes(FY) == "2026-07-14"
    for day, expected in ((date(2026, 6, 30), False), (date(2026, 7, 1), True),
                          (date(2026, 7, 14), True), (date(2026, 7, 15), False),
                          (date(2027, 7, 5), False)):
        monkeypatch.setattr(pbnr, "today", lambda d=day: d)
        assert pbnr.called_update_open(FY) is expected
    monkeypatch.setattr(pbnr, "today", lambda: date(2026, 7, 15))
    with pytest.raises(pbnr.PbnrError):
        pbnr.update_called_for_ledger(book, FY)
    monkeypatch.setattr(pbnr, "today", lambda: date(2026, 7, 14))
    n = pbnr.update_called_for_ledger(book, FY)         # RADHA/SOMA/KIRAN received, GOURI called
    assert n == 1                                       # only LATHA was neither called nor received
    assert pbnr.get_row(book, "5829799298", FY)["pb_called_date"] == "2026-07-14"
    assert pbnr.update_called_for_ledger(book, FY) == 0


def test_delete_fy_table_data_keeps_a_restorable_backup(ready, tmp_path):
    assert pbnr.fy_table_count(ready) == 2
    n, saved = pbnr.delete_fy_table_data(ready, tmp_path / "bk")
    assert n == 2 and saved.exists() and pbnr.fy_table_count(ready) == 0
    assert ready.execute("SELECT COUNT(*) FROM hmv_index").fetchone()[0] > 0   # other data untouched
    backup.restore_db(ready, saved)
    assert pbnr.fy_table_count(ready) == 2


def test_reset_all_except_fy_needs_the_passcode_and_keeps_fy(book, tmp_path):
    fy_rows = pbnr.fy_table_count(book)
    assert fy_rows > 0
    with pytest.raises(pbnr.PbnrError):
        pbnr.reset_all_except_fy(book, "wrong", tmp_path / "bk")
    assert book.execute("SELECT COUNT(*) FROM AddInt").fetchone()[0] > 0       # nothing deleted
    removed, saved = pbnr.reset_all_except_fy(book, "29022004", tmp_path / "bk")
    assert saved.exists() and removed["AddInt"] > 0 and "FY" not in removed
    for table in ("AddInt", "BalanceText", "hmv_index"):
        assert book.execute(f"SELECT COUNT(*) FROM {table}").fetchone()[0] == 0
    assert pbnr.fy_table_count(book) == fy_rows                                # FY table kept
    backup.restore_db(book, saved)                                             # fully restorable
    assert book.execute("SELECT COUNT(*) FROM AddInt").fetchone()[0] > 0
