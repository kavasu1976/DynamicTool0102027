"""Half Margin Memo Generator tests. All names / accounts here are made up; the
transaction text is the sample Financial Transactions Inquiry."""
import os
import sys
import tempfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
os.environ.setdefault("SILENT_SB_DATA_DIR", tempfile.mkdtemp(prefix="kavasu_test_"))

from app import backup, db, hmv, hmv_reports  # noqa: E402

SAMPLE = Path(__file__).with_name("sample_hmv_transactions.txt")

ACCOUNTS = [   # account, name, cif, address, BO, status
    ("0010743140", "RADHA", "000847438", "1 MAIN ROAD,TESTPURA,HASSAN,KARNATAKA,573220", "TESTPURA", "Active"),
    ("3634414328", "GOURI", "446449521", "2 TEMPLE ST,SAMPLEHALLI,HASSAN,KARNATAKA,573226", "SAMPLEHALLI", "Active"),
    ("010058342027", "KIRAN N", "479866399", "3 CROSS,TESTPURA,HASSAN,KARNATAKA,573220", "TESTPURA", "Active"),
    ("010006236985", "MEERA", "405301771", "4 LANE,DEMOGERE,HASSAN,KARNATAKA,573226", "DEMOGERE", "Dormant"),
    ("5829804651", "SOMA", "405300446", "5 ROAD,TESTPURA,HASSAN,KARNATAKA,573128", "TESTPURA", "Active"),
]
BO_LIST = ("BO21303237004, Testpura B.O\nBO21303237002, Samplehalli B.O\n"
           "BO21303237003, Demogere B.O")


@pytest.fixture()
def con(tmp_path):
    c = db.connect(tmp_path / "t.db")
    yield c
    c.close()


def make_index(path, rows=ACCOUNTS):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(["Silent Account Report"])
    ws.append(["Account Number", "Name", "CIF ID", "Address", "Status", "BO Name"])
    for acct, name, cif, addr, bo, status in rows:
        ws.append([acct, name, cif, addr, status, bo])
    wb.save(path)
    return path


def ready(con, tmp_path):
    hmv.save_settings(con, "Testpura S.O", "", "573226", "Hassan Sub Division")
    hmv.save_branches_text(con, BO_LIST)
    hmv.import_index_file(con, make_index(tmp_path / "idx.xlsx"))


# ---- parsing --------------------------------------------------------------------

def test_parse_all_six_sample_lines():
    lines = [hmv.parse_line(l, n) for n, l in enumerate(SAMPLE.read_text().splitlines(), 1)]
    rows = [l for l in lines if l]
    assert len(rows) == 6
    first = rows[0]
    assert (first.txn_date, first.txn_id, first.txn_short) == ("2026-09-05", "S51502626/1", "S51502626")
    assert first.account_no == "0010743140" and first.amount == 15000.0
    assert first.bo_code == "BO21303237004" and first.dr_cr == "D"
    assert first.seq == "05-09-2026 0010743140 S51502626/1"


def test_particulars_with_a_space_is_one_field():
    row = [hmv.parse_line(l) for l in SAMPLE.read_text().splitlines() if "CASH_P" in l][0]
    assert row.particulars == "SDP_BO21303237004_50588196_BY CASH_P"
    assert row.amount == 50000.0 and row.bo_code == "BO21303237004"


def test_tab_separated_and_master_account_column():
    line = "05-09-2026\t05-09-2026\t05-09-2026\tS1/1\t0010743140\t\tINR\tTransfer\tSDP_BO21303237004_1_BY_CASH\t15,000.00\tD\tVerified"
    p = hmv.parse_line(line)
    assert p and p.account_no == "0010743140" and p.ccy == "INR" and p.amount == 15000.0
    with_master = line.replace("\t\t", "\t9999999999\t")
    assert hmv.parse_line(with_master).ccy == "INR"


def test_headings_and_blank_lines_are_not_transactions():
    assert hmv.parse_line("Financial Transactions Inquiry") is None
    assert hmv.parse_line("") is None
    assert hmv.parse_line("Transaction Date Value Date General Ledger Date Transaction ID A/c. ID") is None


def test_header_gives_sol_id_and_date():
    day, user, sol = hmv.parse_header(SAMPLE.read_text())
    assert (day, user, sol) == ("2026-09-12", "10063459", "57322601")


# ---- import into the separate table ----------------------------------------------

def test_import_text_fills_its_own_table(con):
    res = hmv.import_text_file(con, SAMPLE)
    assert (res.added, res.duplicates) == (6, 0)
    assert con.execute("SELECT COUNT(*) FROM hmv_import_text").fetchone()[0] == 6
    assert hmv.get_settings(con)["so_lid"] == "57322601"                         # read from the header
    assert con.execute("SELECT COUNT(*) FROM hmv_import_batch").fetchone()[0] == 1


def test_import_same_text_twice_marks_duplicates(con):
    hmv.import_text_file(con, SAMPLE)
    res = hmv.import_text_file(con, SAMPLE)
    assert (res.added, res.duplicates) == (0, 6)


def test_text_without_transactions_is_refused(con):
    with pytest.raises(ValueError):
        hmv.import_text(con, "nothing useful here")


def test_saved_sol_id_is_not_overwritten(con):
    hmv.save_settings(con, "X S.O", "11111111", "", "")
    hmv.import_text_file(con, SAMPLE)
    assert hmv.get_settings(con)["so_lid"] == "11111111"


# ---- account list from Excel -------------------------------------------------------

def test_index_import_keeps_active_accounts(con, tmp_path):
    res = hmv.import_index_file(con, make_index(tmp_path / "i.xlsx"))
    assert (res.added, res.updated) == (5, 0)
    assert con.execute("SELECT COUNT(*) FROM hmv_index WHERE status='Active'").fetchone()[0] == 4
    res2 = hmv.import_index_file(con, tmp_path / "i.xlsx")
    assert (res2.added, res2.updated) == (0, 5)


def test_index_lookup_ignores_leading_zeros(con, tmp_path):
    hmv.import_index_file(con, make_index(tmp_path / "i.xlsx"))
    assert hmv.find_index(con, "10743140")["name"] == "RADHA"
    assert hmv.find_index(con, "0010743140")["name"] == "RADHA"
    assert hmv.find_index(con, "999999999") is None


def test_index_file_without_headings_is_refused(con, tmp_path):
    from openpyxl import Workbook
    wb = Workbook()
    wb.active.append(["hello", "world"])
    wb.save(tmp_path / "bad.xlsx")
    with pytest.raises(ValueError):
        hmv.import_index_file(con, tmp_path / "bad.xlsx")


# ---- ledger and register -------------------------------------------------------------

def test_generate_register(con, tmp_path):
    ready(con, tmp_path)
    hmv.import_text_file(con, SAMPLE)
    res = hmv.process_imported(con)
    assert res.new_in_register == 6 and res.no_index == 0 and res.unknown_bo == []
    rows = hmv.register_rows(con)
    assert [r["ser"] for r in rows] == [1, 2, 3, 4, 5, 6]
    # numbered in transaction date, then transaction id order
    assert [r["txn_id"] for r in rows] == ["S51502626", "S53408414", "S54857723",
                                           "S56835577", "S58105047", "S58177968"]
    r0 = rows[0]
    assert r0["bo_name"] == "Testpura B.O" and r0["name"] == "RADHA"
    assert r0["so_name"] == "Testpura S.O" and r0["to_whom"] == "Hassan Sub Division"
    assert r0["so_lid"] == "57322601" and r0["amount"] == 15000
    assert con.execute("SELECT COUNT(*) FROM hmv_ledger").fetchone()[0] == 6
    assert hmv.text_counts(con)["REGISTER"] == 6


def test_serial_numbers_restart_on_first_april(con, tmp_path):
    ready(con, tmp_path)
    hmv.import_text_file(con, SAMPLE)
    hmv.process_imported(con, today="2027-03-31 23:55:00")
    old_rows = hmv.register_rows(con)
    assert [r["fy_serial"] for r in old_rows] == [1, 2, 3, 4, 5, 6]
    assert {r["financial_year"] for r in old_rows} == {"2026-27"}

    # A new transaction generated on 1 April belongs to the new financial year.
    con.execute(
        "INSERT INTO hmv_ledger(today, txn_date, txn_id, account_no, name, cif, address, "
        "index_bo, seq, bo_code, amount) VALUES (?,?,?,?,?,?,?,?,?,?,?)",
        ("2027-04-01 08:00:00", "2027-04-01", "NEWAPRIL1", "0010743140", "RADHA", "1",
         "Test address", "Testpura B.O", "new-april-seq", "BO21303237004", 1000),
    )
    hmv.process_imported(con, today="2027-04-01 08:00:00")
    newest = hmv.register_rows(con)[-1]
    assert newest["financial_year"] == "2027-28"
    assert newest["fy_serial"] == 1
    assert hmv.next_ser(con, "2027-04-01") == 2


def test_generate_twice_adds_nothing(con, tmp_path):
    ready(con, tmp_path)
    hmv.import_text_file(con, SAMPLE)
    hmv.process_imported(con)
    assert hmv.process_imported(con).new_in_register == 0
    assert hmv.import_text_file(con, SAMPLE).duplicates == 6


def test_unmatched_accounts_wait_and_are_picked_up_later(con, tmp_path):
    hmv.save_settings(con, "Testpura S.O", "", "", "Hassan Sub Division")
    hmv.save_branches_text(con, BO_LIST)
    hmv.import_index_file(con, make_index(tmp_path / "i.xlsx", ACCOUNTS[:3]))
    hmv.import_text_file(con, SAMPLE)
    res = hmv.process_imported(con)
    assert (res.new_in_register, res.no_index) == (4, 2)
    assert hmv.text_counts(con)["NO_INDEX"] == 2
    hmv.import_index_file(con, make_index(tmp_path / "i2.xlsx", ACCOUNTS))
    res = hmv.process_imported(con)
    assert res.new_in_register == 2 and res.no_index == 0
    assert [r["ser"] for r in hmv.register_rows(con)] == [1, 2, 3, 4, 5, 6]


def test_credit_entries_are_not_withdrawals(con, tmp_path):
    ready(con, tmp_path)
    text = SAMPLE.read_text().replace("20,000.00 D", "20,000.00 C", 1)
    hmv.import_text(con, text)
    res = hmv.process_imported(con)
    assert res.credits_skipped == 1 and res.new_in_register == 5


def test_unknown_bo_code_falls_back_to_account_list_bo(con, tmp_path):
    ready(con, tmp_path)
    hmv.save_branches_text(con, "BO21303237002, Samplehalli B.O")
    hmv.import_text_file(con, SAMPLE)
    res = hmv.process_imported(con)
    assert res.unknown_bo == ["BO21303237003", "BO21303237004"]
    assert hmv.register_rows(con)[0]["bo_name"] == "TESTPURA"


def test_branch_list_text_format(con):
    with pytest.raises(ValueError):
        hmv.save_branches_text(con, "BO1 Testpura")
    assert hmv.save_branches_text(con, BO_LIST) == 3
    assert "BO21303237004, Testpura B.O" in hmv.branches_text(con)


# ---- memo wording -----------------------------------------------------------------------

def test_memo_text_matches_the_access_report(con, tmp_path):
    ready(con, tmp_path)
    hmv.import_text_file(con, SAMPLE)
    hmv.process_imported(con)
    text = hmv.memo_text(hmv.register_rows(con)[0], hmv.get_phrases(con))
    assert text == (
        "A withdrawal Activity for Rs. 15000 has been effected in Savings Account No 0010743140 "
        "vide TransID S51502626 Standing at Testpura B.O in account with Testpura S.O on 05-09-2026. "
        "Kindly verify the genuineness of the withdrawal by contacting the depositor and intimate "
        "result within 10/30 Days. The Name and address of the depositor is : RADHA "
        "1 MAIN ROAD,TESTPURA,HASSAN,KARNATAKA,573220")


def test_phrases_can_be_changed_and_restored(con):
    hmv.save_phrases(con, {"G": "Please verify."})
    assert hmv.get_phrases(con)["G"] == "Please verify."
    hmv.reset_phrases(con)
    assert hmv.get_phrases(con)["G"].startswith("Kindly verify")


def test_fmt_amount():
    assert hmv.fmt_amount(15000.0) == "15000" and hmv.fmt_amount(15000.5) == "15000.50"
    assert hmv.fmt_amount(None) == ""


# ---- RL number, reminders, replies ------------------------------------------------------

def test_rl_number_reminder_and_reply_flow(con, tmp_path):
    ready(con, tmp_path)
    hmv.import_text_file(con, SAMPLE)
    hmv.process_imported(con)
    assert len(hmv.register_rows(con, "pending")) == 6
    with pytest.raises(ValueError):
        hmv.set_rl_number(con, " ")
    assert hmv.set_rl_number(con, "EK123456789IN", sers=[1, 2]) == 2
    assert hmv.set_rl_number(con, "EK999999999IN") == 4          # only memos without a number
    assert hmv.register_rows(con)[0]["remarks"] == "EK123456789IN"
    assert len(hmv.register_rows(con, "pending")) == 0

    # reminders: sent, no reply yet, up to Ser 3
    assert hmv.issue_reminders(con, 3, "2026-10-01") == 3
    assert hmv.issue_reminders(con, 3, "2026-10-02") == 0        # never reminded twice

    # replies up to a transaction date (inclusive)
    assert hmv.mark_returned(con, "2026-09-08", "2026-10-05") == 3
    assert len(hmv.register_rows(con, "awaiting")) == 3
    hmv.record_reply(con, 4, "2026-10-06", "Satisfactory", "PM")
    row = [r for r in hmv.register_rows(con) if r["ser"] == 4][0]
    assert (row["receipt_date"], row["result"]) == ("2026-10-06", "Satisfactory")
    assert len(hmv.register_rows(con, "replied")) == 4


def test_unsent_memos_get_no_reminder_or_reply_stamp(con, tmp_path):
    ready(con, tmp_path)
    hmv.import_text_file(con, SAMPLE)
    hmv.process_imported(con)
    assert hmv.issue_reminders(con, 99) == 0
    assert hmv.mark_returned(con, "2026-12-31") == 0


def test_register_filter_and_search(con, tmp_path):
    ready(con, tmp_path)
    hmv.import_text_file(con, SAMPLE)
    hmv.process_imported(con)
    assert len(hmv.register_rows(con, "all", "GOURI")) == 2
    assert len(hmv.register_rows(con, "all", "S58177968")) == 1


def test_clear_register_allows_reimport(con, tmp_path):
    ready(con, tmp_path)
    hmv.import_text_file(con, SAMPLE)
    hmv.process_imported(con)
    assert hmv.clear_register(con) == 6
    assert hmv.register_rows(con) == []
    res = hmv.import_text_file(con, SAMPLE)
    assert res.added == 6 and res.duplicates == 0
    hmv.process_imported(con)
    assert [r["ser"] for r in hmv.register_rows(con)] == [1, 2, 3, 4, 5, 6]


# ---- reports ---------------------------------------------------------------------------------

def test_memo_report_html(con, tmp_path):
    ready(con, tmp_path)
    hmv.import_text_file(con, SAMPLE)
    hmv.process_imported(con)
    hmv.set_rl_number(con, "EK1IN", sers=[6])
    out = hmv_reports.memos_html(con)
    html = out.read_text(encoding="utf-8")
    assert out.suffix == ".html" and out.parent.name == "KAVASU Reports"
    assert html.count('class="memo"') == 5                        # the one with an RL number is left out
    assert "Hassan Sub Division" in html and "S51502626" in html and "S58177968" not in html
    assert "Satisfactory / Not Satisfactory" in html
    assert "Department of Posts" in html
    assert "border-right: 2px solid #B3261E" in html
    assert 'alt="India Post"' in html and 'alt="KAVASU"' not in html
    assert 'class="variable"' in html
    assert "Savings Account No" in html and "vide TransID" in html
    assert "Signature of PostMaster" in html
    assert "Signature of Inspector of Posts" in html
    assert "The Inspector of Posts" in html and "The SPM" in html
    assert "within 10 days" in html and "within 30 days" in html
    assert "Soft Designed By : Umesha H N LSGPA Hassan Division Karnataka 573201" in html


def test_register_and_awaiting_reports(con, tmp_path):
    ready(con, tmp_path)
    hmv.import_text_file(con, SAMPLE)
    hmv.process_imported(con)
    html = hmv_reports.register_html(con).read_text(encoding="utf-8")
    assert "Total - 6 entries" in html and "133500" in html
    hmv.set_rl_number(con, "EK1IN", sers=[1])
    html = hmv_reports.awaiting_reply_html(con).read_text(encoding="utf-8")
    assert "Total - 1 entries" in html


def test_empty_memo_report_says_so(con, tmp_path):
    ready(con, tmp_path)
    assert "No memos are waiting" in hmv_reports.memos_html(con).read_text(encoding="utf-8")


# ---- the database itself --------------------------------------------------------------------------

def test_backup_and_restore_carry_the_hmv_tables(con, tmp_path):
    ready(con, tmp_path)
    hmv.import_text_file(con, SAMPLE)
    hmv.process_imported(con)
    out = backup.backup_db(con, dest_dir=tmp_path)
    hmv.clear_register(con)
    backup.restore_db(con, out)
    assert len(hmv.register_rows(con)) == 6


def test_legacy_register_is_upgraded_with_financial_year_serials(tmp_path):
    import sqlite3
    path = tmp_path / "legacy-hmv.db"
    raw = sqlite3.connect(path)
    raw.execute("CREATE TABLE hmv_register (ser INTEGER PRIMARY KEY AUTOINCREMENT, "
                "today_date TEXT, txn_date TEXT, txn_id TEXT, account_no TEXT, "
                "bo_name TEXT DEFAULT '', amount REAL, to_whom TEXT DEFAULT '', "
                "signature_pm TEXT DEFAULT '', receipt_date TEXT, result TEXT DEFAULT '', "
                "initial_pm TEXT DEFAULT '', reminder_date TEXT, remarks TEXT DEFAULT '', "
                "name TEXT DEFAULT '', address TEXT DEFAULT '', so_name TEXT DEFAULT '', "
                "so_lid TEXT DEFAULT '', seq TEXT UNIQUE)")
    raw.execute("INSERT INTO hmv_register(ser,today_date,txn_date,txn_id,account_no,seq) "
                "VALUES (1,'2026-03-31 09:00:00','2026-03-30','OLD1','123','legacy-1')")
    raw.commit()
    raw.close()
    upgraded = db.connect(path)
    row = upgraded.execute("SELECT financial_year, fy_serial FROM hmv_register WHERE ser=1").fetchone()
    assert (row["financial_year"], row["fy_serial"]) == ("2025-26", 1)
    upgraded.close()


def test_legacy_duplicate_fy_serials_are_made_unique(tmp_path):
    import sqlite3
    path = tmp_path / "duplicate-legacy-hmv.db"
    raw = sqlite3.connect(path)
    raw.execute("CREATE TABLE hmv_register (ser INTEGER PRIMARY KEY AUTOINCREMENT, "
                "today_date TEXT, txn_date TEXT, txn_id TEXT, account_no TEXT, "
                "bo_name TEXT DEFAULT '', amount REAL, to_whom TEXT DEFAULT '', "
                "signature_pm TEXT DEFAULT '', receipt_date TEXT, result TEXT DEFAULT '', "
                "initial_pm TEXT DEFAULT '', reminder_date TEXT, remarks TEXT DEFAULT '', "
                "name TEXT DEFAULT '', address TEXT DEFAULT '', so_name TEXT DEFAULT '', "
                "so_lid TEXT DEFAULT '', seq TEXT UNIQUE)")
    for i in range(1, 4):
        raw.execute("INSERT INTO hmv_register(ser,today_date,txn_date,txn_id,account_no,seq) "
                    "VALUES (?,?,?,?,?,?)",
                    (i, '2026-05-01', '2026-05-01', f'T{i}', str(i), f'seq-{i}'))
    raw.commit()
    raw.close()
    upgraded = db.connect(path)
    serials = [r[0] for r in upgraded.execute(
        "SELECT fy_serial FROM hmv_register WHERE financial_year='2026-27' ORDER BY ser")]
    assert serials == [1, 2, 3]
    assert upgraded.execute(
        "SELECT COUNT(*) FROM (SELECT financial_year, fy_serial FROM hmv_register "
        "GROUP BY financial_year, fy_serial HAVING COUNT(*) > 1)").fetchone()[0] == 0
    upgraded.close()


def test_existing_duplicate_fy_serials_are_repaired(tmp_path):
    import sqlite3
    path = tmp_path / "duplicate-number-hmv.db"
    raw = sqlite3.connect(path)
    raw.execute("CREATE TABLE hmv_register (ser INTEGER PRIMARY KEY AUTOINCREMENT, "
                "financial_year TEXT DEFAULT '', fy_serial INTEGER, today_date TEXT, "
                "txn_date TEXT, txn_id TEXT, account_no TEXT, bo_name TEXT DEFAULT '', "
                "amount REAL, to_whom TEXT DEFAULT '', signature_pm TEXT DEFAULT '', "
                "receipt_date TEXT, result TEXT DEFAULT '', initial_pm TEXT DEFAULT '', "
                "reminder_date TEXT, remarks TEXT DEFAULT '', name TEXT DEFAULT '', "
                "address TEXT DEFAULT '', so_name TEXT DEFAULT '', so_lid TEXT DEFAULT '', seq TEXT UNIQUE)")
    for i, serial in enumerate((1, 1, 3), 1):
        raw.execute("INSERT INTO hmv_register(ser,financial_year,fy_serial,today_date,txn_date,"
                    "txn_id,account_no,seq) VALUES (?,?,?,?,?,?,?,?)",
                    (i, "2026-27", serial, "2026-05-01", "2026-05-01", f"T{i}", str(i), f"dup-{i}"))
    raw.commit()
    raw.close()
    upgraded = db.connect(path)
    serials = [r[0] for r in upgraded.execute(
        "SELECT fy_serial FROM hmv_register WHERE financial_year='2026-27' ORDER BY ser")]
    assert serials == [1, 4, 3]
    assert upgraded.execute(
        "SELECT COUNT(*) FROM (SELECT financial_year, fy_serial FROM hmv_register "
        "GROUP BY financial_year, fy_serial HAVING COUNT(*) > 1)").fetchone()[0] == 0
    upgraded.close()


def test_old_database_gets_the_new_tables(tmp_path):
    p = tmp_path / "old.db"
    first = db.connect(p)                      # a database from before this tool existed
    for (name,) in first.execute("SELECT name FROM sqlite_master WHERE name LIKE 'hmv_%' "
                                 "AND type='table' AND name NOT LIKE 'sqlite_%'").fetchall():
        first.execute(f"DROP TABLE {name}")
    first.commit()
    first.close()
    c = db.connect(p)
    assert c.execute("SELECT COUNT(*) FROM hmv_register").fetchone()[0] == 0
    assert "G" in hmv.get_phrases(c)
    c.close()




def test_hmv_delete_and_access_unlock_passcode():
    from app import access_import
    assert access_import.verify_unlock_passcode("06051976")
    assert not access_import.verify_unlock_passcode("00000000")


# ---- register layout, HMV-Paste, signature validity, unknown accounts ------------

PNG_A = ("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAA"
         "BJRU5ErkJggg==")
GIF_B = "R0lGODlhAQABAAAAACw="


def filled(con, tmp_path):
    ready(con, tmp_path)
    hmv.import_text_file(con, SAMPLE)
    hmv.process_imported(con)
    return hmv.register_rows(con)


def test_register_columns_memodate_second_then_transdate(con, tmp_path):
    filled(con, tmp_path)
    for report in (hmv_reports.register_html(con), hmv_reports.awaiting_reply_html(con)):
        text = report.read_text(encoding="utf-8")
        assert "<th>Ser</th><th>MemoDate</th><th>TransDate</th>" in text
        assert "<th>Date</th>" not in text


def test_hmv_paste_is_table_and_developer_sentence_only(con, tmp_path):
    rows = filled(con, tmp_path)
    out = hmv_reports.paste_html(con, rows)
    text = out.read_text(encoding="utf-8")
    assert "HMV-Paste" in out.name and "A4 landscape; margin: 0" in text
    body = text.split("<body>")[1]
    assert body.startswith('<table class="reg">') and "Developed by Sri Umesha H N" in body
    for absent in ('class="hdr"', 'class="foot"', 'class="tot"', "Generated on", "Total -"):
        assert absent not in body


def test_initial_of_pm_uses_signature_valid_for_the_row(con, tmp_path):
    rows = filled(con, tmp_path)
    first = hmv.save_signature(con, "Old PM", PNG_A, "2000-01-01")
    second = hmv.save_signature(con, "New PM", GIF_B, "2999-01-01", reason="Transfer")
    assert hmv.signature_for(con, "2998-12-31")["id"] == first      # closed automatically
    assert hmv.signature_for(con, "2999-01-01")["id"] == second
    hmv.mark_memos_printed(con, [rows[0]["ser"]], on_date="2999-02-01")
    text = hmv_reports.register_html(con).read_text(encoding="utf-8")
    assert text.count(f'data-sig="sig{second}"') == 1
    assert text.count(f'data-sig="sig{first}"') == len(rows) - 1
    assert text.count(PNG_A) == 1                                   # picture stored once


def test_expired_signature_is_not_printed(con, tmp_path):
    rows = filled(con, tmp_path)
    hmv.save_signature(con, "Old PM", PNG_A, "2000-01-01", "2000-12-31")
    assert hmv.signatory_name(con) == "" and hmv_reports.hmv_signature_img(con) == ""
    text = hmv_reports.paste_html(con, rows).read_text(encoding="utf-8")
    assert "data-sig" not in text


def test_signature_periods_are_checked(con):
    hmv.save_signature(con, "A", PNG_A, "2026-01-01", "2026-06-30")
    with pytest.raises(ValueError):
        hmv.save_signature(con, "B", PNG_A, "2026-06-30")
    with pytest.raises(ValueError):
        hmv.save_signature(con, "B", PNG_A, "2026-08-01", "2026-07-01")
    with pytest.raises(ValueError):
        hmv.save_signature(con, "B", PNG_A, None)


def test_signature_of_an_earlier_version_is_carried_over(con):
    con.execute("UPDATE hmv_setting SET signature_image = ? WHERE id = 1", (PNG_A,))
    hmv.ensure_schema(con)
    saved = hmv.list_signatures(con)
    assert len(saved) == 1 and saved[0]["image"] == PNG_A and saved[0]["valid_from"] is None
    hmv.delete_signature(con, saved[0]["id"])
    hmv.ensure_schema(con)
    assert not hmv.list_signatures(con)                             # does not come back


def test_unknown_accounts_of_a_pasted_text_are_listed(con, tmp_path):
    ready(con, tmp_path)
    res = hmv.import_text(con, SAMPLE.read_text().replace("0010743140", "0099999999"))
    assert hmv.unknown_accounts(con, res.batch_id) == ["0099999999"]
    assert hmv.process_imported(con).unknown_accounts == ["0099999999"]
    again = hmv.import_text(con, SAMPLE.read_text().replace("0010743140", "0099999999"))
    assert hmv.unknown_accounts(con, again.batch_id) == ["0099999999"]


def test_change_of_official_rules(con, tmp_path):
    first = hmv.save_signature(con, "Old PM", PNG_A, "2000-01-01")
    with pytest.raises(ValueError):                      # dated entry is protected
        hmv.delete_signature(con, first)
    with pytest.raises(ValueError):                      # needs a new signature
        hmv.save_signature(con, "New PM", PNG_A, "2001-01-01", reason="Transfer")
    with pytest.raises(ValueError):                      # needs a reason
        hmv.save_signature(con, "New PM", GIF_B, "2001-01-01")
    saved = backup.backup_db(con, dest_dir=tmp_path)
    hmv.save_signature(con, "New PM", GIF_B, "2001-01-01", reason="Transfer")
    backup.restore_db(con, saved, keep_signatures=True)
    assert len(hmv.list_signatures(con)) == 2
    assert hmv.signature_history(con)[0]["reason"] == "Transfer"
    hmv.delete_signature(con, first)
    assert len(hmv.list_signatures(con)) == 1
