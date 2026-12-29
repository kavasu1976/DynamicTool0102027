"""PBNR HTML reports (self-contained files in Desktop/KAVASU Reports; Ctrl+P to print).

    kind                 report                                           entries listed
    -------------------  -----------------------------------------------  ---------------------------
    ledger               PBNR Ledger                                      every entry of the year
    interest_added       Interest Added Accounts                          Int Added Date present
    returned             List of Passbooks Returned to Branch Post Office returned to the BO (optionally
                                                                          only those returned on ONE date)
    sdh                  Report to SDH - PBs not received, BO-wise        no PB received date
    call_list            PBs to be Called from B.O                        not yet called
    not_received         List of PBs Not Received for Interest Addition   no PB received date
    received             PBs Received - Interest Not Yet Added            received, no Int Added Date
    statement_received   Statement of Passbooks Received from B.O         every PB received
"""
import re

from . import db, hmv, hmv_reports, htmlreports, pbnr
from .htmlreports import _e, _footer, _header, _money, _page, _signature_img
from .utils import fmt_date, safe_filename

_CSS = (htmlreports._CSS + "@page{size:A4 landscape;margin:10mm}"
        ".ref{display:flex;justify-content:space-between;font-size:12.5px;margin:6px 0}"
        ".to{font-size:12.5px;line-height:1.5;margin:6px 0}"
        ".bo-block{page-break-before:always}"
        "h3{margin:10px 0 4px;font-size:14px;color:#1F3A5F}")


def _save_pbnr(con, tag, document):
    """Save a PBNR HTML report without the KAVASU logo; retain India Post branding."""
    document = re.sub(
        r'<img\s+class="logo"\s+alt="KAVASU"\s+src="[^"]*"\s*/?>',
        '', document, flags=re.IGNORECASE,
    )
    return hmv_reports._save(con, tag, document)

# kind -> (report title, AddInt stage filter, columns)
REPORTS = {
    "ledger": ("PBNR Ledger", "all",
               ("acct", "name", "scheme", "dlt", "balance", "interest", "called", "received",
                "int_added", "returned", "rl", "pm", "note", "remarks")),
    "interest_added": ("Interest Added Accounts", "intadded",
                       ("acct", "name", "scheme", "balance", "interest", "int_added", "returned",
                        "remarks")),
    "returned": ("List of Passbooks Returned to Branch Post Office", "returned",
                 ("acct", "name", "scheme", "balance", "received", "int_added",
                  "returned")),
    "sdh": ("Report to SDH - Passbooks Not Received for Interest Addition", "notreceived",
            ("acct", "name", "scheme", "called")),
    "call_list": ("PBs to be Called from B.O", "notcalled",
                  ("acct", "name", "scheme", "dlt", "balance", "called", "remarks")),
    "not_received": ("List of PBs Not Received for Interest Addition", "notreceived",
                     ("acct", "name", "scheme", "dlt", "balance", "called", "remarks")),
    "received": ("PBs Received - Interest Not Yet Added", "received",
                 ("acct", "name", "scheme", "balance", "called", "received", "note", "remarks")),
    "statement_received": ("Statement of Passbooks Received from B.O", "allreceived",
                           ("acct", "name", "scheme", "balance", "called", "received",
                            "int_added", "note", "remarks")),
    "topic79_register": ("Topic 79 - BO Passbook Movement Register", "all", ()),
    "topic80_register": ("Topic 80 - Account Office BO-wise Register", "all", ()),
    "bpm_account_list": ("Topic 80 - BPM List of Accounts", "all", ()),
}

_HEADINGS = {
    "acct": "Account No.", "name": "Name", "scheme": "Scheme", "dlt": "DLT",
    "balance": "Balance", "interest": "Interest", "called": "PB Called Date",
    "received": "PB Received Date", "int_added": "Int Added Date",
    "returned": "PB Returned to BO", "rl": "RL No.", "pm": "Initial of PM",
    "remarks": "Remarks", "note": "Note",
}
_SUMMED = ("balance", "interest")      # columns that get a subtotal / total


def _value(key, r):
    """Raw value of a column for one row."""
    if key == "balance":
        return r["balance"]
    if key == "interest":
        return r["fy_interest"]
    return None


def _cell(key, r):
    if key == "acct":
        return r["account_no"], "white-space:nowrap"
    if key == "name":
        return r["name"] or "", ""
    if key == "scheme":
        return r["scheme"], ""
    if key == "dlt":
        return fmt_date(r["dlt"]), "white-space:nowrap"
    if key in _SUMMED:
        return _money(_value(key, r)), "num"
    if key in ("called", "received", "int_added", "returned"):
        col = {"called": "pb_called_date", "received": "pb_received_date",
               "int_added": "int_added_date", "returned": "pb_returned_date"}[key]
        return fmt_date(r[col]), "white-space:nowrap"
    if key == "rl":
        return r["rl_number"] or "", ""
    if key == "pm":
        return r["pm_initial"] or "", ""
    if key == "note":
        return ("Late - received after 30 June; follow-up required, not interest forfeiture" if pbnr.is_late(r) else ""), ""
    return r["remarks"] or "", ""


def rows_for(con, kind, fy, bo=None, on_date=None):
    """The entries a report lists (optionally one BO; `on_date`, an ISO date, keeps only the
    passbooks returned to the BO on that date - used by the 'returned' report)."""
    return pbnr.list_rows(con, fy, REPORTS[kind][1], bo=bo, returned_on=on_date)


def _sum(items, key):
    return sum(_value(key, i) or 0 for i in items)


def _group_by_bo(rows):
    groups = {}
    for r in rows:
        groups.setdefault((r["bo_name"] or "").strip(), []).append(r)
    return groups


def _table(cols, rows):
    """The BO-grouped table with subtotals and a grand total."""
    n = len(cols) + 1
    heads = "<th>S.No</th>" + "".join(f"<th>{_e(_HEADINGS[c])}</th>" for c in cols)
    body, serial = [], 0
    for bo_name, items in _group_by_bo(rows).items():
        parts = [f"{len(items)} passbook(s)"]
        parts += [f"{_HEADINGS[c].lower()} {_money(_sum(items, c))}" for c in cols if c in _SUMMED]
        if bo_name:
            body.append(f'<tr class="grp"><td colspan="{n}">BO: {_e(bo_name)} - '
                        f'{_e(", ".join(parts))}</td></tr>')
        for r in items:
            serial += 1
            tds = [f'<td class="num">{serial}</td>']
            for c in cols:
                text, style = _cell(c, r)
                if style == "num":
                    tds.append(f'<td class="num">{_e(text)}</td>')
                else:
                    tds.append(f'<td{f" style={chr(34)}{style}{chr(34)}" if style else ""}>'
                               f'{_e(text)}</td>')
            body.append("<tr>" + "".join(tds) + "</tr>")
    if not rows:
        body.append(f'<tr><td colspan="{n}">No entries.</td></tr>')
    else:
        cells = "".join(f'<td class="num">{_money(_sum(rows, c))}</td>' if c in _SUMMED
                        else "<td></td>" for c in cols[1:])
        body.append(f'<tr class="tot"><td colspan="2">Total - {serial} passbook(s)</td>{cells}</tr>')
    return f"<table><thead><tr>{heads}</tr></thead><tbody>{''.join(body)}</tbody></table>"


def _subtitle(fy, bo=None, on_date=None):
    start, end = pbnr.receipt_window(fy)
    text = f"Interest for FY {fy} - passbooks received {fmt_date(start)} to {fmt_date(end)}"
    if on_date:
        text += f" - returned on {fmt_date(on_date)}"
    if bo:
        text += f" - BO: {bo}"
    return text


def _report_page(con, kind, fy, rows, bo=None, on_date=None):
    title, _stage, cols = REPORTS[kind]
    page = ('<div class="sheet">'
            + _header(title, _subtitle(fy, bo, on_date), office=hmv_reports._office_line(con),
                      contact=db.contact_line(con))
            + _table(cols, list(rows)) + _footer() + "</div>")
    return _page(f"KAVASU - {title}", page, _CSS)


def build_returned(con, fy, rows, on_date=None):
    """The 'returned to BO' report: one HTML file per Branch Office; returns a list of paths."""
    rows = list(rows)
    groups = _group_by_bo(rows) or {"": []}
    files = []
    for bo_name, items in groups.items():
        tag = "PBNR_returned"
        if bo_name:
            tag += f"_{safe_filename(bo_name)}"
        if on_date:
            tag += f"_{on_date}"
        files.append(_save_pbnr(con, tag, _report_page(con, "returned", fy, items, bo_name or None, on_date)))
    return files


def build(con, kind, fy, rows, bo=None, on_date=None):
    """Write one report. Returns the file path - except 'returned', which returns a list of
    paths (one file per Branch Office)."""
    if kind in ("topic79_register", "topic80_register", "bpm_account_list"):
        return build_prescribed_register(con, kind, fy)
    if kind == "sdh":
        return build_sdh(con, fy, rows)
    if kind == "returned":
        return build_returned(con, fy, rows, on_date=on_date)
    title = REPORTS[kind][0]
    tag = f"PBNR_{kind}" + (f"_{on_date}" if on_date else "")
    return _save_pbnr(con, tag, _report_page(con, kind, fy, rows, bo, on_date))


# ---- Prescribed registers and lists in POSB CBS Manual, 2026 -------------------------------

def _active_bo_accounts(con):
    """Current SB/SSA accounts in the central BO master.

    The master contains all statuses. Exclude records explicitly marked closed or
    transferred; retain blank/other status labels rather than silently dropping them.
    """
    return con.execute(
        "SELECT account_number, name, scheme, bo_name, status "
        "FROM hmv_index "
        "WHERE (upper(trim(scheme)) LIKE 'SB%' OR upper(trim(scheme)) LIKE 'SSA%') "
        "AND lower(coalesce(status,'')) NOT LIKE '%clos%' "
        "AND lower(coalesce(status,'')) NOT LIKE '%transfer%' "
        "ORDER BY bo_name, account_number"
    ).fetchall()


def _register_page(title, subtitle, table, con, note=""):
    office = hmv_reports._office_line(con)
    page = ('<div class="sheet">' + _header(title, subtitle, office=office,
             contact=db.contact_line(con)) + (f'<p class="note">{note}</p>' if note else '')
             + table + _footer() + '</div>')
    return page


def build_prescribed_register(con, kind, fy):
    """Produce paper-ready forms following Topics 79 and 80.

    Fields not captured by the application (e.g. depositor acquittance and staff initials)
    are deliberately left blank for contemporaneous manual completion.
    """
    if kind == "topic79_register":
        rows = pbnr.list_rows(con, fy, "all")
        groups = _group_by_bo(rows)
        chunks = []
        for bo, items in groups.items():
            # Topic 79(1) requires separate duplicate lists for SB, PPF and SSA.
            # This PBNR application covers SB and SSA only; PPF is outside its data scope.
            by_scheme = {"SB": [], "SSA": []}
            for row in items:
                bucket = "SSA" if (row["scheme"] or "").strip().upper().startswith("SSA") else "SB"
                by_scheme[bucket].append(row)
            for scheme_group, scheme_items in by_scheme.items():
                if not scheme_items:
                    continue
                body = []
                for i, r in enumerate(scheme_items, 1):
                    # Dates not captured by the application remain blank for manual entry.
                    body.append('<tr>' + f'<td>{i}</td><td>{_e(r["account_no"])}</td>'
                        + f'<td>{_e(r["name"] or "")}</td><td class="write"></td>'
                        + '<td class="write"></td>'
                        + f'<td>{_e(fmt_date(r["pb_returned_date"]))}</td>'
                        + '<td class="write"></td><td class="write"></td></tr>')
                table = ('<table><thead><tr><th>Sl. No.</th><th>Account No.</th><th>Name of depositor</th>'
                         '<th>Date of receipt of passbook from depositor</th><th>Date passbook sent to Account Office</th>'
                         '<th>Date received back from Account Office</th><th>Date delivered to depositor / '
                         'returned to AO for safe custody</th><th>Acquittance of depositor</th></tr></thead>'
                         f'<tbody>{"".join(body)}</tbody></table>')
                chunks.append(_register_page(f"{REPORTS[kind][0]} - {bo} - {scheme_group}",
                    f"FY {fy} | Branch Office: {bo} | {scheme_group} accounts", table, con,
                    "Topic 79(1): prepare in duplicate, separately for SB and SSA. Print two copies. "
                    "The PBNR application covers SB and SSA; PPF is outside this application's scope. "
                    "Blank fields are to be completed from SB-28 receipt, dispatch, delivery and "
                    "acquittance records. The application does not capture those dates/signatures."))
        if not chunks:
            chunks.append(_register_page(REPORTS[kind][0], f"FY {fy}",
                '<p>No PBNR entries are available for this financial year.</p>', con))
        return _save_pbnr(con, f"PBNR_{kind}_{fy}",
            _page(f"KAVASU - {REPORTS[kind][0]}", ''.join(chunks), _CSS))

    accounts = _active_bo_accounts(con)
    groups = {}
    for a in accounts:
        groups.setdefault(a["bo_name"] or "(BO not specified)", []).append(a)

    if kind == "bpm_account_list":
        chunks = []
        for bo, items in groups.items():
            trs = ''.join(f'<tr><td>{i}</td><td>{_e(a["account_number"])}</td></tr>'
                          for i, a in enumerate(items, 1))
            empty_row = '<tr><td colspan="2">No accounts</td></tr>'
            table = ('<table><thead><tr><th>Sl. No.</th><th>Savings Account Number</th></tr></thead>'
                     f'<tbody>{trs or empty_row}</tbody></table>'
                     '<p style="margin-top:18mm">Date: ____________________</p>'
                     '<p style="margin-top:10mm">Signature of GDS BPM: ______________________________</p>'
                     '<p style="margin-top:12mm"><b>Account Office verification</b></p>'
                     '<p>Checked; list is complete: Yes / No</p>'
                     '<p>Signature of PM / SPM: ____________________ Date: __________</p>')
            chunks.append(_register_page(f"{REPORTS[kind][0]} - {bo}",
                f"Branch Office: {bo} | SB / SSA accounts shown from the central master", table, con,
                "Topic 80(1)(iv): BPM to verify, sign and forward the list in duplicate to the Account Office."))
        if not chunks:
            chunks.append(_register_page(REPORTS[kind][0], "BO account list", '<p>No SB/SSA accounts found.</p>', con))
        return _save_pbnr(con, f"PBNR_{kind}",
            _page(f"KAVASU - {REPORTS[kind][0]}", ''.join(chunks), _CSS))

    # Topic 80 specimen: Sl. No., Account Number, and for each FY a date/initials pair.
    end_year = pbnr.fy_start_year(fy)
    years = [f"{y}-{(y+1)%100:02d}" for y in range(end_year-4, end_year+1)]
    chunks = []
    for bo, items in groups.items():
        head = '<th rowspan="2">Sl. No.</th><th rowspan="2">Account Number</th>'
        subhead = ''
        for year in years:
            head += f'<th colspan="2">Financial Year {_e(year)}</th>'
            subhead += '<th>Date of receipt of passbook</th><th>Initials of Ledger / Counter Assistant / APM / SPM</th>'
        trs = []
        for i, a in enumerate(items, 1):
            cells = [f'<td>{i}</td>', f'<td>{_e(a["account_number"])}</td>']
            for year in years:
                rec = con.execute("SELECT pb_received_date FROM AddInt WHERE account_no=? AND fy=?",
                                  (a["account_number"], year)).fetchone()
                cells.append(f'<td>{_e(fmt_date(rec[0]) if rec and rec[0] else "")}</td>')
                cells.append('<td class="write"></td>')
            trs.append('<tr>' + ''.join(cells) + '</tr>')
        table = ('<table><thead><tr>' + head + '</tr><tr>' + subhead + '</tr></thead><tbody>'
                 + ''.join(trs) + '</tbody></table>')
        chunks.append(_register_page(f"{REPORTS[kind][0]} - {bo}",
            f"Branch Office: {bo} | Five-year register ending FY {fy}", table, con,
            "Topic 80(1)(iii): scrutinise on 20 July. Missing date/initials indicate passbook not "
            "received for interest entry. This register is a five-FY working view; maintain and "
            "update it as accounts open, transfer in, close or transfer out."))
    if not chunks:
        chunks.append(_register_page(REPORTS[kind][0], f"Five-year register ending FY {fy}",
            '<p>No SB/SSA accounts found in the central master.</p>', con))
    return _save_pbnr(con, f"PBNR_{kind}_{fy}",
        _page(f"KAVASU - {REPORTS[kind][0]}", ''.join(chunks), _CSS))


# ---- Report to SDH: passbooks not received, BO-wise ------------------------------------------------------

def build_sdh(con, fy, rows):
    """A letter to the Sub Divisional Head: a BO-wise summary of the passbooks not received for
    interest addition, then the list of every BO on a page of its own."""
    title = REPORTS["sdh"][0]
    rows = list(rows)
    groups = _group_by_bo(rows)
    settings = hmv.get_settings(con)
    office = db.get_office_settings(con)
    start, end = pbnr.receipt_window(fy)

    def _is_ssa(r):
        return (r["scheme"] or "").strip().upper().startswith("SSA")

    summary = []
    total_sba = total_ssa = 0
    for i, (bo, items) in enumerate(groups.items(), 1):
        ssa = sum(1 for r in items if _is_ssa(r))
        sba = len(items) - ssa
        total_sba += sba
        total_ssa += ssa
        summary.append(f'<tr><td class="num">{i}</td><td>{_e(bo)}</td>'
                       f'<td class="num">{sba}</td><td class="num">{ssa}</td>'
                       f'<td class="num">{len(items)}</td></tr>')
    if rows:
        summary.append(f'<tr class="tot"><td colspan="2">Total - {len(groups)} BO(s)</td>'
                       f'<td class="num">{total_sba}</td><td class="num">{total_ssa}</td>'
                       f'<td class="num">{len(rows)}</td></tr>')
    else:
        summary.append('<tr><td colspan="5">No passbook is pending.</td></tr>')

    sub = (settings["subdivision"] or "").strip()
    to = ("To,<br>The Sub Divisional Head" + (f",<br>{_e(sub)}" if sub else "") + ".")
    body = (f"Sir,<br>The passbooks of the SB / SSA accounts listed below, whose interest for the "
            f"financial year {_e(fy)} is to be added, have not been received in this office from "
            f"the Branch Offices concerned (normal period {fmt_date(start)} to {fmt_date(end)}). "
            "Kindly direct the Branch Offices to send the passbooks before 15th July so that the "
            "interest can be added. Thereafter, only the verification of passbooks by your office "
            "during inspection or special visits to the Branch Offices will remain. "
            "The Branch Office-wise summary and the list of passbooks are given below.")
    sig = _signature_img(con)
    lines = [x for x in (hmv.signatory_name(con), office["designation"], db.own_office_name(con)) if x]
    signoff = ('<div class="signoff">' + (sig or '<div class="gap"></div>')
               + "".join(f"<div>{_e(x)}</div>" for x in lines) + "</div>")

    detail = []
    cols = REPORTS["sdh"][2]
    heads = "<th>S.No</th>" + "".join(f"<th>{_e(_HEADINGS[c])}</th>" for c in cols)
    for bo, items in groups.items():
        trs = []
        for n, r in enumerate(items, 1):
            tds = "".join((f'<td class="num">{_e(_cell(c, r)[0])}</td>' if _cell(c, r)[1] == "num"
                           else f"<td>{_e(_cell(c, r)[0])}</td>") for c in cols)
            trs.append(f'<tr><td class="num">{n}</td>{tds}</tr>')
        trs.append(f'<tr class="tot"><td colspan="{len(cols) + 1}">Total - {len(items)} passbook(s)</td></tr>')
        bo_heading = f'BO: {_e(bo)} - ' if bo else ''
        detail.append(f'<div class="bo-block"><h3>{bo_heading}passbooks not received for '
                      f'interest addition, FY {_e(fy)}</h3><table><thead><tr>{heads}</tr></thead>'
                      f'<tbody>{"".join(trs)}</tbody></table></div>')

    page = ('<div class="sheet">'
            + _header(title, f"Interest for FY {fy}", office=hmv_reports._office_line(con),
                      contact=db.contact_line(con))
            + f'<div class="ref"><span>Date: {pbnr.today().strftime("%d-%m-%Y")}</span></div>'
            + f'<div class="to">{to}</div>'
            + f'<div class="note"><p><b>Subject:</b> Passbooks not received from Branch Offices '
              f'for interest addition, FY {_e(fy)}.</p><p>{body}</p></div>'
            + '<table><thead><tr><th rowspan="2">S.No</th><th rowspan="2">BO Name</th>'
              '<th colspan="3">PBs not received</th></tr>'
              '<tr><th>SBA</th><th>SSA</th><th>Total</th></tr></thead><tbody>'
            + "".join(summary) + "</tbody></table>"
            + signoff + _footer() + "".join(detail) + "</div>")
    return _save_pbnr(con, "PBNR_sdh", _page(f"KAVASU - {title}", page, _CSS))
