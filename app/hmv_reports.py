"""Half Margin Memo and register HTML reports.

Memo output: one A4 landscape page per withdrawal, split into two equal halves.
Left: Memo for Verification (Half Margin).
Right: Reply by the Sub Divisional Head.

The KAVASU logo is intentionally omitted from these memo pages. The India Post
logo is retained on both halves. Reports remain self-contained HTML files.
"""
from datetime import datetime

from . import branding, db, hmv, htmlreports, paths
from .htmlreports import _e, _footer, _header, _page
from .utils import fmt_date, safe_filename


_MEMO_CSS = htmlreports._CSS + """
@page { size: 297mm 210mm; margin: 0; }
* { box-sizing: border-box; }
html, body { width: 100%; margin: 0; padding: 0; background: #fff; }
.memo-report { width: 100%; margin: 0; padding: 0; }
/* One exact A4 landscape sheet (297 x 210 mm) per withdrawal, two equal halves. */
.memo {
    display: grid; grid-template-columns: 1fr 1fr;
    width: 297mm; height: 209.5mm; margin: 0;
    background: #fff; overflow: hidden;
    page-break-inside: avoid; break-inside: avoid;
    page-break-after: always; break-after: page;
}
.memo:last-child { page-break-after: auto; break-after: auto; }
.memo-half {
    display: flex; flex-direction: column;
    position: relative; min-width: 0; height: 209.5mm;
    padding: 7mm 7mm 5mm; overflow: hidden; background: #fff;
}
.memo-left { border-right: 2px solid #B3261E; }
.memo-header {
    flex: none; display: grid; grid-template-columns: 19mm minmax(0, 1fr) 23mm;
    align-items: center; min-height: 27mm; padding: 0 1mm 2mm;
    margin: 0 0 4mm; border: 0;
}
.memo-header-spacer { width: 19mm; }
.memo-header-title { min-width: 0; text-align: center; }
.memo-header-title .department {
    color: #111; font-size: 14pt; line-height: 1.2;
    font-weight: bold; margin: 0 0 3mm;
}
.memo-header-title .sub-office {
    color: #111; font-size: 12pt; line-height: 1.2;
    font-weight: bold; margin: 0;
}
.memo-post-logo {
    display: block; width: 22mm; max-height: 24mm;
    object-fit: contain; justify-self: end;
}
.memo-reference {
    flex: none; display: flex; justify-content: space-between; align-items: baseline;
    gap: 3mm; font-size: 11pt; line-height: 1.35; margin: 0 1mm 4mm;
}
.memo-reference span { min-width: 0; }
/* BOName sits on the right side of the half. */
.memo-bo-name { flex: none; text-align: right; font-size: 11.5pt; margin: 0 1mm 3mm; }
.memo-title {
    flex: none; text-align: center; font-size: 14pt; line-height: 1.25;
    font-weight: bold; font-style: italic; text-decoration: underline;
    margin: 0 0 4mm;
}
.memo-body { flex: 1 1 auto; min-height: 0; overflow: hidden; }
.memo-particulars {
    font-size: 12pt; line-height: 1.45; font-style: italic;
    text-align: justify; text-indent: 9mm; overflow-wrap: anywhere;
    padding: 0 1mm;
}
.memo-particulars .variable { text-decoration: underline; text-underline-offset: 1px; }
.reply-title {
    text-align: center; font-size: 14pt; line-height: 1.25;
    font-weight: bold; font-style: italic; text-decoration: underline;
    margin: 6mm 0 7mm;
}
.reply-instruction {
    color: #111; font-size: 11pt; line-height: 1.5;
    font-weight: normal; text-align: left; margin: 0 1mm;
}
.reply-result {
    text-align: center; font-size: 12pt; line-height: 1.4;
    font-weight: bold; margin: 16mm 0 0;
}
.reply-investigation {
    color: #111; font-size: 11pt; line-height: 1.4;
    font-weight: normal; text-align: center; margin: 11mm 0 0;
}
.reply-note {
    text-align: center; font-size: 10pt; font-weight: bold; margin: 6mm 0 0;
}
/* Footer is laid out in normal flow at the bottom of each half:
   signature (right) -> To (left, just below the signature lines) -> Note
   -> one blank line -> designer credit. */
.memo-footer {
    flex: none; color: #111; font-size: 8.5pt; line-height: 1.3;
    padding: 0 1mm;
}
.memo-footer-sign {
    width: 58%; margin: 0 0 0 auto; text-align: center; font-weight: bold;
}
/* Signature + To block sits 4 lines higher; the bottom margin (about 4 lines = 16 mm)
   also leaves the gap between "Inspector of Posts, <Sub Division>" and the Note. */
.memo-footer-sign img.sig { display: block; margin: 0 auto 1mm; max-width: 100%; object-fit: contain; }
.memo-footer-to { width: 58%; margin: 1mm 0 17mm 0; text-align: left; }
.memo-footer-to .inspector { font-family: Georgia, serif; font-style: italic; font-weight: bold; }
.memo-footer-note {
    border-top: 1px dashed #555; padding-top: 1.5mm;
    color: #111; font-size: 8pt; line-height: 1.25; text-align: left;
}
.memo-footer-gap { height: 1.3em; }          /* the blank line before the credit */
.memo-footer-credit {
    font-size: 7.5pt; font-weight: bold; text-align: left; text-decoration: underline;
}
.memo-empty { padding: 18px; color: #B22A22; font-weight: bold; }
@media screen {
    body { background: #e8e8e8; }
    .memo { margin: 8mm auto; box-shadow: 0 1px 5px #999; border: 1px solid #222; }
}
@media print {
    html, body { width: 297mm; margin: 0; padding: 0; background: #fff; }
    .memo { margin: 0; box-shadow: none; border: 0; }
    * { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
}
"""


def _office_line(con) -> str:
    """Return the configured official office header line."""
    line = db.header_line(con)
    if line:
        return line
    settings = hmv.get_settings(con)
    return " ".join(
        part for part in (
            f"Office of the {settings['so_name']}" if settings["so_name"] else "",
            settings["pincode"],
        ) if part
    )


def _memo_half_header(so_name: str, pincode: str = "") -> str:
    """Official memo header: 'Sub Post Office : <SO name> <pincode>' on both halves.
    India Post logo is top-right; KAVASU logo is omitted."""
    india_post_logo = branding.logo_data_uri("indiapost")
    office_label = f"Sub Post Office : {_e(so_name)}"
    if pincode:
        office_label += f" {_e(pincode)}"
    return (
        '<div class="memo-header">'
        '<div class="memo-header-spacer" aria-hidden="true"></div>'
        '<div class="memo-header-title">'
        f'<div class="department">{_e(htmlreports.DEPT_TITLE)}</div>'
        f'<div class="sub-office">{office_label}</div>'
        '</div>'
        f'<img class="memo-post-logo" alt="India Post" src="{india_post_logo}">'
        '</div>'
    )


def hmv_signature_img(con) -> str:
    """<img> of the signature valid today (Half Margin Memo > Setup), '' if none."""
    return htmlreports._signature_img(con)


def _memo_footer(side: str, so_name: str, subdivision: str, sig_html: str = "") -> str:
    """Footer: signature picture + 'Signature of PostMaster' (right), 'To' block just below it
    on the left, the Note, one blank line, then the designer credit (left half only)."""
    credit = "Soft Designed By : Umesha H N LSGPA Hassan Division Karnataka 573201"
    if side == "left":
        sign = (f'<div class="memo-footer-sign">{sig_html}Signature of PostMaster<br>'
                f'{_e(so_name)}</div>')
        to = ('<div class="memo-footer-to"><b>To,</b><br>'
              '<span class="inspector">The Inspector of Posts</span><br>'
              f'{_e(subdivision)}</div>')
        note = (
            '<div class="memo-footer-note"><b>Note :</b> The verification memo should be '
            'returned to the HO/SO within 10 days in case where the place of residence of '
            'the depositor lies in the jurisdiction of PRI and within 30 days in all other cases.</div>'
        )
        tail = ('<div class="memo-footer-gap" aria-hidden="true">&nbsp;</div>'
                f'<div class="memo-footer-credit">{_e(credit)}</div>')
    else:
        sign = ('<div class="memo-footer-sign">Signature of Inspector of Posts<br>'
                f'{_e(subdivision)}</div>')
        to = (f'<div class="memo-footer-to"><b>To,</b><br><b>The SPM</b><br>'
              f'<b>{_e(so_name)}</b></div>')
        note = ''
        tail = ''                      # no designer credit on the right-hand half
    return f'<div class="memo-footer">{sign}{to}{note}{tail}</div>'


def _memo_particulars(row) -> str:
    """Fixed official memo wording; only transaction-specific values are underlined."""
    def u(value):
        return '<span class="variable">' + _e(value) + '</span>'

    return (
        'A withdrawal Activity for Rs. ' + u(hmv.fmt_amount(row["amount"])) +
        ' has been effected in Savings Account No ' + u(row["account_no"]) +
        ' vide TransID ' + u(row["txn_id"]) +
        ' Standing at ' + u(row["bo_name"]) +
        ' in account with ' + u(row["so_name"]) +
        ' on ' + u(fmt_date(row["txn_date"]).replace("-", "/")) +
        '. Kindly verify the genuineness of the withdrawal by contacting the depositor '
        'and intimate result within 10/30 Days. The Name and address of the depositor is : ' +
        u(row["name"]) + ' ' + u(row["address"])
    )


def _save(con, tag, text):
    """Save a self-contained HTML report in the configured reports folder."""
    base = (
        f"{safe_filename(db.own_office_name(con) or hmv.get_settings(con)['so_name'])}"
        f"_{tag}_{datetime.now():%Y%m%d_%H%M%S}"
    )
    out = paths.reports_dir() / f"{base}.html"
    n = 2
    while out.exists():
        out = paths.reports_dir() / f"{base}_{n}.html"
        n += 1
    out.write_text(text, encoding="utf-8")
    return out


def memos_html(con, rows=None):
    """Generate one A4 landscape HTML page per pending withdrawal.

    The wording is fixed (not user-editable), and each transaction-specific value
    is underlined. Each page has two equal halves and a red centre separator.
    """
    rows = hmv.register_rows(con, "pending") if rows is None else list(rows)
    today = datetime.now().strftime("%d/%m/%Y")
    pincode = (hmv.get_settings(con).get("pincode") or "").strip()
    body = []

    if not rows:
        body.append(
            '<div class="memo-empty">No memos are waiting - every entry in the '
            'register already has an RL number.</div>'
        )
    else:
        rows = sorted(rows, key=lambda row: ((row["to_whom"] or ""),
                                             row["financial_year"] or "", row["fy_serial"] or row["ser"]))
        sig_html = hmv_signature_img(con)
        for row in rows:
            so_name = row["so_name"] or ""
            bo_name = row["bo_name"] or ""
            memo_no = row["fy_serial"] or row["ser"]
            subdivision = row["to_whom"] or hmv.get_settings(con).get("subdivision", "")
            particulars = _memo_particulars(row)
            reply_instruction = (
                "The result of verification of the withdrawal particularised in the "
                "margin has been found as follow:-"
            )

            left = (
                '<section class="memo-half memo-left">'
                f'{_memo_half_header(so_name, pincode)}'
                '<div class="memo-reference">'
                f'<span>Memo No: &nbsp; <b>{_e(memo_no)}</b></span>'
                f'<span>Dated : {_e(today)}</span>'
                '</div>'
                f'<div class="memo-bo-name">BOName: &nbsp; <u><b>{_e(bo_name)}</b></u></div>'
                '<div class="memo-title">Memo for Verification (Half Margin)</div>'
                f'<div class="memo-body"><div class="memo-particulars">{particulars}</div></div>'
                f'{_memo_footer("left", so_name, subdivision, sig_html)}'
                '</section>'
            )

            right = (
                '<section class="memo-half memo-right">'
                f'{_memo_half_header(so_name, pincode)}'
                '<div class="memo-reference">'
                f'<span>Refer &nbsp; Memo No: &nbsp; <b>{_e(memo_no)}</b></span>'
                f'<span>Dated : {_e(today)}</span>'
                '</div>'
                '<div class="memo-body">'
                '<div class="reply-title">Reply by the Sub Divisional Head</div>'
                f'<div class="reply-instruction">{_e(reply_instruction)}</div>'
                '<div class="reply-result">Satisfactory / Not Satisfactory</div>'
                '<div class="reply-investigation">Investigation has been taken up **</div>'
                '<div class="reply-note">** (Incase of found Not Satisfactory)</div>'
                '</div>'
                f'{_memo_footer("right", so_name, subdivision)}'
                '</section>'
            )
            body.append(f'<div class="memo">{left}{right}</div>')

    html_body = f'<div class="memo-report">{"".join(body)}</div>'
    return _save(con, "HMM_Memos", _page("Half Margin Memos", html_body, _MEMO_CSS))


# The register and awaiting-reply reports retain the existing standard HTML
# report header and styling (including the standard KAVASU branding).
_REG_COLS = (
    ("Ser", lambda row: row["fy_serial"] or row["ser"]),
    ("MemoDate", lambda row: fmt_date(row["memo_date"])),
    ("TransDate", lambda row: fmt_date(row["txn_date"])),
    ("Account Number", lambda row: row["account_no"]),
    ("BO Name", lambda row: row["bo_name"]),
    ("Amount", lambda row: hmv.fmt_amount(row["amount"])),
    ("To Whom Memo Is Sent", lambda row: row["to_whom"]),
    ("Signature of PM", lambda row: row["signature_pm"]),
    ("Date of Receipt of Back Memo", lambda row: fmt_date(row["receipt_date"])),
    ("Result", lambda row: row["result"]),
    ("Initial of PM", lambda row: row["initial_pm"]),
    ("Reminder Issued Date", lambda row: fmt_date(row["reminder_date"])),
    ("Remarks", lambda row: row["remarks"]),
)

_REG_CSS = htmlreports._CSS + """
@page { size: A4 landscape; margin: 8mm; }
table.reg td { height: 9mm; vertical-align: middle; }
table.reg th { text-align: center; vertical-align: middle; }
table.reg td:nth-child(2), table.reg td:nth-child(3) { white-space: nowrap; }
/* auto fit: "To Whom Memo Is Sent" and "Date of Receipt of Back Memo" */
table.reg tbody tr:not(.tot) td:nth-child(7),
table.reg tbody tr:not(.tot) td:nth-child(9) { width: 1%; white-space: nowrap; }
table.reg tbody tr:not(.tot) td:nth-child(9) { min-width: 20mm; }
table.reg img.initial { display: block; margin: 0 auto; height: 6mm; max-width: 22mm;
                        object-fit: contain; }
"""

# HMV-Paste: table only. A zero page margin stops the browser printing its own header and
# footer; the empty rows keep a top and bottom margin on every printed page.
_PASTE_CSS = _REG_CSS + """
@page { size: A4 landscape; margin: 0; }
body { padding: 0 8mm; }
table.reg { margin: 0; }
table.reg tr.space td, table.reg tr.space th { height: 8mm; padding: 0; border: 0;
                                               background: #fff; }
.developed { font-size: 10px; margin: 2mm 0 0; }
"""


def _register_table(con, rows, total=True, paste=False) -> str:
    """The register table. Each "Initial of PM" cell carries, in small size, the signature
    that was valid on the reply date (else the MemoDate, else today). Each picture is
    written into the file once and copied into the cells by a short script."""
    head = "".join(f"<th>{_e(heading)}</th>" for heading, _ in _REG_COLS)
    today = datetime.now().strftime("%Y-%m-%d")
    pictures, table_rows = {}, []

    for row in rows:
        sig = hmv.signature_for(con, row["receipt_date"] or row["memo_date"] or today)
        tag = ""
        if sig is not None and sig["image"]:
            if sig["id"] not in pictures:
                pictures[sig["id"]] = htmlreports.signature_tag(
                    sig, f'id="sig{sig["id"]}" hidden')
            if pictures[sig["id"]]:
                tag = f'<img class="initial" alt="Signature" data-sig="sig{sig["id"]}">'
        cells = []
        for heading, getter in _REG_COLS:
            value = _e(getter(row))
            if heading == "Initial of PM":
                cells.append(f"<td>{tag}{value}</td>")
            elif heading in ("Ser", "Amount"):
                cells.append(f'<td class="num">{value}</td>')
            else:
                cells.append(f"<td>{value}</td>")
        table_rows.append(f"<tr>{''.join(cells)}</tr>")

    if total:
        amount_at = [heading for heading, _ in _REG_COLS].index("Amount")
        table_rows.append(
            f'<tr class="tot"><td colspan="{amount_at}">Total - {len(rows)} entries</td>'
            f'<td class="num">{_e(hmv.fmt_amount(sum((r["amount"] or 0) for r in rows)))}</td>'
            f'<td colspan="{len(_REG_COLS) - amount_at - 1}"></td></tr>')

    space = f'<tr class="space"><th colspan="{len(_REG_COLS)}"></th></tr>' if paste else ""
    foot = (f'<tfoot><tr class="space"><td colspan="{len(_REG_COLS)}"></td></tr></tfoot>'
            if paste else "")
    script = ""
    if pictures:
        script = ("".join(pictures.values()) +
                  "<script>document.querySelectorAll('img[data-sig]').forEach(function(i){"
                  "i.src=document.getElementById(i.getAttribute('data-sig')).src;});</script>")
    return (f'<table class="reg"><thead>{space}<tr>{head}</tr></thead>'
            f"{foot}<tbody>{''.join(table_rows)}</tbody></table>{script}")


def register_html(con, rows=None, title="HMV Register", subtitle=""):
    """Generate the HMV register HTML report."""
    rows = hmv.register_rows(con, financial_year=hmv.financial_year_for()) if rows is None else list(rows)
    report_body = (
        '<div class="sheet">'
        + _header(
            title,
            subtitle,
            office=_office_line(con),
            contact=db.contact_line(con),
        )
        + _register_table(con, rows)
        + _footer()
        + '</div>'
    )
    return _save(con, "HMM_Register", _page(title, report_body, _REG_CSS))


def paste_html(con, rows):
    """HMV-Paste: the register table in landscape with the "Developed by" sentence only -
    no page header or footer and no total."""
    credit = f"Developed by {branding.DEVELOPER_NAME}, {branding.DEVELOPER_ADDRESS}"
    body = (_register_table(con, list(rows), total=False, paste=True)
            + f'<div class="developed">{_e(credit)}</div>')
    return _save(con, "HMV-Paste", _page("HMV-Paste", body, _PASTE_CSS))


def awaiting_reply_html(con):
    """Generate the list of memos sent but not yet answered."""
    return register_html(
        con,
        hmv.register_rows(con, "awaiting"),
        title="Memos Awaiting Reply",
        subtitle="Sent to the Sub Division, no reply received",
    )


# ---- reminder letter to the Sub Divisional Head (copy to the Divisional Head) ----------------

_LETTER_CSS = """
body{font-family:"Segoe UI",Arial,Helvetica,sans-serif;margin:0;color:#111;background:#eee}
@page{size:A4;margin:18mm}
.page{background:#fff;font-size:12pt;line-height:1.5;max-width:210mm;margin:12px auto;
      padding:18mm;border:1px solid #bbb;page-break-after:always;position:relative}
.page:last-child{page-break-after:auto}
.lh{display:flex;align-items:center;justify-content:space-between;border-bottom:2px solid #000;
    padding-bottom:6px;margin-bottom:12px;font-weight:bold;font-size:14pt;line-height:1.35}
.lh .t{flex:1;text-align:center}
.lh .sp,.lh img.post{width:32mm;flex:none}
.lh img.post{height:auto;max-height:24mm;object-fit:contain}
.ref{display:flex;justify-content:space-between;gap:12px;font-weight:bold;margin:0 0 12px}
.to{margin:0 0 10px}
.subject{font-weight:bold;text-decoration:underline;margin:0 0 10px}
.body p{margin:0 0 8px;text-align:justify}
table.list{border-collapse:collapse;width:100%;font-size:10.5pt;margin:8px 0 12px}
table.list th,table.list td{border:1px solid #444;padding:3px 5px;vertical-align:top}
table.list th{background:#e9eef5;text-align:center}
table.list td.num{text-align:right;white-space:nowrap}
.copy{margin-top:10px;font-size:11pt}
.signoff{margin-top:14px;margin-left:auto;width:max-content;max-width:100%;text-align:center;
         line-height:1.45;page-break-inside:avoid}
.signoff img.sig{display:block;margin:0 auto 3px;max-width:60mm;object-fit:contain}
.signoff .yf{margin-bottom:2px}
.signoff .gap{height:16mm}
.empty{padding:18px;color:#B22A22;font-weight:bold}
@media print{body{background:#fff}.page{border:0;margin:0;max-width:none;padding:0}}
"""


def _division_head(settings) -> str:
    division = (settings.get("division") or "").strip()
    return division or "The Divisional Head"


def reminder_letters_html(con, rows, financial_year, today=None):
    """One reminder letter per Sub Division (the 'ToWhomMemoIsSent' of the memos) for the
    memos that have not come back duly verified. India Post logo in the letterhead, the
    Postmaster's signature block and office at the bottom right, copy to the Divisional Head."""
    settings = hmv.get_settings(con)
    today = today or datetime.now().strftime("%d-%m-%Y")
    office = db.own_office_name(con) or settings["so_name"]
    office_settings = db.get_office_settings(con)
    pincode = (settings.get("pincode") or "").strip()
    sig = hmv_signature_img(con)
    post_logo = branding.logo_data_uri("indiapost")
    line2 = f"{office} {pincode}".strip()
    letterhead = (
        '<div class="lh"><div class="sp"></div><div class="t">'
        f'{_e(htmlreports.DEPT_TITLE)}<br>{_e(line2)}</div>'
        f'<img class="post" alt="India Post" src="{post_logo}"></div>'
    )
    designation = office_settings.get("designation") or "Postmaster"
    sign_lines = [x for x in (hmv.signatory_name(con), designation, office) if x]
    signoff = ('<div class="signoff"><div class="yf">Yours faithfully,</div>' +
               (sig or '<div class="gap"></div>') +
               "".join(f"<div>{_e(x)}</div>" for x in sign_lines) + "</div>")

    groups = {}
    for row in sorted(rows, key=lambda r: int(r["fy_serial"] or r["ser"])):
        key = (row["to_whom"] or settings.get("subdivision") or "").strip()
        groups.setdefault(key, []).append(row)

    pages = []
    if not groups:
        pages.append('<div class="empty">No memo is pending for a reminder.</div>')
    for sub, items in groups.items():
        serial_list = ", ".join(str(r["fy_serial"] or r["ser"]) for r in items)
        body = (
            '<div class="body">'
            "<p>Sir,</p>"
            "<p>The Half Margin Verification memos, the serial numbers of which are given below, were sent from this office for "
            "verification of withdrawals in the Savings Accounts. The memos have not been "
            "received back duly verified, although the time prescribed in the departmental "
            "ruling (10 days where the depositor resides within the jurisdiction of PRI and "
            "30 days in all other cases) has elapsed.</p>"
            "<p>It is therefore requested that the verification of the withdrawals may kindly be "
            "completed and the memos returned to this office duly verified at the earliest, so "
            "that the work is completed as per the departmental ruling.</p>"
            f"<p><b>Memo Serial No(s): {_e(serial_list)}</b> "
            f"(financial year {_e(financial_year)}).</p></div>")
        copy_to = (
            '<div class="copy"><b>Copy to:</b><br>'
            f'{_e(_division_head(settings))} - for information and necessary action.</div>')
        pages.append(
            '<section class="page">' + letterhead +
            '<div class="ref">'
            f'<span>No: HMV/Reminder/{_e(office)}/{_e(financial_year)}</span>'
            f'<span>Dated: {_e(today)}</span></div>'
            '<div class="to"><b>To,</b><br>'
            f'<b>The Inspector of Posts</b><br><b>{_e(sub)}</b></div>'
            '<div class="subject">Subject: Reminder - Half Margin Verification memos not '
            "received back duly verified.</div>"
            + body + signoff + copy_to + '</section>')
    return _save(con, "HMM_Reminder", _page("Reminder - Half Margin Verification",
                                              "".join(pages), _LETTER_CSS))
