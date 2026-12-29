"""Shared pieces of the self-contained HTML reports (open in any browser; Ctrl+P to
print). The reports are saved in Desktop/KAVASU Reports."""
import base64
import html
from datetime import datetime

from . import branding, db, hmv


_CSS = """
*{box-sizing:border-box}
body{font-family:"Segoe UI",Arial,Helvetica,sans-serif;margin:0;color:#111;background:#fff}
.sheet{padding:14px 18px}
.hdr{display:flex;align-items:center;justify-content:space-between;
     border-bottom:3px solid #B22A22;padding-bottom:8px;margin-bottom:10px}
.hdr img.logo{height:84px}
.hdr img.post{height:68px}
.ttl{text-align:center;flex:1;padding:0 10px}
.ttl h1{margin:0;font-size:20px;color:#1F3A5F}
.ttl .tag{color:#B22A22;font-size:13px}
.ttl .contact{color:#333;font-size:12px;margin-top:1px}
.ttl h2{margin:8px 0 0;font-size:17px}
.sub{font-size:12px;color:#444;margin-top:2px}
table{border-collapse:collapse;width:100%;font-size:11.5px;margin-bottom:12px}
th,td{border:1px solid #888;padding:3px 5px;vertical-align:top}
th{background:#e9eef5;text-align:left}
tr.grp td{background:#fbe9e7;font-weight:bold}
tr.tot td{background:#eef3f8;font-weight:bold}
td.num{text-align:right;white-space:nowrap}
.cards{display:flex;gap:10px;flex-wrap:wrap;margin:8px 0 12px}
.card{border:1px solid #aab;border-radius:6px;padding:6px 12px;background:#f6f8fb}
.card b{display:block;font-size:18px;color:#1F3A5F}
.foot{margin-top:14px;font-size:11px;color:#444;border-top:1px solid #aaa;padding-top:5px}
.note{font-size:12.5px;line-height:1.55;margin:10px 0 12px;text-align:justify}
.note p{margin:0 0 6px}
.signoff{margin-top:22px;margin-left:auto;width:max-content;max-width:100%;text-align:center;
         font-size:12.5px;line-height:1.5;page-break-inside:avoid}
.signoff img.sig{display:block;margin:0 auto 3px;max-width:60mm;object-fit:contain}
.signoff .gap{height:14mm}
@media print{thead{display:table-header-group}tr{page-break-inside:avoid}}
"""

DEPT_TITLE = "Department of Posts, India"


def _e(value) -> str:
    return html.escape("" if value is None else str(value))


def _money(value) -> str:
    return "" if value is None else f"{value:,.2f}"


def _page(title, body, css, extra_head="") -> str:
    return ("<!DOCTYPE html>\n<html lang=\"en\"><head><meta charset=\"utf-8\">"
            f"<title>{_e(title)}</title><style>{css}</style>{extra_head}</head>"
            f"<body>{body}</body></html>")


def _header(report_title, subtitle="", office=None, contact="") -> str:
    """office=None: tool title and tagline. office='...' (may be ''): the official
    header - 'Department of Posts, India' and, on the second line, the office; `contact`
    (Contact No. / Email) goes on a line just below the office line."""
    if office is None:
        title, tag = branding.TOOL_TITLE, branding.TOOL_TAGLINE
    else:
        title, tag = DEPT_TITLE, office
    tag_html = f'<div class="tag">{_e(tag)}</div>' if tag else ""
    if contact and office is not None:
        tag_html += f'<div class="contact">{_e(contact)}</div>'
    sub = f'<div class="sub">{_e(subtitle)}</div>' if subtitle else ""
    return (
        '<div class="hdr">'
        f'<img class="logo" alt="KAVASU" src="{branding.logo_data_uri("kavasu")}">'
        f'<div class="ttl"><h1>{_e(title)}</h1>{tag_html}'
        f'<h2>{_e(report_title)}</h2>{sub}</div>'
        f'<img class="post" alt="India Post" src="{branding.logo_data_uri("indiapost")}">'
        '</div>')


def _footer(developer=True) -> str:
    """developer=False (Summary Report): only the date and time of generation."""
    lead = f'{_e(branding.footer_line())}<br>' if developer else ""
    return f'<div class="foot">{lead}Generated on {datetime.now():%d-%m-%Y %H:%M}</div>'


def signature_tag(row, attrs="") -> str:
    """<img> for one row of hmv_signature, or '' when there is no usable picture."""
    if row is None or not row["image"]:
        return ""
    try:
        mime = db.sniff_image_mime(base64.b64decode(row["image"]))
    except Exception:
        mime = ""
    if not mime:
        return ""
    attrs = attrs or f'class="sig" style="height:{int(row["height"])}mm"'
    return f'<img alt="Signature" {attrs} src="data:{mime};base64,{row["image"]}">'


def _signature_img(con, day=None) -> str:
    """The signature valid on `day` (default today), '' if none."""
    return signature_tag(hmv.signature_for(con, day))
