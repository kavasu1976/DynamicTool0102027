"""Read the Excel / CSV account-list report (and other spreadsheet formats)."""
import csv
import re
import xml.etree.ElementTree as ET
import zipfile
from html.parser import HTMLParser
from pathlib import Path

from .utils import clean

# Header text (lower-case, letters/digits only) -> database field
ALIASES = {
    "account_number": ["accountnumber", "accountno", "acno", "accno", "account",
                       "acctnumber", "acctno", "accountnum", "actno", "foracid",
                       "acid", "sbaccountno", "sbaccountnumber", "accountid"],
    "customer_id": ["customerid", "cifid", "cif", "custid", "cifno", "customerno",
                    "cifnumber", "cust1cifid", "cust1cif"],
    "name": ["name", "accountholder", "accountname", "customername",
             "holdername", "acctname", "nameofholder", "custname",
             "accountholdername", "nameofaccountholder", "cust1name"],
    "address": ["address", "addr", "customeraddress", "address1"],
    "pincode": ["pincode", "pin", "zip", "postalcode", "pincodeno"],
    "last_updated": ["lastupdated", "lasttransactiondate", "lasttxndate",
                     "acctupdateddate", "lasttrandate", "lastupdateddate",
                     "lasttransdate", "lasttransaction", "lastoperateddate",
                     "lastactivitydate", "lasttrdate", "dateoflasttransaction",
                     "dateoflasttxn", "lasttransactiondt"],
    "office_name": ["officename", "boname", "office", "bo", "branch",
                    "branchname", "branchoffice", "soname", "subofficename",
                    "officenamebo"],
    "status": ["status", "accountstatus", "acctstatus", "accountstate",
               "accstatus"],
    "scheme": ["scheme", "schemecode", "schm", "schemetype", "schemename"],
    "ho_name": ["honame", "headoffice", "ho", "headofficename"],
    "balance": ["balance", "balanceamount", "clearbalance", "clbalance",
                "bal", "currentbalance", "availablebalance", "balanceaftertransaction",
                "balanceaftertxn", "lastbalance"],
}
_LOOKUP = {alias: field_ for field_, al in ALIASES.items() for alias in al}

_STATUS = {
    "active": "Active", "operative": "Active",
    "dormant": "Dormant", "inoperative": "Dormant", "inactive": "Dormant",
    "freezed": "Freezed", "frozen": "Freezed", "freeze": "Freezed",
}


def _norm(header) -> str:
    return re.sub(r"[^a-z0-9]", "", str(header or "").lower())


class _TableParser(HTMLParser):
    """Pull <table> rows out of an HTML file that was saved with an .xls name."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tables = []
        self._stack = []
        self._row = None
        self._cell = None

    def _end_cell(self):
        if self._cell is not None and self._row is not None:
            self._row.append(" ".join("".join(self._cell).split()))
        self._cell = None

    def _end_row(self):
        self._end_cell()
        if self._row is not None and self._stack:
            self._stack[-1].append(self._row)
        self._row = None

    def handle_starttag(self, tag, attrs):
        if tag == "table":
            self._stack.append([])
        elif tag == "tr" and self._stack:
            self._end_row()
            self._row = []
        elif tag in ("td", "th") and self._row is not None:
            self._end_cell()
            self._cell = []
        elif tag == "br" and self._cell is not None:
            self._cell.append(" ")

    def handle_endtag(self, tag):
        if tag in ("td", "th"):
            self._end_cell()
        elif tag == "tr":
            self._end_row()
        elif tag == "table" and self._stack:
            self._end_row()
            self.tables.append(self._stack.pop())

    def handle_data(self, data):
        if self._cell is not None:
            self._cell.append(data)


def _decode(raw: bytes) -> str:
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16", errors="replace")
    for enc in ("utf-8-sig", "cp1252"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1")


_UNREADABLE = ("This file is not in a spreadsheet format the program can read.\n"
               "Open it in Excel (or LibreOffice) and use File > Save As > "
               "Excel Workbook (.xlsx), then import that file.")


def _sniff(path: Path) -> str:
    """Decide the real file type from its first bytes, not from its extension."""
    with open(path, "rb") as fh:
        head = fh.read(4096)
    if not head:
        raise ValueError("The file is empty.")
    if head.startswith(b"PK\x03\x04"):
        try:
            with zipfile.ZipFile(path) as z:
                names = set(z.namelist())
        except zipfile.BadZipFile:
            raise ValueError("The file is damaged or incomplete. Copy it again "
                             "or download the report again.")
        if "xl/workbook.bin" in names:
            return "xlsb"
        if "content.xml" in names and "mimetype" in names:
            return "ods"
        if any(n.startswith("xl/") for n in names):
            return "xlsx"
        raise ValueError(_UNREADABLE)
    if head.startswith(b"\xd0\xcf\x11\xe0"):
        return "xls"
    if not head.startswith((b"\xff\xfe", b"\xfe\xff")) and b"\x00" in head:
        raise ValueError(_UNREADABLE)
    low = _decode(head).lower()
    if "urn:schemas-microsoft-com:office:spreadsheet" in low:
        return "xml"
    if "<html" in low or "<table" in low or "<!doctype html" in low:
        return "html"
    return "csv"


def _sheets_xlsx(path):
    from openpyxl import load_workbook
    with open(path, "rb") as fh:      # file object: works whatever the extension
        wb = load_workbook(fh, read_only=True, data_only=True)
        try:
            return [[list(r) for r in ws.iter_rows(values_only=True)]
                    for ws in wb.worksheets]
        finally:
            wb.close()


def _sheets_xls(path):
    try:
        import xlrd
    except ImportError:
        raise ValueError("Reading .xls needs the 'xlrd' component, which is "
                         "missing from this build. Save the file as .xlsx in "
                         "Excel (File > Save As) and import that.")
    try:
        book = xlrd.open_workbook(str(path))
    except Exception as exc:                     # xlrd.XLRDError and friends
        why = str(exc)
        if "encrypt" in why.lower() or "compound document" in why.lower():
            raise ValueError("This workbook looks password-protected or uses an "
                             "unsupported format. Open it in Excel, remove the "
                             "password, save as .xlsx and import that file.")
        raise ValueError(f"Could not read this .xls file ({why}). Open it in "
                         "Excel and save it as .xlsx, then import that file.")
    sheets = []
    for sh in book.sheets():
        rows = []
        for r in range(sh.nrows):
            row = []
            for c in range(sh.ncols):
                cell = sh.cell(r, c)
                v = cell.value
                if cell.ctype == xlrd.XL_CELL_DATE:
                    v = xlrd.xldate.xldate_as_datetime(v, book.datemode)
                elif cell.ctype == xlrd.XL_CELL_NUMBER and float(v).is_integer():
                    v = int(v)
                elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                    v = None
                row.append(v)
            rows.append(row)
        sheets.append(rows)
    return sheets


def _sheets_html(path):
    parser = _TableParser()
    parser.feed(_decode(Path(path).read_bytes()))
    parser.close()
    return parser.tables


def _sheets_xml(path):
    """Excel 2003 'XML Spreadsheet' (.xml / .xls)."""
    ns = {"ss": "urn:schemas-microsoft-com:office:spreadsheet"}
    idx = "{urn:schemas-microsoft-com:office:spreadsheet}Index"
    root = ET.fromstring(Path(path).read_bytes())
    sheets = []
    for ws in root.findall(".//ss:Worksheet", ns):
        rows = []
        for tr in ws.findall(".//ss:Row", ns):
            row = []
            for cell in tr.findall("ss:Cell", ns):
                if idx in cell.attrib:                 # skipped empty cells
                    row.extend([None] * (int(cell.attrib[idx]) - 1 - len(row)))
                data = cell.find("ss:Data", ns)
                row.append(data.text if data is not None else None)
            rows.append(row)
        sheets.append(rows)
    return sheets


def _sheets_csv(path):
    text = _decode(Path(path).read_bytes())
    sample = text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    return [[row for row in csv.reader(text.splitlines(), dialect)]]


def _sheets_xlsb(path):
    try:
        from pyxlsb import open_workbook
    except ImportError:
        raise ValueError("Reading .xlsb needs the 'pyxlsb' component, which is "
                         "missing from this build. Save the file as .xlsx in "
                         "Excel and import that.")
    sheets = []
    with open_workbook(str(path)) as wb:
        for name in wb.sheets:
            with wb.get_sheet(name) as sh:
                rows = []
                for row in sh.rows():
                    vals = []
                    for cell in row:
                        v = cell.v
                        if isinstance(v, float) and v.is_integer():
                            v = int(v)
                        vals.append(v)
                    rows.append(vals)
                sheets.append(rows)
    return sheets


def _sheets_ods(path):
    """LibreOffice / OpenOffice .ods (read with the standard library only)."""
    ns = {
        "t": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
        "o": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
        "x": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    }
    q = lambda p, n: "{%s}%s" % (ns[p], n)
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("content.xml"))
    sheets = []
    for table in root.iter(q("t", "table")):
        rows = []
        for tr in table.iter(q("t", "table-row")):
            vals = []
            for cell in tr:
                if cell.tag not in (q("t", "table-cell"), q("t", "covered-table-cell")):
                    continue
                kind = cell.get(q("o", "value-type"))
                if kind in ("float", "currency", "percentage"):
                    v = float(cell.get(q("o", "value"), "0"))
                    v = int(v) if v.is_integer() else v
                elif kind == "date":
                    v = cell.get(q("o", "date-value"))
                else:
                    paras = ["".join(p.itertext()) for p in cell.findall("x:p", ns)]
                    v = "\n".join(paras) if paras else None
                reps = int(cell.get(q("t", "number-columns-repeated"), "1"))
                if v is None and reps > 50:       # trailing empty columns
                    continue
                vals.extend([v] * min(reps, 200))
            rep_rows = int(tr.get(q("t", "number-rows-repeated"), "1"))
            if any(v not in (None, "") for v in vals):
                rows.extend([vals] * min(rep_rows, 1000))
        sheets.append(rows)
    return sheets


def _read_sheets(path: Path):
    """Return a list of sheets; each sheet is a list of rows (lists of cells)."""
    kind = _sniff(path)
    reader = {"xlsx": _sheets_xlsx, "xlsb": _sheets_xlsb, "ods": _sheets_ods,
              "xls": _sheets_xls, "html": _sheets_html, "xml": _sheets_xml,
              "csv": _sheets_csv}[kind]
    return reader(path)


def normalise_status(value) -> str:
    text = clean(value)
    return _STATUS.get(text.lower(), text.title() if text else "")


_ACCT_RE = re.compile(r"\d{6,20}")
_CONTEXT = {"solid": "sol", "scheme": "scheme", "branchid": "branch"}



def _header_mapping(row):
    """Column map if this row is a heading row, else None."""
    mapping = {}
    for col, cell in enumerate(row):
        f = _LOOKUP.get(_norm(cell))
        if f and f not in mapping:
            mapping[f] = col
    if "account_number" in mapping and len(mapping) >= 2:
        return mapping
    return None


def _value_right_of(row, col):
    """Value shown to the right of a label cell such as 'Scheme :'."""
    for cell in row[col + 1:]:
        text = clean(cell)
        if text:
            return text
    return ""


def _cell_at(rows, ref):
    """Text of a cell such as 'G12' ('' when the sheet is smaller)."""
    m = re.fullmatch(r"([A-Za-z]+)(\d+)", ref)
    col = 0
    for ch in m.group(1).upper():
        col = col * 26 + (ord(ch) - 64)
    try:
        return clean(rows[int(m.group(2)) - 1][col - 1])
    except (IndexError, TypeError):
        return ""


def pincode_from_sol(value) -> str:
    """G12 holds the Sol Id (for example 57322601). Leave off its last two
    digits to get the pincode (573226). Fewer than six digits -> ''."""
    digits = re.sub(r"\D", "", clean(value))
    if len(digits) < 6:
        return ""
    return digits[:-2] if len(digits) > 6 else digits


_OFFICE_WORD = re.compile(
    r"^[A-Za-z][A-Za-z0-9 .&'/-]{1,60}?\s(?:S\.?\s?O|H\.?\s?O|B\.?\s?O)\.?$", re.I)


def _plausible_office(text) -> bool:
    """Does this cell look like an office name (not a heading or a label)?"""
    text = clean(text)
    if not text or len(text) > 60 or not re.search(r"[A-Za-z]", text) or text.endswith(":"):
        return False
    key = _norm(text)
    return key not in _LOOKUP and key not in _CONTEXT


def _sol_lines(rows, limit=80):
    """(Sol Id, name beside it) for every 'Sol Id : 57322601  Office S.O' line."""
    for row in rows[:limit]:
        for col, c in enumerate(row[:10]):
            if _norm(c) == "solid":
                vals = _values_right_of(row, col)
                if vals:
                    yield vals[0], (vals[1] if len(vals) > 1 else "")
                break


def data_office_info(rows):
    """(office, pincode) of the office that updated the data.

    The office name is the text shown in column K beside the second 'Sol Id' line
    (it appears in row 18). It sits in a merged cell, and Excel keeps the text of
    a merged cell in its top-left cell - K17 - so column K rows 12 to 22 are
    searched, K18 first. If no 'xxxx S.O / H.O / B.O' name is found there, cell
    K18 is used when it holds a name, then the name written beside a 'Sol Id'
    value, then any such name above the column headings.

    The pincode is cell G12 (the Sol Id) without its last two digits; if G12 is
    empty, the first 'Sol Id' value of the report is used."""
    if not rows:
        return "", ""
    k_cells = [_cell_at(rows, f"K{r}") for r in (18, 17, 19, 16, 20, 15, 21, 14, 22, 13, 12)]
    office = next((c for c in k_cells if _OFFICE_WORD.match(c)), "")
    if not office and _plausible_office(k_cells[0]):
        office = k_cells[0]
    sols = list(_sol_lines(rows))
    if not office:
        office = next((n for _, n in sols if _plausible_office(n)), "")
    if not office:
        for row in rows[:80]:
            if _header_mapping(row):
                break
            office = next((clean(c) for c in row if _OFFICE_WORD.match(clean(c))), "")
            if office:
                break
    sol = _cell_at(rows, "G12")
    if len(re.sub(r"\D", "", sol)) < 6:
        sol = next((v for v, _ in sols if len(re.sub(r"\D", "", v)) >= 6), "")
    return office, pincode_from_sol(sol)


def _values_right_of(row, col):
    return [clean(c) for c in row[col + 1:] if clean(c)]
