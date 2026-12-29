"""Small helpers shared by the other modules."""
import re
from datetime import date, datetime, timedelta

_DATE_FORMATS = (
    "%d-%b-%y", "%d-%b-%Y", "%d-%m-%Y", "%d/%m/%Y",
    "%Y-%m-%d", "%d-%m-%y", "%d/%m/%y", "%d.%m.%Y",
)


def safe_filename(name, default="KAVASU"):
    """An office name made safe for a Windows file name: 'Bhuvanahalli S.O' becomes
    'Bhuvanahalli_S.O'."""
    text = re.sub(r'[\\/:*?"<>|\x00-\x1f]+', " ", str(name or ""))
    text = re.sub(r"\s+", "_", text.strip()).strip("._")
    return text[:60] or default


def parse_date(value):
    """Return an ISO date string (YYYY-MM-DD) or None. Accepts Excel dates and
    text such as 31-MAR-26, 31-03-2026, 31/03/2026, 2026-03-31."""
    if value is None:
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if 20000 <= value <= 80000:                     # Excel serial date
            return (date(1899, 12, 30) + timedelta(days=int(value))).isoformat()
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    text = str(value).strip()
    if not text:
        return None
    candidates = [text]
    if re.match(r"^\d{4}-\d{2}-\d{2}[T ]", text):      # 2026-03-31T00:00:00
        candidates.append(text[:10])
    if " " in text:                                    # 31-03-2026 10:15:00
        candidates.append(text.split()[0])
    for cand in candidates:
        for fmt in _DATE_FORMATS:
            try:
                return datetime.strptime(cand, fmt).date().isoformat()
            except ValueError:
                continue
    return None


def fmt_date(iso):
    """ISO date -> DD-MM-YYYY for display ('' when empty)."""
    if not iso:
        return ""
    try:
        return datetime.strptime(iso, "%Y-%m-%d").strftime("%d-%m-%Y")
    except ValueError:
        return str(iso)


def clean(value) -> str:
    """Cell value -> trimmed text. Whole-number floats lose the trailing .0."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return " ".join(str(value).split())


def to_float(value):
    if value is None or value == "":
        return None
    try:
        return float(str(value).replace(",", "").strip())
    except ValueError:
        return None


def today_display() -> str:
    return date.today().strftime("%d-%m-%Y")
