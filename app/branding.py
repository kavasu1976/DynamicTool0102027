"""Names, developer note and logos used by the window and the HTML reports."""
from . import __version__
from . import assets_data

TOOL_NAME = "KAVASU Dynamic Tool for PostOffice Work"
TOOL_TITLE = "KAVASU Dynamic Tool for PostOffice Work"
TOOL_TAGLINE = "Half Margin Verification and PBNR Interest Addition"
# Shown just above the India Post logo (right side of the main window header)
VERSION_TEXT = "1.1  01-01-2027"
VERSION_LABEL = f"Version: {VERSION_TEXT}"
# Half Margin Verification has its own version and date
HMV_VERSION_LABEL = "Version: 2.1  01-01-2027"

DEVELOPER_NAME = "Sri Umesha H N"
DEVELOPER_ADDRESS = "LSGPA, Hassan Division, Karnataka Circle 573201"
TELEGRAM = "9449759640"
EMAIL = "skpumesha@gmail.com"
CALL_HOURS = "between 14:00 hrs to 15:00 hrs on any working days"
ISSUE_NOTE = ("Any issues in the tool must be reported by eMail to the "
              "address given above.")

_IMAGES = {
    "kavasu": assets_data.KAVASU_HEADER_PNG,       # software logo
    "indiapost": assets_data.INDIAPOST_HEADER_PNG,  # post office symbol
    "icon": assets_data.ICON_PNG,                   # window / .exe icon
}


def photo_data(which: str) -> str:
    """Base64 PNG text, ready for tkinter.PhotoImage(data=...)."""
    return _IMAGES[which]


def logo_data_uri(which: str) -> str:
    """Same image as a data: URI so HTML reports are single, self-contained files."""
    return "data:image/png;base64," + _IMAGES[which]


def developer_note_text() -> str:
    return "\n".join([
        f"Tool Name: {TOOL_NAME}",
        VERSION_LABEL,
        "",
        f"Developer Name: {DEVELOPER_NAME}",
        DEVELOPER_ADDRESS,
        "",
        "Contact:",
        f"Telegram: {TELEGRAM}",
        f"eMail: {EMAIL}",
        f"Calls: {CALL_HOURS}",
        "",
        ISSUE_NOTE,
    ])


def footer_line() -> str:
    return (f"Developed by {DEVELOPER_NAME}, {DEVELOPER_ADDRESS}  |  "
            f"Issues: eMail {EMAIL}")
