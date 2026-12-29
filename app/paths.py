"""Where the app keeps its data, backups and reports."""
import os
from pathlib import Path

APP_NAME = "SilentSBAccounts"          # data folder name (kept so old data is found)
BACKUP_FOLDER_NAME = "KAVASU"          # Desktop/KAVASU            - backups
REPORTS_FOLDER_NAME = "KAVASU Reports"  # Desktop/KAVASU Reports    - all HTML reports


def data_dir() -> Path:
    """Per-user data folder. Override with env var SILENT_SB_DATA_DIR."""
    override = os.environ.get("SILENT_SB_DATA_DIR")
    if override:
        p = Path(override)
    elif os.name == "nt":
        base = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
        p = Path(base) / APP_NAME
    else:
        p = Path.home() / f".{APP_NAME.lower()}"
    p.mkdir(parents=True, exist_ok=True)
    return p


def db_path() -> Path:
    return data_dir() / "silent_sb.db"


def desktop_dir() -> Path:
    """The user's real Desktop folder (also when it has been moved)."""
    if os.environ.get("SILENT_SB_DATA_DIR"):          # tests / portable use
        p = data_dir() / "Desktop"
    elif os.name == "nt":
        p = None
        try:
            import ctypes
            buf = ctypes.create_unicode_buffer(260)
            # 0x10 = CSIDL_DESKTOPDIRECTORY
            if ctypes.windll.shell32.SHGetFolderPathW(None, 0x10, None, 0, buf) == 0:
                p = Path(buf.value)
        except Exception:
            p = None
        if not p:
            p = Path.home() / "Desktop"
    else:
        p = Path.home() / "Desktop"
    p.mkdir(parents=True, exist_ok=True)
    return p


def backup_dir() -> Path:
    """Desktop/KAVASU - created on first use."""
    p = desktop_dir() / BACKUP_FOLDER_NAME
    p.mkdir(parents=True, exist_ok=True)
    return p


def reports_dir() -> Path:
    """Desktop/KAVASU Reports - every HTML report is saved here."""
    p = desktop_dir() / REPORTS_FOLDER_NAME
    p.mkdir(parents=True, exist_ok=True)
    return p
