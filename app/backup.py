"""Time-stamped database backups and restore."""
import sqlite3
from datetime import datetime
from pathlib import Path

from . import db, paths
from .utils import safe_filename


def backup_db(con, dest_dir=None, tag="") -> Path:
    """Copy the database to Office Name + date + time, for example
    Bhuvanahalli_S.O_20261124_150311.db (the office name is the one read from K17).
    `tag` (e.g. BeforeImport) is added after the office name for automatic safety copies."""
    dest = Path(dest_dir) if dest_dir else paths.backup_dir()
    dest.mkdir(parents=True, exist_ok=True)
    base = safe_filename(db.own_office_name(con))
    if tag:
        base += f"_{tag}"
    base += f"_{datetime.now():%Y%m%d_%H%M%S}"
    out = dest / f"{base}.db"
    n = 2
    while out.exists():
        out = dest / f"{base}_{n}.db"
        n += 1
    target = sqlite3.connect(str(out))
    try:
        con.backup(target)
    finally:
        target.close()
    return out


def list_backups(dest_dir=None):
    d = Path(dest_dir) if dest_dir else paths.backup_dir()
    return sorted(d.glob("*.db"), reverse=True)


def restore_db(con, backup_file) -> Path:
    """Replace the live database with a backup. A safety copy of the current
    data is made first; its path is returned."""
    backup_file = Path(backup_file)
    src = sqlite3.connect(str(backup_file))
    try:
        tables = {r[0] for r in src.execute(
            "SELECT name FROM sqlite_master WHERE type='table'")}
        if "office_settings" not in tables:
            raise ValueError("This file is not a KAVASU Dynamic Tool backup.")
        safety = backup_db(con, tag="BeforeRestore")
        src.backup(con)
        db.ensure_schema(con)        # add tables that older backups lack
    finally:
        src.close()
    return safety
