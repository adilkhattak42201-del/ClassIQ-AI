"""Daily, consistent copies of ClassIQ AI's SQLite databases.

Uses SQLite's own backup API, so a copy is safe even if the database is in
use. Each database is verified before it replaces anything, and only the
newest `keep` daily folders are kept.
"""

import os
import shutil
import sqlite3
from datetime import datetime
from pathlib import Path


def _copy_database(source, destination):
    """Copy one database safely. Returns (ok, message)."""
    source = Path(source).resolve()
    temp = destination.with_name(destination.name + ".tmp")
    if temp.exists():
        temp.unlink()
    source_connection = None
    target_connection = None
    try:
        source_connection = sqlite3.connect(source.as_uri() + "?mode=ro", uri=True, timeout=10)
        target_connection = sqlite3.connect(str(temp))
        source_connection.backup(target_connection)
        result = target_connection.execute("PRAGMA integrity_check").fetchone()
        if not result or result[0] != "ok":
            raise RuntimeError("copy failed the integrity check")
    except Exception as error:
        for connection in (target_connection, source_connection):
            if connection is not None:
                connection.close()
        if temp.exists():
            temp.unlink()
        return False, str(error)
    target_connection.close()
    source_connection.close()
    os.replace(temp, destination)
    return True, f"{destination.stat().st_size} bytes"


def backup_databases(data_dir, backup_root, refresh=False, keep=30, today=None):
    """Back up every *.db in data_dir into backup_root/AUTO_<date>/.

    Returns a list of (database name, ok, message).
    """
    data_dir = Path(data_dir).resolve()
    backup_root = Path(backup_root).resolve()
    databases = sorted(data_dir.glob("*.db")) if data_dir.is_dir() else []
    if not databases:
        return []

    day = (today or datetime.now()).strftime("%Y-%m-%d")
    target_dir = backup_root / f"AUTO_{day}"
    target_dir.mkdir(parents=True, exist_ok=True)

    report = []
    for database in databases:
        destination = target_dir / database.name
        if destination.exists() and not refresh:
            report.append((database.name, True, "already backed up today"))
            continue
        ok, message = _copy_database(database, destination)
        report.append((database.name, ok, message))

    folders = sorted(
        (item for item in backup_root.glob("AUTO_*") if item.is_dir()),
        key=lambda item: item.name, reverse=True
    )
    for old_folder in folders[keep:]:
        shutil.rmtree(old_folder, ignore_errors=True)

    return report
