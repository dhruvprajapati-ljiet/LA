#!/usr/bin/env python3
"""
Add core_department.faculty_show_daily_risky_student on every known SQLite file if missing.

Run on PythonAnywhere when Bash shows column OK but the website still errors
(different db file used by web workers).

  cd ~/attendance_portal
  python scripts/repair_sqlite_daily_risky_column.py
"""
from __future__ import annotations

import sqlite3
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

# Default paths for LJIET; extend via argv
DEFAULT_PATHS = [
    ROOT / 'db.sqlite3',
    Path('/home/LJIET/attendance_portal/db.sqlite3'),
    Path('/home/LJIET/Attendance/db.sqlite3'),
]


def repair(path: Path) -> bool:
    if not path.is_file():
        print(f'skip (not found): {path}')
        return False
    conn = sqlite3.connect(path)
    try:
        cur = conn.cursor()
        cur.execute('PRAGMA table_info(core_department)')
        cols = {row[1] for row in cur.fetchall()}
        if not cols:
            print(f'skip (no core_department table): {path}')
            return False
        if 'faculty_show_daily_risky_student' in cols:
            print(f'OK: {path}')
            return True
        cur.execute(
            'ALTER TABLE core_department '
            'ADD COLUMN faculty_show_daily_risky_student INTEGER NOT NULL DEFAULT 0'
        )
        conn.commit()
        try:
            cur.execute('PRAGMA wal_checkpoint(FULL)')
        except sqlite3.Error:
            pass
        print(f'FIXED (column added): {path}')
        return True
    finally:
        conn.close()


def main() -> int:
    paths = [Path(p) for p in sys.argv[1:]] if len(sys.argv) > 1 else DEFAULT_PATHS
    seen: set[Path] = set()
    fixed_any = False
    for raw in paths:
        p = raw.resolve()
        if p in seen:
            continue
        seen.add(p)
        if repair(p):
            fixed_any = True
    if not fixed_any:
        print('No database files were repaired. Check paths and run migrate.')
        return 1
    print('Done. Reload the PythonAnywhere web app.')
    return 0


if __name__ == '__main__':
    sys.exit(main())
