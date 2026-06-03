#!/usr/bin/env python3
"""
Add missing SQLite columns when django_migrations is ahead of the real schema.

Run on PythonAnywhere:
  cd ~/attendance_portal
  source ~/.virtualenvs/myenv/bin/activate
  python scripts/repair_sqlite_schema.py
  python manage.py migrate
"""
from __future__ import annotations

import sqlite3
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

DEFAULT_DB = Path('/home/LJIET/attendance_portal/db.sqlite3')

# (table, column, SQLite column definition)
PATCHES = [
    ('core_faculty', 'mobile_no', 'varchar(20) NOT NULL DEFAULT ""'),
    ('core_faculty', 'date_of_joining', 'date NULL'),
    ('core_faculty', 'designation', 'varchar(200) NOT NULL DEFAULT ""'),
    ('core_faculty', 'qualification', 'varchar(300) NOT NULL DEFAULT ""'),
    ('core_faculty', 'profile_photo', 'varchar(100) NULL'),
    ('core_department', 'faculty_show_daily_risky_student', 'bool NOT NULL DEFAULT 0'),
    ('core_department', 'faculty_show_risk_student_info_dual', 'bool NOT NULL DEFAULT 0'),
    ('core_department', 'faculty_show_suggestion_feedback', 'bool NOT NULL DEFAULT 0'),
    ('core_admissionyear', 'sif_batch_end_year', 'varchar(4) NOT NULL DEFAULT ""'),
    ('core_admissionyear', 'sif_admission_type', 'varchar(10) NOT NULL DEFAULT "regular"'),
]


def _table_exists(cur: sqlite3.Cursor, table: str) -> bool:
    cur.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name=? LIMIT 1",
        (table,),
    )
    return cur.fetchone() is not None


def _columns(cur: sqlite3.Cursor, table: str) -> set[str]:
    cur.execute(f'PRAGMA table_info({table})')
    return {row[1] for row in cur.fetchall()}


def repair_db(path: Path) -> int:
    if not path.is_file():
        print(f'skip (not found): {path}')
        return 0
    conn = sqlite3.connect(path)
    fixed = 0
    try:
        cur = conn.cursor()
        for table, column, col_def in PATCHES:
            if not _table_exists(cur, table):
                print(f'skip (no table {table}): {path}')
                continue
            cols = _columns(cur, table)
            if column in cols:
                print(f'OK  {table}.{column}')
                continue
            cur.execute(f'ALTER TABLE {table} ADD COLUMN {column} {col_def}')
            conn.commit()
            print(f'FIX {table}.{column}')
            fixed += 1
        try:
            cur.execute('PRAGMA wal_checkpoint(FULL)')
        except sqlite3.Error:
            pass
    finally:
        conn.close()
    return fixed


def main() -> int:
    paths = [Path(p) for p in sys.argv[1:]] if len(sys.argv) > 1 else [ROOT / 'db.sqlite3', DEFAULT_DB]
    seen: set[Path] = set()
    total = 0
    for raw in paths:
        p = raw.resolve()
        if p in seen:
            continue
        seen.add(p)
        print(f'--- {p} ---')
        total += repair_db(p)
    print('')
    if total:
        print(f'Added {total} column(s). Run: python manage.py migrate')
    else:
        print('All patched columns present.')
    print('Reload the PythonAnywhere web app.')
    return 0


if __name__ == '__main__':
    sys.exit(main())
