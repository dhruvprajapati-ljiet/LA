#!/usr/bin/env python3
"""
Add missing PythonAnywhere .env keys without overwriting secrets.

Run on the server after git pull:
  cd ~/attendance_portal && python scripts/ensure_pythonanywhere_env.py
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
ENV_PATH = ROOT / '.env'

# Keys to set only if missing (value used when key not present).
DEFAULTS = {
    'SQLITE_PATH': '/home/LJIET/attendance_portal/db.sqlite3',
    'SQLITE_BACKUP_DIR': '/home/LJIET/attendance_portal/backups',
    'SQLITE_JOURNAL_MODE': 'DELETE',
    'SQLITE_SYNCHRONOUS': 'FULL',
    'SQLITE_AUTO_RESTORE': '1',
    'ALLOWED_HOSTS': 'ljiet.pythonanywhere.com',
    'CSRF_TRUSTED_ORIGINS': 'https://ljiet.pythonanywhere.com',
    'SITE_URL': 'https://ljiet.pythonanywhere.com',
    'DEBUG': 'False',
}

# Remove wrong host casing if present (causes CSRF / DisallowedHost issues)
ALLOWED_HOSTS_FIX = {
    'LJIET.pythonanywhere.com': 'ljiet.pythonanywhere.com',
}

# Fix common typo: uppercase hostname does not match ljiet.pythonanywhere.com
ALLOWED_HOSTS_FIX = {
    'LJIET.pythonanywhere.com': 'ljiet.pythonanywhere.com',
}


def _parse_env(text: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for line in text.splitlines():
        line = line.strip()
        if not line or line.startswith('#') or '=' not in line:
            continue
        key, _, val = line.partition('=')
        out[key.strip()] = val.strip()
    return out


def _postgres_configured(data: dict[str, str]) -> bool:
    engine = (data.get('DB_ENGINE') or '').strip().lower()
    if engine in ('postgresql', 'postgres', 'pg'):
        return True
    url = (data.get('DATABASE_URL') or '').strip().lower()
    return url.startswith('postgres://') or url.startswith('postgresql://')


def main() -> int:
    if not ENV_PATH.is_file():
        print(f'No .env at {ENV_PATH}; copy deploy/pythonanywhere-ljiet.env.example to .env first.')
        return 1

    raw = ENV_PATH.read_text(encoding='utf-8')
    data = _parse_env(raw)
    changed = False
    lines = raw.splitlines()

    for key, val in DEFAULTS.items():
        if key == 'SQLITE_PATH' and _postgres_configured(data):
            print('Skipping SQLITE_PATH default (PostgreSQL configured in .env).')
            continue
        if key not in data:
            lines.append(f'{key}={val}')
            print(f'Added: {key}={val}')
            changed = True
            data[key] = val

    if data.get('ALLOWED_HOSTS') in ALLOWED_HOSTS_FIX:
        old = data['ALLOWED_HOSTS']
        new = ALLOWED_HOSTS_FIX[old]
        raw = '\n'.join(lines) + '\n'
        raw = re.sub(
            rf'^ALLOWED_HOSTS={re.escape(old)}\s*$',
            f'ALLOWED_HOSTS={new}',
            raw,
            flags=re.MULTILINE,
        )
        lines = raw.splitlines()
        print(f'Fixed ALLOWED_HOSTS: {old} -> {new}')
        changed = True

    if changed:
        ENV_PATH.write_text('\n'.join(lines).rstrip() + '\n', encoding='utf-8')
        print(f'Updated {ENV_PATH}')
    else:
        print('.env already has required PythonAnywhere keys.')
    return 0


if __name__ == '__main__':
    sys.exit(main())
