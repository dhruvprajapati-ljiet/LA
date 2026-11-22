"""
Database configuration: SQLite (default) or PostgreSQL via environment.

Set either:
  DATABASE_URL=postgres://USER:PASSWORD@HOST:PORT/DBNAME
or:
  DB_ENGINE=postgresql
  POSTGRES_DB=attendance_portal
  POSTGRES_USER=...
  POSTGRES_PASSWORD=...
  POSTGRES_HOST=127.0.0.1
  POSTGRES_PORT=5432
"""
from __future__ import annotations

import os
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlparse


def _postgres_ssl_options() -> dict:
    """SSL for external hosts (Neon, Supabase, etc.). Set POSTGRES_SSLMODE=require in .env."""
    sslmode = (os.environ.get('POSTGRES_SSLMODE') or '').strip()
    return {'sslmode': sslmode} if sslmode else {}


def _postgres_options_from_url_query(query: str) -> dict:
    if not query:
        return {}
    q = parse_qs(query, keep_blank_values=True)
    opts = {}
    if 'sslmode' in q and q['sslmode'][0]:
        opts['sslmode'] = q['sslmode'][0]
    return opts


def _postgres_from_url(url: str) -> dict:
    parsed = urlparse(url)
    if parsed.scheme not in ('postgres', 'postgresql'):
        raise ValueError(f'Unsupported DATABASE_URL scheme: {parsed.scheme!r}')
    db_name = (parsed.path or '/').lstrip('/') or 'postgres'
    options = _postgres_options_from_url_query(parsed.query) or _postgres_ssl_options()
    return {
        'ENGINE': 'django.db.backends.postgresql',
        'NAME': db_name,
        'USER': unquote(parsed.username or ''),
        'PASSWORD': unquote(parsed.password or ''),
        'HOST': parsed.hostname or '127.0.0.1',
        'PORT': str(parsed.port or 5432),
        'CONN_MAX_AGE': int(os.environ.get('POSTGRES_CONN_MAX_AGE', '60')),
        'OPTIONS': options,
    }


def _postgres_from_env() -> dict:
    return {
        'ENGINE': 'django.db.backends.postgresql',
        'NAME': os.environ.get('POSTGRES_DB', 'attendance_portal'),
        'USER': os.environ.get('POSTGRES_USER', 'postgres'),
        'PASSWORD': os.environ.get('POSTGRES_PASSWORD', ''),
        'HOST': os.environ.get('POSTGRES_HOST', '127.0.0.1'),
        'PORT': os.environ.get('POSTGRES_PORT', '5432'),
        'CONN_MAX_AGE': int(os.environ.get('POSTGRES_CONN_MAX_AGE', '60')),
        'OPTIONS': _postgres_ssl_options(),
    }


def sqlite_database(base_dir: Path) -> dict:
    name = os.environ.get('SQLITE_PATH', '').strip()
    db_path = Path(name) if name else base_dir / 'db.sqlite3'
    return {
        'ENGINE': 'django.db.backends.sqlite3',
        'NAME': db_path,
        'OPTIONS': {
            # Wait longer under multi-worker PA load (Saturday risk-save / attendance spikes).
            'timeout': int(os.environ.get('SQLITE_TIMEOUT', '60')),
        },
    }


def build_databases(base_dir: Path) -> dict:
    # Explicit SQLITE_PATH wins over DATABASE_URL (PythonAnywhere web vs Bash mismatch).
    sqlite_path = (os.environ.get('SQLITE_PATH') or '').strip()
    if sqlite_path:
        cfg = sqlite_database(base_dir)
        cfg['NAME'] = Path(sqlite_path)
        return {'default': cfg}

    url = (os.environ.get('DATABASE_URL') or '').strip()
    if url:
        if url.startswith('sqlite'):
            # sqlite:///db.sqlite3 or sqlite:///absolute/path.db
            parsed = urlparse(url)
            rel = (parsed.path or '').lstrip('/')
            if rel:
                db_path = Path(rel)
                if not db_path.is_absolute():
                    db_path = base_dir / rel
            else:
                db_path = base_dir / 'db.sqlite3'
            cfg = sqlite_database(base_dir)
            cfg['NAME'] = db_path
            return {'default': cfg}
        if url.startswith('postgres'):
            return {'default': _postgres_from_url(url)}

    engine = (os.environ.get('DB_ENGINE') or 'sqlite').strip().lower()
    if engine in ('postgresql', 'postgres', 'pg'):
        return {'default': _postgres_from_env()}
    return {'default': sqlite_database(base_dir)}


def sqlite_source_database(base_dir: Path, sqlite_path: Path | None = None) -> dict:
    """Secondary SQLite connection for one-off imports (management command only)."""
    path = sqlite_path or (base_dir / 'db.sqlite3')
    return {
        'default': build_databases(base_dir)['default'],
        'sqlite_source': {
            'ENGINE': 'django.db.backends.sqlite3',
            'NAME': path,
            'OPTIONS': {'timeout': 30},
        },
    }
