"""
SQLite health checks, safe backups, and auto-restore for PythonAnywhere.

WAL + multi-worker web apps often corrupt SQLite on shared hosting. We:
  - Prefer DELETE journal mode (not WAL) unless SQLITE_JOURNAL_MODE=WAL
  - Keep rotating verified backups under SQLITE_BACKUP_DIR
  - Auto-restore from the newest good backup when the live file is corrupt
"""
from __future__ import annotations

import logging
import os
import shutil
import sqlite3
import time
from datetime import datetime
from pathlib import Path

logger = logging.getLogger(__name__)

SQLITE_MAGIC = b'SQLite format 3'
LATEST_BACKUP_NAME = 'db_backup_latest.sqlite3'


def sqlite_header_ok(path: Path) -> bool:
    try:
        if not path.is_file() or path.stat().st_size < 100:
            return False
        with path.open('rb') as f:
            return f.read(15) == SQLITE_MAGIC
    except OSError:
        return False


def sqlite_integrity_ok(path: Path) -> bool:
    if not sqlite_header_ok(path):
        return False
    try:
        conn = sqlite3.connect(f'file:{path}?mode=ro', uri=True, timeout=30)
        try:
            row = conn.execute('PRAGMA integrity_check').fetchone()
            return bool(row) and str(row[0]).lower() == 'ok'
        finally:
            conn.close()
    except sqlite3.Error:
        return False


def list_backup_candidates(backup_dir: Path) -> list[Path]:
    if not backup_dir.is_dir():
        return []
    files = []
    latest = backup_dir / LATEST_BACKUP_NAME
    if latest.is_file():
        files.append(latest)
    for p in sorted(backup_dir.glob('db_backup_*.sqlite3'), key=lambda x: x.stat().st_mtime, reverse=True):
        if p.name == LATEST_BACKUP_NAME:
            continue
        files.append(p)
    # de-dupe while preserving order
    seen: set[Path] = set()
    out: list[Path] = []
    for p in files:
        rp = p.resolve()
        if rp in seen:
            continue
        seen.add(rp)
        out.append(p)
    return out


def find_latest_good_backup(backup_dir: Path) -> Path | None:
    for p in list_backup_candidates(backup_dir):
        if sqlite_integrity_ok(p):
            return p
    return None


def convert_to_delete_journal(path: Path) -> None:
    """Checkpoint WAL (if any) and switch to DELETE journal — safer for multi-worker PA."""
    if not sqlite_header_ok(path):
        return
    conn = sqlite3.connect(str(path), timeout=60)
    try:
        try:
            conn.execute('PRAGMA wal_checkpoint(TRUNCATE)')
        except sqlite3.Error:
            pass
        conn.execute('PRAGMA journal_mode=DELETE')
        conn.commit()
    finally:
        conn.close()
    for suffix in ('-wal', '-shm', '-journal'):
        side = Path(str(path) + suffix)
        try:
            if side.is_file():
                side.unlink()
        except OSError:
            pass


def create_verified_backup(
    src: Path,
    backup_dir: Path,
    *,
    keep: int = 14,
    also_latest: bool = True,
) -> Path | None:
    """Atomic backup via sqlite3 backup API; only keeps verified copies."""
    if not sqlite_integrity_ok(src):
        logger.error('Refusing to back up corrupt/invalid SQLite: %s', src)
        return None
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    dest = backup_dir / f'db_backup_{stamp}.sqlite3'
    tmp = backup_dir / f'.db_backup_{stamp}.tmp'
    if tmp.exists():
        tmp.unlink()
    src_conn = sqlite3.connect(str(src), timeout=60)
    try:
        dst_conn = sqlite3.connect(str(tmp), timeout=60)
        try:
            with dst_conn:
                src_conn.backup(dst_conn)
        finally:
            dst_conn.close()
    finally:
        src_conn.close()

    if not sqlite_integrity_ok(tmp):
        try:
            tmp.unlink()
        except OSError:
            pass
        logger.error('Backup failed integrity check; discarded')
        return None

    convert_to_delete_journal(tmp)
    os.replace(tmp, dest)

    if also_latest:
        latest = backup_dir / LATEST_BACKUP_NAME
        latest_tmp = backup_dir / f'.{LATEST_BACKUP_NAME}.tmp'
        try:
            if latest_tmp.exists():
                latest_tmp.unlink()
            shutil.copy2(dest, latest_tmp)
            os.replace(latest_tmp, latest)
        except OSError as exc:
            logger.warning('Could not update %s: %s', LATEST_BACKUP_NAME, exc)

    # prune old stamped backups (keep newest N, never delete latest symlink/file by stamp rule)
    stamped = sorted(
        [p for p in backup_dir.glob('db_backup_*.sqlite3') if p.name != LATEST_BACKUP_NAME],
        key=lambda x: x.stat().st_mtime,
        reverse=True,
    )
    for old in stamped[max(0, int(keep)) :]:
        try:
            old.unlink()
        except OSError:
            pass
    return dest


def restore_sqlite_from_backup(backup: Path, live: Path) -> bool:
    if not sqlite_integrity_ok(backup):
        return False
    live.parent.mkdir(parents=True, exist_ok=True)
    broken = live.parent / f'db.sqlite3.BROKEN_{datetime.now().strftime("%Y%m%d_%H%M%S")}'
    if live.is_file():
        try:
            os.replace(live, broken)
        except OSError:
            shutil.copy2(live, broken)
            try:
                live.unlink()
            except OSError:
                pass
    for suffix in ('-wal', '-shm', '-journal'):
        side = Path(str(live) + suffix)
        try:
            if side.is_file():
                side.unlink()
        except OSError:
            pass
    tmp = live.parent / f'.db.sqlite3.restore_{int(time.time())}.tmp'
    shutil.copy2(backup, tmp)
    convert_to_delete_journal(tmp)
    if not sqlite_integrity_ok(tmp):
        try:
            tmp.unlink()
        except OSError:
            pass
        return False
    os.replace(tmp, live)
    logger.warning('Restored SQLite from backup %s -> %s (broken kept as %s)', backup, live, broken)
    return True


def ensure_sqlite_path_healthy(live: Path, backup_dir: Path, *, auto_restore: bool = True) -> tuple[bool, str]:
    """
    Ensure live SQLite is usable. Returns (ok, message).
    If corrupt and auto_restore, restores newest good backup.

    Fast path: header check only (no full integrity_check on every web worker start).
    Full integrity is used when selecting/creating backups.
    """
    live = Path(live)
    backup_dir = Path(backup_dir)

    if sqlite_header_ok(live):
        try:
            convert_to_delete_journal(live)
        except Exception as exc:  # noqa: BLE001
            logger.warning('journal convert failed (non-fatal): %s', exc)
        return True, f'OK {live}'

    msg = f'INVALID/corrupt SQLite at {live}'
    logger.error(msg)
    if not auto_restore:
        return False, msg

    backup = find_latest_good_backup(backup_dir)
    if not backup:
        return False, f'{msg}; no good backup in {backup_dir}'
    if restore_sqlite_from_backup(backup, live):
        return True, f'Restored from {backup}'
    return False, f'{msg}; restore from {backup} failed'


def ensure_default_sqlite_healthy() -> None:
    """Called from AppConfig.ready / deploy scripts. No-op for PostgreSQL."""
    if os.environ.get('SKIP_SQLITE_HEALTHCHECK', '').strip().lower() in ('1', 'true', 'yes'):
        return
    try:
        from django.conf import settings
    except Exception:
        return
    if not getattr(settings, 'configured', True):
        return
    db = settings.DATABASES.get('default') or {}
    engine = (db.get('ENGINE') or '')
    if 'sqlite3' not in engine:
        return
    name = db.get('NAME')
    if not name:
        return
    live = Path(name)
    backup_dir = Path(getattr(settings, 'SQLITE_BACKUP_DIR', live.parent / 'backups'))
    auto = getattr(settings, 'SQLITE_AUTO_RESTORE', True)
    if isinstance(auto, str):
        auto = auto.strip().lower() in ('1', 'true', 'yes', 'on')
    env_auto = os.environ.get('SQLITE_AUTO_RESTORE', '').strip().lower()
    if env_auto in ('0', 'false', 'no'):
        auto = False
    elif env_auto in ('1', 'true', 'yes'):
        auto = True
    ok, message = ensure_sqlite_path_healthy(live, backup_dir, auto_restore=bool(auto))
    if not ok:
        # Log loudly; do not raise here — raising in ready() breaks all manage.py commands.
        logger.error('SQLite health check failed: %s', message)
    else:
        logger.info('SQLite health: %s', message)
