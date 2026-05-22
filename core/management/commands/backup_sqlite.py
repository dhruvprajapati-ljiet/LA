"""
Copy the default SQLite database to SQLITE_BACKUP_DIR using sqlite3 backup API.

Schedule on PythonAnywhere (e.g. weekly), then download copies from Files tab:

  cd /home/YOURUSER/attendance_portal && /home/YOURUSER/.virtualenvs/myenv/bin/python manage.py backup_sqlite

Optional: SQLITE_BACKUP_DIR=/home/YOURUSER/db_backups in .env
"""
import sqlite3
from datetime import datetime
from pathlib import Path

from django.conf import settings
from django.core.management.base import BaseCommand


class Command(BaseCommand):
    help = 'Create a timestamped SQLite backup of the default DATABASES["default"] file.'

    def add_arguments(self, parser):
        parser.add_argument(
            '--dest',
            type=str,
            default='',
            help='Explicit output file path (default: SQLITE_BACKUP_DIR/db_backup_YYYYMMDD_HHMMSS.sqlite3).',
        )

    def handle(self, *args, **options):
        if settings.DATABASES['default'].get('ENGINE') != 'django.db.backends.sqlite3':
            self.stderr.write(
                self.style.ERROR(
                    'Default database is not SQLite (use pg_dump or your host backup for PostgreSQL).'
                )
            )
            return
        name = settings.DATABASES['default'].get('NAME')
        if not name:
            self.stderr.write(self.style.ERROR('No DATABASES["default"]["NAME"] configured.'))
            return
        src_path = Path(name)
        if not src_path.is_file():
            self.stderr.write(self.style.ERROR(f'Source database not found: {src_path}'))
            return

        dest_arg = (options.get('dest') or '').strip()
        if dest_arg:
            dest = Path(dest_arg)
        else:
            out_dir = Path(getattr(settings, 'SQLITE_BACKUP_DIR', settings.BASE_DIR / 'backups'))
            out_dir.mkdir(parents=True, exist_ok=True)
            stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            dest = out_dir / f'db_backup_{stamp}.sqlite3'

        dest.parent.mkdir(parents=True, exist_ok=True)
        if dest.exists():
            self.stderr.write(self.style.ERROR(f'Refusing to overwrite existing file: {dest}'))
            return

        src = sqlite3.connect(str(src_path))
        try:
            dst = sqlite3.connect(str(dest))
            try:
                with dst:
                    src.backup(dst)
            finally:
                dst.close()
        finally:
            src.close()

        try:
            sz = dest.stat().st_size
        except OSError:
            sz = 0
        self.stdout.write(self.style.SUCCESS(f'Backup written: {dest} ({sz} bytes)'))
