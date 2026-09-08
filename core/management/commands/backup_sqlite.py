"""
Copy the default SQLite database to SQLITE_BACKUP_DIR using sqlite3 backup API.

Schedule on PythonAnywhere (Tasks / daily):

  cd /home/LJIET/attendance_portal && \\
    /home/LJIET/.virtualenvs/myenv/bin/python manage.py backup_sqlite

Or: bash scripts/pa_daily_sqlite_backup.sh

Optional: SQLITE_BACKUP_DIR=/home/LJIET/attendance_portal/backups in .env
"""
from pathlib import Path

from django.conf import settings
from django.core.management.base import BaseCommand

from core.sqlite_health import create_verified_backup, ensure_sqlite_path_healthy


class Command(BaseCommand):
    help = 'Create a verified timestamped SQLite backup (and update db_backup_latest.sqlite3).'

    def add_arguments(self, parser):
        parser.add_argument(
            '--dest',
            type=str,
            default='',
            help='Explicit output file path (skips rotation / latest update).',
        )
        parser.add_argument(
            '--keep',
            type=int,
            default=14,
            help='How many stamped backups to keep (default 14).',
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
        backup_dir = Path(getattr(settings, 'SQLITE_BACKUP_DIR', settings.BASE_DIR / 'backups'))

        ok, message = ensure_sqlite_path_healthy(src_path, backup_dir, auto_restore=True)
        if not ok:
            self.stderr.write(self.style.ERROR(message))
            raise SystemExit(1)

        dest_arg = (options.get('dest') or '').strip()
        if dest_arg:
            from datetime import datetime
            import os
            import sqlite3

            dest = Path(dest_arg)
            dest.parent.mkdir(parents=True, exist_ok=True)
            if dest.exists():
                self.stderr.write(self.style.ERROR(f'Refusing to overwrite existing file: {dest}'))
                return
            tmp = dest.with_suffix(dest.suffix + f'.tmp_{datetime.now().strftime("%H%M%S")}')
            src = sqlite3.connect(str(src_path))
            try:
                dst = sqlite3.connect(str(tmp))
                try:
                    with dst:
                        src.backup(dst)
                finally:
                    dst.close()
            finally:
                src.close()
            os.replace(tmp, dest)
            self.stdout.write(self.style.SUCCESS(f'Backup written: {dest} ({dest.stat().st_size} bytes)'))
            return

        dest = create_verified_backup(src_path, backup_dir, keep=int(options['keep']))
        if not dest:
            self.stderr.write(self.style.ERROR('Backup failed (source invalid or integrity check failed).'))
            raise SystemExit(1)
        self.stdout.write(self.style.SUCCESS(f'Backup written: {dest} ({dest.stat().st_size} bytes)'))
        self.stdout.write(f'Latest pointer: {backup_dir / "db_backup_latest.sqlite3"}')
