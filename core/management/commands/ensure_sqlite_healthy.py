"""
Harden SQLite for PythonAnywhere and keep rotating backups.

  python manage.py ensure_sqlite_healthy
  python manage.py ensure_sqlite_healthy --backup
  python manage.py ensure_sqlite_healthy --no-restore
"""
from __future__ import annotations

from pathlib import Path

from django.conf import settings
from django.core.management.base import BaseCommand

from core.sqlite_health import create_verified_backup, ensure_sqlite_path_healthy


class Command(BaseCommand):
    help = 'Check live SQLite health; auto-restore from backup if corrupt; optional verified backup.'

    def add_arguments(self, parser):
        parser.add_argument(
            '--backup',
            action='store_true',
            help='Create a verified backup after the live DB is healthy.',
        )
        parser.add_argument(
            '--no-restore',
            action='store_true',
            help='Do not auto-restore from backup if corrupt.',
        )
        parser.add_argument(
            '--keep',
            type=int,
            default=14,
            help='How many stamped backups to keep (default 14).',
        )

    def handle(self, *args, **options):
        db = settings.DATABASES.get('default') or {}
        if 'sqlite3' not in (db.get('ENGINE') or ''):
            self.stdout.write('Default DB is not SQLite — nothing to do.')
            return
        live = Path(db['NAME'])
        backup_dir = Path(getattr(settings, 'SQLITE_BACKUP_DIR', settings.BASE_DIR / 'backups'))
        ok, message = ensure_sqlite_path_healthy(
            live,
            backup_dir,
            auto_restore=not options['no_restore'],
        )
        if ok:
            self.stdout.write(self.style.SUCCESS(message))
        else:
            self.stderr.write(self.style.ERROR(message))
            self.stderr.write(
                'Upload a valid db.sqlite3, or place a good file in backups/ as '
                'db_backup_latest.sqlite3, then re-run this command.'
            )
            raise SystemExit(1)

        if options['backup']:
            dest = create_verified_backup(live, backup_dir, keep=options['keep'])
            if dest:
                self.stdout.write(self.style.SUCCESS(f'Backup written: {dest}'))
            else:
                self.stderr.write(self.style.ERROR('Backup failed'))
                raise SystemExit(1)
