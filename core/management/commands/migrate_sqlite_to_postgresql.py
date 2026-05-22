"""
Copy all data from a SQLite file into the configured PostgreSQL database.

Prerequisites:
  - .env points default DB to PostgreSQL (DATABASE_URL or DB_ENGINE=postgresql).
  - Empty PostgreSQL database (or use --flush to wipe target first).
  - pip install psycopg[binary]

Usage:
  python manage.py migrate_sqlite_to_postgresql
  python manage.py migrate_sqlite_to_postgresql --sqlite-path db.sqlite3 --flush
"""
from __future__ import annotations

import tempfile
from pathlib import Path

from django.conf import settings
from django.core.management import call_command
from django.core.management.base import BaseCommand, CommandError


class Command(BaseCommand):
    help = 'Export SQLite db.sqlite3 and load into PostgreSQL (default database).'

    def add_arguments(self, parser):
        parser.add_argument(
            '--sqlite-path',
            default='',
            help='Path to SQLite file (default: project db.sqlite3).',
        )
        parser.add_argument(
            '--flush',
            action='store_true',
            help='Flush PostgreSQL tables before import (destructive).',
        )
        parser.add_argument(
            '--noinput',
            action='store_true',
            help='Do not ask for confirmation when using --flush.',
        )

    def handle(self, *args, **options):
        default = settings.DATABASES['default']
        if default.get('ENGINE') != 'django.db.backends.postgresql':
            raise CommandError(
                'Default database is not PostgreSQL. Set DATABASE_URL or DB_ENGINE=postgresql in .env first.'
            )

        base = Path(settings.BASE_DIR)
        sqlite_path = Path(options['sqlite_path']) if options['sqlite_path'] else base / 'db.sqlite3'
        if not sqlite_path.is_file():
            raise CommandError(f'SQLite file not found: {sqlite_path}')

        if options['flush']:
            if not options['noinput']:
                confirm = input('Flush ALL data in PostgreSQL? Type yes: ')
                if confirm.strip().lower() != 'yes':
                    self.stdout.write('Aborted.')
                    return
            self.stdout.write('Flushing PostgreSQL…')
            call_command('flush', '--noinput')

        self.stdout.write('Applying migrations on PostgreSQL…')
        call_command('migrate', '--noinput')

        settings.DATABASES['sqlite_source'] = {
            'ENGINE': 'django.db.backends.sqlite3',
            'NAME': sqlite_path,
            'OPTIONS': {'timeout': 30},
        }

        excludes = ['contenttypes', 'auth.Permission']
        with tempfile.NamedTemporaryFile(
            mode='w+',
            suffix='.json',
            delete=False,
            encoding='utf-8',
        ) as tmp:
            dump_path = Path(tmp.name)

        self.stdout.write(f'Exporting from {sqlite_path}…')
        with open(dump_path, 'w', encoding='utf-8') as out:
            call_command(
                'dumpdata',
                database='sqlite_source',
                natural_foreign=True,
                natural_primary=True,
                indent=2,
                stdout=out,
                exclude=excludes,
            )

        self.stdout.write('Importing into PostgreSQL (may take several minutes)…')
        call_command('loaddata', str(dump_path))

        dump_path.unlink(missing_ok=True)
        del settings.DATABASES['sqlite_source']

        self.stdout.write(self.style.SUCCESS('Import finished.'))
        self.stdout.write(
            'Run sequence reset if you see duplicate-key errors on new rows:\n'
            '  python manage.py sqlsequencereset accounts core auth | python manage.py dbshell'
        )
