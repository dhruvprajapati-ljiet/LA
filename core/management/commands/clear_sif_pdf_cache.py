"""
Remove on-disk SIF PDF cache files (BASE_DIR/.cache/sif_pdf/).

On PythonAnywhere free tier, schedule weekly, e.g.:

  cd /home/YOURUSER/attendance_portal && /home/YOURUSER/.virtualenvs/myenv/bin/python manage.py clear_sif_pdf_cache
"""
from pathlib import Path

from django.conf import settings
from django.core.management.base import BaseCommand


class Command(BaseCommand):
    help = 'Delete cached SIF PDF files under .cache/sif_pdf/ (frees disk quota).'

    def add_arguments(self, parser):
        parser.add_argument(
            '--dry-run',
            action='store_true',
            help='List files that would be deleted without removing them.',
        )

    def handle(self, *args, **options):
        base = Path(getattr(settings, 'BASE_DIR', '.')) / '.cache' / 'sif_pdf'
        if not base.is_dir():
            self.stdout.write(f'Nothing to do — {base} does not exist.')
            return

        paths = sorted(p for p in base.iterdir() if p.is_file())
        if not paths:
            self.stdout.write(f'No files in {base}.')
            return

        dry = options['dry_run']
        total = 0
        for p in paths:
            try:
                sz = p.stat().st_size
            except OSError:
                sz = 0
            total += sz
            if dry:
                self.stdout.write(f'Would delete {p.name} ({sz} bytes)')
            else:
                try:
                    p.unlink()
                    self.stdout.write(f'Deleted {p.name} ({sz} bytes)')
                except OSError as e:
                    self.stderr.write(self.style.ERROR(f'{p}: {e}'))

        if dry:
            self.stdout.write(self.style.WARNING(f'Dry run: {len(paths)} file(s), ~{total} bytes total.'))
        else:
            self.stdout.write(self.style.SUCCESS(f'Removed {len(paths)} file(s), ~{total} bytes freed.'))
