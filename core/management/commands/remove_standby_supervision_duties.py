"""Delete supervision duties imported for standby (SB) faculty rows."""
from django.core.management.base import BaseCommand

from core.models import SupervisionDuty
from core.supervision_excel import supervision_duty_is_standby


class Command(BaseCommand):
    help = 'Remove existing SupervisionDuty rows marked as standby (SB) in the sheet.'

    def add_arguments(self, parser):
        parser.add_argument(
            '--dry-run',
            action='store_true',
            help='Show how many rows would be deleted without writing to the database.',
        )

    def handle(self, *args, **options):
        dry = options['dry_run']
        qs = SupervisionDuty.objects.select_related('faculty', 'original_faculty').all()
        to_delete = [d.pk for d in qs if supervision_duty_is_standby(d)]
        if not to_delete:
            self.stdout.write(self.style.SUCCESS('No standby (SB) supervision duties found.'))
            return
        if dry:
            self.stdout.write(
                f'Would delete {len(to_delete)} standby (SB) supervision duty row(s).'
            )
            return
        deleted, _ = SupervisionDuty.objects.filter(pk__in=to_delete).delete()
        self.stdout.write(
            self.style.SUCCESS(f'Deleted {deleted} standby (SB) supervision duty row(s).')
        )
