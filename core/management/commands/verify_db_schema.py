"""Print whether recent migration columns exist on the active database."""

from django.core.management.base import BaseCommand
from django.db import connection


CHECKS = [
    ('core_department', 'faculty_show_daily_risky_student'),
    ('core_department', 'faculty_show_risk_student_info_dual'),
    ('core_department', 'faculty_show_suggestion_feedback'),
    ('core_faculty', 'designation'),
    ('core_faculty', 'qualification'),
    ('core_faculty', 'mobile_no'),
    ('core_faculty', 'date_of_joining'),
]


class Command(BaseCommand):
    help = 'Verify SQLite columns from migrations 0080–0089 exist.'

    def handle(self, *args, **options):
        db_name = connection.settings_dict.get('NAME')
        self.stdout.write(f'Database: {db_name}')
        ok = True
        with connection.cursor() as cur:
            for table, column in CHECKS:
                cur.execute(f'PRAGMA table_info({table})')
                cols = {r[1] for r in cur.fetchall()}
                present = column in cols
                if not present:
                    ok = False
                style = self.style.SUCCESS if present else self.style.ERROR
                self.stdout.write(style(f'  {table}.{column}: {"YES" if present else "MISSING"}'))
        if not ok:
            self.stdout.write(self.style.WARNING('Run: python scripts/repair_sqlite_schema.py'))
        else:
            self.stdout.write(self.style.SUCCESS('Schema OK.'))
