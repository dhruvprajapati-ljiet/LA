"""Safety net: add faculty_show_daily_risky_student if missing (e.g. partial deploy)."""

from django.db import migrations


def _column_names(cursor, table):
    cursor.execute(f'PRAGMA table_info({table})')
    return {row[1] for row in cursor.fetchall()}


def ensure_faculty_show_daily_risky_column(apps, schema_editor):
    connection = schema_editor.connection
    if connection.vendor != 'sqlite':
        Department = apps.get_model('core', 'Department')
        field = Department._meta.get_field('faculty_show_daily_risky_student')
        table = Department._meta.db_table
        with connection.cursor() as cursor:
            if 'faculty_show_daily_risky_student' in _column_names(cursor, table):
                return
        schema_editor.add_field(Department, field)
        return

    with connection.cursor() as cursor:
        if 'faculty_show_daily_risky_student' in _column_names(cursor, 'core_department'):
            return
        cursor.execute(
            'ALTER TABLE core_department '
            'ADD COLUMN faculty_show_daily_risky_student bool NOT NULL DEFAULT 0'
        )


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0088_daily_risky_default_off'),
    ]

    operations = [
        migrations.RunPython(
            ensure_faculty_show_daily_risky_column,
            migrations.RunPython.noop,
        ),
    ]
