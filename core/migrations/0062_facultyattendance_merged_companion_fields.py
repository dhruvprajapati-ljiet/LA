# Generated manually: DB may already have these columns from a partial install.

from django.db import migrations, models
import django.db.models.deletion


def _ensure_merged_companion_columns(apps, schema_editor):
    connection = schema_editor.connection
    table = 'core_facultyattendance'
    if connection.vendor == 'sqlite':
        with connection.cursor() as cursor:
            cursor.execute(f'PRAGMA table_info({table})')
            existing = {row[1] for row in cursor.fetchall()}
        with connection.cursor() as cursor:
            if 'merged_companion_absent_reasons' not in existing:
                cursor.execute(
                    f"ALTER TABLE {table} ADD COLUMN merged_companion_absent_reasons TEXT NOT NULL DEFAULT ''"
                )
            if 'merged_companion_absent_roll_numbers' not in existing:
                cursor.execute(
                    f"ALTER TABLE {table} ADD COLUMN merged_companion_absent_roll_numbers TEXT NOT NULL DEFAULT ''"
                )
            if 'merged_companion_batch_id' not in existing:
                cursor.execute(
                    f'ALTER TABLE {table} ADD COLUMN merged_companion_batch_id bigint NULL REFERENCES core_batch(id)'
                )
        return
    if connection.vendor == 'postgresql':
        with connection.cursor() as cursor:
            cursor.execute(
                """
                SELECT column_name FROM information_schema.columns
                WHERE table_schema = 'public' AND table_name = %s
                """,
                [table],
            )
            existing = {row[0] for row in cursor.fetchall()}
        with connection.cursor() as cursor:
            if 'merged_companion_absent_reasons' not in existing:
                cursor.execute(
                    f"ALTER TABLE {table} ADD COLUMN merged_companion_absent_reasons TEXT NOT NULL DEFAULT ''"
                )
            if 'merged_companion_absent_roll_numbers' not in existing:
                cursor.execute(
                    f"ALTER TABLE {table} ADD COLUMN merged_companion_absent_roll_numbers TEXT NOT NULL DEFAULT ''"
                )
            if 'merged_companion_batch_id' not in existing:
                cursor.execute(
                    f'ALTER TABLE {table} ADD COLUMN merged_companion_batch_id bigint NULL REFERENCES core_batch(id) DEFERRABLE INITIALLY DEFERRED'
                )


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0061_lecture_merge'),
    ]

    operations = [
        migrations.SeparateDatabaseAndState(
            state_operations=[
                migrations.AddField(
                    model_name='facultyattendance',
                    name='merged_companion_batch',
                    field=models.ForeignKey(
                        blank=True,
                        null=True,
                        on_delete=django.db.models.deletion.SET_NULL,
                        related_name='+',
                        to='core.batch',
                        help_text='Optional: companion batch when this row stores merged-lecture companion absences.',
                    ),
                ),
                migrations.AddField(
                    model_name='facultyattendance',
                    name='merged_companion_absent_roll_numbers',
                    field=models.TextField(
                        blank=True,
                        default='',
                        help_text='Comma-separated absent rolls for merged companion batch (if used).',
                    ),
                ),
                migrations.AddField(
                    model_name='facultyattendance',
                    name='merged_companion_absent_reasons',
                    field=models.TextField(
                        blank=True,
                        default='',
                        help_text='JSON absent reasons for merged companion batch (if used).',
                    ),
                ),
            ],
            database_operations=[
                migrations.RunPython(_ensure_merged_companion_columns, migrations.RunPython.noop),
            ],
        ),
    ]
