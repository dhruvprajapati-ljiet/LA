"""
Repair SQLite DBs where core_admissionsifdraft was created from an older schema
(admission_year_id) without institute_semester_id / department_id.

Safe to run multiple times (checks PRAGMA columns first).
"""

from django.db import migrations


def repair_sqlite_admissionsifdraft(apps, schema_editor):
    conn = schema_editor.connection
    if conn.vendor != 'sqlite':
        return

    InstituteSemester = apps.get_model('core', 'InstituteSemester')
    Department = apps.get_model('core', 'Department')

    sem = InstituteSemester.objects.order_by('-sort_order', '-pk').first()
    dept = Department.objects.filter(institute_semester_id=sem.pk).first() if sem else None
    sem_id = int(sem.pk) if sem else 1
    dept_id = int(dept.pk) if dept else 1

    with conn.cursor() as cursor:
        cursor.execute('PRAGMA table_info(core_admissionsifdraft)')
        cols = {row[1] for row in cursor.fetchall()}

        if 'institute_semester_id' not in cols:
            cursor.execute(
                f'ALTER TABLE core_admissionsifdraft ADD COLUMN institute_semester_id '
                f'INTEGER NOT NULL DEFAULT {sem_id} REFERENCES core_institutesemester(id)'
            )
        if 'department_id' not in cols:
            cursor.execute(
                f'ALTER TABLE core_admissionsifdraft ADD COLUMN department_id '
                f'INTEGER NOT NULL DEFAULT {dept_id} REFERENCES core_department(id)'
            )

        cursor.execute('PRAGMA table_info(core_admissionsifdraft)')
        cols = {row[1] for row in cursor.fetchall()}

        if 'admission_year_id' in cols:
            cursor.execute(
                "SELECT name FROM sqlite_master WHERE type='index' AND tbl_name='core_admissionsifdraft'"
            )
            for (idx_name,) in cursor.fetchall():
                if idx_name and 'admission_year' in idx_name:
                    cursor.execute(f'DROP INDEX IF EXISTS "{idx_name}"')
            cursor.execute('ALTER TABLE core_admissionsifdraft DROP COLUMN admission_year_id')

    # Ensure rows have valid FKs (in case defaults pointed to missing ids)
    AdmissionSifDraft = apps.get_model('core', 'AdmissionSifDraft')
    if sem and dept:
        AdmissionSifDraft.objects.all().update(
            institute_semester_id=sem_id,
            department_id=dept_id,
        )


def noop_reverse(apps, schema_editor):
    pass


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0065_alter_admissionsifdraft_department'),
    ]

    operations = [
        migrations.RunPython(repair_sqlite_admissionsifdraft, noop_reverse),
    ]
