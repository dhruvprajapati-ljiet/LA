from django.db import migrations


def force_exam_credit_dr_off(apps, schema_editor):
    InstituteSemester = apps.get_model('core', 'InstituteSemester')
    InstituteSemester.objects.filter(faculty_exam_credit_dr_enabled=True).update(
        faculty_exam_credit_dr_enabled=False
    )


def noop_reverse(apps, schema_editor):
    # Do not re-enable; admins turn Exam Credit DR on per semester when ready.
    pass


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0144_examcreditdrentry_defined_stayback'),
    ]

    operations = [
        migrations.RunPython(force_exam_credit_dr_off, noop_reverse),
    ]
