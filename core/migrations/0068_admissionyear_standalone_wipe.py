# Standalone AdmissionYear (no institute_semester) + wipe all admission data for a clean start.

from django.db import migrations


def wipe_admission_data(apps, schema_editor):
    User = apps.get_model('auth', 'User')
    UserRole = apps.get_model('accounts', 'UserRole')
    AdmissionSifDraft = apps.get_model('core', 'AdmissionSifDraft')
    AdmissionYear = apps.get_model('core', 'AdmissionYear')

    AdmissionSifDraft.objects.all().delete()
    admission_user_ids = list(
        UserRole.objects.filter(role='admission').values_list('user_id', flat=True).distinct()
    )
    UserRole.objects.filter(role='admission').delete()
    for uid in admission_user_ids:
        if uid and not UserRole.objects.filter(user_id=uid).exists():
            User.objects.filter(pk=uid).delete()
    AdmissionYear.objects.all().delete()


def noop_reverse(apps, schema_editor):
    pass


class Migration(migrations.Migration):

    dependencies = [
        ('accounts', '0010_userrole_admission_year'),
        ('core', '0067_admission_year_intake'),
    ]

    operations = [
        migrations.RunPython(wipe_admission_data, noop_reverse),
        migrations.RemoveField(
            model_name='admissionyear',
            name='institute_semester',
        ),
    ]
