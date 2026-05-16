import django.db.models.deletion
from django.db import migrations, models


def link_existing_admission_logins(apps, schema_editor):
    UserRole = apps.get_model('accounts', 'UserRole')
    AdmissionYear = apps.get_model('core', 'AdmissionYear')
    ay = AdmissionYear.objects.order_by('-sort_order', '-pk').first()
    if not ay:
        return
    UserRole.objects.filter(role='admission', admission_year__isnull=True).update(admission_year_id=ay.pk)


def drop_legacy_managed_admission_year_column(apps, schema_editor):
    conn = schema_editor.connection
    if conn.vendor != 'sqlite':
        return
    with conn.cursor() as c:
        c.execute('PRAGMA table_info(accounts_userrole)')
        cols = {row[1] for row in c.fetchall()}
        if 'managed_admission_year_id' not in cols:
            return
        try:
            c.execute('ALTER TABLE accounts_userrole DROP COLUMN managed_admission_year_id')
        except Exception:
            pass


def noop_reverse(apps, schema_editor):
    pass


class Migration(migrations.Migration):

    dependencies = [
        ('accounts', '0009_admission_sif_and_role'),
        ('core', '0067_admission_year_intake'),
    ]

    operations = [
        migrations.AddField(
            model_name='userrole',
            name='admission_year',
            field=models.ForeignKey(
                blank=True,
                help_text='For Admission role: which intake this login manages (drafts and departments are limited to this admission year).',
                null=True,
                on_delete=django.db.models.deletion.PROTECT,
                related_name='admission_user_roles',
                to='core.admissionyear',
            ),
        ),
        migrations.RunPython(link_existing_admission_logins, noop_reverse),
        migrations.RunPython(drop_legacy_managed_admission_year_column, noop_reverse),
    ]
