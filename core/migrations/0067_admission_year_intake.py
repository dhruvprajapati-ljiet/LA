# AdmissionYear (intake) + link drafts; uniqueness per intake + department + merit.

import django.db.models.deletion
from django.db import migrations, models


def _clear_legacy_admission_year_fks(apps, schema_editor):
    """Some SQLite DBs had a stray managed_admission_year_id column breaking FK checks."""
    conn = schema_editor.connection
    if conn.vendor != 'sqlite':
        return
    with conn.cursor() as cursor:
        cursor.execute('PRAGMA table_info(accounts_userrole)')
        cols = {row[1] for row in cursor.fetchall()}
        if 'managed_admission_year_id' in cols:
            cursor.execute('UPDATE accounts_userrole SET managed_admission_year_id = NULL WHERE managed_admission_year_id IS NOT NULL')


def _noop_clear_reverse(apps, schema_editor):
    pass


def backfill_admission_years(apps, schema_editor):
    AdmissionYear = apps.get_model('core', 'AdmissionYear')
    AdmissionSifDraft = apps.get_model('core', 'AdmissionSifDraft')
    InstituteSemester = apps.get_model('core', 'InstituteSemester')

    sem_ids = list(
        AdmissionSifDraft.objects.values_list('institute_semester_id', flat=True).distinct()
    )
    year_pk_by_sem = {}
    for sem_id in sem_ids:
        if not sem_id:
            continue
        sem = InstituteSemester.objects.filter(pk=sem_id).first()
        label = (getattr(sem, 'label', None) or str(sem_id)) if sem else str(sem_id)
        ay = AdmissionYear.objects.create(
            name=f'Admission intake — {label}',
            institute_semester_id=sem_id,
            is_active=True,
            sort_order=0,
        )
        year_pk_by_sem[sem_id] = ay.pk

    if not year_pk_by_sem:
        sem = InstituteSemester.objects.order_by('-sort_order', '-pk').first()
        if sem:
            ay = AdmissionYear.objects.create(
                name='Admission 2026 Regular',
                institute_semester_id=sem.pk,
                is_active=True,
                sort_order=0,
            )
            year_pk_by_sem[sem.pk] = ay.pk

    fallback_pk = next(iter(year_pk_by_sem.values())) if year_pk_by_sem else None
    first_year_pk = AdmissionYear.objects.order_by('pk').values_list('pk', flat=True).first()
    for d in AdmissionSifDraft.objects.all():
        sid = d.institute_semester_id
        ypk = year_pk_by_sem.get(sid) if sid else None
        if not ypk:
            ypk = fallback_pk or first_year_pk
        if ypk:
            d.admission_year_id = ypk
            d.save(update_fields=['admission_year_id'])

    if AdmissionYear.objects.count() == 1:
        ay = AdmissionYear.objects.first()
        ay.name = 'Admission 2026 Regular'
        ay.save(update_fields=['name'])


def noop_reverse(apps, schema_editor):
    pass


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0066_repair_admissionsifdraft_legacy_schema'),
    ]

    operations = [
        migrations.RunPython(_clear_legacy_admission_year_fks, _noop_clear_reverse),
        migrations.CreateModel(
            name='AdmissionYear',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('name', models.CharField(max_length=200)),
                ('is_active', models.BooleanField(default=True, help_text='Inactive intakes are hidden when assigning new admission logins.')),
                ('sort_order', models.PositiveSmallIntegerField(default=0)),
                ('created_at', models.DateTimeField(auto_now_add=True)),
                (
                    'institute_semester',
                    models.ForeignKey(
                        on_delete=django.db.models.deletion.CASCADE,
                        related_name='admission_years',
                        to='core.institutesemester',
                    ),
                ),
            ],
            options={
                'verbose_name': 'Admission year (intake)',
                'verbose_name_plural': 'Admission years (intakes)',
                'ordering': ['-sort_order', '-pk'],
            },
        ),
        migrations.AddField(
            model_name='admissionsifdraft',
            name='admission_year',
            field=models.ForeignKey(
                help_text='Admission intake this draft belongs to (same as the logged-in admission user when created).',
                null=True,
                on_delete=django.db.models.deletion.CASCADE,
                related_name='admission_sif_drafts',
                to='core.admissionyear',
            ),
        ),
        migrations.SeparateDatabaseAndState(
            state_operations=[
                migrations.AlterUniqueTogether(
                    name='admissionsifdraft',
                    unique_together=set(),
                ),
            ],
            database_operations=[],
        ),
        migrations.RunPython(backfill_admission_years, noop_reverse),
        migrations.AlterField(
            model_name='admissionsifdraft',
            name='admission_year',
            field=models.ForeignKey(
                help_text='Admission intake this draft belongs to (same as the logged-in admission user when created).',
                on_delete=django.db.models.deletion.CASCADE,
                related_name='admission_sif_drafts',
                to='core.admissionyear',
            ),
        ),
        migrations.AlterUniqueTogether(
            name='admissionsifdraft',
            unique_together={('admission_year', 'department', 'merit_number')},
        ),
    ]
