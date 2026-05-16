# Admission SIF drafts + student merit (for CSV prefill).

import django.db.models.deletion
from django.conf import settings
from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0062_facultyattendance_merged_companion_fields'),
        migrations.swappable_dependency(settings.AUTH_USER_MODEL),
    ]

    operations = [
        migrations.AddField(
            model_name='student',
            name='merit_number',
            field=models.CharField(
                blank=True,
                db_index=True,
                help_text='ACPC / admission merit no.; used to prefill SIF from admission drafts when CSV matches.',
                max_length=64,
            ),
        ),
        migrations.CreateModel(
            name='AdmissionSifDraft',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('merit_number', models.CharField(db_index=True, max_length=64)),
                ('student_name', models.CharField(max_length=200)),
                ('payloads', models.JSONField(blank=True, default=dict)),
                ('created_at', models.DateTimeField(auto_now_add=True)),
                ('updated_at', models.DateTimeField(auto_now=True)),
                (
                    'created_by',
                    models.ForeignKey(
                        blank=True,
                        null=True,
                        on_delete=django.db.models.deletion.SET_NULL,
                        related_name='admission_sif_drafts_created',
                        to=settings.AUTH_USER_MODEL,
                    ),
                ),
                (
                    'department',
                    models.ForeignKey(
                        on_delete=django.db.models.deletion.CASCADE,
                        related_name='admission_sif_drafts',
                        to='core.department',
                    ),
                ),
                (
                    'institute_semester',
                    models.ForeignKey(
                        on_delete=django.db.models.deletion.CASCADE,
                        related_name='admission_sif_drafts',
                        to='core.institutesemester',
                    ),
                ),
                (
                    'linked_student',
                    models.ForeignKey(
                        blank=True,
                        null=True,
                        on_delete=django.db.models.deletion.SET_NULL,
                        related_name='admission_sif_draft_source',
                        to='core.student',
                    ),
                ),
            ],
            options={
                'verbose_name': 'Admission SIF draft',
                'verbose_name_plural': 'Admission SIF drafts',
                'ordering': ['-updated_at'],
                'unique_together': {('institute_semester', 'department', 'merit_number')},
            },
        ),
    ]
