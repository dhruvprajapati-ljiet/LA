from django.db import migrations, models


def copy_start_to_end_year(apps, schema_editor):
    AdmissionYear = apps.get_model('core', 'AdmissionYear')
    for ay in AdmissionYear.objects.exclude(sif_batch_year='').filter(sif_batch_end_year=''):
        ay.sif_batch_end_year = ay.sif_batch_year
        ay.save(update_fields=['sif_batch_end_year'])


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0102_alter_department_faculty_show_risk_student_info_dual'),
    ]

    operations = [
        migrations.AddField(
            model_name='admissionyear',
            name='sif_batch_end_year',
            field=models.CharField(
                blank=True,
                default='',
                help_text='SIF title end year for this intake (e.g. 2030).',
                max_length=4,
            ),
        ),
        migrations.AddField(
            model_name='admissionyear',
            name='sif_admission_type',
            field=models.CharField(
                blank=True,
                choices=[('regular', 'Regular'), ('d2d', 'D2D')],
                default='regular',
                help_text='Shown in SIF masthead as Regular Batch or D2D Batch (not both).',
                max_length=10,
            ),
        ),
        migrations.AlterField(
            model_name='admissionyear',
            name='sif_batch_year',
            field=models.CharField(
                blank=True,
                default='',
                help_text='SIF title start year for this intake (e.g. 2026).',
                max_length=4,
            ),
        ),
        migrations.RunPython(copy_start_to_end_year, migrations.RunPython.noop),
    ]
