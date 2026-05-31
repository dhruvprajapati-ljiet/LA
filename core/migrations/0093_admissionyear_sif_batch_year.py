from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0092_institute_sif_unlock_setting'),
    ]

    operations = [
        migrations.AddField(
            model_name='admissionyear',
            name='sif_batch_year',
            field=models.CharField(
                blank=True,
                default='',
                help_text=(
                    'Batch year on all SIF forms for this intake (e.g. 2026 → "2026 Batch" in title, print, and PDF).'
                ),
                max_length=4,
            ),
        ),
    ]
