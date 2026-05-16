# Generated manually for admission first-five SIF page locks.

from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0076_department_sif_page_unlock_password_hash_sifpagelock'),
    ]

    operations = [
        migrations.AddField(
            model_name='admissionyear',
            name='sif_page_3_locked',
            field=models.BooleanField(
                default=False,
                help_text='When on, approved Admission SIF page 3 is read-only unless unlocked by password for the current session.',
            ),
        ),
        migrations.AddField(
            model_name='admissionyear',
            name='sif_page_4_locked',
            field=models.BooleanField(
                default=False,
                help_text='When on, approved Admission SIF page 4 is read-only unless unlocked by password for the current session.',
            ),
        ),
        migrations.AddField(
            model_name='admissionyear',
            name='sif_page_5_locked',
            field=models.BooleanField(
                default=False,
                help_text='When on, approved Admission SIF page 5 (mentor) is read-only unless unlocked by password for the current session.',
            ),
        ),
    ]
