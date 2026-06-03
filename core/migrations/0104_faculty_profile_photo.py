from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0103_admissionyear_sif_title_settings'),
    ]

    operations = [
        migrations.AddField(
            model_name='faculty',
            name='profile_photo',
            field=models.ImageField(
                blank=True,
                help_text='Passport-style faculty photo (max 200 KB on upload).',
                null=True,
                upload_to='faculty_profile_photos/',
            ),
        ),
    ]
