from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0091_admissionyear_semester_unlock_password'),
    ]

    operations = [
        migrations.CreateModel(
            name='InstituteSifUnlockSetting',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                (
                    'unlock_password_hash',
                    models.CharField(
                        blank=True,
                        default='',
                        help_text='Default unlock password for all semesters/departments unless overridden.',
                        max_length=255,
                    ),
                ),
                ('updated_at', models.DateTimeField(auto_now=True)),
            ],
            options={
                'verbose_name': 'Institute SIF unlock (default)',
                'verbose_name_plural': 'Institute SIF unlock (default)',
            },
        ),
    ]
