from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0122_nt_dr_eos_softcopy_daily_absent_split'),
    ]

    operations = [
        migrations.CreateModel(
            name='InstituteSifDataManagementSetting',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                (
                    'access_password_hash',
                    models.CharField(
                        blank=True,
                        default='',
                        help_text='Default password for SIF Data Management (bulk/import). HOD may override per department.',
                        max_length=255,
                    ),
                ),
                ('updated_at', models.DateTimeField(auto_now=True)),
            ],
            options={
                'verbose_name': 'Institute SIF data management password (default)',
                'verbose_name_plural': 'Institute SIF data management password (default)',
            },
        ),
        migrations.AddField(
            model_name='department',
            name='sif_data_management_password_hash',
            field=models.CharField(
                blank=True,
                default='',
                help_text='Optional department override for faculty SIF Data Management (uploads). If blank, uses institute default password.',
                max_length=255,
            ),
        ),
    ]
