# Allow fractional HOD leave count (0.25 / 0.5 / 0.75).

from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0129_nt_dr_extra_activity'),
    ]

    operations = [
        migrations.AlterField(
            model_name='nonteachingdrentry',
            name='hod_leave_count',
            field=models.DecimalField(
                decimal_places=2,
                default=0,
                help_text='No. of leave days (supports fractions e.g. 0.25 / 0.5 / 0.75).',
                max_digits=8,
            ),
        ),
    ]
