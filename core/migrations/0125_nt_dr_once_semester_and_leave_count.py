from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0124_nt_dr_sif_direct_credits'),
    ]

    operations = [
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='eos_weekly_attendance_weeks',
            field=models.PositiveIntegerField(
                default=0,
                help_text='Weekly attendance compilation: no. of weeks (15 min/week; credit = total hours ÷ 3).',
            ),
        ),
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='eos_daily_absent_report_days',
            field=models.PositiveIntegerField(
                default=0,
                help_text='Daily absent report: no. of teaching days (10 min/day; credit = total hours ÷ 3).',
            ),
        ),
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='hod_leave_count',
            field=models.PositiveIntegerField(default=0),
        ),
        migrations.AlterField(
            model_name='nonteachingdrentry',
            name='hod_leave_taken',
            field=models.TextField(blank=True, default='', help_text='Description of leave.'),
        ),
    ]
