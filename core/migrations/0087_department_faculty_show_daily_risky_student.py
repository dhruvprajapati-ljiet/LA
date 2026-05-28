from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0086_riskstudentmentorlog_attendance_daily_constraint'),
    ]

    operations = [
        migrations.AddField(
            model_name='department',
            name='faculty_show_daily_risky_student',
            field=models.BooleanField(
                default=True,
                help_text='If off, Daily risky student sidebar/tools (faculty + admin/HOD) are hidden and blocked.',
            ),
        ),
    ]

