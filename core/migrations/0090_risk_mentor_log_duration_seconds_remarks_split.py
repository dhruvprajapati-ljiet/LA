from django.db import migrations, models


def copy_daily_remarks_to_faculty(apps, schema_editor):
    RiskStudentMentorLog = apps.get_model('core', 'RiskStudentMentorLog')
    for lg in RiskStudentMentorLog.objects.filter(kind='attendance_daily').exclude(remarks=''):
        if not (lg.faculty_remarks or '').strip():
            lg.faculty_remarks = lg.remarks
            lg.save(update_fields=['faculty_remarks'])


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0089_ensure_faculty_show_daily_risky_column'),
    ]

    operations = [
        migrations.AddField(
            model_name='riskstudentmentorlog',
            name='duration_seconds',
            field=models.PositiveSmallIntegerField(
                blank=True,
                help_text='Call duration seconds part (0–59); used with duration_minutes on daily risky rows.',
                null=True,
            ),
        ),
        migrations.AddField(
            model_name='riskstudentmentorlog',
            name='faculty_remarks',
            field=models.TextField(blank=True, help_text='Faculty notes (daily risky parent-call logs).'),
        ),
        migrations.AddField(
            model_name='riskstudentmentorlog',
            name='parent_remarks',
            field=models.TextField(blank=True, help_text='Parent/guardian notes (daily risky parent-call logs).'),
        ),
        migrations.RunPython(copy_daily_remarks_to_faculty, migrations.RunPython.noop),
        migrations.AlterField(
            model_name='riskstudentmentorlog',
            name='duration_minutes',
            field=models.PositiveSmallIntegerField(
                blank=True,
                help_text='Call duration minutes part (introduction call and daily risky rows).',
                null=True,
            ),
        ),
        migrations.AlterField(
            model_name='riskstudentmentorlog',
            name='remarks',
            field=models.TextField(
                blank=True,
                help_text='General remarks (attendance week / marks / legacy); daily rows use faculty_remarks and parent_remarks.',
            ),
        ),
    ]
