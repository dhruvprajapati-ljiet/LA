from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0085_faculty_designation_qualification'),
    ]

    operations = [
        migrations.AddConstraint(
            model_name='riskstudentmentorlog',
            constraint=models.UniqueConstraint(
                condition=models.Q(kind='attendance_daily'),
                fields=('student', 'kind', 'phase', 'subject_name'),
                name='uniq_risk_mentor_log_attendance_daily',
            ),
        ),
    ]

