from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0137_exam_credit_dr_supervision_lines'),
    ]

    operations = [
        migrations.AddField(
            model_name='institutesemester',
            name='faculty_exam_credit_dr_enabled',
            field=models.BooleanField(
                default=False,
                help_text=(
                    'When on, Exam Credit DR appears for faculty and HOD for departments in this '
                    'academic semester. Super admin turns this on/off on Academic semesters '
                    '(semester super admin: their period only).'
                ),
            ),
        ),
    ]
