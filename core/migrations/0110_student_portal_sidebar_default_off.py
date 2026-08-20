from django.db import migrations, models


STUDENT_SIDEBAR_FLAGS = (
    'student_show_attendance_analytics',
    'student_show_sif',
    'student_show_mentorship',
    'student_show_friends_details',
    'student_show_hostel_details',
    'student_show_scholarship_details',
    'student_show_cocurricular_details',
)


def turn_off_student_sidebar(apps, schema_editor):
    Department = apps.get_model('core', 'Department')
    Department.objects.all().update(**{fn: False for fn in STUDENT_SIDEBAR_FLAGS})


def noop(apps, schema_editor):
    pass


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0109_department_student_show_cocurricular_details'),
    ]

    operations = [
        migrations.AlterField(
            model_name='department',
            name='student_show_attendance_analytics',
            field=models.BooleanField(
                default=False,
                help_text='If off, student sidebar hides Attendance Analytics.',
            ),
        ),
        migrations.AlterField(
            model_name='department',
            name='student_show_sif',
            field=models.BooleanField(
                default=False,
                help_text='If off, student sidebar hides SIF (even when SIF data exists).',
            ),
        ),
        migrations.AlterField(
            model_name='department',
            name='student_show_mentorship',
            field=models.BooleanField(
                default=False,
                help_text='If off, student sidebar hides Mentorship.',
            ),
        ),
        migrations.RunPython(turn_off_student_sidebar, noop),
    ]
