from django.db import migrations, models


def set_daily_risky_off_for_existing_departments(apps, schema_editor):
    Department = apps.get_model('core', 'Department')
    Department.objects.all().update(faculty_show_daily_risky_student=False)


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0087_department_faculty_show_daily_risky_student'),
    ]

    operations = [
        migrations.AlterField(
            model_name='department',
            name='faculty_show_daily_risky_student',
            field=models.BooleanField(
                default=False,
                help_text='If off, Daily risky student sidebar/tools (faculty + admin/HOD) are hidden and blocked.',
            ),
        ),
        migrations.RunPython(
            set_daily_risky_off_for_existing_departments,
            migrations.RunPython.noop,
        ),
    ]

