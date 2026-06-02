from django.db import migrations, models


def enable_dual_where_risk_info_on(apps, schema_editor):
    Department = apps.get_model('core', 'Department')
    Department.objects.filter(faculty_show_risk_student_info=True).update(
        faculty_show_risk_student_info_dual=True
    )


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0095_department_faculty_show_risk_student_info_dual'),
    ]

    operations = [
        migrations.AlterField(
            model_name='department',
            name='faculty_show_risk_student_info_dual',
            field=models.BooleanField(
                default=True,
                help_text=(
                    'If on, faculty see Risk student info (individual + overall) with cumulative '
                    'and selected-week at-risk badges. Original Risk student info is unchanged.'
                ),
            ),
        ),
        migrations.RunPython(enable_dual_where_risk_info_on, migrations.RunPython.noop),
    ]
