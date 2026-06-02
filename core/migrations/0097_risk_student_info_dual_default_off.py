from django.db import migrations, models


def turn_off_dual_risk_info(apps, schema_editor):
    Department = apps.get_model('core', 'Department')
    Department.objects.all().update(faculty_show_risk_student_info_dual=False)


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0096_enable_risk_student_info_dual_default'),
    ]

    operations = [
        migrations.AlterField(
            model_name='department',
            name='faculty_show_risk_student_info_dual',
            field=models.BooleanField(
                default=False,
                help_text=(
                    'If on, faculty see Risk student info (individual + overall) with cumulative '
                    'and selected-week at-risk badges. Original Risk student info is unchanged.'
                ),
            ),
        ),
        migrations.RunPython(turn_off_dual_risk_info, migrations.RunPython.noop),
    ]
