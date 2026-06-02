from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0094_alter_admissionsifdraft_is_active_and_more'),
    ]

    operations = [
        migrations.AddField(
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
    ]
