from django.db import migrations, models
import django.db.models.deletion


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0110_student_portal_sidebar_default_off'),
    ]

    operations = [
        migrations.AddField(
            model_name='papercheckingduty',
            name='is_proxy',
            field=models.BooleanField(
                default=False,
                help_text='True if a sub-unit coordinator reassigned this paper-checking duty.',
            ),
        ),
        migrations.AddField(
            model_name='papercheckingduty',
            name='original_faculty',
            field=models.ForeignKey(
                blank=True,
                help_text='Sheet evaluator; unchanged when the duty is proxied to someone else.',
                null=True,
                on_delete=django.db.models.deletion.SET_NULL,
                related_name='paper_checking_duties_as_original',
                to='core.faculty',
            ),
        ),
        migrations.AddField(
            model_name='papersettingduty',
            name='is_proxy',
            field=models.BooleanField(
                default=False,
                help_text='True if a sub-unit coordinator reassigned this paper-showing / paper-setting duty.',
            ),
        ),
        migrations.AddField(
            model_name='papersettingduty',
            name='original_faculty',
            field=models.ForeignKey(
                blank=True,
                help_text='Sheet assignee; unchanged when the duty is proxied to someone else.',
                null=True,
                on_delete=django.db.models.deletion.SET_NULL,
                related_name='paper_setting_duties_as_original',
                to='core.faculty',
            ),
        ),
    ]
