from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0118_exam_attendance_sheet_generation'),
    ]

    operations = [
        migrations.AddField(
            model_name='papercheckingcompletionrequest',
            name='papers_checked',
            field=models.PositiveIntegerField(
                blank=True,
                help_text='Theory: papers actually evaluated (may be less than allocated if absent).',
                null=True,
            ),
        ),
        migrations.AddField(
            model_name='papercheckingcompletionrequest',
            name='papers_offline',
            field=models.PositiveIntegerField(
                blank=True,
                help_text='Practical: offline papers actually evaluated.',
                null=True,
            ),
        ),
        migrations.AddField(
            model_name='papercheckingcompletionrequest',
            name='papers_online',
            field=models.PositiveIntegerField(
                blank=True,
                help_text='Practical: online papers actually evaluated.',
                null=True,
            ),
        ),
    ]
