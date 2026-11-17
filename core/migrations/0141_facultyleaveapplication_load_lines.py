from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0140_faculty_leave_apply'),
    ]

    operations = [
        migrations.AddField(
            model_name='facultyleaveapplication',
            name='load_lines',
            field=models.JSONField(
                blank=True,
                default=list,
                help_text='Alternate load rows: [{date, subject, semester, time, staff}, ...]',
            ),
        ),
    ]
