from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0141_facultyleaveapplication_load_lines'),
    ]

    operations = [
        migrations.AddField(
            model_name='facultyleaveapplication',
            name='apply_date',
            field=models.DateField(
                blank=True,
                help_text='Date the leave form was applied / signed (shown on PDF footer Date).',
                null=True,
            ),
        ),
    ]
