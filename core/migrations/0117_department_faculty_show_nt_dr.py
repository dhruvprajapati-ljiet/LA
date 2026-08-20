from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0116_nt_dr_assigned_hod'),
    ]

    operations = [
        migrations.AddField(
            model_name='department',
            name='faculty_show_nt_dr',
            field=models.BooleanField(
                default=True,
                help_text='If off, faculty sidebar hides Non-teaching DR and faculty cannot open entry, department table, or analytics.',
            ),
        ),
    ]
