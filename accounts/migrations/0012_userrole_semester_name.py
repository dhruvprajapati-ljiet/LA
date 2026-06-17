from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('accounts', '0011_userrole_admission_can_manage_users'),
    ]

    operations = [
        migrations.AddField(
            model_name='userrole',
            name='semester_name',
            field=models.CharField(
                blank=True,
                default='',
                help_text='Short semester label for departmental admin (e.g. I, II, III). Used on reports and exports.',
                max_length=20,
            ),
        ),
    ]
