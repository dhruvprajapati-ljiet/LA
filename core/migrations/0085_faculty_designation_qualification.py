from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0084_admissionsifdraft_is_active'),
    ]

    operations = [
        migrations.AddField(
            model_name='faculty',
            name='designation',
            field=models.CharField(
                blank=True,
                help_text='e.g. Assistant Professor, HOD',
                max_length=200,
            ),
        ),
        migrations.AddField(
            model_name='faculty',
            name='qualification',
            field=models.CharField(
                blank=True,
                help_text='e.g. M.Tech, Ph.D.',
                max_length=300,
            ),
        ),
    ]
