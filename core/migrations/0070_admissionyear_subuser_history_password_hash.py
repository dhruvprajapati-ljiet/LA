from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0069_admissionsifdraft_optional_dept_semester'),
    ]

    operations = [
        migrations.AddField(
            model_name='admissionyear',
            name='subuser_history_password_hash',
            field=models.CharField(
                blank=True,
                default='',
                help_text='Optional: common password required for admission sub-users to open History for this intake.',
                max_length=255,
            ),
        ),
    ]

