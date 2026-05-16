from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('accounts', '0010_userrole_admission_year'),
    ]

    operations = [
        migrations.AddField(
            model_name='userrole',
            name='admission_can_manage_users',
            field=models.BooleanField(
                default=True,
                help_text='For Admission role: can create additional admission users under the same intake.',
            ),
        ),
    ]

