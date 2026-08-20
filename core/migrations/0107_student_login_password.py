from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0106_department_student_portal_sidebar_toggles'),
    ]

    operations = [
        migrations.AddField(
            model_name='student',
            name='login_password',
            field=models.CharField(
                blank=True,
                default='',
                help_text='Last generated/reset student login PIN (4 digits). Shown to mentor/admin in their scope.',
                max_length=20,
            ),
        ),
    ]
