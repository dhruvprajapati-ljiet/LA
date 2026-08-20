from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0107_student_login_password'),
    ]

    operations = [
        migrations.AddField(
            model_name='department',
            name='faculty_show_student_credentials',
            field=models.BooleanField(
                default=False,
                help_text='If on, faculty sidebar shows Student credentials (mentees’ username / password).',
            ),
        ),
    ]
