from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0104_faculty_profile_photo'),
    ]

    operations = [
        migrations.AddField(
            model_name='department',
            name='student_show_friends_details',
            field=models.BooleanField(
                default=False,
                help_text='If on, student sidebar shows Friends Details (semester-wise friends circle synced to SIF page 40).',
            ),
        ),
    ]
