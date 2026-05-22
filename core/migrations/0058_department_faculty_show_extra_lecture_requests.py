from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0057_extralecturerequest'),
    ]

    operations = [
        migrations.AddField(
            model_name='department',
            name='faculty_show_extra_lecture_requests',
            field=models.BooleanField(
                default=True,
                help_text='If off, faculty cannot submit extra-lecture requests and HOD review is hidden; admin “Add Extra Lecture” is unchanged.',
            ),
        ),
    ]
