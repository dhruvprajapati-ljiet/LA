# Generated manually for less-attendance follow-up phone description.

from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0132_faculty_wish_kind_anniversary'),
    ]

    operations = [
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='fu_la_description',
            field=models.TextField(
                blank=True,
                default='',
                help_text='Phone call description for less-attendance / any other reason follow-up.',
            ),
        ),
    ]
