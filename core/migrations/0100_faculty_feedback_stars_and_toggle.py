from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0099_faculty_portal_review_suggestion'),
    ]

    operations = [
        migrations.AddField(
            model_name='department',
            name='faculty_show_suggestion_feedback',
            field=models.BooleanField(
                default=True,
                help_text='If off, Suggestion & Feedback sidebar and page are hidden for faculty in this department.',
            ),
        ),
        migrations.AddField(
            model_name='facultyportalreview',
            name='website_rating',
            field=models.PositiveSmallIntegerField(
                blank=True,
                help_text='1–5 star rating for the portal',
                null=True,
            ),
        ),
        migrations.AlterField(
            model_name='facultyportalreview',
            name='developer_review',
            field=models.TextField(
                blank=True,
                default='',
                help_text='Legacy field; no longer collected in the portal UI',
            ),
        ),
        migrations.AlterField(
            model_name='facultyportalreview',
            name='website_review',
            field=models.TextField(blank=True, help_text='Written review of the website / portal'),
        ),
    ]
