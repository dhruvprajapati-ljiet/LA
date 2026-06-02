from django.db import migrations, models


def set_suggestion_feedback_off_for_existing_departments(apps, schema_editor):
    Department = apps.get_model('core', 'Department')
    Department.objects.all().update(faculty_show_suggestion_feedback=False)


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0100_faculty_feedback_stars_and_toggle'),
    ]

    operations = [
        migrations.AlterField(
            model_name='department',
            name='faculty_show_suggestion_feedback',
            field=models.BooleanField(
                default=False,
                help_text='If off, Suggestion & Feedback sidebar and page are hidden for faculty in this department.',
            ),
        ),
        migrations.RunPython(
            set_suggestion_feedback_off_for_existing_departments,
            migrations.RunPython.noop,
        ),
    ]
