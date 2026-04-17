from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0054_studentsifrecord'),
    ]

    operations = [
        migrations.AddField(
            model_name='institutesemester',
            name='faculty_sif_enabled',
            field=models.BooleanField(
                default=True,
                help_text='When off, faculty cannot see or use SIF (Student Information Form) for departments in this academic semester. Super admin changes this on Academic semesters (semester super admin: their period only).',
            ),
        ),
    ]
