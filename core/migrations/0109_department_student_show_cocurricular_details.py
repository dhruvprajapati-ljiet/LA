from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0108_department_faculty_show_student_credentials'),
    ]

    operations = [
        migrations.AddField(
            model_name='department',
            name='student_show_cocurricular_details',
            field=models.BooleanField(
                default=False,
                help_text='If on, student sidebar shows Co-curricular Activities (semester-wise events synced to SIF page 35).',
            ),
        ),
    ]
