from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0138_institute_semester_exam_credit_dr_enabled'),
    ]

    operations = [
        migrations.AddField(
            model_name='studentmark',
            name='marks_status',
            field=models.CharField(
                blank=True,
                default='',
                help_text='Non-numeric marksheet codes such as AB (absent) or UFM (unfair means).',
                max_length=8,
            ),
        ),
    ]
