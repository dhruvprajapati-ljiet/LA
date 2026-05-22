from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0072_admissionsifdraft_approval_fields'),
    ]

    operations = [
        migrations.AddField(
            model_name='admissionsifdraft',
            name='faculty_name',
            field=models.CharField(
                blank=True,
                default='',
                help_text='Faculty/mentor name captured at draft creation for approval trace.',
                max_length=200,
            ),
        ),
    ]
