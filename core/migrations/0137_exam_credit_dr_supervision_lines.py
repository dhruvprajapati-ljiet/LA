from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0136_exam_credit_dr_section_descriptions'),
    ]

    operations = [
        migrations.AddField(
            model_name='examcreditdrentry',
            name='supervision_lines',
            field=models.JSONField(
                blank=True,
                default=list,
                help_text='List of supervision blocks: session/duty/room/counts per duty.',
            ),
        ),
    ]
