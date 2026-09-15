# Generated for Extra Activity NT DR section.

from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0128_nt_dr_poor_result_followup'),
    ]

    operations = [
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='extra_activity_lines',
            field=models.JSONField(
                blank=True,
                default=list,
                help_text='Extra Activity NT DR lines (cascading main/sub/role with fixed Excel credit rules).',
            ),
        ),
    ]
