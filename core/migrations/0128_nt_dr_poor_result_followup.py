# Generated manually for NT DR Poor-result follow-up section.

from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0127_nt_dr_parent_direct_credits'),
    ]

    operations = [
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='fu_pr_description',
            field=models.TextField(blank=True, default=''),
        ),
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='fu_pr_received',
            field=models.PositiveIntegerField(
                default=0,
                help_text='No. of phone calls (Poor Result) — received; credit = count ÷ 20.',
            ),
        ),
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='fu_pr_not_received',
            field=models.PositiveIntegerField(
                default=0,
                help_text='No. of phone calls (Poor Result) — not received; credit = count ÷ 100.',
            ),
        ),
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='fu_pr_sms_count',
            field=models.PositiveIntegerField(
                default=0,
                help_text='No. of SMS done (Poor Result); credit = count ÷ 60.',
            ),
        ),
    ]
