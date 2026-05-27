from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0083_admissionyear_most_important_sif_field_keys'),
    ]

    operations = [
        migrations.AddField(
            model_name='admissionsifdraft',
            name='is_active',
            field=models.BooleanField(
                db_index=True,
                default=True,
                help_text=(
                    'For approved drafts: when off, student is hidden from Download Excel '
                    'and Extra information Excel exports.'
                ),
            ),
        ),
    ]
