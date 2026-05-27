from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0082_admissionyear_required_sif_field_keys'),
    ]

    operations = [
        migrations.AddField(
            model_name='admissionyear',
            name='most_important_sif_field_keys',
            field=models.JSONField(
                blank=True,
                default=None,
                help_text=(
                    'Per-intake “most important” SIF fields as composite keys '
                    '"section_key::field_key". Null = none configured yet; '
                    'saved list is used on forms (green highlight).'
                ),
                null=True,
            ),
        ),
    ]
