from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0081_alter_extralecture_help_texts'),
    ]

    operations = [
        migrations.AddField(
            model_name='admissionyear',
            name='required_sif_field_keys',
            field=models.JSONField(
                blank=True,
                default=None,
                help_text=(
                    'Per-intake required SIF fields as composite keys "section_key::field_key". '
                    'Null = built-in defaults; a saved list (even empty) is used as configured.'
                ),
                null=True,
            ),
        ),
    ]
