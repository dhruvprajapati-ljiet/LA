from decimal import Decimal, ROUND_HALF_UP

from django.db import migrations, models


def _q(val: Decimal) -> Decimal:
    return val.quantize(Decimal('0.0001'), rounding=ROUND_HALF_UP)


def convert_sif_counts_to_credits(apps, schema_editor):
    Entry = apps.get_model('core', 'NonTeachingDrEntry')
    for entry in Entry.objects.all().iterator():
        counsel = _q(Decimal(entry.sif_counseling_count or 0) / Decimal('3'))
        hard = _q(Decimal(entry.sif_hardcopy_count or 0) / Decimal('4'))
        soft = _q(Decimal(entry.sif_softcopy_count or 0) / Decimal('6'))
        sip = _q(Decimal(entry.sip_office_hours or 0) / Decimal('5'))
        entry.sif_counseling_credit = counsel + sip
        entry.sif_hardcopy_credit = hard
        entry.sif_softcopy_credit = soft
        entry.save(
            update_fields=['sif_counseling_credit', 'sif_hardcopy_credit', 'sif_softcopy_credit']
        )


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0123_sif_data_management_password'),
    ]

    operations = [
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='sif_counseling_credit',
            field=models.DecimalField(decimal_places=3, default=0, max_digits=8),
        ),
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='sif_hardcopy_credit',
            field=models.DecimalField(decimal_places=3, default=0, max_digits=8),
        ),
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='sif_softcopy_credit',
            field=models.DecimalField(decimal_places=3, default=0, max_digits=8),
        ),
        migrations.RunPython(convert_sif_counts_to_credits, migrations.RunPython.noop),
        migrations.RemoveField(
            model_name='nonteachingdrentry',
            name='sif_counseling_count',
        ),
        migrations.RemoveField(
            model_name='nonteachingdrentry',
            name='sif_hardcopy_count',
        ),
        migrations.RemoveField(
            model_name='nonteachingdrentry',
            name='sif_softcopy_count',
        ),
        migrations.RemoveField(
            model_name='nonteachingdrentry',
            name='sip_office_hours',
        ),
    ]
