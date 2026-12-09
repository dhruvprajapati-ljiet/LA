import django.db.models.deletion
from django.db import migrations, models


def forwards_seed_ids(apps, schema_editor):
    ExamCreditDrEntry = apps.get_model('core', 'ExamCreditDrEntry')
    for e in ExamCreditDrEntry.objects.exclude(attributed_hod_id=None).iterator(chunk_size=500):
        if e.attributed_hod_id and not (e.attributed_hod_ids or []):
            e.attributed_hod_ids = [e.attributed_hod_id]
            e.save(update_fields=['attributed_hod_ids'])


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0142_facultyleaveapplication_apply_date'),
    ]

    operations = [
        migrations.AddField(
            model_name='examcreditdrentry',
            name='attributed_hod_ids',
            field=models.JSONField(
                blank=True,
                default=list,
                help_text=(
                    'Faculty PKs of HODs who share the faculty HOD-section minus equally as plus. '
                    'Empty → fall back to attributed_hod / department default HOD.'
                ),
            ),
        ),
        migrations.AlterField(
            model_name='examcreditdrentry',
            name='attributed_hod',
            field=models.ForeignKey(
                blank=True,
                help_text='Primary attributed HOD (first of multi-select). Kept for compatibility.',
                null=True,
                on_delete=django.db.models.deletion.SET_NULL,
                related_name='exam_credit_dr_attributed_entries',
                to='core.faculty',
            ),
        ),
        migrations.RunPython(forwards_seed_ids, migrations.RunPython.noop),
    ]
