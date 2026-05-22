# Optional department/semester on admission drafts; one draft per (intake, merit).

import django.db.models.deletion
from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0068_admissionyear_standalone_wipe'),
    ]

    operations = [
        migrations.AlterUniqueTogether(
            name='admissionsifdraft',
            unique_together=set(),
        ),
        migrations.AlterField(
            model_name='admissionsifdraft',
            name='department',
            field=models.ForeignKey(
                blank=True,
                help_text='Optional. If set, CSV prefill matches this department and semester; otherwise merit only.',
                null=True,
                on_delete=django.db.models.deletion.CASCADE,
                related_name='admission_sif_drafts',
                to='core.department',
            ),
        ),
        migrations.AlterField(
            model_name='admissionsifdraft',
            name='institute_semester',
            field=models.ForeignKey(
                blank=True,
                null=True,
                on_delete=django.db.models.deletion.CASCADE,
                related_name='admission_sif_drafts',
                to='core.institutesemester',
            ),
        ),
        migrations.AddConstraint(
            model_name='admissionsifdraft',
            constraint=models.UniqueConstraint(
                fields=('admission_year', 'merit_number'),
                name='uniq_admission_sif_draft_year_merit',
            ),
        ),
    ]
