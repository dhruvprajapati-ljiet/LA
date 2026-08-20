from django.db import migrations, models
import django.db.models.deletion


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0115_nt_dr_leave_credit'),
    ]

    operations = [
        migrations.AddField(
            model_name='nonteachingdrperiod',
            name='assigned_hod',
            field=models.ForeignKey(
                blank=True,
                help_text='Department HOD — minus credits from faculty HOD sections are attributed to this name.',
                null=True,
                on_delete=django.db.models.deletion.SET_NULL,
                related_name='nt_dr_hod_periods',
                to='core.faculty',
            ),
        ),
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='attributed_hod',
            field=models.ForeignKey(
                blank=True,
                help_text='HOD name credited with minus adjustments for this faculty row.',
                null=True,
                on_delete=django.db.models.deletion.SET_NULL,
                related_name='nt_dr_attributed_entries',
                to='core.faculty',
            ),
        ),
    ]
