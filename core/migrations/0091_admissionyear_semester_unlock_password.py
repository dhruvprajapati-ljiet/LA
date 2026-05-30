from django.db import migrations, models
import django.db.models.deletion


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0090_risk_mentor_log_duration_seconds_remarks_split'),
    ]

    operations = [
        migrations.AddField(
            model_name='admissionyear',
            name='institute_semester',
            field=models.ForeignKey(
                blank=True,
                help_text=(
                    'Academic semester whose Admin → SIF lock/unlock password applies to this '
                    'intake (e.g. SY EVEN 2026). Required for page unlock to work when drafts '
                    'have no department.'
                ),
                null=True,
                on_delete=django.db.models.deletion.SET_NULL,
                related_name='admission_intakes',
                to='core.institutesemester',
            ),
        ),
        migrations.AddField(
            model_name='admissionyear',
            name='sif_page_unlock_password_hash',
            field=models.CharField(
                blank=True,
                default='',
                help_text=(
                    'Optional: intake-only unlock password (overrides linked semester). '
                    'Leave blank to use Admin → SIF lock/unlock for the linked semester.'
                ),
                max_length=255,
            ),
        ),
    ]
