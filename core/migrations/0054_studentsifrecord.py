from django.db import migrations, models
import django.db.models.deletion


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0053_risk_mentor_introduction_call'),
    ]

    operations = [
        migrations.CreateModel(
            name='StudentSifRecord',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('section_key', models.CharField(max_length=120)),
                ('section_label', models.CharField(max_length=255)),
                ('payload', models.JSONField(blank=True, default=dict)),
                ('updated_at', models.DateTimeField(auto_now=True)),
                ('department', models.ForeignKey(on_delete=django.db.models.deletion.CASCADE, related_name='student_sif_records', to='core.department')),
                ('student', models.ForeignKey(on_delete=django.db.models.deletion.CASCADE, related_name='sif_records', to='core.student')),
                ('updated_by', models.ForeignKey(blank=True, null=True, on_delete=django.db.models.deletion.SET_NULL, related_name='updated_sif_records', to='core.faculty')),
            ],
            options={
                'verbose_name': 'Student SIF record',
                'verbose_name_plural': 'Student SIF records',
                'ordering': ['student_id', 'section_label'],
                'unique_together': {('student', 'section_key')},
            },
        ),
    ]
