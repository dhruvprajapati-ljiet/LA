from django.conf import settings
from django.db import migrations, models
import django.db.models.deletion


class Migration(migrations.Migration):

    dependencies = [
        migrations.swappable_dependency(settings.AUTH_USER_MODEL),
        ('core', '0139_studentmark_marks_status'),
    ]

    operations = [
        migrations.AddField(
            model_name='department',
            name='faculty_show_leave_apply',
            field=models.BooleanField(
                default=False,
                help_text='If off, faculty sidebar hides Leave Apply and HOD leave tools for this department are hidden.',
            ),
        ),
        migrations.CreateModel(
            name='FacultyLeaveBalance',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('position', models.CharField(blank=True, default='', help_text='Designation shown on leave form (e.g. Assistant professor).', max_length=200)),
                ('balances', models.JSONField(blank=True, default=dict)),
                ('updated_at', models.DateTimeField(auto_now=True)),
                ('department', models.ForeignKey(on_delete=django.db.models.deletion.CASCADE, related_name='leave_balances', to='core.department')),
                ('faculty', models.ForeignKey(on_delete=django.db.models.deletion.CASCADE, related_name='leave_balances', to='core.faculty')),
                ('updated_by', models.ForeignKey(blank=True, null=True, on_delete=django.db.models.deletion.SET_NULL, related_name='+', to=settings.AUTH_USER_MODEL)),
            ],
            options={
                'verbose_name': 'Faculty leave balance',
                'verbose_name_plural': 'Faculty leave balances',
                'unique_together': {('faculty', 'department')},
            },
        ),
        migrations.CreateModel(
            name='FacultyLeaveApplication',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('leave_type', models.CharField(max_length=16)),
                ('from_date', models.DateField()),
                ('to_date', models.DateField()),
                ('days', models.DecimalField(decimal_places=2, default=1, max_digits=6)),
                ('half_label', models.CharField(blank=True, choices=[('', 'Full day / N/A'), ('FIRST HALF', 'First half'), ('SECOND HALF', 'Second half')], default='', max_length=32)),
                ('load_category', models.CharField(choices=[('NO_LOAD', 'No Load'), ('LOAD', 'Load')], default='NO_LOAD', max_length=16)),
                ('reason', models.TextField(blank=True, default='')),
                ('status', models.CharField(choices=[('pending', 'Pending'), ('approved', 'Approved'), ('rejected', 'Rejected'), ('cancelled', 'Cancelled')], default='pending', max_length=16)),
                ('balances_before', models.JSONField(blank=True, default=dict)),
                ('balances_after', models.JSONField(blank=True, default=dict)),
                ('position_snapshot', models.CharField(blank=True, default='', max_length=200)),
                ('department_label', models.CharField(blank=True, default='', max_length=120)),
                ('review_note', models.TextField(blank=True, default='')),
                ('reviewed_at', models.DateTimeField(blank=True, null=True)),
                ('created_at', models.DateTimeField(auto_now_add=True)),
                ('updated_at', models.DateTimeField(auto_now=True)),
                ('department', models.ForeignKey(on_delete=django.db.models.deletion.CASCADE, related_name='leave_applications', to='core.department')),
                ('faculty', models.ForeignKey(on_delete=django.db.models.deletion.CASCADE, related_name='leave_applications', to='core.faculty')),
                ('reviewed_by', models.ForeignKey(blank=True, null=True, on_delete=django.db.models.deletion.SET_NULL, related_name='+', to=settings.AUTH_USER_MODEL)),
            ],
            options={
                'verbose_name': 'Faculty leave application',
                'verbose_name_plural': 'Faculty leave applications',
                'ordering': ['-from_date', '-pk'],
            },
        ),
        migrations.AddIndex(
            model_name='facultyleaveapplication',
            index=models.Index(fields=['department', 'status'], name='core_facult_departm_leave1_idx'),
        ),
        migrations.AddIndex(
            model_name='facultyleaveapplication',
            index=models.Index(fields=['faculty', 'from_date'], name='core_facult_faculty_leave2_idx'),
        ),
    ]
