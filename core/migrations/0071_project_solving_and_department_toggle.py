from django.conf import settings
from django.db import migrations, models
import django.db.models.deletion


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0070_admissionyear_subuser_history_password_hash'),
        migrations.swappable_dependency(settings.AUTH_USER_MODEL),
    ]

    operations = [
        migrations.AddField(
            model_name='department',
            name='faculty_show_project_solving',
            field=models.BooleanField(
                default=True,
                help_text='If off, faculty sidebar hides Project solving and the feature is blocked.',
            ),
        ),
        migrations.CreateModel(
            name='FacultyProjectRequest',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('date', models.DateField()),
                ('start_time', models.TimeField()),
                ('end_time', models.TimeField()),
                ('location', models.CharField(blank=True, help_text='Where the project session takes place (room, lab, online link, etc.).', max_length=255)),
                ('question_asked_by_students', models.TextField(blank=True, help_text='Main question/problem asked by students for this project-solving session.')),
                ('status', models.CharField(choices=[('pending', 'Pending'), ('accepted', 'Accepted'), ('rejected', 'Rejected')], default='pending', max_length=20)),
                ('created_at', models.DateTimeField(auto_now_add=True)),
                ('reviewed_at', models.DateTimeField(blank=True, null=True)),
                ('review_notes', models.CharField(blank=True, max_length=500)),
                ('batch', models.ForeignKey(blank=True, help_text='Deprecated: use batches. Kept for older rows.', null=True, on_delete=django.db.models.deletion.CASCADE, to='core.batch')),
                ('batches', models.ManyToManyField(blank=True, related_name='faculty_project_requests', to='core.batch')),
                ('department', models.ForeignKey(on_delete=django.db.models.deletion.CASCADE, related_name='project_requests', to='core.department')),
                ('faculty', models.ForeignKey(on_delete=django.db.models.deletion.CASCADE, related_name='project_requests', to='core.faculty')),
                ('reviewed_by', models.ForeignKey(blank=True, null=True, on_delete=django.db.models.deletion.SET_NULL, related_name='project_requests_reviewed', to=settings.AUTH_USER_MODEL)),
            ],
            options={
                'verbose_name': 'Project solving request',
                'verbose_name_plural': 'Project solving requests',
                'ordering': ['-date', '-start_time', '-pk'],
            },
        ),
        migrations.CreateModel(
            name='FacultyProjectRequestStudent',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('request', models.ForeignKey(on_delete=django.db.models.deletion.CASCADE, related_name='student_lines', to='core.facultyprojectrequest')),
                ('student', models.ForeignKey(on_delete=django.db.models.deletion.CASCADE, to='core.student')),
            ],
            options={
                'verbose_name': 'Project request student',
                'verbose_name_plural': 'Project request students',
                'ordering': ['student__roll_no'],
                'unique_together': {('request', 'student')},
            },
        ),
    ]
