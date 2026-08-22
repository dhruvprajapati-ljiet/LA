from django.db import migrations, models
import django.db.models.deletion


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0117_department_faculty_show_nt_dr'),
    ]

    operations = [
        migrations.CreateModel(
            name='ExamAttendanceSheetConfig',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('total_blocks', models.PositiveSmallIntegerField(default=1)),
                ('exam_name', models.CharField(blank=True, default='', max_length=120)),
                ('exam_option', models.CharField(blank=True, default='', max_length=120)),
                ('exam_date', models.DateField(blank=True, null=True)),
                ('exam_timing', models.CharField(blank=True, default='', max_length=120)),
                ('semester_label', models.CharField(blank=True, default='', max_length=80)),
                ('template_file', models.FileField(blank=True, null=True, upload_to='exam_attendance_templates/')),
                ('updated_at', models.DateTimeField(auto_now=True)),
                ('profile', models.OneToOneField(on_delete=django.db.models.deletion.CASCADE, related_name='attendance_sheet_config', to='core.departmentexamprofile')),
            ],
            options={
                'verbose_name': 'Exam attendance sheet config',
                'verbose_name_plural': 'Exam attendance sheet configs',
            },
        ),
        migrations.CreateModel(
            name='ExamAttendanceSubject',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('subject_code', models.CharField(max_length=40)),
                ('subject_name', models.CharField(blank=True, default='', max_length=200)),
                ('created_at', models.DateTimeField(auto_now_add=True)),
                ('updated_at', models.DateTimeField(auto_now=True)),
                ('profile', models.ForeignKey(on_delete=django.db.models.deletion.CASCADE, related_name='attendance_subjects', to='core.departmentexamprofile')),
            ],
            options={
                'verbose_name': 'Exam attendance subject',
                'verbose_name_plural': 'Exam attendance subjects',
                'ordering': ['subject_code', 'subject_name'],
            },
        ),
        migrations.CreateModel(
            name='ExamAttendanceBranchRank',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('branch_name', models.CharField(max_length=80)),
                ('sort_rank', models.PositiveSmallIntegerField(default=1)),
                ('config', models.ForeignKey(on_delete=django.db.models.deletion.CASCADE, related_name='branch_ranks', to='core.examattendancesheetconfig')),
            ],
            options={
                'verbose_name': 'Exam attendance branch rank',
                'verbose_name_plural': 'Exam attendance branch ranks',
                'ordering': ['sort_rank', 'branch_name'],
            },
        ),
        migrations.CreateModel(
            name='ExamAttendanceBlock',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('block_no', models.PositiveSmallIntegerField()),
                ('room_no', models.CharField(blank=True, default='', max_length=60)),
                ('student_count', models.PositiveIntegerField(default=0)),
                ('config', models.ForeignKey(on_delete=django.db.models.deletion.CASCADE, related_name='blocks', to='core.examattendancesheetconfig')),
            ],
            options={
                'verbose_name': 'Exam attendance block',
                'verbose_name_plural': 'Exam attendance blocks',
                'ordering': ['block_no'],
            },
        ),
        migrations.AddConstraint(
            model_name='examattendancesubject',
            constraint=models.UniqueConstraint(fields=('profile', 'subject_code'), name='uniq_exam_attendance_subject_code_per_profile'),
        ),
        migrations.AddConstraint(
            model_name='examattendancebranchrank',
            constraint=models.UniqueConstraint(fields=('config', 'branch_name'), name='uniq_exam_attendance_branch_rank_per_config'),
        ),
        migrations.AddConstraint(
            model_name='examattendanceblock',
            constraint=models.UniqueConstraint(fields=('config', 'block_no'), name='uniq_exam_attendance_block_per_config'),
        ),
    ]
