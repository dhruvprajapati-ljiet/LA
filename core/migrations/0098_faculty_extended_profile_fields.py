from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0097_risk_student_info_dual_default_off'),
    ]

    operations = [
        migrations.AddField(
            model_name='faculty',
            name='pan_no',
            field=models.CharField(blank=True, max_length=20),
        ),
        migrations.AddField(
            model_name='faculty',
            name='biometric_no',
            field=models.CharField(blank=True, max_length=30),
        ),
        migrations.AddField(
            model_name='faculty',
            name='employee_code',
            field=models.CharField(blank=True, max_length=40),
        ),
        migrations.AddField(
            model_name='faculty',
            name='qualification_degree',
            field=models.CharField(blank=True, max_length=120),
        ),
        migrations.AddField(
            model_name='faculty',
            name='qualification_university',
            field=models.CharField(blank=True, max_length=200),
        ),
        migrations.AddField(
            model_name='faculty',
            name='qualification_attained_date',
            field=models.CharField(
                blank=True,
                help_text='Date/month/year of highest qualification (as in HR sheet)',
                max_length=80,
            ),
        ),
        migrations.AddField(
            model_name='faculty',
            name='designation_norms',
            field=models.CharField(blank=True, max_length=200),
        ),
        migrations.AddField(
            model_name='faculty',
            name='date_designated_professor',
            field=models.DateField(
                blank=True,
                help_text='Date designated Professor / Associate Professor',
                null=True,
            ),
        ),
        migrations.AddField(
            model_name='faculty',
            name='profile_department_code',
            field=models.CharField(
                blank=True,
                help_text='Current department code in LJIET system (e.g. SY1)',
                max_length=50,
            ),
        ),
        migrations.AddField(
            model_name='faculty',
            name='department_as_per_qualification',
            field=models.CharField(blank=True, max_length=100),
        ),
        migrations.AddField(
            model_name='faculty',
            name='ljiet_role',
            field=models.CharField(
                blank=True,
                help_text='HOD / faculty / admin as per LJIET system',
                max_length=80,
            ),
        ),
        migrations.AddField(
            model_name='faculty',
            name='current_hod_name',
            field=models.CharField(blank=True, max_length=30),
        ),
        migrations.AddField(
            model_name='faculty',
            name='specialization',
            field=models.CharField(blank=True, max_length=200),
        ),
        migrations.AddField(
            model_name='faculty',
            name='research_paper_publication',
            field=models.CharField(blank=True, max_length=300),
        ),
        migrations.AddField(
            model_name='faculty',
            name='phd_guidance',
            field=models.CharField(blank=True, max_length=50),
        ),
        migrations.AddField(
            model_name='faculty',
            name='faculty_receiving_phd',
            field=models.CharField(blank=True, max_length=50),
        ),
    ]
