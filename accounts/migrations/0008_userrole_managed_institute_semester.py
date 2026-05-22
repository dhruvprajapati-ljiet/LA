import django.db.models.deletion
from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0053_risk_mentor_introduction_call'),
        ('accounts', '0007_delete_userroledepartmentassignment'),
    ]

    operations = [
        migrations.AddField(
            model_name='userrole',
            name='managed_institute_semester',
            field=models.ForeignKey(
                blank=True,
                help_text='Semester-scoped super admin: leave blank only for full institute super admin (all semesters).',
                null=True,
                on_delete=django.db.models.deletion.PROTECT,
                related_name='semester_super_admin_roles',
                to='core.institutesemester',
            ),
        ),
    ]
