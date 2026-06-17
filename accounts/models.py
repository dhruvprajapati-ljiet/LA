"""
User roles: Admin, Faculty, Student.
"""
from django.core.exceptions import ValidationError
from django.db import models
from django.contrib.auth.models import User


class UserRole(models.Model):
    ROLE_CHOICES = [
        ('admin', 'Admin'),
        ('hod', 'HOD'),
        ('exam_admin', 'Exam Admin'),
        ('exam_section', 'Exam Section'),
        ('dept_exam_parent', 'Department exam coordinator (parent)'),
        ('dept_exam_child', 'Department exam sub-unit (e.g. SY_1)'),
        ('admission', 'Admission'),
        ('faculty', 'Faculty'),
        ('student', 'Student'),
    ]
    user = models.OneToOneField(User, on_delete=models.CASCADE, related_name='role_profile')
    role = models.CharField(max_length=20, choices=ROLE_CHOICES)
    # For role='admin': if set, this user is a departmental admin (only this dept); if null, super admin (all depts).
    department = models.ForeignKey(
        'core.Department', on_delete=models.SET_NULL, null=True, blank=True, related_name='admin_users'
    )
    # For role='admin' with department null: if set, same powers as super admin but only for this academic semester.
    managed_institute_semester = models.ForeignKey(
        'core.InstituteSemester',
        on_delete=models.PROTECT,
        null=True,
        blank=True,
        related_name='semester_super_admin_roles',
        help_text='Semester-scoped super admin: leave blank only for full institute super admin (all semesters).',
    )
    admission_year = models.ForeignKey(
        'core.AdmissionYear',
        on_delete=models.PROTECT,
        null=True,
        blank=True,
        related_name='admission_user_roles',
        help_text='For Admission role: which intake this login manages (drafts and departments are limited to this admission year).',
    )
    admission_can_manage_users = models.BooleanField(
        default=True,
        help_text='For Admission role: can create additional admission users under the same intake.',
    )
    semester_name = models.CharField(
        max_length=20,
        blank=True,
        default='',
        help_text='Short semester label for departmental admin (e.g. I, II, III). Used on reports and exports.',
    )

    def clean(self):
        super().clean()
        if self.managed_institute_semester_id:
            if self.role != 'admin':
                raise ValidationError(
                    {'managed_institute_semester': 'Only admin users can be assigned to an academic semester.'}
                )
            if self.department_id:
                raise ValidationError(
                    {
                        'managed_institute_semester': 'Remove department assignment or clear semester scope — not both.'
                    }
                )
        if self.role != 'admission' and self.admission_year_id:
            raise ValidationError({'admission_year': 'Only admission users can be assigned an admission year.'})
        if self.role != 'admission' and self.admission_can_manage_users:
            raise ValidationError(
                {'admission_can_manage_users': 'Only admission users can manage admission users.'}
            )

    def __str__(self):
        extra = ''
        if self.managed_institute_semester_id:
            extra = f', {self.managed_institute_semester}'
        elif self.role == 'admin' and not self.department_id:
            extra = ', full super admin'
        return f"{self.user.username} ({self.get_role_display()}{extra})"
