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

    def __str__(self):
        extra = ''
        if self.managed_institute_semester_id:
            extra = f', {self.managed_institute_semester}'
        elif self.role == 'admin' and not self.department_id:
            extra = ', full super admin'
        return f"{self.user.username} ({self.get_role_display()}{extra})"
