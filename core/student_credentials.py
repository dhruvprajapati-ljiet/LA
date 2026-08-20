"""
Student login credentials: username = enrollment number, password = random 4-digit PIN.

Students without an enrollment number are skipped (pending) until enrollment exists.
The PIN is stored on Student.login_password so mentors/admins can view and reset it.
"""
from __future__ import annotations

import random
import re

from django.contrib.auth.models import User
from django.db.models import IntegerField, Q
from django.db.models.functions import Cast

from accounts.models import UserRole
from core.models import Student
from core.sif_d2d_excel_import import normalize_enrollment


def enrollment_username(student: Student) -> str:
    en = normalize_enrollment(getattr(student, 'enrollment_no', None) or '')
    if not en:
        return ''
    return re.sub(r'[^\w.@+-]', '', en)[:30]


def has_enrollment(student: Student) -> bool:
    return bool(enrollment_username(student))


def random_pin() -> str:
    return str(random.randint(0, 9999)).zfill(4)


def is_valid_pin(raw: str) -> bool:
    s = (raw or '').strip()
    return bool(re.fullmatch(r'\d{4}', s))


def student_is_pending(student: Student) -> bool:
    """True if this student cannot log in with enrollment yet."""
    uname = enrollment_username(student)
    if not uname:
        return True
    user = getattr(student, 'user', None)
    if user is None:
        return True
    return (user.username or '') != uname


def _ordered_students(qs):
    return qs.select_related('batch', 'mentor', 'user').annotate(
        roll_no_int=Cast('roll_no', IntegerField())
    ).order_by('batch__name', 'roll_no_int', 'roll_no')


def students_ready_to_generate(qs):
    """Has enrollment, but no matching login yet."""
    qs = qs.exclude(Q(enrollment_no__isnull=True) | Q(enrollment_no=''))
    out = []
    for st in _ordered_students(qs):
        if student_is_pending(st) and has_enrollment(st):
            out.append(st)
    return out


def issue_or_repair_student_login(student: Student, *, password: str | None = None) -> dict:
    """
    Create or repair login so username = enrollment.
    Returns a row dict. Raises ValueError if no enrollment or username clash.
    """
    username = enrollment_username(student)
    if not username:
        raise ValueError('No enrollment number — left pending.')
    pin = password if is_valid_pin(password or '') else random_pin()

    clash = User.objects.filter(username=username).first()
    user = student.user
    if clash and (not user or clash.pk != user.pk):
        raise ValueError(f'Username {username} already belongs to another account.')

    if user is None:
        user = User.objects.create_user(username=username, password=pin)
        student.user = user
        student.login_password = pin
        student.save(update_fields=['user', 'login_password'])
        UserRole.objects.get_or_create(user=user, defaults={'role': 'student'})
        status = 'new'
        note = 'New login created'
    else:
        changed = []
        if (user.username or '') != username:
            user.username = username
            changed.append('username')
        user.set_password(pin)
        user.save()
        student.login_password = pin
        student.save(update_fields=['login_password'])
        UserRole.objects.get_or_create(user=user, defaults={'role': 'student'})
        status = 'repaired' if changed else 'password_set'
        note = 'Username set to enrollment' if changed else 'Password generated'
    return {
        'student_id': student.pk,
        'department': student.department.name if student.department_id else '',
        'batch': student.batch.name if student.batch_id else '',
        'roll_no': student.roll_no,
        'enrollment_no': student.enrollment_no or '',
        'name': student.name,
        'username': username,
        'password': pin,
        'email': student.email or '',
        'status': status,
        'note': note,
    }


def generate_for_students(students: list[Student]) -> tuple[list[dict], list[dict]]:
    """Issue logins. Returns (created/updated rows, skipped pending/error rows)."""
    rows = []
    skipped = []
    for st in students:
        if not has_enrollment(st):
            skipped.append({
                'student_id': st.pk,
                'roll_no': st.roll_no,
                'name': st.name,
                'reason': 'No enrollment number (pending)',
            })
            continue
        if not student_is_pending(st):
            continue
        try:
            rows.append(issue_or_repair_student_login(st))
        except ValueError as e:
            skipped.append({
                'student_id': st.pk,
                'roll_no': st.roll_no,
                'name': st.name,
                'reason': str(e),
            })
    return rows, skipped


def set_student_password(student: Student, new_pin: str) -> None:
    if not student.user_id:
        raise ValueError('This student has no login yet. Generate credentials first.')
    if not is_valid_pin(new_pin):
        raise ValueError('Password must be exactly 4 digits.')
    pin = new_pin.strip()
    student.user.set_password(pin)
    student.user.save()
    student.login_password = pin
    student.save(update_fields=['login_password'])


def credential_row(student: Student) -> dict:
    uname = enrollment_username(student)
    user = getattr(student, 'user', None)
    pending = student_is_pending(student)
    return {
        'student': student,
        'username': (user.username if user else '') or uname,
        'password': (student.login_password or '').strip(),
        'pending': pending,
        'pending_reason': (
            'No enrollment number' if not uname
            else 'Login not generated yet'
        ) if pending else '',
        'has_login': bool(user),
    }
