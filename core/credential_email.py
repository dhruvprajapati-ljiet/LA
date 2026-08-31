"""Email helpers for faculty/student credential delivery."""
from django.conf import settings
from django.core.exceptions import ValidationError
from django.core.validators import validate_email
from django.db.models import Q

from core.faculty_scope import portal_faculty_root
from core.models import Faculty


def credential_from_email():
    """SMTP-friendly From address (many providers require matching EMAIL_HOST_USER)."""
    host_user = (getattr(settings, 'EMAIL_HOST_USER', '') or '').strip()
    if host_user and '@' in host_user:
        return host_user
    default = (getattr(settings, 'DEFAULT_FROM_EMAIL', '') or '').strip()
    if default:
        return default
    return 'noreply@localhost'


def is_smtp_configured():
    backend = (getattr(settings, 'EMAIL_BACKEND', '') or '').lower()
    if 'console' in backend or 'locmem' in backend:
        return False
    if 'smtp' in backend:
        return bool((getattr(settings, 'EMAIL_HOST_USER', '') or '').strip())
    return True


def _clean_email(value):
    email = (value or '').strip().replace('\u00a0', ' ').strip()
    if not email or '@' not in email:
        return ''
    try:
        validate_email(email)
    except ValidationError:
        # Accept simple user@domain.tld shapes that strict validation may reject.
        local, _, domain = email.partition('@')
        if local and domain and '.' in domain and ' ' not in email:
            return email
        return ''
    return email


def _email_from_faculty_row(faculty):
    root = portal_faculty_root(faculty)
    for candidate in (
        getattr(faculty, 'email', ''),
        getattr(root.user, 'email', '') if root and root.user_id else '',
        getattr(root, 'email', '') if root else '',
    ):
        email = _clean_email(candidate)
        if email:
            return email
    return ''


def faculty_row_export_email(faculty, login_user=None):
    """Best email for a Faculty model instance (handles linked portal_canonical rows)."""
    root = portal_faculty_root(faculty)
    user = login_user or (root.user if root and root.user_id else None) or faculty.user
    for candidate in (
        getattr(faculty, 'email', ''),
        getattr(user, 'email', '') if user else '',
        getattr(root, 'email', '') if root else '',
    ):
        email = _clean_email(candidate)
        if email:
            return email
    return ''


def resolve_faculty_credential_email(row, dept=None):
    """
    Resolve recipient email for a credentials CSV row.
    Checks CSV column, User.email, and any Faculty row for username (including linked rows).
    """
    if not row:
        return ''

    email = _clean_email(row.get('email'))
    if email:
        return email

    username = (row.get('username') or '').strip()
    short_name = (row.get('short_name') or '').strip()
    department_name = (row.get('department') or '').strip()

    if username:
        from django.contrib.auth.models import User

        user = User.objects.filter(username__iexact=username).first()
        if user:
            email = _clean_email(user.email)
            if email:
                return email

        qs = Faculty.objects.filter(
            Q(user__username__iexact=username) | Q(portal_canonical__user__username__iexact=username)
        ).select_related('user', 'portal_canonical', 'portal_canonical__user')

        if dept:
            fac = qs.filter(department=dept).first()
            if fac:
                email = _email_from_faculty_row(fac)
                if email:
                    return email
        elif department_name:
            fac = qs.filter(department__name=department_name).first()
            if fac:
                email = _email_from_faculty_row(fac)
                if email:
                    return email

        for fac in qs.order_by('-pk'):
            email = _email_from_faculty_row(fac)
            if email:
                return email

    if short_name and dept:
        fac = (
            Faculty.objects.filter(department=dept, short_name__iexact=short_name)
            .select_related('user', 'portal_canonical', 'portal_canonical__user')
            .first()
        )
        if fac:
            return _email_from_faculty_row(fac)

    return ''


def faculty_login_targets_for_department(dept):
    """
    One entry per unique portal login in a department (direct owner or linked via portal_canonical).
    Each dict has keys: faculty (row in this dept), root, user.
    """
    if not dept:
        return []
    faculties = (
        Faculty.objects.filter(department=dept)
        .select_related('user', 'portal_canonical', 'portal_canonical__user', 'department')
        .order_by('short_name')
    )
    seen_user_ids = set()
    targets = []
    for faculty in faculties:
        root = portal_faculty_root(faculty)
        if not root or not root.user_id:
            continue
        if root.user_id in seen_user_ids:
            continue
        seen_user_ids.add(root.user_id)
        targets.append({'faculty': faculty, 'root': root, 'user': root.user})
    return targets
