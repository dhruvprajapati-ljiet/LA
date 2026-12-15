"""Faculty wishes helpers — birthdays, work anniversaries, and messages."""
from __future__ import annotations

from datetime import date
from typing import Any

from django.db.models import Q, QuerySet
from django.utils import timezone

from core.models import Faculty, FacultyBirthdayWish

WISH_KIND_BIRTHDAY = 'birthday'
WISH_KIND_ANNIVERSARY = 'anniversary'
INSTITUTION_NAME = 'L.J University'


def faculties_with_birthday_today(
    qs: QuerySet | None = None,
    *,
    on_date: date | None = None,
) -> QuerySet:
    """Filter faculty whose ``date_of_birth`` month/day matches ``on_date`` (default today)."""
    day = on_date or timezone.localdate()
    base = qs if qs is not None else Faculty.objects.all()
    return (
        base.filter(date_of_birth__isnull=False)
        .filter(date_of_birth__month=day.month, date_of_birth__day=day.day)
        .select_related('department', 'user')
        .order_by('full_name')
    )


def faculties_with_work_anniversary_today(
    qs: QuerySet | None = None,
    *,
    on_date: date | None = None,
) -> QuerySet:
    """Filter faculty whose ``date_of_joining`` month/day matches today (completed ≥1 year)."""
    day = on_date or timezone.localdate()
    base = qs if qs is not None else Faculty.objects.all()
    return (
        base.filter(date_of_joining__isnull=False)
        .filter(date_of_joining__month=day.month, date_of_joining__day=day.day)
        .filter(date_of_joining__lt=day)  # not first day / future
        .select_related('department', 'user')
        .order_by('full_name')
    )


def years_of_service(doj: date | None, *, on_date: date | None = None) -> int:
    if not doj:
        return 0
    day = on_date or timezone.localdate()
    years = day.year - doj.year
    if (day.month, day.day) < (doj.month, doj.day):
        years -= 1
    return max(0, years)


def anniversary_headline(years: int) -> str:
    if years <= 0:
        return f'Welcome to {INSTITUTION_NAME}!'
    unit = 'year' if years == 1 else 'years'
    return f'Congratulations, {years} {unit} completed at {INSTITUTION_NAME}'


def _faculty_identity_key(faculty: Faculty) -> str:
    """Collapse duplicate person rows (same short name / portal root) across divisions."""
    from core.faculty_scope import portal_faculty_root

    try:
        root = portal_faculty_root(faculty)
        if root and root.pk:
            return f'root:{root.pk}'
    except Exception:
        pass
    sn = (faculty.short_name or '').strip().upper()
    if sn:
        return f'sn:{sn}'
    return f'id:{faculty.pk}'


def _dedupe_faculty_rows(rows: list[Faculty], *, prefer_attr: str | None = None) -> list[Faculty]:
    """Keep one row per person; prefer the row that has ``prefer_attr`` set."""
    best: dict[str, Faculty] = {}
    for fac in rows:
        key = _faculty_identity_key(fac)
        prev = best.get(key)
        if prev is None:
            best[key] = fac
            continue
        if prefer_attr:
            prev_val = getattr(prev, prefer_attr, None)
            cur_val = getattr(fac, prefer_attr, None)
            if prev_val is None and cur_val is not None:
                best[key] = fac
    return list(best.values())


def faculty_queryset_for_wish_scope(dept=None) -> QuerySet:
    """
    Faculty visible for birthday/anniversary wishes.

    Includes **all faculty** under every **active** institute semester
    (``faculty_portal_active=True``), so wishes appear for the whole institute
    regardless of which division the viewer has selected.
    """
    from core.models import Department, InstituteSemester

    active_sem_ids = list(
        InstituteSemester.objects.filter(faculty_portal_active=True).values_list('pk', flat=True)
    )
    if active_sem_ids:
        depts = Department.objects.filter(institute_semester_id__in=active_sem_ids)
    elif dept is not None:
        # No active semester flagged — fall back to viewer's semester / dept
        sem_id = getattr(dept, 'institute_semester_id', None)
        if sem_id:
            depts = Department.objects.filter(institute_semester_id=sem_id)
        else:
            depts = Department.objects.filter(pk=dept.pk)
    else:
        depts = Department.objects.all()

    dept_ids = list(depts.values_list('pk', flat=True))
    if not dept_ids:
        return Faculty.objects.none()

    return (
        Faculty.objects.filter(
            Q(department_id__in=dept_ids) | Q(department_memberships__department_id__in=dept_ids)
        )
        .select_related('department', 'user')
        .distinct()
        .order_by('full_name')
    )


def birthday_faculties_for_department(dept=None) -> list[Faculty]:
    rows = list(faculties_with_birthday_today(faculty_queryset_for_wish_scope(dept)))
    return _dedupe_faculty_rows(rows, prefer_attr='date_of_birth')


def anniversary_faculties_for_department(dept=None) -> list[Faculty]:
    day = timezone.localdate()
    rows = []
    for fac in faculties_with_work_anniversary_today(
        faculty_queryset_for_wish_scope(dept), on_date=day
    ):
        if years_of_service(fac.date_of_joining, on_date=day) >= 1:
            rows.append(fac)
    return _dedupe_faculty_rows(rows, prefer_attr='date_of_joining')


def build_wish_cards_for_department(
    dept,
    *,
    exclude_faculty: Faculty | None = None,
) -> list[dict[str, Any]]:
    """
    Dashboard cards for today: birthdays + work anniversaries (multiple of each).

    Each card: kind, faculty, years (anniversary only), title, subtitle, placeholder.
    """
    day = timezone.localdate()
    exclude_keys: set[str] = set()
    if exclude_faculty:
        exclude_keys.add(_faculty_identity_key(exclude_faculty))
    cards: list[dict[str, Any]] = []

    for fac in birthday_faculties_for_department(dept):
        if _faculty_identity_key(fac) in exclude_keys:
            continue
        cards.append(
            {
                'kind': WISH_KIND_BIRTHDAY,
                'faculty': fac,
                'years': None,
                'badge': 'Birthday',
                'title': fac.full_name,
                'subtitle_line': 'Happy Birthday!',
                'placeholder': 'Write your birthday wish…',
            }
        )

    for fac in anniversary_faculties_for_department(dept):
        if _faculty_identity_key(fac) in exclude_keys:
            continue
        years = years_of_service(fac.date_of_joining, on_date=day)
        cards.append(
            {
                'kind': WISH_KIND_ANNIVERSARY,
                'faculty': fac,
                'years': years,
                'badge': 'Work anniversary',
                'title': fac.full_name,
                'subtitle_line': anniversary_headline(years),
                'placeholder': 'Write your anniversary wish…',
            }
        )

    cards.sort(
        key=lambda c: (0 if c['kind'] == WISH_KIND_BIRTHDAY else 1, c['faculty'].full_name or '')
    )
    return cards


def unread_wish_count_for_faculty(faculty: Faculty | None) -> int:
    if not faculty:
        return 0
    from django.core.cache import cache

    cache_key = f'fac_wish_unread:v1:{faculty.pk}'
    cached = cache.get(cache_key)
    if cached is not None:
        return int(cached)
    n = FacultyBirthdayWish.objects.filter(recipient=faculty, is_read=False).count()
    cache.set(cache_key, n, timeout=60)
    return n


def wishes_for_faculty(faculty: Faculty) -> QuerySet:
    return (
        FacultyBirthdayWish.objects.filter(recipient=faculty)
        .select_related('sender_user')
        .order_by('-created_at')
    )


def create_birthday_wish(
    *,
    recipient: Faculty,
    message: str,
    sender_user=None,
    sender_name: str = '',
    wish_kind: str = WISH_KIND_BIRTHDAY,
) -> FacultyBirthdayWish | None:
    text = (message or '').strip()
    if not text or not recipient:
        return None
    if len(text) > 1000:
        text = text[:1000]
    kind = (wish_kind or WISH_KIND_BIRTHDAY).strip().lower()
    if kind not in (WISH_KIND_BIRTHDAY, WISH_KIND_ANNIVERSARY):
        kind = WISH_KIND_BIRTHDAY
    name = (sender_name or '').strip()
    if not name and sender_user is not None:
        name = (
            getattr(getattr(sender_user, 'faculty_profile', None), 'full_name', None)
            or getattr(sender_user, 'get_full_name', lambda: '')()
            or getattr(sender_user, 'username', '')
            or 'Colleague'
        )
    wish = FacultyBirthdayWish.objects.create(
        recipient=recipient,
        sender_user=sender_user if getattr(sender_user, 'is_authenticated', False) else None,
        sender_name=name[:200],
        message=text,
        wish_kind=kind,
    )
    from django.core.cache import cache

    cache.delete(f'fac_wish_unread:v1:{recipient.pk}')
    return wish


def mark_wishes_read(faculty: Faculty, wish_ids: list[int] | None = None) -> int:
    qs = FacultyBirthdayWish.objects.filter(recipient=faculty, is_read=False)
    if wish_ids:
        qs = qs.filter(pk__in=wish_ids)
    n = qs.update(is_read=True)
    if n:
        from django.core.cache import cache

        cache.delete(f'fac_wish_unread:v1:{faculty.pk}')
    return n
