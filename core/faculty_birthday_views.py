"""Faculty wishes: send from HOD/admin dashboard; faculty inbox (birthday + anniversary)."""
from __future__ import annotations

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.shortcuts import get_object_or_404, redirect, render
from django.utils import timezone
from django.views.decorators.http import require_POST

from core.faculty_birthday import (
    WISH_KIND_ANNIVERSARY,
    WISH_KIND_BIRTHDAY,
    anniversary_headline,
    build_wish_cards_for_department,
    create_birthday_wish,
    faculty_queryset_for_wish_scope,
    mark_wishes_read,
    wishes_for_faculty,
    years_of_service,
)
from core.models import Faculty


def _is_birthday_today(faculty: Faculty | None) -> bool:
    if not faculty or not faculty.date_of_birth:
        return False
    today = timezone.localdate()
    return (
        faculty.date_of_birth.month == today.month
        and faculty.date_of_birth.day == today.day
    )


def _is_anniversary_today(faculty: Faculty | None) -> bool:
    if not faculty or not faculty.date_of_joining:
        return False
    today = timezone.localdate()
    if (
        faculty.date_of_joining.month != today.month
        or faculty.date_of_joining.day != today.day
    ):
        return False
    return years_of_service(faculty.date_of_joining, on_date=today) >= 1


def _sender_display_name(request) -> str:
    from core.views import get_faculty_user, is_hod, is_super_admin, user_can_admin, user_can_faculty

    fac = get_faculty_user(request) if user_can_faculty(request) else None
    if fac and fac.full_name:
        return fac.full_name
    if is_hod(request):
        return f'HOD ({request.user.username})'
    if is_super_admin(request) or user_can_admin(request):
        return f'Admin ({request.user.get_full_name() or request.user.username})'
    return request.user.get_full_name() or request.user.username or 'Colleague'


@login_required
@require_POST
def send_faculty_birthday_wish(request):
    """HOD/admin (or peer faculty) sends a birthday or anniversary wish."""
    from core.views import (
        get_admin_department,
        get_faculty_user,
        get_faculty_working_department,
        is_super_admin,
        user_can_admin,
        user_can_faculty,
    )

    next_url = (request.POST.get('next') or '').strip() or None
    recipient_id = (request.POST.get('recipient_id') or '').strip()
    message = (request.POST.get('message') or '').strip()
    wish_kind = (request.POST.get('wish_kind') or WISH_KIND_BIRTHDAY).strip().lower()
    if wish_kind not in (WISH_KIND_BIRTHDAY, WISH_KIND_ANNIVERSARY):
        wish_kind = WISH_KIND_BIRTHDAY

    if not user_can_admin(request) and not user_can_faculty(request):
        messages.error(request, 'Access denied.')
        return redirect(next_url or 'accounts:role_redirect')

    recipient = get_object_or_404(Faculty, pk=recipient_id)

    allowed = False
    if user_can_admin(request):
        dept = get_admin_department(request)
        if is_super_admin(request) and not dept:
            allowed = True
        elif dept and faculty_queryset_for_wish_scope(dept).filter(pk=recipient.pk).exists():
            allowed = True
    if user_can_faculty(request) and not allowed:
        fac = get_faculty_user(request)
        dept = get_faculty_working_department(request) or (fac.department if fac else None)
        if fac and fac.pk == recipient.pk:
            messages.error(request, 'You cannot send a wish to yourself.')
            return redirect(next_url or 'core:faculty_dashboard')
        if dept and faculty_queryset_for_wish_scope(dept).filter(pk=recipient.pk).exists():
            allowed = True

    if not allowed:
        messages.error(request, 'You cannot send a wish to this faculty.')
        return redirect(next_url or 'core:admin_dashboard')

    if not message:
        messages.error(request, 'Please write a message.')
        return redirect(next_url or 'core:admin_dashboard')

    wish = create_birthday_wish(
        recipient=recipient,
        message=message,
        sender_user=request.user,
        sender_name=_sender_display_name(request),
        wish_kind=wish_kind,
    )
    if wish:
        label = 'Anniversary' if wish_kind == WISH_KIND_ANNIVERSARY else 'Birthday'
        messages.success(request, f'{label} wish sent to {recipient.full_name}.')
    else:
        messages.error(request, 'Could not send the wish. Try again.')
    return redirect(next_url or 'core:admin_dashboard')


@login_required
def faculty_birthday_wishes(request):
    """Faculty inbox: birthday and anniversary wishes received."""
    from core.views import get_faculty_user, user_can_faculty

    if not user_can_faculty(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    faculty = get_faculty_user(request)
    if not faculty:
        messages.error(request, 'No faculty profile linked.')
        return redirect('accounts:logout')

    if request.method == 'POST' and (request.POST.get('action') or '') == 'mark_all_read':
        n = mark_wishes_read(faculty)
        if n:
            messages.success(request, f'Marked {n} wish(es) as read.')
        return redirect('core:faculty_birthday_wishes')

    qs = wishes_for_faculty(faculty)
    unread_ids = list(qs.filter(is_read=False).values_list('pk', flat=True)[:200])
    wishes = list(qs[:100])
    if unread_ids:
        mark_wishes_read(faculty, unread_ids)

    years = years_of_service(faculty.date_of_joining) if faculty.date_of_joining else 0
    return render(
        request,
        'core/faculty/birthday_wishes.html',
        {
            'faculty': faculty,
            'wishes': wishes,
            'today_is_birthday': _is_birthday_today(faculty),
            'today_is_anniversary': _is_anniversary_today(faculty),
            'anniversary_years': years,
            'anniversary_headline': anniversary_headline(years) if years >= 1 else '',
        },
    )


def _dashboard_wish_context(request, dept, *, next_name: str, self_fac: Faculty | None) -> dict:
    cards = build_wish_cards_for_department(dept, exclude_faculty=self_fac)
    return {
        'wish_cards_today': cards,
        'birthday_faculties_today': [c['faculty'] for c in cards if c['kind'] == WISH_KIND_BIRTHDAY],
        'anniversary_faculties_today': [c['faculty'] for c in cards if c['kind'] == WISH_KIND_ANNIVERSARY],
        'birthday_wish_next': next_name,
        'my_birthday_today': _is_birthday_today(self_fac),
        'my_anniversary_today': _is_anniversary_today(self_fac),
        'my_anniversary_headline': (
            anniversary_headline(years_of_service(self_fac.date_of_joining))
            if self_fac and _is_anniversary_today(self_fac)
            else ''
        ),
    }


def admin_dashboard_birthday_context(request, dept) -> dict:
    from core.views import get_faculty_user

    return _dashboard_wish_context(
        request,
        dept,
        next_name='core:admin_dashboard',
        self_fac=get_faculty_user(request),
    )


def faculty_dashboard_birthday_context(request, faculty, dept) -> dict:
    return _dashboard_wish_context(
        request,
        dept,
        next_name='core:faculty_dashboard',
        self_fac=faculty,
    )
