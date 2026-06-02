"""Faculty portal reviews & suggestions; super admin inbox."""
from __future__ import annotations

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.http import HttpResponseForbidden
from django.shortcuts import redirect, render

from core.faculty_scope import get_faculty_working_department, portal_faculty_root
from core.models import FacultyPortalReview, FacultyPortalSuggestion
from core.views import get_faculty_user, is_super_admin, user_can_faculty


def faculty_suggestion_feedback_allowed(request) -> bool:
    """True when the faculty member's working department allows Suggestion & Feedback."""
    if not user_can_faculty(request):
        return False
    from core.faculty_scope import faculty_portal_member_departments_qs

    fac = get_faculty_user(request)
    if not fac:
        return False
    dept = get_faculty_working_department(request)
    if dept is not None:
        return bool(getattr(dept, 'faculty_show_suggestion_feedback', False))
    root = portal_faculty_root(fac)
    member_depts = faculty_portal_member_departments_qs(fac)
    if member_depts.exists():
        return member_depts.filter(faculty_show_suggestion_feedback=True).exists()
    if root.department_id:
        return bool(getattr(root.department, 'faculty_show_suggestion_feedback', False))
    return False


def _faculty_for_feedback(request):
    fac = get_faculty_user(request)
    if not fac:
        return None
    return portal_faculty_root(fac)


def _parse_star_rating(raw: str) -> int | None:
    try:
        n = int((raw or '').strip())
    except (TypeError, ValueError):
        return None
    if 1 <= n <= 5:
        return n
    return None


@login_required
def faculty_feedback(request):
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    if not faculty_suggestion_feedback_allowed(request):
        messages.error(request, 'Suggestion & Feedback is turned off for your department.')
        return redirect('core:faculty_dashboard')
    faculty = _faculty_for_feedback(request)
    if not faculty:
        messages.error(request, 'No faculty profile is linked to your login.')
        return redirect('core:faculty_dashboard')

    dept = get_faculty_working_department(request) or faculty.department

    if request.method == 'POST':
        action = (request.POST.get('action') or '').strip()
        if action == 'submit_review':
            rating = _parse_star_rating(request.POST.get('website_rating'))
            website = (request.POST.get('website_review') or '').strip()
            if rating is None:
                messages.error(request, 'Please select a star rating (1 to 5) for the website.')
            else:
                FacultyPortalReview.objects.create(
                    faculty=faculty,
                    department=dept,
                    website_rating=rating,
                    website_review=website,
                    developer_review='',
                )
                messages.success(request, 'Thank you — your review has been submitted.')
            return redirect('core:faculty_feedback')
        if action == 'submit_suggestion':
            text = (request.POST.get('suggestion_text') or '').strip()
            if not text:
                messages.error(request, 'Please enter your suggestion.')
            else:
                FacultyPortalSuggestion.objects.create(
                    faculty=faculty,
                    department=dept,
                    suggestion_text=text[:8000],
                )
                messages.success(request, 'Thank you — your suggestion has been submitted.')
            return redirect('core:faculty_feedback')

    my_reviews = (
        FacultyPortalReview.objects.filter(faculty=faculty)
        .select_related('department')
        .order_by('-created_at')[:20]
    )
    my_suggestions = (
        FacultyPortalSuggestion.objects.filter(faculty=faculty)
        .select_related('department')
        .order_by('-created_at')[:20]
    )

    return render(
        request,
        'core/faculty/feedback.html',
        {
            'faculty': faculty,
            'department': dept,
            'my_reviews': my_reviews,
            'my_suggestions': my_suggestions,
            'star_choices': range(1, 6),
        },
    )


@login_required
def admin_faculty_feedback_inbox(request):
    if not is_super_admin(request):
        return HttpResponseForbidden('Super admin only.')

    tab = (request.GET.get('tab') or 'reviews').strip().lower()
    if tab not in ('reviews', 'suggestions'):
        tab = 'reviews'

    reviews = (
        FacultyPortalReview.objects.select_related('faculty', 'department')
        .order_by('-created_at')
    )
    suggestions = (
        FacultyPortalSuggestion.objects.select_related('faculty', 'department')
        .order_by('-created_at')
    )

    return render(
        request,
        'core/admin/faculty_feedback_inbox.html',
        {
            'tab': tab,
            'reviews': reviews,
            'suggestions': suggestions,
            'review_count': reviews.count(),
            'suggestion_count': suggestions.count(),
            'star_choices': range(1, 6),
        },
    )
