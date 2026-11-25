from django.shortcuts import render, redirect
from django.contrib.auth import authenticate, login, logout, get_user_model, update_session_auth_hash
from django.contrib.auth.decorators import login_required
from django.contrib.auth.password_validation import validate_password
from django.core.exceptions import ValidationError
from django.views.decorators.http import require_http_methods
from django.contrib import messages

from .models import UserRole
from .security import (
    login_clear_failures,
    login_is_blocked,
    login_register_failure,
    password_change_clear_failures,
    password_change_is_blocked,
    password_change_register_failure,
)

User = get_user_model()

# Set on successful sign-in via /login/admission/; read in logout_view *before* logout() (session is cleared on logout).
_LOGOUT_RETURN_SESSION_KEY = 'accounts_logout_return_portal'

_GENERIC_AUTH_ERROR = 'Invalid username or password.'
_GENERIC_PW_CHANGE_ERROR = 'Could not change password. Check your details and try again.'
_RATE_LIMIT_MSG = 'Too many attempts. Please wait 15 minutes and try again.'


def _authenticate_username_flexible(request, username_raw: str, password: str):
    """
    Authenticate with forgiving username handling:
    - trims whitespace
    - resolves case-insensitive username to canonical stored username
    """
    username = (username_raw or '').strip()
    if not username or not password:
        return None
    # Prefer exact first; fallback to case-insensitive lookup.
    user = authenticate(request, username=username, password=password)
    if user is not None:
        return user
    match = User.objects.filter(username__iexact=username).only('username').first()
    if not match:
        return None
    return authenticate(request, username=match.username, password=password)


def _do_login_post(request, *, admission: bool):
    username = request.POST.get('username')
    password = request.POST.get('password')
    if login_is_blocked(request, username or ''):
        messages.error(request, _RATE_LIMIT_MSG)
        return None
    user = _authenticate_username_flexible(request, username, password)
    if user is not None and getattr(user, 'is_active', True):
        login(request, user)
        login_clear_failures(request, username or '')
        if admission:
            request.session[_LOGOUT_RETURN_SESSION_KEY] = 'admission'
        else:
            request.session.pop(_LOGOUT_RETURN_SESSION_KEY, None)
            try:
                from core.faculty_scope import ensure_faculty_default_department_on_login

                ensure_faculty_default_department_on_login(request, user)
            except Exception:
                pass
        return redirect('accounts:role_redirect')
    login_register_failure(request, username or '')
    messages.error(request, _GENERIC_AUTH_ERROR)
    return None


def login_view(request):
    if request.user.is_authenticated:
        return redirect('accounts:role_redirect')
    if request.method == 'POST':
        result = _do_login_post(request, admission=False)
        if result is not None:
            return result
    return render(request, 'accounts/login.html')


def admission_login_view(request):
    """Sign-in page styled for admission (pre-enrollment SIF) portal logins."""
    if request.user.is_authenticated:
        return redirect('accounts:role_redirect')
    if request.method == 'POST':
        result = _do_login_post(request, admission=True)
        if result is not None:
            return result
    return render(request, 'accounts/admission_login.html')


@login_required
@require_http_methods(['GET', 'POST'])
def logout_view(request):
    """Logout via POST (CSRF-protected). GET still works but POSTs from nav forms are preferred."""
    logout(request)
    messages.success(request, 'You have been logged out.')
    return redirect('accounts:login')


@login_required
def role_redirect(request):
    """Redirect to the correct dashboard based on user role."""
    try:
        role_profile = request.user.role_profile
    except UserRole.DoesNotExist:
        # Superuser or staff -> admin dashboard
        if request.user.is_superuser or request.user.is_staff:
            return redirect('core:admin_dashboard')
        messages.warning(request, 'No role assigned. Contact administrator.')
        return redirect('accounts:login')
    if role_profile.role in ('admin', 'hod'):
        return redirect('core:admin_dashboard')
    if role_profile.role == 'exam_admin':
        return redirect('core:exam_admin_dashboard')
    if role_profile.role == 'exam_section':
        return redirect('core:exam_section_dashboard')
    if role_profile.role in ('dept_exam_parent', 'dept_exam_child'):
        return redirect('core:dept_exam_dashboard')
    if role_profile.role == 'faculty':
        return redirect('core:faculty_dashboard')
    if role_profile.role == 'admission':
        return redirect('core:admission_dashboard')
    if role_profile.role == 'student':
        return redirect('core:student_dashboard')
    return redirect('core:home')


def change_password_view(request):
    """Change password: logged-in or anonymous (username + current password). Rate-limited; no user enumeration."""
    show_username = not request.user.is_authenticated
    if request.method != 'POST':
        return render(request, 'accounts/change_password.html', {'show_username': show_username})

    if password_change_is_blocked(request):
        messages.error(request, _RATE_LIMIT_MSG)
        return render(request, 'accounts/change_password.html', {'show_username': show_username})

    # Determine user (anonymous path does not reveal whether username exists).
    if request.user.is_authenticated:
        user = request.user
    else:
        username = request.POST.get('username', '').strip()
        user = User.objects.filter(username__iexact=username).first() if username else None

    old_password = request.POST.get('old_password', '')
    new_password = request.POST.get('new_password', '')
    confirm_password = request.POST.get('confirm_password', '')

    def _fail(msg=None):
        password_change_register_failure(request)
        messages.error(request, msg or _GENERIC_PW_CHANGE_ERROR)
        return render(request, 'accounts/change_password.html', {'show_username': show_username})

    if not user or not old_password or not user.check_password(old_password):
        return _fail()

    if not new_password or new_password != confirm_password:
        return _fail('New password and confirmation do not match.')

    try:
        validate_password(new_password, user=user)
    except ValidationError as exc:
        for err in exc.messages:
            messages.error(request, err)
        password_change_register_failure(request)
        return render(request, 'accounts/change_password.html', {'show_username': show_username})

    user.set_password(new_password)
    user.save(update_fields=['password'])
    password_change_clear_failures(request)
    if request.user.is_authenticated and request.user.pk == user.pk:
        update_session_auth_hash(request, user)
        messages.success(request, 'Your password has been changed successfully.')
        return redirect('accounts:role_redirect')
    messages.success(request, 'Your password has been changed successfully. Please sign in with your new password.')
    return redirect('accounts:login')
