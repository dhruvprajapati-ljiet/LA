"""Leave Apply helpers — types from LJIET leave form Excel, balances, filenames."""
from __future__ import annotations

from copy import deepcopy
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any

from django.db import transaction

# Same order / codes as Leave Application Form Excel (row 8).
LEAVE_TYPES: tuple[str, ...] = ('CL', 'SD', 'Ex.L', 'EL', 'SL', 'RH', 'LWP', 'VL', 'DL')

LEAVE_TYPE_CHOICES = tuple((t, t) for t in LEAVE_TYPES)

HALF_CHOICES = (
    ('', 'Full day / N/A'),
    ('FIRST HALF', 'First half'),
    ('SECOND HALF', 'Second half'),
)

LOAD_CHOICES = (
    ('NO_LOAD', 'No Load'),
    ('LOAD', 'Load'),
)

D = Decimal
Q2 = Decimal('0.01')


def empty_balances() -> dict[str, str]:
    return {t: '0' for t in LEAVE_TYPES}


def _dec(val: Any) -> Decimal:
    if val is None or val == '':
        return D('0')
    try:
        return D(str(val)).quantize(Q2, rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError, TypeError):
        return D('0')


def normalize_balances(raw: Any) -> dict[str, str]:
    out = empty_balances()
    if isinstance(raw, dict):
        for t in LEAVE_TYPES:
            if t in raw:
                out[t] = format(_dec(raw.get(t)), 'f')
            # tolerate missing SD etc.
    return out


def format_days_token(days: Any) -> str:
    d = _dec(days)
    if d == d.to_integral_value():
        return str(int(d))
    s = format(d.normalize(), 'f')
    if '.' in s:
        s = s.rstrip('0').rstrip('.')
    return s or '0'


def format_leave_date(d) -> str:
    """26August2026 style."""
    return d.strftime('%d%B%Y')


def build_leave_filename(app, *, ext: str = 'pdf') -> str:
    """
    Match Excel naming, e.g.
    DVP_0.25CL_(SECOND HALF)26August2026TO 26August2026_NO_LOAD.pdf
    """
    short = (getattr(app.faculty, 'short_name', None) or 'FAC').strip().replace(' ', '')
    days = format_days_token(app.days)
    ltype = (app.leave_type or 'CL').strip()
    half = (app.half_label or '').strip()
    half_part = f'_({half})' if half else '_'
    d0 = format_leave_date(app.from_date)
    d1 = format_leave_date(app.to_date)
    load = (app.load_category or 'NO_LOAD').strip() or 'NO_LOAD'
    ext = (ext or 'pdf').lstrip('.')
    return f'{short}_{days}{ltype}{half_part}{d0}TO {d1}_{load}.{ext}'


def get_or_create_balance(faculty, department, *, user=None):
    from core.models import FacultyLeaveBalance

    obj, created = FacultyLeaveBalance.objects.get_or_create(
        faculty=faculty,
        department=department,
        defaults={
            'position': (getattr(faculty, 'designation', None) or '').strip(),
            'balances': empty_balances(),
            'updated_by': user,
        },
    )
    if not obj.position and (getattr(faculty, 'designation', None) or '').strip():
        obj.position = faculty.designation.strip()
        obj.save(update_fields=['position', 'updated_at'])
    bal = normalize_balances(obj.balances)
    if bal != (obj.balances or {}):
        obj.balances = bal
        obj.save(update_fields=['balances', 'updated_at'])
    return obj


def apply_leave_deduction(balances: dict, leave_type: str, days: Any) -> tuple[dict[str, str], dict[str, str]]:
    """Return (before, after) with leave_type reduced by days (floor at 0)."""
    before = normalize_balances(balances)
    after = deepcopy(before)
    lt = (leave_type or '').strip()
    if lt not in after:
        after[lt] = '0'
        before[lt] = before.get(lt, '0')
    remaining = _dec(after.get(lt, 0)) - _dec(days)
    if remaining < 0:
        remaining = D('0')
    after[lt] = format(remaining, 'f')
    return before, after


def restore_leave_credit(balances: dict, leave_type: str, days: Any) -> dict[str, str]:
    out = normalize_balances(balances)
    lt = (leave_type or '').strip()
    if lt not in out:
        out[lt] = '0'
    out[lt] = format(_dec(out.get(lt, 0)) + _dec(days), 'f')
    return out


def normalize_load_lines(raw_lines) -> list[dict]:
    """Keep up to 7 alternate-load rows for the Excel form (rows 19–25)."""
    out: list[dict] = []
    if not isinstance(raw_lines, list):
        return out
    for item in raw_lines:
        if not isinstance(item, dict):
            continue
        date_s = str(item.get('date') or '').strip()
        subject = str(item.get('subject') or '').strip()[:120]
        semester = str(item.get('semester') or '').strip()[:40]
        time_s = str(item.get('time') or '').strip()[:40]
        staff = str(item.get('staff') or '').strip()[:160]
        if not any((date_s, subject, semester, time_s, staff)):
            continue
        out.append(
            {
                'date': date_s,
                'subject': subject,
                'semester': semester,
                'time': time_s,
                'staff': staff,
            }
        )
        if len(out) >= 7:
            break
    return out


@transaction.atomic
def create_leave_application(
    *,
    faculty,
    department,
    leave_type: str,
    from_date,
    to_date,
    days,
    half_label: str = '',
    load_category: str = 'NO_LOAD',
    load_lines=None,
    reason: str = '',
    apply_date=None,
    user=None,
):
    from datetime import date as date_cls

    from core.models import FacultyLeaveApplication

    lt = (leave_type or '').strip()
    if lt not in LEAVE_TYPES:
        raise ValueError(f'Invalid leave type: {leave_type}')
    days_d = _dec(days)
    if days_d <= 0:
        raise ValueError('Days must be greater than 0.')
    if to_date < from_date:
        raise ValueError('To date cannot be before from date.')
    apply_d = apply_date or date_cls.today()

    load_cat = (load_category or 'NO_LOAD').strip() or 'NO_LOAD'
    lines = normalize_load_lines(load_lines or [])
    if load_cat == 'LOAD' and not lines:
        raise ValueError('Add at least one load arrangement row (date / subject / staff).')
    if load_cat != 'LOAD':
        lines = []

    bal_row = get_or_create_balance(faculty, department, user=user)
    before, after = apply_leave_deduction(bal_row.balances, lt, days_d)
    if _dec(before.get(lt, 0)) < days_d:
        raise ValueError(
            f'Insufficient {lt} balance ({before.get(lt, "0")}). Need {format_days_token(days_d)}.'
        )

    bal_row.balances = after
    if user is not None:
        bal_row.updated_by = user
    bal_row.save(update_fields=['balances', 'updated_by', 'updated_at'])

    app = FacultyLeaveApplication.objects.create(
        faculty=faculty,
        department=department,
        leave_type=lt,
        from_date=from_date,
        to_date=to_date,
        apply_date=apply_d,
        days=days_d,
        half_label=(half_label or '').strip(),
        load_category=load_cat,
        load_lines=lines,
        reason=(reason or '').strip(),
        # No HOD acceptance step — form is ready once faculty applies.
        status=FacultyLeaveApplication.STATUS_APPROVED,
        balances_before=before,
        balances_after=after,
        position_snapshot=(bal_row.position or faculty.designation or '').strip(),
        department_label=(department.name or '').strip(),
    )
    return app


@transaction.atomic
def update_pending_leave_application(
    app,
    *,
    leave_type: str,
    from_date,
    to_date,
    days,
    half_label: str = '',
    load_category: str = 'NO_LOAD',
    load_lines=None,
    reason: str = '',
    apply_date=None,
    user=None,
):
    """Faculty may edit their leave application. Restores then re-deducts balances."""
    from datetime import date as date_cls

    from core.models import FacultyLeaveApplication

    if app.status == FacultyLeaveApplication.STATUS_CANCELLED:
        raise ValueError('Cancelled leave applications cannot be edited.')

    lt = (leave_type or '').strip()
    if lt not in LEAVE_TYPES:
        raise ValueError(f'Invalid leave type: {leave_type}')
    days_d = _dec(days)
    if days_d <= 0:
        raise ValueError('Days must be greater than 0.')
    if to_date < from_date:
        raise ValueError('To date cannot be before from date.')
    apply_d = apply_date or app.apply_date or date_cls.today()

    load_cat = (load_category or 'NO_LOAD').strip() or 'NO_LOAD'
    lines = normalize_load_lines(load_lines or [])
    if load_cat == 'LOAD' and not lines:
        raise ValueError('Add at least one load arrangement row (date / subject / staff).')
    if load_cat != 'LOAD':
        lines = []

    bal_row = get_or_create_balance(app.faculty, app.department, user=user)
    # Undo previous deduction first so the new request is checked against restored credit.
    restored = restore_leave_credit(bal_row.balances, app.leave_type, app.days)
    before, after = apply_leave_deduction(restored, lt, days_d)
    if _dec(before.get(lt, 0)) < days_d:
        # Keep original deduction; abort edit.
        raise ValueError(
            f'Insufficient {lt} balance ({before.get(lt, "0")}). Need {format_days_token(days_d)}.'
        )

    bal_row.balances = after
    if user is not None:
        bal_row.updated_by = user
    bal_row.save(update_fields=['balances', 'updated_by', 'updated_at'])

    app.leave_type = lt
    app.from_date = from_date
    app.to_date = to_date
    app.apply_date = apply_d
    app.days = days_d
    app.half_label = (half_label or '').strip()
    app.load_category = load_cat
    app.load_lines = lines
    app.reason = (reason or '').strip()
    app.balances_before = before
    app.balances_after = after
    app.position_snapshot = (
        bal_row.position or getattr(app.faculty, 'designation', '') or app.position_snapshot or ''
    ).strip()
    app.department_label = (app.department.name or app.department_label or '').strip()
    app.save()
    return app


@transaction.atomic
def set_application_status(app, new_status: str, *, user=None, note: str = ''):
    """Approve / reject / cancel; restore balance on reject/cancel from pending/approved."""
    from django.utils import timezone

    from core.models import FacultyLeaveApplication

    new_status = (new_status or '').strip()
    if new_status not in {
        FacultyLeaveApplication.STATUS_PENDING,
        FacultyLeaveApplication.STATUS_APPROVED,
        FacultyLeaveApplication.STATUS_REJECTED,
        FacultyLeaveApplication.STATUS_CANCELLED,
    }:
        raise ValueError('Invalid status')

    old = app.status
    if old == new_status:
        app.review_note = (note or app.review_note or '').strip()
        if user is not None:
            app.reviewed_by = user
        app.reviewed_at = timezone.now()
        app.save(update_fields=['review_note', 'reviewed_by', 'reviewed_at', 'updated_at'])
        return app

    restore_from = {
        FacultyLeaveApplication.STATUS_PENDING,
        FacultyLeaveApplication.STATUS_APPROVED,
    }
    if old in restore_from and new_status in {
        FacultyLeaveApplication.STATUS_REJECTED,
        FacultyLeaveApplication.STATUS_CANCELLED,
    }:
        bal_row = get_or_create_balance(app.faculty, app.department, user=user)
        bal_row.balances = restore_leave_credit(bal_row.balances, app.leave_type, app.days)
        if user is not None:
            bal_row.updated_by = user
        bal_row.save(update_fields=['balances', 'updated_by', 'updated_at'])

    if old in {
        FacultyLeaveApplication.STATUS_REJECTED,
        FacultyLeaveApplication.STATUS_CANCELLED,
    } and new_status in restore_from:
        bal_row = get_or_create_balance(app.faculty, app.department, user=user)
        before, after = apply_leave_deduction(bal_row.balances, app.leave_type, app.days)
        if _dec(before.get(app.leave_type, 0)) < _dec(app.days):
            raise ValueError(f'Cannot set {new_status}: insufficient {app.leave_type} balance.')
        bal_row.balances = after
        if user is not None:
            bal_row.updated_by = user
        bal_row.save(update_fields=['balances', 'updated_by', 'updated_at'])
        app.balances_before = before
        app.balances_after = after

    app.status = new_status
    app.review_note = (note or '').strip()
    if user is not None:
        app.reviewed_by = user
    app.reviewed_at = timezone.now()
    app.save()
    return app
