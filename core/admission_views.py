"""Admission portal: pre-enrollment SIF (first five workbook pages + optional Page 6 extra fields), merit-keyed; CSV prefill."""

from __future__ import annotations

import re
from dataclasses import dataclass
from types import SimpleNamespace

from django.core.cache import cache
from django.contrib import messages
from django.contrib.auth import get_user_model
from django.contrib.auth.decorators import login_required
from django.contrib.auth.hashers import check_password, make_password
from django.db import transaction
from django.db.models import Max, Q
from django.http import HttpResponse, JsonResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.template.loader import render_to_string
from django.urls import reverse
from django.utils import timezone
from django.utils.text import slugify

from core import sif_template
from core.admission_sif_photos import (
    clear_photo_in_payloads,
    get_admission_photos_from_payloads,
    get_photos_updated_at,
    photo_cards_for_ui,
    photos_filled_count,
    save_photo_in_payloads,
)
from core.admission_sif_phone_verify import (
    ADMISSION_PHONE_VERIFY_NAV_HEADING,
    ADMISSION_PHONE_VERIFY_NAV_LABEL,
    ADMISSION_PHONE_VERIFY_PAGE8_KEY,
    ADMISSION_PHONE_VERIFY_ROLES,
    apply_verified_phone_to_payloads,
    clear_verified_phone_in_payloads,
    get_phone_verify_updated_at,
    get_verified_phones_from_payloads,
    issue_otp_for_role,
    mask_mobile,
    phone_verify_cards_for_ui,
    phones_verified_count,
    verify_otp_for_role,
)
from core.admission_sif_signatures import (
    ADMISSION_SIGNATURE_ROLES,
    ADMISSION_SIGNATURES_NAV_HEADING,
    ADMISSION_SIGNATURES_NAV_LABEL,
    ADMISSION_SIGNATURES_PAGE7_KEY,
    clear_signature_in_payloads,
    get_admission_signatures_for_pdf_export,
    get_admission_signatures_from_payloads,
    get_signatures_updated_at,
    save_signature_in_payloads,
    signature_cards_for_ui,
    signatures_filled_count,
)
from core.whatsapp_otp import whatsapp_otp_backend, whatsapp_otp_configured
from core.admission_extra_page6 import (
    ADMISSION_EXTRA_PAGE6_CELL_PREFIX,
    ADMISSION_EXTRA_PAGE6_FIELDS,
    ADMISSION_EXTRA_PAGE6_KEY,
    ADMISSION_EXTRA_PAGE6_NAV_HEADING,
    ADMISSION_EXTRA_PAGE6_NAV_LABEL,
    admission_extra_page6_filled_count,
    admission_extra_page6_values_from_post,
    build_admission_extra_page6_rows,
    parse_and_validate_admission_extra_page6_post,
)
from core.models import AdmissionSifDraft, AdmissionYear, Department, Student, StudentSifRecord
from core.sqlite_retry import student_sif_record_update_or_create_retry
from core.sif_unlock_password import (
    sif_unlock_password_hash_for_admission_draft,
    sif_unlock_password_hash_for_admission_intake,
    sif_unlock_password_hash_for_department,
)
from core.sif_pdf import sif_html_to_pdf_bytes
from accounts.models import UserRole

admission_login_required = login_required(login_url='accounts:admission_login')
User = get_user_model()

# First five SIF workbook sections (personal ×4 + mentor).
ADMISSION_SIF_SECTION_KEYS = (
    '1_personal_info1_l',
    '2_personal_info2_r',
    '3_personal_info3_l',
    '4_personal_info4_r',
    '5_5_mentor_details_u',
)

# Portrait pack used by institute full-SIF PDF (first four only; mentor prints in landscape tail).
ADMISSION_SIF_PORTRAIT_PREFIX_KEYS = ADMISSION_SIF_SECTION_KEYS[:4]

# Wording aligned to circulated PDF (SIF 2025_9-JUL-25.pdf); workbook tabs stay short internally.
ADMISSION_SIF_DISPLAY_HEADING = {
    '1_personal_info1_l': 'PERSONAL INFORMATION Page 1',
    '2_personal_info2_r': 'PERSONAL INFORMATION Page 2',
    '3_personal_info3_l': 'PERSONAL INFORMATION Page 3',
    '4_personal_info4_r': 'PERSONAL INFORMATION Page 4',
    '5_5_mentor_details_u': 'MENTOR DETAILS',
}
ADMISSION_SIF_DISPLAY_SUBHEADING = {
    '5_5_mentor_details_u': (
        "Student's Mentors' Details — Telephonic Interaction for Mentor Introduction. "
        'He/She must help the parents to fill this form accurately. '
        'Responsibility for getting SIF filled in presence of parents just after admission.'
    ),
}
ADMISSION_SIF_PAGE_TOTAL = len(ADMISSION_SIF_SECTION_KEYS)
ADMISSION_SIF_META_KEY = '__meta__'
ADMISSION_SIF_BATCH_YEAR_KEY = 'batch_year'
SIF_ADMISSION_TYPE_REGULAR = 'regular'
SIF_ADMISSION_TYPE_D2D = 'd2d'

ADMISSION_SIF_PERSONAL_KEYS = frozenset(ADMISSION_SIF_SECTION_KEYS[:4])
# Mandatory serial-numbered SIF fields (as printed in workbook first column).
ADMISSION_REQUIRED_SIF_SERIALS = frozenset(
    {
        2, 3, 4, 5, 6, 8, 9, 10, 11, 13, 14, 16, 19, 20, 21, 25, 27, 30, 36, 37, 53, 54, 55, 57, 58, 59, 60,
    }
)
ADMISSION_REQUIRED_LABEL_SNIPPETS = frozenset(
    {
        'permanent residential address (house no.)',
        'society name',
        'nearest landmark',
        'area',
        'city',
        'state',
        'country',
        'permanent residential address pin code',
    }
)

ADMISSION_LOCKABLE_SECTION_PAGE_MAP = {
    ADMISSION_SIF_SECTION_KEYS[i]: i + 1 for i in range(len(ADMISSION_SIF_SECTION_KEYS))
}


def _admission_year_page_locked(ay: AdmissionYear | None, page_no: int) -> bool:
    if not ay or page_no < 1 or page_no > 5:
        return False
    return bool(getattr(ay, f'sif_page_{page_no}_locked', False))


def _admission_sif_page_lock_context(
    draft: AdmissionSifDraft,
    request,
    *,
    selected_key: str | None = None,
) -> dict:
    """
    Lock state for the admission draft editor: current page + per-section nav badges (pages 1–5).
    """
    ctx = {
        'is_locked_page': False,
        'is_page_unlocked': False,
        'lock_password_set': False,
        'selected_lock_page_no': None,
        'admission_sif_nav_lock_by_key': {},
    }
    if not draft.is_approved or not draft.admission_year_id:
        return ctx
    ay = draft.admission_year
    ctx['lock_password_set'] = bool(sif_unlock_password_hash_for_admission_draft(draft))
    for sk, page_no in ADMISSION_LOCKABLE_SECTION_PAGE_MAP.items():
        locked = _admission_year_page_locked(ay, page_no)
        unlocked = bool(
            request.session.get(_admission_sif_unlock_session_key(ay.id, page_no))
        )
        ctx['admission_sif_nav_lock_by_key'][sk] = {
            'page_no': page_no,
            'locked': locked,
            'unlocked': unlocked,
        }
    if selected_key:
        page_no = ADMISSION_LOCKABLE_SECTION_PAGE_MAP.get(selected_key)
        ctx['selected_lock_page_no'] = page_no
        if page_no:
            entry = ctx['admission_sif_nav_lock_by_key'].get(selected_key) or {}
            ctx['is_locked_page'] = bool(entry.get('locked'))
            ctx['is_page_unlocked'] = bool(entry.get('unlocked'))
    return ctx


def _admission_draft_page_is_locked_for_request(draft: AdmissionSifDraft, request, section_key: str) -> bool:
    """True when this workbook section is intake-locked and not unlocked in the session."""
    lock = _admission_sif_page_lock_context(draft, request, selected_key=section_key)
    return bool(lock['is_locked_page'] and not lock['is_page_unlocked'])


def admission_year_for_student_portal_sif(
    student: Student | None,
    dept: Department | None,
) -> AdmissionYear | None:
    """Admission intake used for required/most-important flags on institute SIF pages 1–5."""
    if student and dept:
        draft = find_admission_draft(dept, student.merit_number or '')
        if draft and draft.admission_year_id:
            return draft.admission_year
    return (
        AdmissionYear.objects.filter(is_active=True)
        .order_by('-sort_order', '-id')
        .first()
    )


def admission_merit_sif_lock_for_student_portal(
    dept: Department | None,
    student: Student,
    section_key: str,
) -> dict:
    """
    Institute SIF (faculty/HOD): lock first five workbook pages when an approved admission
    draft exists for the student's merit in this department's semester and the intake has
    the corresponding page flag set. Unlock password matches Admin → SIF lock/unlock
    (semester default and optional department override), same as the admission draft editor.
    """
    sk = (section_key or '').strip()
    if sk not in ADMISSION_SIF_SECTION_KEYS or not dept or not student:
        return {'is_locked': False, 'unlock_session_key': '', 'unlock_password_hash': ''}
    draft = find_admission_draft(dept, student.merit_number or '')
    if not draft or not draft.is_approved or not draft.admission_year_id:
        return {'is_locked': False, 'unlock_session_key': '', 'unlock_password_hash': ''}
    ay = draft.admission_year
    page_no = ADMISSION_LOCKABLE_SECTION_PAGE_MAP.get(sk)
    if not page_no or not _admission_year_page_locked(ay, page_no):
        return {'is_locked': False, 'unlock_session_key': '', 'unlock_password_hash': ''}
    return {
        'is_locked': True,
        'unlock_session_key': _admission_sif_unlock_session_key(ay.id, page_no),
        'unlock_password_hash': (
            sif_unlock_password_hash_for_admission_draft(draft)
            or sif_unlock_password_hash_for_admission_intake(ay)
            or sif_unlock_password_hash_for_department(dept)
        ),
    }


def _norm_required_label(text: str) -> str:
    return re.sub(r'\s+', ' ', str(text or '').strip().lower())


def _admission_composite_key(section_key: str, field_key: str) -> str:
    return f'{section_key}::{field_key}'


def _admission_field_serial_map(section: dict) -> dict[str, int | None]:
    out: dict[str, int | None] = {}
    for row in section.get('rows', []):
        cells = [c for c in (row.get('cells') or []) if not c.get('skip')]
        if not cells:
            continue
        sr_cell = next((c for c in cells if int(c.get('c') or 0) == 1), None)
        sr_txt = str((sr_cell.get('text') if sr_cell else '') or '').strip()
        serial = int(sr_txt) if sr_txt.isdigit() else None
        for cell in cells:
            if cell.get('editable') and cell.get('key'):
                out[str(cell['key'])] = serial
    return out


def admission_default_required_composite_keys() -> set[str]:
    """Built-in mandatory fields (used when intake has no saved settings)."""
    sec_by_key = {s['key']: s for s in sif_template.load_sif_sections()}
    keys: set[str] = set()
    for sk in ADMISSION_SIF_SECTION_KEYS:
        section = sec_by_key.get(sk)
        if not section:
            continue
        for rf in sif_template.sif_required_fields_by_serial_numbers(
            section, ADMISSION_REQUIRED_SIF_SERIALS
        ):
            fk = rf.get('key')
            if fk:
                keys.add(_admission_composite_key(sk, str(fk)))
        label_map = sif_template.sif_section_editable_label_map(section)
        for key, label in label_map.items():
            nlab = _norm_required_label(label)
            if not any(sn in nlab for sn in ADMISSION_REQUIRED_LABEL_SNIPPETS):
                continue
            keys.add(_admission_composite_key(sk, str(key)))
    for spec in ADMISSION_EXTRA_PAGE6_FIELDS:
        ck = f'{ADMISSION_EXTRA_PAGE6_CELL_PREFIX}{spec["key"]}'
        keys.add(_admission_composite_key(ADMISSION_EXTRA_PAGE6_KEY, ck))
    return keys


def admission_required_composite_keys_for_year(ay: AdmissionYear | None) -> set[str]:
    """
    Required keys used on SIF forms (validation + blue highlight).
    Empty until intake settings are saved; does not auto-apply built-in defaults on forms.
    """
    if not ay:
        return set()
    stored = ay.required_sif_field_keys
    if stored is None:
        return set()
    return {str(x) for x in stored if x}


def admission_required_composite_keys_for_settings_ui(ay: AdmissionYear | None) -> set[str]:
    """Toggle defaults on the settings page only (first visit shows workbook defaults)."""
    if not ay or ay.required_sif_field_keys is None:
        return admission_default_required_composite_keys()
    return {str(x) for x in ay.required_sif_field_keys if x}


def admission_most_important_composite_keys_for_year(ay: AdmissionYear | None) -> set[str]:
    """Most-important keys used on SIF forms (green highlight)."""
    if not ay:
        return set()
    stored = ay.most_important_sif_field_keys
    if stored is None:
        return set()
    return {str(x) for x in stored if x}


def admission_most_important_composite_keys_for_settings_ui(ay: AdmissionYear | None) -> set[str]:
    """Toggle state on settings page (empty until first save)."""
    if not ay or ay.most_important_sif_field_keys is None:
        return set()
    return {str(x) for x in ay.most_important_sif_field_keys if x}


def _admission_most_important_field_keys_for_section(section: dict, ay: AdmissionYear | None) -> set[str]:
    sk = str(section.get('key') or '')
    prefix = f'{sk}::'
    configured = admission_most_important_composite_keys_for_year(ay)
    return {ck.split('::', 1)[1] for ck in configured if ck.startswith(prefix)}


def _admission_most_important_field_keys_for_section_key(section_key: str, ay: AdmissionYear | None) -> set[str]:
    configured = admission_most_important_composite_keys_for_year(ay)
    prefix = f'{section_key}::'
    return {ck.split('::', 1)[1] for ck in configured if ck.startswith(prefix)}


def _admission_required_field_keys_for_section(section: dict, ay: AdmissionYear | None) -> set[str]:
    """Editable field keys mandatory on save for this intake — must match POST validation."""
    sk = str(section.get('key') or '')
    prefix = f'{sk}::'
    configured = admission_required_composite_keys_for_year(ay)
    return {ck.split('::', 1)[1] for ck in configured if ck.startswith(prefix)}


def _admission_required_field_keys_for_section_key(section_key: str, ay: AdmissionYear | None) -> set[str]:
    configured = admission_required_composite_keys_for_year(ay)
    prefix = f'{section_key}::'
    return {ck.split('::', 1)[1] for ck in configured if ck.startswith(prefix)}


def _admission_configurable_field_catalog() -> list[dict]:
    """All workbook + page-6 fields for the required-field settings screen."""
    sec_by_key = {s['key']: s for s in sif_template.load_sif_sections()}
    sections: list[dict] = []
    for sk in ADMISSION_SIF_SECTION_KEYS:
        section = sec_by_key.get(sk)
        if not section:
            continue
        serial_map = _admission_field_serial_map(section)
        label_map = sif_template.sif_section_editable_label_map(section)
        fields = []
        for key in section.get('editable_keys', []):
            fields.append(
                {
                    'composite_key': _admission_composite_key(sk, str(key)),
                    'field_key': str(key),
                    'label': label_map.get(key, key),
                    'serial': serial_map.get(str(key)),
                }
            )
        fields.sort(key=lambda f: (f['serial'] if f['serial'] is not None else 9999, str(f['label']).lower()))
        sections.append(
            {
                'section_key': sk,
                'section_heading': ADMISSION_SIF_DISPLAY_HEADING.get(sk, section['label']),
                'fields': fields,
            }
        )
    p6_fields = []
    for i, spec in enumerate(ADMISSION_EXTRA_PAGE6_FIELDS, start=1):
        fk = f'{ADMISSION_EXTRA_PAGE6_CELL_PREFIX}{spec["key"]}'
        p6_fields.append(
            {
                'composite_key': _admission_composite_key(ADMISSION_EXTRA_PAGE6_KEY, fk),
                'field_key': fk,
                'label': spec['label'],
                'serial': i,
            }
        )
    sections.append(
        {
            'section_key': ADMISSION_EXTRA_PAGE6_KEY,
            'section_heading': ADMISSION_EXTRA_PAGE6_NAV_HEADING,
            'fields': p6_fields,
        }
    )
    return sections


def _admission_validate_payload_required(
    section: dict,
    payload: dict,
    ay: AdmissionYear | None,
    label_map: dict,
) -> dict[str, str]:
    """Return field_key -> error for empty required fields on this section."""
    field_error_map: dict[str, str] = {}
    required_keys = _admission_required_field_keys_for_section(section, ay)
    for key in required_keys:
        if key in field_error_map:
            continue
        label = label_map.get(key, key)
        if not (payload.get(key) or '').strip():
            field_error_map[key] = f'{label} — This is a required field. Please enter a value.'
    return field_error_map


def _apply_admission_required_html_flags(rows: list, required_keys: set[str]) -> None:
    """Set cell['required'] so the draft form emits HTML5 required attributes."""
    if not required_keys:
        return
    for row in rows or []:
        for cell in row.get('cells') or []:
            if cell.get('skip') or not cell.get('editable'):
                continue
            k = cell.get('key')
            if k and str(k) in required_keys:
                cell['required'] = True


def _apply_admission_most_important_html_flags(rows: list, important_keys: set[str]) -> None:
    """Mark editable cells highlighted as most important (green on SIF form)."""
    if not important_keys:
        return
    for row in rows or []:
        for cell in row.get('cells') or []:
            if cell.get('skip') or not cell.get('editable'):
                continue
            k = cell.get('key')
            if k and str(k) in important_keys:
                cell['most_important'] = True


def _admission_apply_row_highlight_classes(rows: list) -> None:
    """Add row['row_css_class'] for required / most-important table rows."""
    for row in rows or []:
        is_req = is_imp = False
        for cell in row.get('cells') or []:
            if cell.get('required'):
                is_req = True
            if cell.get('most_important'):
                is_imp = True
        classes: list[str] = []
        if is_req:
            classes.append('sif-required-row')
        if is_imp:
            classes.append('sif-most-important-row')
        row['row_css_class'] = ' '.join(classes)


# Excel bottom band on each sheet (duplicate of our <h2>); dropping it avoids an extra print page when it orphans with tfoot.
_ADMISSION_WORKBOOK_PERSONAL_FOOTER_RE = re.compile(
    r'^personal\s+information\s*page\s*\d+\s*$',
    re.I,
)
_ADMISSION_WORKBOOK_MENTOR_FOOTER_RE = re.compile(
    r'^mentor\s+details\s*page\s*\d+\s*$',
    re.I,
)


def user_can_admission(request) -> bool:
    if not request.user.is_authenticated:
        return False
    try:
        return request.user.role_profile.role == 'admission'
    except Exception:
        return False


def _admission_guard(request):
    if user_can_admission(request):
        return None
    messages.error(request, 'Admission access only.')
    return redirect('accounts:role_redirect')


def _admission_year_for_user(user) -> AdmissionYear | None:
    try:
        rp = user.role_profile
        if rp.role != 'admission':
            return None
        return rp.admission_year
    except Exception:
        return None


def _admission_can_manage_users(user) -> bool:
    try:
        rp = user.role_profile
        return rp.role == 'admission' and bool(getattr(rp, 'admission_can_manage_users', False))
    except Exception:
        return False


@admission_login_required
def admission_save_sif_batch_year(request):
    """Set intake-wide SIF title settings (sidebar); applies to all drafts, print, and PDF."""
    if request.method != 'POST':
        return redirect('core:admission_dashboard')
    if not _admission_can_manage_users(request.user):
        messages.error(request, 'Only the main intake login can set the admission year.')
        return redirect('core:admission_dashboard')
    ay = _admission_year_for_user(request.user)
    if not ay:
        messages.error(request, 'No admission intake assigned to this login.')
        return redirect('core:admission_dashboard')
    start_year = _normalize_sif_year(
        (request.POST.get('sif_batch_start_year') or request.POST.get('sif_batch_year') or '').strip()
    )
    end_year = _normalize_sif_year((request.POST.get('sif_batch_end_year') or '').strip())
    admission_type = (request.POST.get('sif_admission_type') or SIF_ADMISSION_TYPE_REGULAR).strip().lower()
    if admission_type not in (SIF_ADMISSION_TYPE_REGULAR, SIF_ADMISSION_TYPE_D2D):
        admission_type = SIF_ADMISSION_TYPE_REGULAR
    ay.sif_batch_year = start_year
    ay.sif_batch_end_year = end_year
    ay.sif_admission_type = admission_type
    ay.save(update_fields=['sif_batch_year', 'sif_batch_end_year', 'sif_admission_type'])
    AdmissionSifDraft.objects.filter(admission_year=ay).update(updated_at=timezone.now())
    settings = sif_title_settings_for_intake(ay)
    if settings.is_configured():
        messages.success(
            request,
            f'SIF title saved: {settings.as_title()}',
        )
    else:
        messages.info(
            request,
            'SIF title settings cleared. Forms will show 20__ placeholders until you set start/end years.',
        )
    next_url = (request.POST.get('next') or '').strip()
    if next_url and next_url.startswith('/'):
        return redirect(next_url)
    return redirect('core:admission_management')


def _admission_management_lock_context(ay: AdmissionYear) -> dict:
    has_approved_draft = AdmissionSifDraft.objects.filter(admission_year=ay, is_approved=True).exists()
    sif_lock_pages = [{'no': i, 'locked': _admission_year_page_locked(ay, i)} for i in range(1, 6)]
    title_settings = sif_title_settings_for_intake(ay)
    return {
        'has_approved_draft': has_approved_draft,
        'sif_lock_pages': sif_lock_pages,
        'sif_unlock_password_configured': bool(sif_unlock_password_hash_for_admission_intake(ay)),
        'sif_title_display': title_settings.as_title() if title_settings.is_configured() else '',
        'sif_title_configured': title_settings.is_configured(),
    }


@admission_login_required
def admission_management(request):
    """Admission hub: SIF title, first-five page locks, and quick links (replaces sidebar widgets)."""
    if err := _admission_guard(request):
        return err
    ay_stub = _admission_year_for_user(request.user)
    if not ay_stub:
        messages.error(request, 'Your login is not linked to an admission intake.')
        return redirect('core:admission_dashboard')
    ay = (
        AdmissionYear.objects.filter(pk=ay_stub.pk)
        .select_related('institute_semester')
        .first()
    )
    can_manage = _admission_can_manage_users(request.user)

    if request.method == 'POST' and can_manage:
        action = (request.POST.get('action') or '').strip()
        if action == 'set_page_lock':
            if not AdmissionSifDraft.objects.filter(admission_year=ay, is_approved=True).exists():
                messages.error(
                    request,
                    'SIF page locks apply after at least one draft is approved. Approve a draft first.',
                )
                return redirect('core:admission_management')
            page_raw = (request.POST.get('page_no') or '').strip()
            mode = (request.POST.get('mode') or '').strip().lower()
            if page_raw not in {'1', '2', '3', '4', '5'}:
                messages.error(request, 'Select page 1–5.')
                return redirect('core:admission_management')
            page_no = int(page_raw)
            field_name = f'sif_page_{page_no}_locked'
            if mode == 'lock':
                setattr(ay, field_name, True)
                ay.save(update_fields=[field_name])
                _admission_clear_sif_page_session_unlock(request, ay.id, page_no)
                messages.success(request, f'Admission SIF page {page_no} locked.')
                return redirect('core:admission_management')
            if mode == 'unlock':
                entered = (request.POST.get('sif_unlock_password') or '').strip()
                pwd_hash = sif_unlock_password_hash_for_admission_intake(ay)
                if not pwd_hash:
                    messages.error(
                        request,
                        'No SIF unlock password is configured for this intake’s semester/department. '
                        'Ask the institute super admin to set it under Admin → SIF lock/unlock.',
                    )
                    return redirect('core:admission_management')
                if not (entered and check_password(entered, pwd_hash)):
                    messages.error(request, 'Invalid SIF unlock password.')
                    return redirect('core:admission_management')
                setattr(ay, field_name, False)
                ay.save(update_fields=[field_name])
                request.session.pop(_admission_sif_unlock_session_key(ay.id, page_no), None)
                messages.success(request, f'Admission SIF page {page_no} unlocked.')
                return redirect('core:admission_management')
            messages.error(request, 'Invalid lock action.')
            return redirect('core:admission_management')

    lock_ctx = _admission_management_lock_context(ay)
    return render(
        request,
        'core/admission/management.html',
        {
            'admission_year': ay,
            'admission_intake': ay,
            'admission_can_manage_users': can_manage,
            **lock_ctx,
        },
    )


def _admission_drafts_queryset(user):
    qs = AdmissionSifDraft.objects.select_related(
        'institute_semester',
        'department',
        'linked_student',
        'linked_student__batch',
        'admission_year',
    )
    ay = _admission_year_for_user(user)
    if ay:
        qs = qs.filter(admission_year_id=ay.id)
    if not _admission_can_manage_users(user):
        qs = qs.filter(created_by=user)
    return qs


def _admission_drafts_queryset_for_excel_export(user):
    """Pending drafts + approved drafts marked active (inactive approved rows are omitted)."""
    # Keep this queryset lean for .only(...) usage in exports.
    # Avoid inheriting select_related() from dashboard queryset to prevent
    # "deferred and traversed" FieldError on admission_year with .only().
    qs = AdmissionSifDraft.objects.all()
    ay = _admission_year_for_user(user)
    if ay:
        qs = qs.filter(admission_year_id=ay.id)
    if not _admission_can_manage_users(user):
        qs = qs.filter(created_by=user)
    return qs.exclude(is_approved=True, is_active=False)


_ADMISSION_EXCEL_ONLY_FIELDS = (
    'id',
    'merit_number',
    'student_name',
    'payloads',
    'faculty_name',
    'is_approved',
    'approved_at',
    'created_at',
    'updated_at',
)


def _admission_excel_drafts_for_request(request) -> tuple[list, str, object | None]:
    """
    Drafts for SIF / Extra Excel downloads, with optional branch / faculty / date filters.
    Returns (drafts, cache_filter_suffix, admission_year).
    """
    from core.admission_analytics import (
        analytics_export_cache_suffix,
        filter_admission_drafts_for_analytics,
    )

    q = (request.GET.get('q') or '').strip()
    branch = (request.GET.get('branch') or '').strip()
    faculty = (request.GET.get('faculty') or '').strip()
    date_from = (request.GET.get('date_from') or '').strip()
    date_to = (request.GET.get('date_to') or '').strip()

    qs = _admission_drafts_queryset_for_excel_export(request.user).order_by(
        'student_name', 'merit_number'
    )
    qs = qs.only(*_ADMISSION_EXCEL_ONLY_FIELDS)
    if q:
        qs = qs.filter(Q(student_name__icontains=q) | Q(merit_number__icontains=q))
    drafts = list(qs[:5000])
    if branch or faculty or date_from or date_to:
        drafts = filter_admission_drafts_for_analytics(
            drafts,
            branch=branch,
            faculty=faculty,
            date_from=date_from,
            date_to=date_to,
        )
    ay = _admission_year_for_user(request.user)
    suffix = analytics_export_cache_suffix(
        branch=branch, faculty=faculty, date_from=date_from, date_to=date_to
    )
    if q:
        suffix = f'q:{q.lower()}|{suffix}'
    return drafts, suffix, ay


def _admission_dashboard_redirect_with_filters(request, *, default_status: str = 'all'):
    """Return to dashboard preserving GET filters after a POST action."""
    from urllib.parse import urlencode

    q = (request.POST.get('redirect_q') or request.GET.get('q') or '').strip()
    status = (
        request.POST.get('redirect_status') or request.GET.get('status') or default_status
    ).strip().lower()
    if status not in {'pending', 'approved', 'all'}:
        status = default_status if default_status in {'pending', 'approved', 'all'} else 'all'
    date_from = (request.POST.get('redirect_date_from') or request.GET.get('date_from') or '').strip()
    date_to = (request.POST.get('redirect_date_to') or request.GET.get('date_to') or '').strip()
    query = {'status': status}
    if q:
        query['q'] = q
    if date_from:
        query['date_from'] = date_from
    if date_to:
        query['date_to'] = date_to
    url = reverse('core:admission_dashboard')
    if query:
        url = f'{url}?{urlencode(query)}'
    return redirect(url)


def _admission_history_unlock_session_key(ay_id: int) -> str:
    return f'admission_history_unlocked_{int(ay_id)}'


def _admission_sif_unlock_session_key(ay_id: int, page_no: int) -> str:
    return f'admission_sif_unlock_{int(ay_id)}_page_{int(page_no)}'


def _admission_clear_sif_page_session_unlock(
    request,
    ay_id: int,
    page_no: int | None = None,
) -> None:
    """Drop per-browser unlock flags so re-locking an intake page shows as locked again."""
    if page_no is None:
        for i in range(1, 6):
            request.session.pop(_admission_sif_unlock_session_key(ay_id, i), None)
    else:
        request.session.pop(_admission_sif_unlock_session_key(ay_id, int(page_no)), None)
    request.session.modified = True


def _get_admission_draft_for_request(request, pk: int) -> AdmissionSifDraft:
    return get_object_or_404(_admission_drafts_queryset(request.user), pk=pk)


def _resolve_admission_year_for_new_draft(user) -> AdmissionYear:
    """Use the intake linked to this admission login."""
    ay = _admission_year_for_user(user)
    if not ay:
        raise ValueError('no_admission_year')
    return ay


def _sections_for_admission():
    all_secs = sif_template.load_sif_sections()
    want = set(ADMISSION_SIF_SECTION_KEYS)
    return [s for s in all_secs if s['key'] in want]


def _admission_sec_by_key():
    return {s['key']: s for s in _sections_for_admission()}


@dataclass(frozen=True)
class SifTitleSettings:
    start_year: str = ''
    end_year: str = ''
    admission_type: str = SIF_ADMISSION_TYPE_REGULAR

    def as_title(self) -> str:
        return sif_template.build_admission_sif_form_title(
            start_year=self.start_year,
            end_year=self.end_year,
            admission_type=self.admission_type,
        )

    def is_configured(self) -> bool:
        return bool(self.start_year or self.end_year)

    def batch_type_label(self) -> str:
        return 'D2D Batch' if self.admission_type == SIF_ADMISSION_TYPE_D2D else 'Regular Batch'


def _normalize_sif_year(raw: str) -> str:
    return re.sub(r'[^0-9]', '', (raw or '').strip())[:4]


def sif_title_settings_for_intake(admission_year: AdmissionYear | None) -> SifTitleSettings:
    if not admission_year:
        return SifTitleSettings()
    start = _normalize_sif_year(getattr(admission_year, 'sif_batch_year', ''))
    end = _normalize_sif_year(getattr(admission_year, 'sif_batch_end_year', ''))
    atype = (getattr(admission_year, 'sif_admission_type', None) or SIF_ADMISSION_TYPE_REGULAR).strip().lower()
    if atype not in (SIF_ADMISSION_TYPE_REGULAR, SIF_ADMISSION_TYPE_D2D):
        atype = SIF_ADMISSION_TYPE_REGULAR
    return SifTitleSettings(start_year=start, end_year=end, admission_type=atype)


def sif_title_settings_for_draft(draft: AdmissionSifDraft) -> SifTitleSettings:
    intake_settings = sif_title_settings_for_intake(getattr(draft, 'admission_year', None))
    if intake_settings.is_configured():
        return intake_settings
    meta = dict((draft.payloads or {}).get(ADMISSION_SIF_META_KEY) or {})
    start = _normalize_sif_year(str(meta.get(ADMISSION_SIF_BATCH_YEAR_KEY) or ''))
    if start:
        return SifTitleSettings(start_year=start, end_year=start, admission_type=SIF_ADMISSION_TYPE_REGULAR)
    return SifTitleSettings()


def _admission_batch_year_for_intake(admission_year: AdmissionYear | None) -> str:
    return sif_title_settings_for_intake(admission_year).start_year


def _admission_batch_year_for_draft(draft: AdmissionSifDraft) -> str:
    return sif_title_settings_for_draft(draft).start_year


def _admission_form_title_for_draft(draft: AdmissionSifDraft) -> str:
    return sif_title_settings_for_draft(draft).as_title()


def admission_form_title_for_batch_year(batch_year: str = '') -> str:
    year = _normalize_sif_year(batch_year)
    return sif_template.build_admission_sif_form_title(
        start_year=year,
        end_year=year,
        admission_type=SIF_ADMISSION_TYPE_REGULAR,
    )


def _apply_sif_title_to_rows(rows: list, settings: SifTitleSettings) -> None:
    """Replace workbook title row text with intake-specific masthead."""
    title = settings.as_title()
    for row in rows or []:
        row_matched = False
        for cell in row.get('cells') or []:
            txt = cell.get('text')
            if isinstance(txt, str) and txt.strip() and ('Information Form' in txt or 'L J I E T' in txt):
                cell['text'] = title
                row_matched = True
        if row_matched:
            row['row_css_class'] = 'sif-form-title-row'


def _apply_batch_year_in_rows(rows: list, batch_year: str) -> None:
    """Backward-compatible wrapper — prefer ``_apply_sif_title_to_rows``."""
    year = _normalize_sif_year(batch_year)
    _apply_sif_title_to_rows(
        rows,
        SifTitleSettings(start_year=year, end_year=year, admission_type=SIF_ADMISSION_TYPE_REGULAR),
    )


def _admission_draft_timestamp_context(draft: AdmissionSifDraft) -> dict:
    sigs_at = get_signatures_updated_at(draft.payloads)
    photos_at = get_photos_updated_at(draft.payloads)
    return {
        'signatures_updated_at': sigs_at,
        'photos_updated_at': photos_at,
        'draft_last_updated': timezone.localtime(draft.updated_at),
    }


def _admission_draft_photo_context(
    draft: AdmissionSifDraft,
    *,
    photo_upload_disabled: bool = False,
) -> dict:
    photos = get_admission_photos_from_payloads(draft.payloads)
    return {
        'admission_photos': photos,
        'photo_cards': photo_cards_for_ui(photos),
        'photos_filled_count': photos_filled_count(photos),
        'photo_save_url': reverse('core:admission_draft_photo', args=[draft.pk]),
        'photo_upload_disabled': photo_upload_disabled,
    }


def _admission_draft_phone_verify_context(draft: AdmissionSifDraft) -> dict:
    verified = get_verified_phones_from_payloads(draft.payloads)
    return {
        'admission_verified_phones': verified,
        'phone_verify_cards': phone_verify_cards_for_ui(verified),
        'phones_verified_count': phones_verified_count(verified),
        'phone_verify_save_url': reverse('core:admission_draft_phone_verify', args=[draft.pk]),
        'phone_verify_updated_at': get_phone_verify_updated_at(draft.payloads),
        'whatsapp_otp_backend': whatsapp_otp_backend(),
        'whatsapp_otp_configured': whatsapp_otp_configured(),
    }


def _pad_admission_personal_three_col_rows(blocks: list[dict]) -> None:
    """
    Personal page 3: legacy helper for rare rows with only two visible cells.
    Do **not** prepend a synthetic Sr. cell when the first visible cell is already
    column B (label): those rows continue a vertical merge in column A from above,
    and an extra <td> shifts labels into the value column in print/PDF.
    """
    for b in blocks:
        if b.get('key') != '3_personal_info3_l':
            continue
        for row in b.get('rows') or []:
            cells = row.get('cells') or []
            visible = [c for c in cells if not c.get('skip')]
            if len(visible) != 2:
                continue
            first_c = int(visible[0].get('c') or 0)
            if first_c != 1:
                continue
            pad = {
                'text': '',
                'editable': False,
                'has_border': True,
                'rowspan': 1,
                'colspan': 1,
                'skip': False,
                'c': 1,
            }
            row['cells'] = [pad, *cells]


def _mentor_admission_pdf_max_cols(rows: list) -> int:
    """ widest row in workbook column units (sum of colspans over visible cells ). """

    def row_units(r):
        cells = r.get('cells') or []
        return sum(int(c.get('colspan') or 1) for c in cells if not c.get('skip'))

    widths = [row_units(r) for r in rows or [] if r]
    return max(widths, default=8)


def _annotate_mentor_admission_pdf_rows(rows: list) -> int:
    """
    Mentor sheet: assign each <td> a width %-age of the logical grid AND a non-shrink KIF mode.
    Also drive a correct footer colspan so xhtml2pdf does not allocate ~99 phantom columns.
    """
    ncol = max(_mentor_admission_pdf_max_cols(rows), 1)
    for row in rows or []:
        for c in row.get('cells') or []:
            if c.get('skip'):
                continue
            cs = max(int(c.get('colspan') or 1), 1)
            pct = round(cs * 100.0 / ncol, 6)
            c['pdf_td_style'] = f'width: {pct:g}%; -pdf-keep-in-frame-mode: overflow;'
    return ncol


def _append_pdf_td_style(cell: dict, fragment: str) -> None:
    """Merge a CSS snippet into cell['pdf_td_style'] for xhtml2pdf (ReportLab reads inline widths reliably)."""
    frag = (fragment or '').strip().rstrip(';')
    if not frag:
        return
    prev = (cell.get('pdf_td_style') or '').strip().rstrip(';')
    cell['pdf_td_style'] = f'{prev}; {frag}' if prev else frag


def _annotate_admission_personal_print_classes(blocks: list[dict]) -> None:
    """Tag Sr./label columns so print CSS avoids :not() (xhtml2pdf cannot parse it)."""
    for b in blocks:
        if b.get('preset') != 'personal':
            continue
        for row in b.get('rows') or []:
            visible = [c for c in row.get('cells') or [] if not c.get('skip')]
            n = len(visible)
            for i, c in enumerate(visible):
                extra: list[str] = []
                if c.get('editable'):
                    pass
                elif n == 1 and int(c.get('colspan') or 1) >= 3:
                    extra.append('sif-print-fullrow')
                    txt = (c.get('text') or '').strip()
                    if 'Information Form' in txt or 'L J I E T' in txt:
                        extra.append('sif-print-form-title-row')
                        _append_pdf_td_style(
                            c,
                            'color: #1e40af; font-weight: bold; font-size: 14pt; '
                            'text-align: center; background-color: #eff6ff; width: 100%;',
                        )
                        c['pdf_col_width'] = '100%'
                else:
                    cc = int(c.get('c') or 0)
                    if cc == 1:
                        extra.append('sif-print-sr')
                    elif cc == 2:
                        extra.append('sif-print-label')
                    elif i == 0:
                        extra.append('sif-print-sr')
                    elif i == 1:
                        extra.append('sif-print-label')
                cls = ' '.join(extra) if extra else ''
                c['adm_print_personal_cls'] = cls
                if 'sif-print-form-title-row' not in cls.split():
                    if 'sif-print-sr' in cls.split():
                        _append_pdf_td_style(
                            c,
                            'vertical-align: middle; text-align: center;',
                        )
                    else:
                        _append_pdf_td_style(
                            c,
                            'vertical-align: middle; text-align: left;',
                        )
                # xhtml2pdf: colWidths from <td width>; PmlTable applies % relative to table width.
                # (Pt/mm on cells was ignored in practice; outer KeepInFrame "shrink" also broke widths.)
                if cls and 'sif-print-sr' in cls.split() and int(c.get('colspan') or 1) == 1:
                    c['pdf_col_width'] = '4%'
                    prev_style = (c.get('pdf_td_style') or '')
                    if 'white-space' not in prev_style.lower():
                        _append_pdf_td_style(c, 'white-space: nowrap')


def _strip_admission_workbook_footer_row(rows: list, section_key: str) -> None:
    """Remove Excel's trailing '… Page N' band; admission UI already shows the same as the section title."""

    def row_joined_text(row: dict) -> str:
        vis = [c for c in row.get('cells') or [] if not c.get('skip')]
        if not vis:
            return ''
        return re.sub(
            r'\s+',
            ' ',
            ' '.join((c.get('text') or '').strip() for c in vis),
        ).strip()

    kept: list = []
    for row in rows:
        j = row_joined_text(row)
        if j and _ADMISSION_WORKBOOK_PERSONAL_FOOTER_RE.match(j):
            continue
        if section_key == '5_5_mentor_details_u' and _ADMISSION_WORKBOOK_MENTOR_FOOTER_RE.match(j):
            continue
        kept.append(row)
    rows[:] = kept


def build_student_sif_admission_style_blocks(
    payload_by_key: dict | None,
    *,
    keys: tuple[str, ...] | None = None,
    batch_year: str = '',
    title_settings: SifTitleSettings | None = None,
) -> list[dict]:
    """
    Build the admission-format workbook blocks (personal 1–4 + mentor) from payloads.
    Used by admission draft print/download and enriched student full-SIF PDF.

    ``keys`` lets the full-SIF flow render only Personal Info 1–4 in the
    portrait pack and push Mentor Details into the landscape tail; the
    standalone admission print/PDF leaves it ``None`` so all five sections
    still render together.
    """
    payload_by_key = payload_by_key or {}
    sec_by_key = _admission_sec_by_key()
    blocks: list[dict] = []
    selected_keys = keys if keys is not None else ADMISSION_SIF_SECTION_KEYS
    settings = title_settings or SifTitleSettings(
        start_year=_normalize_sif_year(batch_year),
        end_year=_normalize_sif_year(batch_year),
        admission_type=SIF_ADMISSION_TYPE_REGULAR,
    )
    for i, sk in enumerate(selected_keys, start=1):
        sec = sec_by_key.get(sk)
        if not sec:
            continue
        payload = dict(payload_by_key.get(sk) or {})
        rows = sif_template.build_sif_view_rows_for_section(sec, payload)
        _apply_sif_title_to_rows(rows, settings)
        if sk in ADMISSION_SIF_PERSONAL_KEYS or sk == '5_5_mentor_details_u':
            _strip_admission_workbook_footer_row(rows, sk)
        mentor_footer_colspan = None
        if sk == '5_5_mentor_details_u':
            mentor_footer_colspan = _annotate_mentor_admission_pdf_rows(rows)
        blk = {
            'key': sk,
            'label': sec['label'],
            'display_heading': ADMISSION_SIF_DISPLAY_HEADING.get(sk, sec['label']),
            'display_subheading': ADMISSION_SIF_DISPLAY_SUBHEADING.get(sk, ''),
            'index': i,
            'rows': rows,
            'show_photo': sk == '1_personal_info1_l',
            'preset': sif_template.sif_section_field_layout_preset(sk),
        }
        if mentor_footer_colspan is not None:
            blk['mentor_footer_colspan'] = mentor_footer_colspan
        blocks.append(blk)
    _pad_admission_personal_three_col_rows(blocks)
    _annotate_admission_personal_print_classes(blocks)
    return blocks


def _admission_draft_blocks(draft: AdmissionSifDraft) -> list[dict]:
    return build_student_sif_admission_style_blocks(
        getattr(draft, 'payloads', None),
        title_settings=sif_title_settings_for_draft(draft),
    )


def admission_draft_sif_pdf_context(draft: AdmissionSifDraft) -> dict:
    """Variables for ``admission_sif_student_pdf.html`` — same shape as ``student_sif_admission_first_five_pdf_context``."""

    dept_name = draft.department.name if draft.department_id else ''
    return {
        'masthead_merit': draft.merit_number or '—',
        'masthead_student_name': draft.student_name,
        'masthead_dept_name': dept_name,
        'generated_at': timezone.now(),
        'admission_sif_form_title': _admission_form_title_for_draft(draft),
        'admission_sif_page_total': ADMISSION_SIF_PAGE_TOTAL,
        'blocks': _admission_draft_blocks(draft),
        'admission_signatures': get_admission_signatures_for_pdf_export(draft.payloads),
        'admission_photos': get_admission_photos_from_payloads(draft.payloads),
    }


def _admission_draft_print_context(draft: AdmissionSifDraft) -> dict:
    ctx = admission_draft_sif_pdf_context(draft)
    ctx['draft'] = draft
    return ctx


def merge_pdf_documents(parts: list[bytes]) -> bytes:
    """Concatenate PDFs (e.g. portrait admission pack + landscape SIF tail)."""
    from io import BytesIO

    from pypdf import PdfReader, PdfWriter

    if not parts:
        return b''
    writer = PdfWriter()
    for data in parts:
        if not data:
            continue
        writer.append(PdfReader(BytesIO(data)))
    buf = BytesIO()
    writer.write(buf)
    return buf.getvalue()


def admission_draft_portrait_pdf_context(draft: AdmissionSifDraft) -> dict:
    """Portrait workbook pages 1–4 only (same admission HTML as merged faculty SIF portrait half)."""

    keys = ADMISSION_SIF_PORTRAIT_PREFIX_KEYS
    dept_name = draft.department.name if draft.department_id else ''
    return {
        'masthead_merit': draft.merit_number or '—',
        'masthead_student_name': draft.student_name,
        'masthead_dept_name': dept_name,
        'generated_at': timezone.now(),
        'admission_sif_form_title': _admission_form_title_for_draft(draft),
        'admission_sif_page_total': len(keys),
        'blocks': build_student_sif_admission_style_blocks(
            getattr(draft, 'payloads', None),
            keys=keys,
            title_settings=sif_title_settings_for_draft(draft),
        ),
        'admission_signatures': get_admission_signatures_for_pdf_export(draft.payloads),
        'admission_photos': get_admission_photos_from_payloads(draft.payloads),
    }


def _draft_student_for_landscape_pdf(draft: AdmissionSifDraft):
    """Minimal ``student`` namespace for ``sif_full_pdf.html`` (title line only)."""

    st = draft.linked_student
    if st:
        b = getattr(st, 'batch', None)
        batch_nm = (b.name if b else None) or '—'
        roll = (st.roll_no or '').strip() or '—'
        return SimpleNamespace(
            roll_no=roll,
            name=st.name or '—',
            batch=SimpleNamespace(name=batch_nm),
        )
    merit = str(draft.merit_number or '').strip()
    return SimpleNamespace(
        roll_no=merit or '—',
        name=draft.student_name or '—',
        batch=SimpleNamespace(name='—'),
    )


def admission_draft_download_pdf_bytes(draft: AdmissionSifDraft) -> tuple[bytes | None, str | None]:
    """Portrait pages 1–4 + landscape Mentor Details (same ``sif_full_pdf`` styling as faculty SIF page 5)."""
    draft_ts = int(draft.updated_at.timestamp()) if getattr(draft, 'updated_at', None) else 0
    pdf_cache_key = f'adm_draft_pdf:v1:{draft.id}:{draft_ts}'
    cached = cache.get(pdf_cache_key)
    if isinstance(cached, dict):
        return cached.get('pdf'), cached.get('warning')

    portrait_ctx = admission_draft_portrait_pdf_context(draft)
    html_p = render_to_string('core/admission/admission_sif_student_pdf.html', portrait_ctx)
    pdf_p, err_p = sif_html_to_pdf_bytes(html_p)

    mentor_key = sif_template.SIF_WIDE_FIELD_LAYOUT_KEY_MENTOR
    sections = sif_template.filter_sif_sections_for_portal(sif_template.load_sif_sections())
    keys_present = {s['key'] for s in sections}

    warning: str | None = None
    pdf_tail: bytes | None = None
    err_t = 0

    if mentor_key not in keys_present:
        warning = (
            'Mentor Details is not available in this configuration; exporting portrait pages 1–4 only.'
        )
    else:
        omit = frozenset(keys_present - {mentor_key})
        payload_by_key = dict(getattr(draft, 'payloads', None) or {})
        pdf_sections = sif_template.build_sif_pdf_sections_with_phone_merge(
            sections,
            payload_by_key,
            omit_section_keys=omit,
            starting_block_index=4,
        )
        if not pdf_sections:
            warning = 'Could not render Mentor Details; exporting portrait pages 1–4 only.'
        else:
            tail_ctx = {
                'student': _draft_student_for_landscape_pdf(draft),
                'faculty': None,
                'dept': draft.department,
                'pdf_sections': pdf_sections,
                'generated_at': timezone.now(),
                'pdf_include_cover': False,
            }
            html_t = render_to_string('core/faculty/sif_full_pdf.html', tail_ctx)
            pdf_tail, err_t = sif_html_to_pdf_bytes(html_t)
            if pdf_tail is None or err_t:
                warning = (
                    'Landscape Mentor Details page failed to generate; exporting portrait pages 1–4 only.'
                )
                pdf_tail = None

    result: tuple[bytes | None, str | None]
    if pdf_p and pdf_tail and not err_p and not err_t:
        result = (merge_pdf_documents([pdf_p, pdf_tail]), warning)
    elif pdf_p and not err_p:
        result = (pdf_p, warning)
    elif pdf_tail and not err_t:
        result = (pdf_tail, warning)
    else:
        result = (None, None)

    # Cache only successful PDFs to reduce repeated xhtml2pdf load.
    if result[0]:
        cache.set(pdf_cache_key, {'pdf': result[0], 'warning': result[1]}, timeout=900)
    return result


def student_sif_admission_first_five_pdf_context(
    student: Student,
    dept: Department | None,
    payload_by_key: dict,
    *,
    keys: tuple[str, ...] | None = None,
):
    """Template context matching admission print for workbook pages 1–5.

    When called from the full-SIF flow we pass ``keys=ADMISSION_SIF_PORTRAIT_PREFIX_KEYS``
    so only Personal Info 1–4 print here and Mentor Details renders in the
    landscape tail. The standalone admission flow leaves ``keys=None`` so
    all five sections still print together (unchanged).
    """
    selected = keys if keys is not None else ADMISSION_SIF_SECTION_KEYS
    ay = admission_year_for_student_portal_sif(student, dept)
    title_settings = sif_title_settings_for_intake(ay)
    from core.student_sif_photos import get_student_portal_photos
    from core.student_sif_signatures import get_student_portal_signatures_for_pdf_export

    draft = None
    if dept:
        draft = find_admission_draft(dept, student.merit_number or '')
        if draft:
            draft_settings = sif_title_settings_for_draft(draft)
            if draft_settings.is_configured():
                title_settings = draft_settings
    signatures = (
        get_admission_signatures_for_pdf_export(draft.payloads)
        if draft
        else {}
    )
    if not any(signatures.values()):
        signatures = get_student_portal_signatures_for_pdf_export(
            student, sync_from_draft=True
        )
    photos = get_student_portal_photos(student, sync_from_draft=True)
    return {
        'masthead_merit': student.merit_number or '—',
        'masthead_student_name': student.name,
        'masthead_dept_name': dept.name if dept else '',
        'admission_sif_form_title': title_settings.as_title(),
        'admission_sif_page_total': len(selected),
        'generated_at': timezone.now(),
        'blocks': build_student_sif_admission_style_blocks(
            payload_by_key, keys=selected, title_settings=title_settings
        ),
        'admission_signatures': signatures,
        'admission_photos': photos,
    }


def student_sif_admission_first_five_pdf_bytes(
    student: Student,
    dept: Department | None,
    payload_by_key: dict,
    *,
    keys: tuple[str, ...] | None = None,
) -> tuple[bytes | None, int]:
    """Portrait A4 PDF of the admission-style sections (personal 1–4 ± mentor)."""
    ctx = student_sif_admission_first_five_pdf_context(
        student, dept, payload_by_key, keys=keys
    )
    html = render_to_string('core/admission/admission_sif_student_pdf.html', ctx)
    return sif_html_to_pdf_bytes(html)


def normalize_merit(s: str) -> str:
    """Normalize merit for display/match; coerces Excel scientific notation to digits."""
    from core.sif_d2d_excel_import import normalize_enrollment

    return normalize_enrollment(s)


def find_admission_draft(department: Department, merit_raw: str) -> AdmissionSifDraft | None:
    merit = normalize_merit(merit_raw)
    if not merit:
        return None
    sid = department.institute_semester_id
    did = department.id
    qs = (
        AdmissionSifDraft.objects.filter(merit_number__iexact=merit)
        .select_related('institute_semester', 'department', 'admission_year')
        .order_by('-updated_at')
    )
    d = qs.filter(department_id=did, institute_semester_id=sid).first()
    if d:
        return d
    d = qs.filter(department__isnull=True, institute_semester_id=sid).first()
    if d:
        return d
    # Fallback: drafts stored with scientific-notation merit strings
    from core.sif_d2d_excel_import import normalize_enrollment

    for cand in (
        AdmissionSifDraft.objects.filter(department_id=did, institute_semester_id=sid)
        .order_by('-updated_at')[:500]
    ):
        if normalize_enrollment(cand.merit_number).casefold() == merit.casefold():
            return cand
    return qs.filter(department__isnull=True, institute_semester__isnull=True).first()


def copy_admission_draft_to_student(
    student: Student,
    draft: AdmissionSifDraft | None,
    *,
    overwrite: bool = False,
) -> int:
    """
    Copy draft payloads into StudentSifRecord for the five sections.
    By default skips section keys that already have saved data (re-upload safe).
    Returns count of sections written.
    """
    if not draft:
        return 0
    sec_by_key = {s['key']: s for s in sif_template.load_sif_sections()}
    n = 0
    for sk in ADMISSION_SIF_SECTION_KEYS:
        payload = (draft.payloads or {}).get(sk) or {}
        if not isinstance(payload, dict) or not payload:
            continue
        if not overwrite:
            existing = StudentSifRecord.objects.filter(student=student, section_key=sk).first()
            if existing and isinstance(existing.payload, dict):
                if any(str(v or '').strip() for v in existing.payload.values()):
                    continue
        meta = sec_by_key.get(sk)
        label = meta['label'] if meta else sk
        student_sif_record_update_or_create_retry(
            student=student,
            section_key=sk,
            defaults={
                'department': student.department,
                'section_label': label,
                'payload': dict(payload),
                'updated_by': None,
            },
        )
        n += 1
    if n and draft.linked_student_id != student.id:
        draft.linked_student_id = student.id
        draft.save(update_fields=['linked_student_id'])
    from core.student_sif_photos import copy_admission_photos_to_student
    from core.student_sif_signatures import copy_admission_signatures_to_student

    copy_admission_signatures_to_student(student, draft.payloads)
    copy_admission_photos_to_student(student, draft.payloads)
    return n


@admission_login_required
def admission_dashboard(request):
    if err := _admission_guard(request):
        return err
    ay = _admission_year_for_user(request.user)
    can_manage_users = _admission_can_manage_users(request.user)
    history_locked = False
    needs_password_setup = False
    if ay and not can_manage_users:
        pwd_hash = (ay.subuser_history_password_hash or '').strip()
        if pwd_hash:
            s_key = _admission_history_unlock_session_key(ay.id)
            unlocked = bool(request.session.get(s_key))
            if request.method == 'POST' and (request.POST.get('action') or '').strip() == 'unlock_history':
                entered = (request.POST.get('history_password') or '').strip()
                if entered and check_password(entered, pwd_hash):
                    request.session[s_key] = True
                    messages.success(request, 'History unlocked for this session.')
                    return redirect(f"{reverse('core:admission_dashboard')}?status=approved")
                messages.error(request, 'Invalid history password.')
                unlocked = False
            history_locked = not unlocked
        else:
            history_locked = True
            needs_password_setup = True

    q = (request.GET.get('q') or '').strip()
    status = (request.GET.get('status') or 'all').strip().lower()
    if status not in {'pending', 'approved', 'all'}:
        status = 'all'
    date_from = (request.GET.get('date_from') or '').strip()
    date_to = (request.GET.get('date_to') or '').strip()
    if request.method == 'POST' and (request.POST.get('action') or '').strip() == 'set_draft_active':
        if not _admission_can_manage_users(request.user):
            messages.error(request, 'Only the main intake login can change active status.')
            return redirect('core:admission_dashboard')
        draft_id = (request.POST.get('draft_id') or '').strip()
        if not draft_id.isdigit():
            messages.error(request, 'Invalid draft id.')
            return redirect('core:admission_dashboard')
        d = _get_admission_draft_for_request(request, int(draft_id))
        if not d.is_approved:
            messages.error(request, 'Active toggle applies only to approved history.')
            return redirect('core:admission_dashboard')
        d.is_active = '1' in request.POST.getlist('is_active')
        d.save(update_fields=['is_active', 'updated_at'])
        if d.is_active:
            messages.success(request, f'“{d.student_name}” is active — included in Excel downloads.')
        else:
            messages.info(request, f'“{d.student_name}” is inactive — excluded from Excel downloads.')
        return _admission_dashboard_redirect_with_filters(request)

    if request.method == 'POST' and (request.POST.get('action') or '').strip() == 'approve_draft':
        draft_id = (request.POST.get('draft_id') or '').strip()
        if not draft_id.isdigit():
            messages.error(request, 'Invalid draft id.')
            return redirect('core:admission_dashboard')
        d = _get_admission_draft_for_request(request, int(draft_id))
        if not d:
            messages.error(request, 'Draft not found.')
            return redirect('core:admission_dashboard')
        d.is_approved = True
        d.is_active = True
        d.approved_at = timezone.now()
        d.approved_by = request.user
        d.save(
            update_fields=['is_approved', 'is_active', 'approved_at', 'approved_by', 'updated_at']
        )
        if d.admission_year_id:
            AdmissionYear.objects.filter(pk=d.admission_year_id).update(
                sif_page_1_locked=True,
                sif_page_2_locked=True,
                sif_page_3_locked=True,
                sif_page_4_locked=True,
                sif_page_5_locked=True,
            )
            _admission_clear_sif_page_session_unlock(request, d.admission_year_id)
        messages.success(request, 'Draft approved. It moved to protected history.')
        from urllib.parse import urlencode

        q_after = (request.POST.get('redirect_q') or request.GET.get('q') or '').strip()
        date_from_after = (request.POST.get('redirect_date_from') or request.GET.get('date_from') or '').strip()
        date_to_after = (request.POST.get('redirect_date_to') or request.GET.get('date_to') or '').strip()
        query_after = {'status': 'all'}
        if q_after:
            query_after['q'] = q_after
        if date_from_after:
            query_after['date_from'] = date_from_after
        if date_to_after:
            query_after['date_to'] = date_to_after
        return redirect(f"{reverse('core:admission_dashboard')}?{urlencode(query_after)}")

    qs = _admission_drafts_queryset(request.user).select_related('approved_by').order_by('-updated_at')
    if q:
        qs = qs.filter(Q(student_name__icontains=q) | Q(merit_number__icontains=q))
    pending_qs = qs.filter(is_approved=False)
    approved_qs = qs.filter(is_approved=True)
    if date_from:
        pending_qs = pending_qs.filter(updated_at__date__gte=date_from)
        approved_qs = approved_qs.filter(
            Q(approved_at__date__gte=date_from) | (Q(approved_at__isnull=True) & Q(updated_at__date__gte=date_from))
        )
    if date_to:
        pending_qs = pending_qs.filter(updated_at__date__lte=date_to)
        approved_qs = approved_qs.filter(
            Q(approved_at__date__lte=date_to) | (Q(approved_at__isnull=True) & Q(updated_at__date__lte=date_to))
        )

    show_pending_section = status in {'pending', 'all'}
    show_approved_section = status in {'approved', 'all'}
    pending_drafts = list(pending_qs[:500]) if show_pending_section else []
    approved_drafts = [] if (history_locked or not show_approved_section) else list(approved_qs[:500])
    combined_drafts = []
    show_combined_table = (
        status == 'all'
        and not history_locked
        and show_pending_section
        and show_approved_section
    )
    if show_combined_table:
        for d in pending_drafts:
            combined_drafts.append({'draft': d, 'approval_state': 'pending', 'is_pending': True})
        for d in approved_drafts:
            combined_drafts.append({'draft': d, 'approval_state': 'approved', 'is_pending': False})
        combined_drafts.sort(key=lambda item: item['draft'].updated_at, reverse=True)
    return render(
        request,
        'core/admission/dashboard.html',
        {
            'pending_drafts': pending_drafts,
            'approved_drafts': approved_drafts,
            'combined_drafts': combined_drafts,
            'show_combined_table': show_combined_table,
            'history_locked': history_locked,
            'needs_password_setup': needs_password_setup,
            'search_q': q,
            'status_filter': status,
            'date_from': date_from,
            'date_to': date_to,
            'show_pending_section': show_pending_section,
            'show_approved_section': show_approved_section,
            'section_count': len(ADMISSION_SIF_SECTION_KEYS),
            'admission_year': ay,
            'admission_can_manage_users': can_manage_users,
        },
    )


@admission_login_required
def admission_manage_users(request):
    """Admission manager: create subordinate intake users (same permissions except user management)."""
    if err := _admission_guard(request):
        return err
    if not _admission_can_manage_users(request.user):
        messages.error(request, 'You do not have permission to create admission users.')
        return redirect('core:admission_dashboard')
    ay_stub = _admission_year_for_user(request.user)
    if not ay_stub:
        messages.error(request, 'Your login is not linked to an intake.')
        return redirect('core:admission_dashboard')
    ay = (
        AdmissionYear.objects.filter(pk=ay_stub.pk)
        .select_related('institute_semester')
        .first()
    )

    if request.method == 'POST':
        action = (request.POST.get('action') or 'create_user').strip()
        if action == 'set_history_password':
            pwd = (request.POST.get('history_password') or '').strip()
            pwd2 = (request.POST.get('history_password_confirm') or '').strip()
            if not pwd:
                messages.error(request, 'History password is required.')
                return redirect('core:admission_manage_users')
            if len(pwd) < 4:
                messages.error(request, 'History password must be at least 4 characters.')
                return redirect('core:admission_manage_users')
            if pwd != pwd2:
                messages.error(request, 'History password and confirmation do not match.')
                return redirect('core:admission_manage_users')
            ay.subuser_history_password_hash = make_password(pwd)
            ay.save(update_fields=['subuser_history_password_hash'])
            messages.success(request, 'Common history password updated for sub-users.')
            return redirect('core:admission_manage_users')
        if action == 'set_page_lock':
            messages.info(request, 'Page locks are managed under Admission management.')
            return redirect('core:admission_management')

        username = (request.POST.get('username') or '').strip()
        password = (request.POST.get('password') or '').strip()
        if not username or not password:
            messages.error(request, 'Username and password are required.')
            return redirect('core:admission_manage_users')
        if len(password) < 6:
            messages.error(request, 'Password must be at least 6 characters.')
            return redirect('core:admission_manage_users')
        if User.objects.filter(username=username).exists():
            messages.error(request, 'That username is already taken.')
            return redirect('core:admission_manage_users')
        try:
            with transaction.atomic():
                user = User.objects.create_user(username=username, password=password)
                UserRole.objects.create(
                    user=user,
                    role='admission',
                    admission_year=ay,
                    department_id=None,
                    managed_institute_semester_id=None,
                    admission_can_manage_users=False,
                )
        except Exception as exc:
            messages.error(request, f'Could not create user: {exc}')
            return redirect('core:admission_manage_users')
        messages.success(request, f'Admission user "{username}" created for intake {ay.name}.')
        return redirect('core:admission_manage_users')

    role_rows = list(
        UserRole.objects.filter(role='admission', admission_year=ay)
        .select_related('user')
        .order_by('-admission_can_manage_users', 'user__username')
    )
    return render(
        request,
        'core/admission/manage_users.html',
        {
            'admission_year': ay,
            'admission_users': role_rows,
            'history_password_set': bool((ay.subuser_history_password_hash or '').strip()),
        },
    )


@admission_login_required
def admission_analytics(request):
    """Branch / faculty / date analytics for this intake’s SIF drafts."""
    if err := _admission_guard(request):
        return err
    from core.admission_analytics import build_admission_analytics

    ay = _admission_year_for_user(request.user)
    can_manage = _admission_can_manage_users(request.user)
    qs = _admission_drafts_queryset_for_excel_export(request.user).only(*_ADMISSION_EXCEL_ONLY_FIELDS)
    drafts = list(qs[:8000])
    stats = build_admission_analytics(drafts)
    return render(
        request,
        'core/admission/analytics.html',
        {
            'admission_year': ay,
            'admission_can_manage_users': can_manage,
            'stats': stats,
            'date_from': (request.GET.get('date_from') or '').strip(),
            'date_to': (request.GET.get('date_to') or '').strip(),
        },
    )


@admission_login_required
def admission_analytics_counts_excel(request):
    """Excel with 3 sheets: branch-wise, faculty-wise, and date-wise SIF counts."""
    if err := _admission_guard(request):
        return err
    if not _admission_can_manage_users(request.user):
        messages.error(request, 'Only main intake login can download Excel.')
        return redirect('core:admission_analytics')
    from core.admission_analytics import (
        admission_analytics_counts_excel_bytes,
        build_admission_analytics,
    )

    ay = _admission_year_for_user(request.user)
    qs = _admission_drafts_queryset_for_excel_export(request.user).only(*_ADMISSION_EXCEL_ONLY_FIELDS)
    drafts = list(qs[:8000])
    stats = build_admission_analytics(drafts)
    latest_updated = qs.aggregate(last=Max('updated_at')).get('last')
    latest_ts = int(latest_updated.timestamp()) if latest_updated else 0
    cache_key = f'adm_excel_an_counts:v2:ay:{getattr(ay, "id", 0)}:ts:{latest_ts}'
    data = cache.get(cache_key)
    if not isinstance(data, (bytes, bytearray)):
        data = admission_analytics_counts_excel_bytes(
            stats, intake_name=(ay.name if ay else '')
        )
        cache.set(cache_key, bytes(data), timeout=900)
    else:
        data = bytes(data)
    base = slugify(ay.name) if ay else 'intake'
    filename = f'Admission_Analytics_Counts_{base}_{timezone.now().strftime("%Y%m%d_%H%M")}.xlsx'
    response = HttpResponse(
        data,
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response


@admission_login_required
def admission_drafts_excel_export(request):
    """Download all drafts (for this intake) as Excel: merit + personal pages 1–4 field columns."""
    if err := _admission_guard(request):
        return err
    if not _admission_can_manage_users(request.user):
        messages.error(request, 'Only main intake login can download Excel.')
        return redirect('core:admission_dashboard')
    from core.admission_sif_excel_export import admission_drafts_to_excel_bytes

    drafts, filter_suffix, ay = _admission_excel_drafts_for_request(request)
    # Cache key uses latest updated_at among exportable rows (unfiltered) for invalidation.
    base_qs = _admission_drafts_queryset_for_excel_export(request.user)
    latest_updated = base_qs.aggregate(last=Max('updated_at')).get('last')
    latest_ts = int(latest_updated.timestamp()) if latest_updated else 0
    cache_key = (
        f'adm_excel_sif:v4:ay:{getattr(ay, "id", 0)}:{filter_suffix}:ts:{latest_ts}'
    )
    data = cache.get(cache_key)
    if not isinstance(data, (bytes, bytearray)):
        data = admission_drafts_to_excel_bytes(drafts)
        cache.set(cache_key, bytes(data), timeout=900)
    else:
        data = bytes(data)
    base = slugify(ay.name) if ay else 'drafts'
    branch = (request.GET.get('branch') or '').strip()
    faculty = (request.GET.get('faculty') or '').strip()
    tag = ''
    if branch:
        tag = f'_{slugify(branch)[:40]}'
    elif faculty:
        tag = f'_{slugify(faculty)[:40]}'
    elif (request.GET.get('date_from') or request.GET.get('date_to')):
        tag = '_dated'
    filename = f'Admission_SIF_{base}{tag}_{timezone.now().strftime("%Y%m%d_%H%M")}.xlsx'
    response = HttpResponse(
        data,
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response


@admission_login_required
def admission_extra_information_excel_export(request):
    """Excel: merit, full name, Aadhar, ABC ID, father's e-mail + all Page 6 extra fields."""
    if err := _admission_guard(request):
        return err
    if not _admission_can_manage_users(request.user):
        messages.error(request, 'Only main intake login can download Excel.')
        return redirect('core:admission_dashboard')
    from core.admission_extra_info_excel_export import admission_extra_information_excel_bytes

    drafts, filter_suffix, ay = _admission_excel_drafts_for_request(request)
    base_qs = _admission_drafts_queryset_for_excel_export(request.user)
    latest_updated = base_qs.aggregate(last=Max('updated_at')).get('last')
    latest_ts = int(latest_updated.timestamp()) if latest_updated else 0
    cache_key = (
        f'adm_excel_extra:v4:ay:{getattr(ay, "id", 0)}:{filter_suffix}:ts:{latest_ts}'
    )
    data = cache.get(cache_key)
    if not isinstance(data, (bytes, bytearray)):
        data = admission_extra_information_excel_bytes(drafts)
        cache.set(cache_key, bytes(data), timeout=900)
    else:
        data = bytes(data)
    base = slugify(ay.name) if ay else 'drafts'
    branch = (request.GET.get('branch') or '').strip()
    faculty = (request.GET.get('faculty') or '').strip()
    tag = ''
    if branch:
        tag = f'_{slugify(branch)[:40]}'
    elif faculty:
        tag = f'_{slugify(faculty)[:40]}'
    elif (request.GET.get('date_from') or request.GET.get('date_to')):
        tag = '_dated'
    filename = f'Admission_Extra_Information_{base}{tag}_{timezone.now().strftime("%Y%m%d_%H%M")}.xlsx'
    response = HttpResponse(
        data,
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response


@admission_login_required
def admission_erp_excel_export(request):
    """ERP-format Excel: columns from format file, values from R-SIF (pages 1–4) + E-SIF (extra/page 6)."""
    if err := _admission_guard(request):
        return err
    if not _admission_can_manage_users(request.user):
        messages.error(request, 'Only main intake login can download Excel.')
        return redirect('core:admission_dashboard')
    from core.admission_erp_excel_export import admission_erp_excel_bytes

    drafts, filter_suffix, ay = _admission_excel_drafts_for_request(request)
    base_qs = _admission_drafts_queryset_for_excel_export(request.user)
    latest_updated = base_qs.aggregate(last=Max('updated_at')).get('last')
    latest_ts = int(latest_updated.timestamp()) if latest_updated else 0
    cache_key = (
        f'adm_excel_erp:v3:ay:{getattr(ay, "id", 0)}:{filter_suffix}:ts:{latest_ts}'
    )
    data = cache.get(cache_key)
    if not isinstance(data, (bytes, bytearray)):
        try:
            data = admission_erp_excel_bytes(drafts)
        except FileNotFoundError:
            messages.error(request, 'ERP format file is missing on the server.')
            return redirect('core:admission_dashboard')
        cache.set(cache_key, bytes(data), timeout=900)
    else:
        data = bytes(data)
    base = slugify(ay.name) if ay else 'drafts'
    filename = f'Admission_ERP_{base}_{timezone.now().strftime("%Y%m%d_%H%M")}.xlsx'
    response = HttpResponse(
        data,
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response


@admission_login_required
def admission_draft_new(request):
    if err := _admission_guard(request):
        return err
    ay = _admission_year_for_user(request.user)
    if request.method == 'POST':
        merit = normalize_merit(request.POST.get('merit_number', ''))
        name = (request.POST.get('student_name') or '').strip()
        faculty_name = (request.POST.get('faculty_name') or '').strip()
        if not merit or not name or not faculty_name:
            messages.error(request, 'ACPC Application Number, student name, and faculty name are required.')
            return redirect('core:admission_draft_new')
        try:
            draft_year = _resolve_admission_year_for_new_draft(request.user)
        except ValueError:
            messages.error(
                request,
                'Your admission login is not linked to an intake. Ask an admin to assign one or recreate your admission year.',
            )
            return redirect('core:admission_draft_new')
        if AdmissionSifDraft.objects.filter(admission_year_id=draft_year.id, merit_number__iexact=merit).exists():
            messages.error(request, 'A draft with this ACPC Application Number already exists for this intake.')
            return redirect('core:admission_draft_new')
        draft = AdmissionSifDraft.objects.create(
            admission_year=draft_year,
            institute_semester=getattr(draft_year, 'institute_semester', None),
            department=None,
            merit_number=merit,
            student_name=name,
            faculty_name=faculty_name,
            payloads={},
            created_by=request.user,
        )
        messages.success(request, 'Draft created. Fill and save each page below.')
        return redirect('core:admission_draft_edit', pk=draft.pk)
    return render(
        request,
        'core/admission/draft_new.html',
        {
            'section_count': len(ADMISSION_SIF_SECTION_KEYS),
            'admission_year': ay,
        },
    )


@admission_login_required
def admission_draft_delete(request, pk):
    if err := _admission_guard(request):
        return err
    draft = _get_admission_draft_for_request(request, pk)
    if request.method == 'POST':
        was_approved = draft.is_approved
        name = draft.student_name
        merit = draft.merit_number
        draft.delete()
        if was_approved:
            messages.success(request, f'Approved record removed from history ({name}, merit {merit}).')
        else:
            messages.success(request, 'Admission SIF draft deleted.')
        return redirect('core:admission_dashboard')
    return render(request, 'core/admission/draft_confirm_delete.html', {'draft': draft})


@admission_login_required
def admission_draft_edit(request, pk):
    if err := _admission_guard(request):
        return err
    draft = _get_admission_draft_for_request(request, pk)
    workbook_sections = _sections_for_admission()
    if len(workbook_sections) != len(ADMISSION_SIF_SECTION_KEYS):
        messages.error(request, 'SIF template is missing one or more required sections.')
        return redirect('core:admission_dashboard')

    sec_by_key = {s['key']: s for s in workbook_sections}
    nav = []
    for i, sec in enumerate(workbook_sections, start=1):
        nav.append(
            {
                'key': sec['key'],
                'label': sec['label'],
                'display_heading': ADMISSION_SIF_DISPLAY_HEADING.get(sec['key'], sec['label']),
                'index': i,
                'theme_idx': (i - 1) % 8,
            }
        )
    nav.append(
        {
            'key': ADMISSION_EXTRA_PAGE6_KEY,
            'label': ADMISSION_EXTRA_PAGE6_NAV_LABEL,
            'display_heading': ADMISSION_EXTRA_PAGE6_NAV_HEADING,
            'index': len(workbook_sections) + 1,
            'theme_idx': len(workbook_sections) % 8,
        }
    )
    nav.append(
        {
            'key': ADMISSION_SIGNATURES_PAGE7_KEY,
            'label': ADMISSION_SIGNATURES_NAV_LABEL,
            'display_heading': ADMISSION_SIGNATURES_NAV_HEADING,
            'short_label': ADMISSION_SIGNATURES_NAV_LABEL,
            'index': len(workbook_sections) + 2,
            'theme_idx': (len(workbook_sections) + 1) % 8,
        }
    )
    nav.append(
        {
            'key': ADMISSION_PHONE_VERIFY_PAGE8_KEY,
            'label': ADMISSION_PHONE_VERIFY_NAV_LABEL,
            'display_heading': ADMISSION_PHONE_VERIFY_NAV_HEADING,
            'short_label': ADMISSION_PHONE_VERIFY_NAV_LABEL,
            'index': len(workbook_sections) + 3,
            'theme_idx': (len(workbook_sections) + 2) % 8,
        }
    )
    nav_keys = {n['key'] for n in nav}

    selected_key = (request.GET.get('section') or nav[0]['key']).strip()
    if selected_key not in nav_keys:
        selected_key = nav[0]['key']
    lock_ctx = _admission_sif_page_lock_context(draft, request, selected_key=selected_key)
    is_locked_page = lock_ctx['is_locked_page']
    is_page_unlocked = lock_ctx['is_page_unlocked']
    lock_password_set = lock_ctx['lock_password_set']
    selected_lock_page_no = lock_ctx['selected_lock_page_no']
    admission_sif_nav_lock_by_key = lock_ctx['admission_sif_nav_lock_by_key']

    payload_override = None
    page6_display_override: dict[str, str] | None = None
    field_error_map: dict[str, str] = {}

    if request.method == 'POST':
        action = (request.POST.get('action') or 'save').strip().lower()
        posted_key = (request.POST.get('section_key') or '').strip()
        if posted_key not in nav_keys:
            messages.error(request, 'Invalid section.')
            return redirect('core:admission_draft_edit', pk=draft.pk)
        selected_key = posted_key
        selected_lock_page_no = ADMISSION_LOCKABLE_SECTION_PAGE_MAP.get(selected_key)

        if draft.is_approved and draft.admission_year_id and selected_lock_page_no:
            ay_obj = draft.admission_year
            page_locked = _admission_year_page_locked(ay_obj, selected_lock_page_no)
            unlock_key = _admission_sif_unlock_session_key(ay_obj.id, selected_lock_page_no)
            page_unlocked = bool(request.session.get(unlock_key))
            if action == 'unlock_page':
                entered = (request.POST.get('unlock_password') or '').strip()
                pwd_hash = sif_unlock_password_hash_for_admission_draft(draft)
                if not page_locked:
                    messages.info(request, f'Page {selected_lock_page_no} is already unlocked.')
                elif not pwd_hash:
                    messages.error(
                        request,
                        'Unlock password is not set for this draft’s semester/department. '
                        'Ask the institute super admin to configure Admin → SIF lock/unlock.',
                    )
                elif entered and check_password(entered, pwd_hash):
                    request.session[unlock_key] = True
                    request.session.modified = True
                    messages.success(request, f'Page {selected_lock_page_no} unlocked for this session.')
                else:
                    messages.error(request, 'Invalid unlock password.')
                return redirect(f'{reverse("core:admission_draft_edit", args=[draft.pk])}?section={posted_key}')

            if action == 'relock_page':
                if not page_locked:
                    messages.info(
                        request,
                        f'Page {selected_lock_page_no} is not locked for this intake.',
                    )
                elif page_unlocked:
                    _admission_clear_sif_page_session_unlock(
                        request, ay_obj.id, selected_lock_page_no
                    )
                    messages.success(
                        request,
                        f'Page {selected_lock_page_no} is locked again. Enter unlock password to edit.',
                    )
                else:
                    messages.info(request, f'Page {selected_lock_page_no} is already locked.')
                return redirect(
                    f'{reverse("core:admission_draft_edit", args=[draft.pk])}?section={posted_key}'
                )

            if page_locked and not page_unlocked and action in {'save', 'save_and_next', 'delete_section'}:
                messages.error(
                    request,
                    f'Page {selected_lock_page_no} is locked after approval. Unlock it with password first.',
                )
                return redirect(f'{reverse("core:admission_draft_edit", args=[draft.pk])}?section={posted_key}')

        if action == 'delete_section':
            payloads = dict(draft.payloads or {})
            payloads.pop(posted_key, None)
            draft.payloads = payloads
            draft.save(update_fields=['payloads', 'updated_at'])
            messages.info(request, 'Saved data for this page was cleared.')
            return redirect(f'{reverse("core:admission_draft_edit", args=[draft.pk])}?section={posted_key}')

        if posted_key == ADMISSION_EXTRA_PAGE6_KEY:
            if action in ('save', 'save_and_next'):
                p6_required = _admission_required_field_keys_for_section_key(
                    ADMISSION_EXTRA_PAGE6_KEY, draft.admission_year
                )
                out, errs = parse_and_validate_admission_extra_page6_post(
                    request.POST, required_cell_keys=p6_required
                )
                if errs:
                    field_error_map = errs
                    page6_display_override = admission_extra_page6_values_from_post(request.POST)
                    messages.error(
                        request,
                        'Please complete all required (blue) fields on this page. Each empty field shows a red message.',
                    )
                else:
                    payloads = dict(draft.payloads or {})
                    payloads[ADMISSION_EXTRA_PAGE6_KEY] = out
                    draft.payloads = payloads
                    draft.save(update_fields=['payloads', 'updated_at'])
                    messages.success(request, 'Saved “Extra information (Page 6)”.')
                    next_sec = (request.POST.get('next_section') or '').strip()
                    if action == 'save_and_next' and next_sec in nav_keys:
                        return redirect(
                            f'{reverse("core:admission_draft_edit", args=[draft.pk])}?section={next_sec}'
                        )
                    return redirect(f'{reverse("core:admission_draft_edit", args=[draft.pk])}?section={posted_key}')
            else:
                messages.error(request, 'Invalid action.')
                return redirect(f'{reverse("core:admission_draft_edit", args=[draft.pk])}?section={posted_key}')
        else:
            selected_section = sec_by_key[posted_key]
            label_map_save = sif_template.sif_section_editable_label_map(selected_section)
            required_keys_save = set(
                _admission_required_field_keys_for_section(
                    selected_section, draft.admission_year
                )
            )
            out = {}
            for key in selected_section.get('editable_keys', []):
                raw = (request.POST.get(f'field_{key}') or '').strip()
                if raw:
                    out[key] = sif_template.sif_normalize_field_value_for_save(
                        label_map_save.get(key, ''), raw
                    )
                elif key not in required_keys_save and posted_key != '5_5_mentor_details_u':
                    out[key] = '-'
            val_errs = sif_template.sif_validate_payload_for_section(selected_section, out)
            rules = sif_template.sif_section_validation_rules(selected_section)
            label_map = sif_template.sif_section_editable_label_map(selected_section)
            for key, rule in rules.items():
                raw = (out.get(key) or '').strip()
                if not raw or raw == '-':
                    continue
                if rule.get('type') == 'digits':
                    need = int(rule.get('count') or 0)
                    if not (raw.isdigit() and len(raw) == need):
                        field_error_map[key] = f'Must be exactly {need} digits.'
                elif rule.get('type') == 'dob':
                    if not sif_template.sif_normalize_dob_value(raw):
                        field_error_map[key] = 'Use dd-Mon-yyyy format (e.g. 09-Sept-1998).'
            field_error_map.update(
                _admission_validate_payload_required(
                    selected_section, out, draft.admission_year, label_map
                )
            )
            if val_errs or field_error_map:
                payload_override = out
                messages.error(
                    request,
                    'Please complete all required (blue) fields on this page. '
                    'Each empty field shows a red message below it.',
                )
            payloads = dict(draft.payloads or {})
            if not (val_errs or field_error_map):
                payloads[posted_key] = out
                draft.payloads = payloads
                draft.save(update_fields=['payloads', 'updated_at'])
                dh = ADMISSION_SIF_DISPLAY_HEADING.get(posted_key, selected_section['label'])
                messages.success(request, f'Saved “{dh}”.')
                next_sec = (request.POST.get('next_section') or '').strip()
                if action == 'save_and_next' and next_sec in nav_keys:
                    return redirect(
                        f'{reverse("core:admission_draft_edit", args=[draft.pk])}?section={next_sec}'
                    )
                return redirect(f'{reverse("core:admission_draft_edit", args=[draft.pk])}?section={posted_key}')

    if selected_key == ADMISSION_EXTRA_PAGE6_KEY:
        payload6 = dict((draft.payloads or {}).get(ADMISSION_EXTRA_PAGE6_KEY) or {})
        if page6_display_override is not None:
            p6_for_rows = page6_display_override
            apply_p6_defaults = False
            filled = sum(1 for f in ADMISSION_EXTRA_PAGE6_FIELDS if (p6_for_rows.get(f['key']) or '').strip())
        else:
            p6_for_rows = payload6
            apply_p6_defaults = True
            filled = admission_extra_page6_filled_count(payload6)
        total_keys = len(ADMISSION_EXTRA_PAGE6_FIELDS)
        nav_index = next((i for i, n in enumerate(nav) if n['key'] == selected_key), 0)
        prev_key = nav[nav_index - 1]['key'] if nav_index > 0 else None
        next_key = nav[nav_index + 1]['key'] if nav_index + 1 < len(nav) else None
        title_settings = sif_title_settings_for_draft(draft)
        p6_required_keys = _admission_required_field_keys_for_section_key(
            ADMISSION_EXTRA_PAGE6_KEY, draft.admission_year
        )
        p6_important_keys = _admission_most_important_field_keys_for_section_key(
            ADMISSION_EXTRA_PAGE6_KEY, draft.admission_year
        )
        p6_rows = build_admission_extra_page6_rows(
            p6_for_rows,
            apply_defaults=apply_p6_defaults,
            required_cell_keys=p6_required_keys,
            most_important_cell_keys=p6_important_keys,
        )
        _admission_apply_row_highlight_classes(p6_rows)
        return render(
            request,
            'core/admission/draft_edit.html',
            {
                'draft': draft,
                'nav_sections': nav,
                'is_extra_page6': True,
                'selected_key': selected_key,
                'selected_display_heading': ADMISSION_EXTRA_PAGE6_NAV_HEADING,
                'selected_display_subheading': (
                    'Admission intake only — not shown or saved to the faculty/admin SIF portal. '
                    'Blue fields are required per your intake’s Required field settings.'
                ),
                'sif_layout_preset': 'personal',
                '_sif_grid_cap': 3,
                'filled_key_count': filled,
                'total_editable_keys': total_keys,
                'prev_key': prev_key,
                'next_key': next_key,
                'page_index': nav_index + 1,
                'page_total': len(nav),
                'show_admission_photo_placeholder': False,
                'admission_sif_form_title': _admission_form_title_for_draft(draft),
                'admission_sif_title_configured': title_settings.is_configured(),
                'important_field_keys': tuple(p6_important_keys),
                'aadhar_field_keys': (),
                'abc_field_keys': (),
                'mobile10_field_keys': (),
                'pin6_field_keys': (),
                'field_error_map': field_error_map,
                'selected_lock_page_no': None,
                'is_locked_page': False,
                'is_page_unlocked': False,
                'lock_password_set': False,
                'admission_sif_nav_lock_by_key': admission_sif_nav_lock_by_key,
                'selected_section': None,
                'selected_rows': p6_rows,
                'admission_required_field_keys': sorted(
                    _admission_required_field_keys_for_section_key(
                        ADMISSION_EXTRA_PAGE6_KEY, draft.admission_year
                    )
                ),
                'admission_most_important_field_keys': sorted(
                    _admission_most_important_field_keys_for_section_key(
                        ADMISSION_EXTRA_PAGE6_KEY, draft.admission_year
                    )
                ),
                'is_signatures_page7': False,
                'is_phone_verify_page8': False,
                'admission_signatures': get_admission_signatures_from_payloads(draft.payloads),
                'signature_cards': [],
                'signature_save_url': reverse(
                    'core:admission_draft_signature', args=[draft.pk]
                ),
                **_admission_draft_photo_context(draft),
                **_admission_draft_phone_verify_context(draft),
                **_admission_draft_timestamp_context(draft),
            },
        )

    if selected_key == ADMISSION_SIGNATURES_PAGE7_KEY:
        signatures = get_admission_signatures_from_payloads(draft.payloads)
        filled = signatures_filled_count(signatures)
        total_keys = len(ADMISSION_SIGNATURE_ROLES)
        nav_index = next((i for i, n in enumerate(nav) if n['key'] == selected_key), 0)
        prev_key = nav[nav_index - 1]['key'] if nav_index > 0 else None
        next_key = nav[nav_index + 1]['key'] if nav_index + 1 < len(nav) else None
        title_settings = sif_title_settings_for_draft(draft)
        return render(
            request,
            'core/admission/draft_edit.html',
            {
                'draft': draft,
                'nav_sections': nav,
                'is_extra_page6': False,
                'is_signatures_page7': True,
                'is_phone_verify_page8': False,
                'selected_key': selected_key,
                'selected_display_heading': ADMISSION_SIGNATURES_NAV_HEADING,
                'selected_display_subheading': (
                    'Upload passport photos and draw each signature, then Save. '
                    'Photos and signatures appear on Page 1 and in print/PDF. '
                    'Any image format; each file must be 100 KB or smaller. Open E-SIGN anytime.'
                ),
                'sif_layout_preset': '',
                '_sif_grid_cap': 3,
                'filled_key_count': filled,
                'total_editable_keys': total_keys,
                'prev_key': prev_key,
                'next_key': next_key,
                'page_index': nav_index + 1,
                'page_total': len(nav),
                'show_admission_photo_placeholder': False,
                'admission_sif_form_title': _admission_form_title_for_draft(draft),
                'admission_sif_title_configured': title_settings.is_configured(),
                'important_field_keys': (),
                'aadhar_field_keys': (),
                'abc_field_keys': (),
                'mobile10_field_keys': (),
                'pin6_field_keys': (),
                'field_error_map': field_error_map,
                'selected_lock_page_no': None,
                'is_locked_page': False,
                'is_page_unlocked': False,
                'lock_password_set': False,
                'admission_sif_nav_lock_by_key': admission_sif_nav_lock_by_key,
                'selected_section': None,
                'selected_rows': [],
                'admission_required_field_keys': [],
                'admission_most_important_field_keys': [],
                'admission_signatures': signatures,
                'signature_cards': signature_cards_for_ui(signatures),
                'signature_save_url': reverse(
                    'core:admission_draft_signature', args=[draft.pk]
                ),
                **_admission_draft_photo_context(draft),
                **_admission_draft_phone_verify_context(draft),
                **_admission_draft_timestamp_context(draft),
            },
        )

    if selected_key == ADMISSION_PHONE_VERIFY_PAGE8_KEY:
        verified = get_verified_phones_from_payloads(draft.payloads)
        filled = phones_verified_count(verified)
        total_keys = len(ADMISSION_PHONE_VERIFY_ROLES)
        nav_index = next((i for i, n in enumerate(nav) if n['key'] == selected_key), 0)
        prev_key = nav[nav_index - 1]['key'] if nav_index > 0 else None
        next_key = nav[nav_index + 1]['key'] if nav_index + 1 < len(nav) else None
        title_settings = sif_title_settings_for_draft(draft)
        return render(
            request,
            'core/admission/draft_edit.html',
            {
                'draft': draft,
                'nav_sections': nav,
                'is_extra_page6': False,
                'is_signatures_page7': False,
                'is_phone_verify_page8': True,
                'selected_key': selected_key,
                'selected_display_heading': ADMISSION_PHONE_VERIFY_NAV_HEADING,
                'selected_display_subheading': (
                    'Verify student, father, and mother WhatsApp numbers with a one-time code. '
                    'Verified numbers are saved automatically to the matching SIF fields '
                    '(Student\'s / Father\'s / Mother\'s Mobile No. — WhatsApp No.).'
                ),
                'sif_layout_preset': '',
                '_sif_grid_cap': 3,
                'filled_key_count': filled,
                'total_editable_keys': total_keys,
                'prev_key': prev_key,
                'next_key': next_key,
                'page_index': nav_index + 1,
                'page_total': len(nav),
                'show_admission_photo_placeholder': False,
                'admission_sif_form_title': _admission_form_title_for_draft(draft),
                'admission_sif_title_configured': title_settings.is_configured(),
                'important_field_keys': (),
                'aadhar_field_keys': (),
                'abc_field_keys': (),
                'mobile10_field_keys': (),
                'pin6_field_keys': (),
                'field_error_map': field_error_map,
                'selected_lock_page_no': None,
                'is_locked_page': False,
                'is_page_unlocked': False,
                'lock_password_set': False,
                'admission_sif_nav_lock_by_key': admission_sif_nav_lock_by_key,
                'selected_section': None,
                'selected_rows': [],
                'admission_required_field_keys': [],
                'admission_most_important_field_keys': [],
                'admission_signatures': get_admission_signatures_from_payloads(draft.payloads),
                'signature_cards': [],
                'signature_save_url': '',
                **_admission_draft_photo_context(draft),
                **_admission_draft_phone_verify_context(draft),
                **_admission_draft_timestamp_context(draft),
            },
        )

    selected_section = sec_by_key[selected_key]
    payload = dict(payload_override if payload_override is not None else ((draft.payloads or {}).get(selected_key) or {}))
    selected_rows = sif_template.build_sif_view_rows_for_section(selected_section, payload)
    admission_required_keys = _admission_required_field_keys_for_section(
        selected_section, draft.admission_year
    )
    admission_most_important_keys = _admission_most_important_field_keys_for_section(
        selected_section, draft.admission_year
    )
    _apply_admission_required_html_flags(selected_rows, admission_required_keys)
    _apply_admission_most_important_html_flags(selected_rows, admission_most_important_keys)
    _admission_apply_row_highlight_classes(selected_rows)
    important_field_keys = tuple(admission_most_important_keys)
    field_rules = sif_template.sif_section_validation_rules(selected_section)
    aadhar_field_keys = [k for k, r in field_rules.items() if r.get('kind') == 'aadhar']
    abc_field_keys = [k for k, r in field_rules.items() if r.get('kind') == 'abc']
    mobile10_field_keys = [k for k, r in field_rules.items() if r.get('kind') == 'mobile10']
    pin6_field_keys = [k for k, r in field_rules.items() if r.get('kind') == 'pin6']
    _cap = sif_template.sif_fixed_grid_max_cols(selected_key)
    sif_layout_preset = sif_template.sif_section_field_layout_preset(selected_key)

    filled = sum(1 for k in selected_section.get('editable_keys', []) if (payload.get(k) or '').strip())
    total_keys = len(selected_section.get('editable_keys', []))

    nav_index = next((i for i, n in enumerate(nav) if n['key'] == selected_key), 0)
    prev_key = nav[nav_index - 1]['key'] if nav_index > 0 else None
    next_key = nav[nav_index + 1]['key'] if nav_index + 1 < len(nav) else None
    title_settings = sif_title_settings_for_draft(draft)
    _apply_sif_title_to_rows(selected_rows, title_settings)

    return render(
        request,
        'core/admission/draft_edit.html',
        {
            'draft': draft,
            'nav_sections': nav,
            'selected_section': selected_section,
            'selected_rows': selected_rows,
            'selected_key': selected_key,
            'sif_layout_preset': sif_layout_preset,
            '_sif_grid_cap': _cap,
            'filled_key_count': filled,
            'total_editable_keys': total_keys,
            'prev_key': prev_key,
            'next_key': next_key,
            'page_index': nav_index + 1,
            'page_total': len(nav),
            'show_admission_photo_placeholder': selected_key == '1_personal_info1_l',
            'admission_sif_form_title': _admission_form_title_for_draft(draft),
            'admission_sif_title_configured': title_settings.is_configured(),
            'selected_display_heading': ADMISSION_SIF_DISPLAY_HEADING.get(
                selected_key, selected_section['label']
            ),
            'selected_display_subheading': ADMISSION_SIF_DISPLAY_SUBHEADING.get(selected_key, ''),
            'important_field_keys': important_field_keys,
            'admission_required_field_keys': sorted(admission_required_keys),
            'admission_most_important_field_keys': sorted(admission_most_important_keys),
            'aadhar_field_keys': aadhar_field_keys,
            'abc_field_keys': abc_field_keys,
            'mobile10_field_keys': mobile10_field_keys,
            'pin6_field_keys': pin6_field_keys,
            'field_error_map': field_error_map,
            'selected_lock_page_no': selected_lock_page_no,
            'is_locked_page': is_locked_page,
            'is_page_unlocked': is_page_unlocked,
            'lock_password_set': lock_password_set,
            'admission_sif_nav_lock_by_key': admission_sif_nav_lock_by_key,
            'is_extra_page6': False,
            'is_signatures_page7': False,
            'is_phone_verify_page8': False,
            'admission_signatures': get_admission_signatures_from_payloads(draft.payloads),
            'signature_cards': [],
            'signature_save_url': reverse(
                'core:admission_draft_signature', args=[draft.pk]
            ),
            **_admission_draft_photo_context(
                draft,
                photo_upload_disabled=bool(is_locked_page and not is_page_unlocked),
            ),
            **_admission_draft_phone_verify_context(draft),
            **_admission_draft_timestamp_context(draft),
        },
    )


@admission_login_required
def admission_draft_phone_verify(request, pk):
    """AJAX: send WhatsApp OTP, verify, or clear student / father / mother mobile."""
    if err := _admission_guard(request):
        return JsonResponse({'ok': False, 'error': 'Not allowed.'}, status=403)
    if request.method != 'POST':
        return JsonResponse({'ok': False, 'error': 'POST required.'}, status=405)
    draft = _get_admission_draft_for_request(request, pk)
    action = (request.POST.get('action') or '').strip().lower()
    role = (request.POST.get('role') or '').strip().lower()

    if action == 'send_otp':
        phone = (request.POST.get('phone') or '').strip()
        ok, msg, extra = issue_otp_for_role(
            draft.pk,
            role,
            phone,
            student_name=draft.student_name or '',
        )
        if not ok:
            return JsonResponse({'ok': False, 'error': msg, **extra}, status=400)
        payload = {'ok': True, 'message': msg, 'role': role, **extra}
        if whatsapp_otp_backend() == 'console' and extra.get('dev_otp'):
            payload['dev_otp'] = extra['dev_otp']
        return JsonResponse(payload)

    if action == 'verify_otp':
        phone = (request.POST.get('phone') or '').strip()
        otp = (request.POST.get('otp') or '').strip()
        ok, err_msg = verify_otp_for_role(draft.pk, role, phone, otp)
        if not ok:
            return JsonResponse({'ok': False, 'error': err_msg}, status=400)
        payloads, apply_err = apply_verified_phone_to_payloads(
            dict(draft.payloads or {}),
            role,
            phone,
        )
        if apply_err:
            return JsonResponse({'ok': False, 'error': apply_err}, status=400)
        draft.payloads = payloads
        draft.save(update_fields=['payloads', 'updated_at'])
        draft.refresh_from_db()
        verified = get_verified_phones_from_payloads(payloads)
        entry = verified.get(role) or {}
        phone10 = entry.get('phone') or ''
        updated_display = timezone.localtime(draft.updated_at).strftime('%d %b %Y, %I:%M %p')
        return JsonResponse(
            {
                'ok': True,
                'role': role,
                'phone': phone10,
                'phone_masked': mask_mobile(phone10),
                'verified_phones': verified,
                'filled_count': phones_verified_count(verified),
                'draft_updated_display': updated_display,
                'phone_verify_updated_display': updated_display,
            }
        )

    if action == 'clear':
        payloads = clear_verified_phone_in_payloads(dict(draft.payloads or {}), role)
        draft.payloads = payloads
        draft.save(update_fields=['payloads', 'updated_at'])
        draft.refresh_from_db()
        verified = get_verified_phones_from_payloads(payloads)
        updated_display = timezone.localtime(draft.updated_at).strftime('%d %b %Y, %I:%M %p')
        return JsonResponse(
            {
                'ok': True,
                'role': role,
                'verified_phones': verified,
                'filled_count': phones_verified_count(verified),
                'draft_updated_display': updated_display,
                'phone_verify_updated_display': updated_display,
            }
        )

    return JsonResponse({'ok': False, 'error': 'Invalid action.'}, status=400)


@admission_login_required
def admission_draft_photo(request, pk):
    """AJAX: save or clear father / mother / student passport photo on draft meta."""
    if err := _admission_guard(request):
        return JsonResponse({'ok': False, 'error': 'Not allowed.'}, status=403)
    if request.method != 'POST':
        return JsonResponse({'ok': False, 'error': 'POST required.'}, status=405)
    draft = _get_admission_draft_for_request(request, pk)
    if _admission_draft_page_is_locked_for_request(draft, request, '1_personal_info1_l'):
        return JsonResponse(
            {
                'ok': False,
                'error': 'Page 1 is locked after approval. Unlock it with password first.',
            },
            status=403,
        )
    action = (request.POST.get('action') or 'save').strip().lower()
    role = (request.POST.get('role') or '').strip().lower()
    if action == 'clear':
        payloads = clear_photo_in_payloads(dict(draft.payloads or {}), role)
        draft.payloads = payloads
        draft.save(update_fields=['payloads', 'updated_at'])
        draft.refresh_from_db()
        photos = get_admission_photos_from_payloads(payloads)
        updated_display = timezone.localtime(draft.updated_at).strftime('%d %b %Y, %I:%M %p')
        photos_at = get_photos_updated_at(payloads)
        photos_display = (
            timezone.localtime(photos_at).strftime('%d %b %Y, %I:%M %p') if photos_at else updated_display
        )
        return JsonResponse(
            {
                'ok': True,
                'role': role,
                'photos': photos,
                'filled_count': photos_filled_count(photos),
                'draft_updated_display': updated_display,
                'photos_updated_display': photos_display,
            }
        )
    if action != 'save':
        return JsonResponse({'ok': False, 'error': 'Invalid action.'}, status=400)
    data_url = (request.POST.get('image_data') or '').strip()
    payloads, err = save_photo_in_payloads(dict(draft.payloads or {}), role, data_url)
    if err:
        return JsonResponse({'ok': False, 'error': err}, status=400)
    draft.payloads = payloads
    draft.save(update_fields=['payloads', 'updated_at'])
    draft.refresh_from_db()
    photos = get_admission_photos_from_payloads(payloads)
    photos_at = get_photos_updated_at(payloads)
    updated_display = timezone.localtime(draft.updated_at).strftime('%d %b %Y, %I:%M %p')
    photos_display = (
        timezone.localtime(photos_at).strftime('%d %b %Y, %I:%M %p') if photos_at else updated_display
    )
    return JsonResponse(
        {
            'ok': True,
            'role': role,
            'data_url': photos.get(role) or '',
            'photos': photos,
            'filled_count': photos_filled_count(photos),
            'draft_updated_display': updated_display,
            'photos_updated_display': photos_display,
        }
    )


@admission_login_required
def admission_draft_signature(request, pk):
    """AJAX: save or clear father / mother / student signature on draft meta."""
    if err := _admission_guard(request):
        return JsonResponse({'ok': False, 'error': 'Not allowed.'}, status=403)
    if request.method != 'POST':
        return JsonResponse({'ok': False, 'error': 'POST required.'}, status=405)
    draft = _get_admission_draft_for_request(request, pk)
    posted_key = (request.POST.get('section_key') or ADMISSION_SIGNATURES_PAGE7_KEY).strip()
    lock_key = (
        '1_personal_info1_l'
        if posted_key == ADMISSION_SIGNATURES_PAGE7_KEY
        else posted_key
    )
    if lock_key in ADMISSION_LOCKABLE_SECTION_PAGE_MAP and _admission_draft_page_is_locked_for_request(
        draft, request, lock_key
    ):
        page_no = ADMISSION_LOCKABLE_SECTION_PAGE_MAP[lock_key]
        return JsonResponse(
            {
                'ok': False,
                'error': f'Page {page_no} is locked after approval. Unlock it with password first.',
            },
            status=403,
        )
    action = (request.POST.get('action') or 'save').strip().lower()
    role = (request.POST.get('role') or '').strip().lower()
    if action == 'clear':
        payloads = clear_signature_in_payloads(dict(draft.payloads or {}), role)
        draft.payloads = payloads
        draft.save(update_fields=['payloads', 'updated_at'])
        draft.refresh_from_db()
        signatures = get_admission_signatures_from_payloads(payloads)
        updated_display = timezone.localtime(draft.updated_at).strftime('%d %b %Y, %I:%M %p')
        return JsonResponse(
            {
                'ok': True,
                'role': role,
                'signatures': signatures,
                'filled_count': signatures_filled_count(signatures),
                'draft_updated_display': updated_display,
                'signatures_updated_display': updated_display,
            }
        )
    if action != 'save':
        return JsonResponse({'ok': False, 'error': 'Invalid action.'}, status=400)
    data_url = (request.POST.get('image_data') or '').strip()
    payloads, err = save_signature_in_payloads(dict(draft.payloads or {}), role, data_url)
    if err:
        return JsonResponse({'ok': False, 'error': err}, status=400)
    draft.payloads = payloads
    draft.save(update_fields=['payloads', 'updated_at'])
    draft.refresh_from_db()
    signatures = get_admission_signatures_from_payloads(payloads)
    sigs_at = get_signatures_updated_at(payloads)
    updated_display = timezone.localtime(draft.updated_at).strftime('%d %b %Y, %I:%M %p')
    sigs_display = (
        timezone.localtime(sigs_at).strftime('%d %b %Y, %I:%M %p') if sigs_at else updated_display
    )
    payload = {
        'ok': True,
        'role': role,
        'data_url': signatures.get(role) or '',
        'signatures': signatures,
        'filled_count': signatures_filled_count(signatures),
        'draft_updated_display': updated_display,
        'signatures_updated_display': sigs_display,
    }
    return JsonResponse(payload)


@admission_login_required
def admission_draft_print(request, pk):
    """Print-friendly HTML: workbook pages 1–5 in portrait for preview; Download PDF adds landscape Mentor Details like faculty SIF."""
    if err := _admission_guard(request):
        return err
    draft = _get_admission_draft_for_request(request, pk)
    ctx = _admission_draft_print_context(draft)
    ctx['pdf_url'] = reverse('core:admission_draft_pdf', args=[draft.pk])
    return render(request, 'core/admission/draft_print.html', ctx)


@admission_login_required
def admission_draft_pdf(request, pk):
    """Pages 1–4 portrait (admission layout) + page 5 Mentor Details landscape — matches faculty SIF workbook page 5."""

    if err := _admission_guard(request):
        return err
    draft = _get_admission_draft_for_request(request, pk)
    pdf_bytes, warning = admission_draft_download_pdf_bytes(draft)
    if warning:
        messages.warning(request, warning)

    if pdf_bytes is None:
        messages.error(
            request,
            'Could not build PDF (install xhtml2pdf / check server logs). Use Print preview and Save as PDF instead.',
        )
        return redirect('core:admission_draft_print', pk=pk)

    merit = re.sub(r'[^\w\-.]+', '_', str(draft.merit_number or '').strip() or 'merit')
    name_slug = slugify(draft.student_name or '') or 'student'
    filename = f'Admission_SIF_{merit}_{name_slug}.pdf'
    response = HttpResponse(pdf_bytes, content_type='application/pdf')
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response


def _admission_required_fields_settings_context(ay: AdmissionYear) -> dict:
    enabled = admission_required_composite_keys_for_settings_ui(ay)
    important_enabled = admission_most_important_composite_keys_for_settings_ui(ay)
    catalog = _admission_configurable_field_catalog()
    for sec in catalog:
        for fld in sec['fields']:
            fld['is_required'] = fld['composite_key'] in enabled
            fld['is_most_important'] = fld['composite_key'] in important_enabled
    total_fields = sum(len(sec['fields']) for sec in catalog)
    return {
        'admission_year': ay,
        'field_sections': catalog,
        'enabled_count': len(enabled),
        'important_count': len(important_enabled),
        'total_fields': total_fields,
        'uses_defaults': ay.required_sif_field_keys is None,
        'uses_important_defaults': ay.most_important_sif_field_keys is None,
    }


def _admission_required_fields_settings_handle_post(request, ay: AdmissionYear) -> bool:
    """Save toggles; returns True on success."""
    enabled = request.POST.getlist('required_keys')
    important = request.POST.getlist('important_keys')
    ay.required_sif_field_keys = [str(x) for x in enabled if x]
    ay.most_important_sif_field_keys = [str(x) for x in important if x]
    ay.save(update_fields=['required_sif_field_keys', 'most_important_sif_field_keys'])
    messages.success(
        request,
        f'Field settings saved for “{ay.name}” '
        f'({len(ay.required_sif_field_keys)} compulsory, '
        f'{len(ay.most_important_sif_field_keys)} most important).',
    )
    return True


@admission_login_required
def admission_required_fields_settings(request):
    """Admission portal: configure which SIF fields are mandatory (blue + validation)."""
    if err := _admission_guard(request):
        return err
    if not _admission_can_manage_users(request.user):
        messages.error(request, 'Only the main intake login can change required field settings.')
        return redirect('core:admission_dashboard')
    ay = _admission_year_for_user(request.user)
    if not ay:
        messages.error(request, 'Your login is not linked to an admission intake.')
        return redirect('core:admission_dashboard')
    if request.method == 'POST':
        _admission_required_fields_settings_handle_post(request, ay)
        return redirect('core:admission_required_fields_settings')
    ctx = _admission_required_fields_settings_context(ay)
    ctx.update(
        {
            'back_url': reverse('core:admission_dashboard'),
            'is_super_admin_settings': False,
        }
    )
    return render(request, 'core/admission/required_fields_settings.html', ctx)


@login_required
def admin_admission_required_fields_settings(request, pk):
    """Super admin: configure required SIF fields for any admission intake."""
    from core.views import is_super_admin, user_can_admin

    if not user_can_admin(request) or not is_super_admin(request):
        messages.error(request, 'Access denied.')
        return redirect('core:admin_dashboard')
    ay = get_object_or_404(AdmissionYear, pk=pk)
    if request.method == 'POST':
        _admission_required_fields_settings_handle_post(request, ay)
        return redirect('core:admin_admission_required_fields_settings', pk=ay.pk)
    ctx = _admission_required_fields_settings_context(ay)
    ctx.update(
        {
            'back_url': reverse('core:admin_admission_years'),
            'is_super_admin_settings': True,
        }
    )
    return render(request, 'core/admission/required_fields_settings.html', ctx)


@admission_login_required
def super_admin_admission_user_create(request):
    """Deprecated: admission logins are created together with each intake on Admission years."""
    messages.info(
        request,
        'Create an admission intake and its username/password on Admin → Admission years (sidebar).',
    )
    return redirect('core:admin_admission_years')
