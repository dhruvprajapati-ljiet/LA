"""
Core views: Admin, Faculty, Student dashboards and features.
"""
import csv
import calendar
import json
import os
import re
import random
from decimal import Decimal
from collections import Counter, defaultdict, OrderedDict
from datetime import date, datetime, timedelta
from uuid import uuid4
from io import BytesIO, StringIO
import tempfile
from urllib.parse import urlencode

import openpyxl
from django.conf import settings
from django.contrib.auth.hashers import check_password, make_password
from django.contrib.auth.models import User
from django.core.mail import send_mail
from django.http import Http404, HttpResponse, JsonResponse

from django.shortcuts import render, redirect, get_object_or_404
from django.template.loader import render_to_string
from django.urls import reverse
from django.contrib.auth.decorators import login_required
from django.views.decorators.http import require_POST
from django.contrib import messages
from django.core.exceptions import ValidationError
from django.core.validators import validate_email
from django.db import OperationalError, transaction
from django.db.models import Count, F, Max, Q, IntegerField
from django.db.models.functions import Cast
from django.utils import timezone
from django.utils.text import slugify

from core.sqlite_retry import (
    retry_on_sqlite_lock as _retry_on_sqlite_lock,
    student_sif_record_update_or_create_retry,
    student_sif_queryset_delete_retry,
)
import zoneinfo
from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel as openpyxl_from_excel

from .models import (
    AdmissionSifDraft,
    AdmissionYear,
    Department,
    DepartmentExamPhaseRiskThreshold,
    DrEffectiveLoadRule,
    InstituteSemester,
    Batch,
    Subject,
    Faculty,
    FacultyDepartmentMembership,
    InstituteExamPhaseRiskThreshold,
    Student,
    ScheduleSlot, TermPhase, FacultyAttendance, LectureAdjustment, LectureMerge, LectureCancellation, ExtraLecture, ExtraLectureRequest,
    PhaseHoliday,
    AttendanceNotificationLog, AttendanceLockSetting, HODWeekLock,
    ExamPhase, ExamPhaseSubject, StudentMark, FacultyDoubtSession,
    FacultyDoubtRequest, FacultyDoubtRequestStudent,
    FacultyProjectRequest, FacultyProjectRequestStudent,
    FacultyCombineDrCache,
    RiskStudentMentorLog,
    StudentSifRecord,
    SifPageLock,
)
from accounts.models import UserRole

from core.faculty_scope import (
    faculty_has_department_access,
    faculty_ids_equivalent_for_portal,
    faculty_queryset_for_department_listing,
    get_faculty_working_department,
    set_faculty_working_department,
)

from . import exam_admin_analytics
from .sif_d2d_excel_import import (
    PERSONAL_SECTION_KEYS as SIF_PERSONAL_SECTION_KEYS,
    merge_payloads_for_row,
    normalize_enrollment,
    parse_d2d_sheet,
)
from .sif_pdf import (
    build_sif_full_pdf_bytes,
    build_sif_full_web_view_context,
    prewarm_sif_full_pdf_async,
)
from . import sif_mooc_excel_import
from . import sif_less_attendance_excel_import
from . import sif_poor_result_excel_import
from . import sif_misc_semester_excel_import
from . import sif_project_title_excel_import
from . import sif_template
from . import admission_views
from .sif_unlock_password import sif_unlock_password_hash_for_department
from .subject_merge import SubjectMergeError, execute_subject_merge
from .exam_phase_order import exam_phase_name_sort_key, sort_exam_phases
from .schedule_utils import get_effective_slots_for_date
from .student_marks_utils import normalize_student_mark
from .risk_policy import attendance_risk_min_percent, mark_fail_below_threshold


# ---------- Error handlers ----------

def handler404(request, exception):
    return render(request, '404.html', status=404)


def handler500(request):
    return render(request, '500.html', status=500)


# ---------- Helpers ----------

def _roll_sort_key(s):
    """Sort key for students: ascending numeric roll_no (75 before 109). Non-numeric sorts last."""
    r = str(getattr(s, 'roll_no', '') or '').strip()
    return (int(r) if r.isdigit() else 999999, r)


def get_phase_holidays(dept, phase):
    """Return set of holiday dates for this department and phase (T1, T2, T3, T4)."""
    if not dept or not phase:
        return set()
    return set(
        PhaseHoliday.objects.filter(department=dept, phase=phase.upper()).values_list('date', flat=True)
    )


def get_all_holiday_dates(dept):
    """Return set of all holiday dates for this department (all phases). Used to exclude from valid/available dates."""
    if not dept:
        return set()
    return set(
        PhaseHoliday.objects.filter(department=dept).values_list('date', flat=True)
    )


def get_cancelled_lectures_set(dept):
    """Return set of (date, batch_id, time_slot) for cancelled lectures in this department."""
    if not dept:
        return set()
    try:
        return set(
            LectureCancellation.objects.filter(batch__department=dept)
            .values_list('date', 'batch_id', 'time_slot')
        )
    except OperationalError:
        return set()  # Table may not exist if migrations not run yet


def _is_admin_manual_locked_by_hod(dept, target_date):
    """Return True if this date falls in a week locked for the department (HOD or super admin). Departmental admins cannot edit manual attendance that week; HOD and super admin may still edit."""
    if not dept:
        return False
    try:
        week_map = {p: _compile_phase_weeks_date_objects(dept, p) for p in ['T1', 'T2', 'T3', 'T4']}
        for phase, weeks in week_map.items():
            for week_idx, week_dates in enumerate(weeks):
                if target_date in week_dates:
                    if HODWeekLock.objects.filter(department=dept, phase=phase, week_index=week_idx).exists():
                        return True
                    return False
    except Exception:
        pass
    return False


def _is_attendance_locked_for_date(target_date, dept=None):
    """Return True if faculty cannot edit attendance for this date. Uses IST per department. Admin manual attendance never calls this."""
    if not dept:
        return False
    try:
        lock = AttendanceLockSetting.objects.filter(department=dept).first()
    except OperationalError:
        return False  # Table may not exist if migrations not run yet
    if not lock or not lock.enabled:
        return False
    ist = zoneinfo.ZoneInfo('Asia/Kolkata')
    now_ist = timezone.now().astimezone(ist)
    today_ist = now_ist.date()
    if target_date < today_ist:
        return True  # past date always locked
    if target_date > today_ist:
        return False  # future date not locked
    lock_minutes = lock.lock_hour * 60 + lock.lock_minute
    now_minutes = now_ist.hour * 60 + now_ist.minute
    return now_minutes >= lock_minutes


# ----------

def _effective_slots_for_date(dept, date, extra_filters=None):
    """Return list of ScheduleSlot objects effective on this date."""
    from core.schedule_utils import get_effective_slots_for_date
    return get_effective_slots_for_date(dept, date, extra_filters)


def _effective_slots_for_faculty_on_date(faculty, dept, date):
    """Return list of ScheduleSlot objects for this faculty effective on date in ``dept``."""
    if not dept or not faculty:
        return []
    ids = list(faculty_ids_equivalent_for_portal(faculty))
    if not ids:
        return []
    return _effective_slots_for_date(dept, date, extra_filters={'faculty_id__in': ids})


def _effective_day_set_for_dept(dept, date):
    """Return set of weekday names that have schedule effective on this date."""
    from core.schedule_utils import get_effective_day_set
    return get_effective_day_set(dept, date)


def _effective_day_set_for_batch(batch, date):
    """Return set of weekday names for this batch effective on this date."""
    slots = _effective_slots_for_date(batch.department, date, extra_filters={'batch': batch})
    return {s.day for s in slots if s.day}


def get_faculty_subject_for_slot(date, batch, time_slot):
    """Return (faculty, subject) for this date/batch/slot; ExtraLecture > LectureMerge(guest->host mapping) > LectureAdjustment > ScheduleSlot."""
    from datetime import date as date_type
    if not isinstance(date, date_type):
        date = date
    weekday = date.strftime('%A')
    ts = (time_slot or '').strip()
    extra = ExtraLecture.objects.filter(
        date=date, batch=batch, time_slot=time_slot
    ).select_related('faculty', 'subject').first()
    if not extra and ts != (time_slot or ''):
        extra = ExtraLecture.objects.filter(
            date=date, batch=batch, time_slot=ts
        ).select_related('faculty', 'subject').first()
    if extra:
        return extra.faculty, extra.subject
    lm = (
        LectureMerge.objects.filter(date=date, guest_batch=batch, guest_time_slot=ts)
        .select_related('guest_original_subject', 'host_batch')
        .first()
    )
    if not lm and ts:
        lm = (
            LectureMerge.objects.filter(date=date, guest_batch=batch, guest_time_slot=time_slot)
            .select_related('guest_original_subject', 'host_batch')
            .first()
        )
    if lm:
        hf, _hs = get_faculty_subject_for_slot(date, lm.host_batch, lm.host_time_slot)
        if hf:
            return hf, _hs
        return None, None
    adj = LectureAdjustment.objects.filter(
        date=date, batch=batch, time_slot=time_slot
    ).select_related('new_faculty', 'new_subject').first()
    if not adj and ts:
        adj = LectureAdjustment.objects.filter(
            date=date, batch=batch, time_slot=ts
        ).select_related('new_faculty', 'new_subject').first()
    if adj:
        return adj.new_faculty, adj.new_subject
    slot = ScheduleSlot.objects.filter(
        batch=batch, day=weekday, time_slot=time_slot,
        effective_from__lte=date
    ).select_related('faculty', 'subject').order_by('-effective_from').first()
    if not slot and ts:
        slot = ScheduleSlot.objects.filter(
            batch=batch, day=weekday, time_slot=ts,
            effective_from__lte=date
        ).select_related('faculty', 'subject').order_by('-effective_from').first()
    if slot:
        return slot.faculty, slot.subject
    return None, None


def _is_extra_lecture_slot(dept, d, batch, time_slot):
    if not batch or not time_slot:
        return False
    return ExtraLecture.objects.filter(date=d, batch=batch, time_slot=time_slot).exists()


def _linked_extra_group_batch_ids(dept, d, batch, time_slot):
    """
    If this date/batch/slot is an extra lecture that belongs to a multi-batch linked group,
    return sorted batch PKs in that group (same faculty/slot on ExtraLecture rows). Otherwise None.
    """
    if not batch or not time_slot:
        return None
    ts = (time_slot or '').strip()
    ex = ExtraLecture.objects.filter(date=d, batch_id=batch.pk, linked_group_id__isnull=False).order_by('pk')
    chosen = None
    for row in ex:
        if (row.time_slot or '').strip() == ts:
            chosen = row
            break
    if not chosen:
        return None
    slot_raw = chosen.time_slot
    lg = chosen.linked_group_id
    bids = sorted(
        {
            bid
            for bid in ExtraLecture.objects.filter(
                date=d, linked_group_id=lg, time_slot=slot_raw, batch__department=dept
            ).values_list('batch_id', flat=True)
        }
    )
    return bids if len(bids) > 1 else None


def _append_extra_lecture_virtual_slots_for_faculty(
    dept, selected_date, portal_faculty_ids, cancelled_set, existing_pairs, slots_by_batch
):
    """Add virtual extra-lecture slots; multi-batch extras appear once on the lowest batch id card."""
    extras = list(
        ExtraLecture.objects.filter(
            date=selected_date,
            faculty_id__in=portal_faculty_ids,
            batch__department=dept,
        )
        .select_related('batch', 'subject', 'faculty')
        .order_by('pk')
    )
    groups = defaultdict(list)
    for ex in extras:
        tsn = (ex.time_slot or '').strip()
        if (selected_date, ex.batch_id, ex.time_slot) in cancelled_set:
            continue
        if ex.linked_group_id:
            key = ('lg', ex.linked_group_id, tsn)
        else:
            key = ('solo', ex.pk, tsn)
        groups[key].append(ex)
    for _key, members in groups.items():
        members = sorted(members, key=lambda x: (x.batch_id, x.pk))
        tsn = (members[0].time_slot or '').strip()
        ref = members[0]
        batch_ids = sorted({m.batch_id for m in members})
        canon_bid = batch_ids[0]
        canon_batch = next(m.batch for m in members if m.batch_id == canon_bid)
        if any((m.batch, tsn) in existing_pairs for m in members):
            continue
        for m in members:
            existing_pairs.add((m.batch, tsn))
        virtual = type('Slot', (), {
            'batch': canon_batch,
            'time_slot': members[0].time_slot,
            'subject': ref.subject,
            'faculty': ref.faculty,
            'extra_linked_batch_ids': batch_ids,
        })()
        slots_by_batch[canon_batch].append(virtual)


def _slot_reason_dict(attendance_reasons, batch_id, slot_ts, *, admin_flat):
    if admin_flat:
        return attendance_reasons.get((batch_id, slot_ts), {}) or {}
    inner = attendance_reasons.get(batch_id)
    if not inner:
        return {}
    return inner.get(slot_ts, {}) or {}


def _hydrate_attendance_slots_students(
    dept,
    selected_date,
    slots_by_batch,
    attendance_prefill,
    attendance_reasons,
    attendance_updated_at,
    *,
    admin_flat_reasons=False,
):
    """Populate batch_students_sorted, per-slot student rows, and counts (supports multi-batch extra slots)."""
    batch_ids_for_students = set()
    for batch in slots_by_batch:
        batch_ids_for_students.add(batch.id)
    for slots in slots_by_batch.values():
        for slot in slots:
            for bid in getattr(slot, 'extra_linked_batch_ids', None) or []:
                batch_ids_for_students.add(bid)
    id_to_name = dict(
        Batch.objects.filter(department=dept, pk__in=batch_ids_for_students).values_list('id', 'name')
    )
    batch_students_sorted = {}
    for bid in batch_ids_for_students:
        bobj = next((b for b in slots_by_batch.keys() if b.id == bid), None)
        if not bobj:
            bobj = Batch.objects.filter(pk=bid, department=dept).first()
        if not bobj:
            continue
        sorted_students = sorted(bobj.student_set.all(), key=_roll_sort_key)
        batch_students_sorted[bid] = sorted_students
    for batch in slots_by_batch:
        if batch.id in batch_students_sorted:
            batch.students_sorted = batch_students_sorted[batch.id]
    for batch, slots in slots_by_batch.items():
        for slot in slots:
            linked = getattr(slot, 'extra_linked_batch_ids', None) or []
            is_multi = len(linked) > 1
            slot.is_multi_batch_extra = is_multi
            if is_multi:
                combined = []
                pre_abs_pks = set()
                for bid in linked:
                    sts = batch_students_sorted.get(bid, [])
                    pre_abs_rolls = set(attendance_prefill.get(bid, {}).get(slot.time_slot, []))
                    rdict = _slot_reason_dict(attendance_reasons, bid, slot.time_slot, admin_flat=admin_flat_reasons)
                    for s in sts:
                        rk = str(s.roll_no)
                        reason = rdict.get(rk, 'general')
                        combined.append((s, id_to_name.get(bid, ''), reason))
                        if rk in pre_abs_rolls:
                            pre_abs_pks.add(s.pk)
                combined.sort(key=lambda t: (t[1], _roll_sort_key(t[0])))
                slot.students_with_reasons = combined
                slot.prefill_absent_pks = pre_abs_pks
                slot.prefill_absent_set = set()
                slot.prefill_reasons = {}
            else:
                sorted_students = batch_students_sorted.get(batch.id, [])
                rdict = _slot_reason_dict(attendance_reasons, batch.id, slot.time_slot, admin_flat=admin_flat_reasons)
                slot.prefill_absent_set = set(attendance_prefill.get(batch.id, {}).get(slot.time_slot, []))
                slot.prefill_reasons = rdict
                slot.students_with_reasons = [(s, '', rdict.get(str(s.roll_no), 'general')) for s in sorted_students]
                slot.prefill_absent_pks = set()
            if is_multi and linked:
                dts = [attendance_updated_at.get((bid, slot.time_slot)) for bid in linked]
                dts = [x for x in dts if x]
                slot.last_updated = max(dts) if dts else None
            else:
                slot.last_updated = attendance_updated_at.get((batch.id, slot.time_slot))
            if selected_date:
                fac, subj = get_faculty_subject_for_slot(selected_date, batch, slot.time_slot)
                slot.display_subject_name = subj.name if subj else (slot.subject.name if slot.subject else 'N/A')
                slot.display_faculty_name = fac.short_name if fac else (slot.faculty.short_name if slot.faculty else '—')
            if is_multi:
                slot.total_students = len(slot.students_with_reasons)
                slot.absent_count = len(slot.prefill_absent_pks)
                slot.present_count = max(0, slot.total_students - slot.absent_count)
                slot.extra_batches_summary = ' + '.join(id_to_name.get(bid, '') for bid in linked if id_to_name.get(bid))
            else:
                slot.total_students = len(batch_students_sorted.get(batch.id, []))
                slot.absent_count = len(slot.prefill_absent_set)
                slot.present_count = max(0, slot.total_students - slot.absent_count)
                slot.extra_batches_summary = ''
    return batch_students_sorted


def _persist_faculty_attendance_one(faculty, selected_date, batch, lecture_slot, absent_roll_numbers, absent_reasons):
    FacultyAttendance.objects.update_or_create(
        faculty=faculty,
        date=selected_date,
        batch=batch,
        lecture_slot=lecture_slot,
        defaults={
            'absent_roll_numbers': absent_roll_numbers,
            'absent_reasons': json.dumps(absent_reasons) if absent_reasons else '',
        },
    )


def _dr_lecture_type_for_slot(dept, d, batch, time_slot, *, is_extra=None):
    """Internal TL / PTL / ETL code for rule matching; DR column text may override via DrEffectiveLoadRule.name_of_lecture."""
    ts = (time_slot or '').strip()
    if not ts:
        return DrEffectiveLoadRule.LECTURE_TL
    if is_extra is None:
        is_extra = _is_extra_lecture_slot(dept, d, batch, ts)
    if is_extra:
        return DrEffectiveLoadRule.LECTURE_ETL
    adj = LectureAdjustment.objects.filter(date=d, batch=batch, time_slot=ts).first()
    return DrEffectiveLoadRule.LECTURE_PTL if adj else DrEffectiveLoadRule.LECTURE_TL


def _dr_extra_lecture_present_tier_effective_and_display(present_count):
    """
    Extra lecture (ETL slot): DR effective load and lecture-type label from present headcount.
    ≤23 → ELAB / 0.5; 24–48 → ETL / 0.75; >48 → ELEC / 1.0.
    """
    try:
        p = int(present_count)
    except (TypeError, ValueError):
        p = 0
    if p <= 23:
        return 0.5, 'ELAB'
    if p <= 48:
        return 0.75, 'ETL'
    return 1.0, 'ELEC'


def _dr_slot_effective_load_legacy(is_extra_lecture, attendance_filled, present_count):
    """DR fallback when no per-semester rules: 0 if not marked; else 0.75 for regular (TL/PTL). Extra tiers live in _dr_extra_lecture_present_tier_effective_and_display."""
    if not attendance_filled:
        return 0
    try:
        int(present_count)
    except (TypeError, ValueError):
        pass
    return 0.75


def _dr_effective_load_merged(attendance_filled, present_count):
    """DR effective load for merged-lecture (guest batch) rows: present ≤ 19 → 0, present > 19 → 0.75."""
    if not attendance_filled:
        return 0.0
    try:
        p = int(present_count)
    except (TypeError, ValueError):
        p = 0
    return 0.75 if p > 19 else 0.0


def _dr_match_effective_load_rule(institute_semester, base_lecture_type, batch_total):
    """Rule where batch enrolled count lies in [min, max] inclusive (max blank = no upper cap)."""
    if not institute_semester:
        return None
    if not DrEffectiveLoadRule.objects.filter(institute_semester=institute_semester).exists():
        return None
    qs = DrEffectiveLoadRule.objects.filter(
        institute_semester=institute_semester,
        lecture_type=base_lecture_type,
        batch_strength_min__lte=batch_total,
    ).filter(Q(batch_strength_max__isnull=True) | Q(batch_strength_max__gte=batch_total))
    return qs.order_by('-batch_strength_min', 'pk').first()


def _dr_effective_load_and_lecture_type_display(
    institute_semester,
    base_lecture_type,
    batch_total,
    attendance_filled,
    is_extra_lecture,
    present_count,
):
    """Returns (effective_load, text_for_daily_report_lecture_type_column). Uses batch total (enrolled) for rule bands."""
    semester_has_rules = bool(
        institute_semester
        and DrEffectiveLoadRule.objects.filter(institute_semester=institute_semester).exists()
    )
    rule = (
        _dr_match_effective_load_rule(institute_semester, base_lecture_type, batch_total)
        if semester_has_rules
        else None
    )

    if semester_has_rules and rule is not None:
        raw_name = (rule.name_of_lecture or '').strip()
        display = raw_name if raw_name else base_lecture_type
    else:
        display = base_lecture_type

    if not attendance_filled:
        return 0.0, display

    # Business rule: when attendance is saved but nobody is present,
    # treat it as Mass Bunk and do not count lecture effective load.
    try:
        p0 = int(present_count)
    except (TypeError, ValueError):
        return 0.0, display
    if p0 <= 0:
        return 0.0, display

    # Extra lectures: present-count bands override per-semester ETL rules for both load and type column.
    if is_extra_lecture:
        eff_x, disp_x = _dr_extra_lecture_present_tier_effective_and_display(p0)
        return float(eff_x), disp_x

    if semester_has_rules and rule is not None:
        return float(rule.effective_load), display

    return float(_dr_slot_effective_load_legacy(False, True, present_count)), display


def _add_batch_schedule_pairs_for_attendance(dept, batch, dates_iter, target_set, cancelled_set=None):
    """Add (date, time_slot) to target_set for held/percent: timetable rows + extra lectures if dept flag on."""
    if cancelled_set is None:
        cancelled_set = get_cancelled_lectures_set(dept)
    include_extra = bool(getattr(dept, 'include_extra_lectures_in_attendance', False))
    for d in dates_iter:
        weekday = d.strftime('%A')
        slots = [s for s in _effective_slots_for_date(dept, d, extra_filters={'batch': batch}) if s.day == weekday]
        for slot in set(s.time_slot for s in slots if s.time_slot):
            if (d, batch.id, slot) not in cancelled_set:
                target_set.add((d, slot))
        if include_extra:
            for ts in ExtraLecture.objects.filter(date=d, batch=batch).values_list('time_slot', flat=True):
                if ts and (d, batch.id, ts) not in cancelled_set:
                    target_set.add((d, ts))


# ----------

def get_admin_department(request, *, super_admin_session_only=False):
    """Department for admin/HOD: departmental admin or HOD has fixed dept; super admin uses session or first.

    If super_admin_session_only is True, multi-department users (is_super_admin) must have
    admin_department_id in session—we do not fall back to the first department (avoids
    editing the wrong dept on e.g. attendance lock).
    """
    from core.semester_scope import departments_for_institute_semester, get_active_institute_semester

    try:
        if request.user.is_authenticated and hasattr(request.user, 'role_profile'):
            rp = request.user.role_profile
            if rp.role in ('admin', 'hod') and rp.department_id:
                return rp.department
    except Exception:
        pass
    dept_id = request.session.get('admin_department_id')
    if dept_id:
        qs = Department.objects.filter(pk=dept_id)
        if is_super_admin(request):
            sem = get_active_institute_semester(request)
            if sem:
                qs = qs.filter(institute_semester=sem)
        return qs.first()
    if super_admin_session_only and is_super_admin(request):
        return None
    if is_super_admin(request):
        sem = get_active_institute_semester(request)
        return departments_for_institute_semester(sem).first()
    return Department.objects.first()


def get_department_if_in_active_institute_semester(request, pk):
    """Resolve a department id only if it belongs to the active institute semester (super-admin pickers)."""
    from core.semester_scope import departments_for_institute_semester, get_active_institute_semester

    try:
        did = int(pk)
    except (TypeError, ValueError):
        return None
    return departments_for_institute_semester(get_active_institute_semester(request)).filter(pk=did).first()


def is_super_admin(request):
    """True if current user is admin with no department (can create depts, admins, and HODs)."""
    if not user_can_admin(request):
        return False
    if request.user.is_superuser or request.user.is_staff:
        return True
    try:
        rp = request.user.role_profile
        return rp.role == 'admin' and not rp.department_id
    except (UserRole.DoesNotExist, AttributeError):
        return True


def can_merge_subjects(request):
    """Institute super admin only (excludes departmental admins and HOD). Used for dangerous subject merge UI."""
    if not user_can_admin(request):
        return False
    if getattr(request.user, 'is_superuser', False):
        return True
    try:
        rp = request.user.role_profile
        return rp.role == 'admin' and not rp.department_id
    except (UserRole.DoesNotExist, AttributeError):
        return False


def get_faculty_user(request):
    """Current user's Faculty or None."""
    if not request.user.is_authenticated:
        return None
    return getattr(request.user, 'faculty_profile', None)


def get_student_user(request):
    """Current user's Student or None."""
    if not request.user.is_authenticated:
        return None
    return getattr(request.user, 'student_profile', None)


def user_can_admin(request):
    """True if user can access admin features (admin, HOD, or superuser/staff)."""
    try:
        role = request.user.role_profile.role
        return role in ('admin', 'hod') or request.user.is_superuser or request.user.is_staff
    except (UserRole.DoesNotExist, AttributeError):
        return request.user.is_superuser or request.user.is_staff


def is_hod(request):
    """True if current user is HOD (can manage week locks for their department)."""
    try:
        return request.user.role_profile.role == 'hod'
    except (UserRole.DoesNotExist, AttributeError):
        return False


def user_can_faculty(request):
    try:
        return request.user.role_profile.role == 'faculty'
    except (UserRole.DoesNotExist, AttributeError):
        return False


def user_can_manage_faculty_portal_settings(request):
    """
    Who may edit Faculty portal Management (master + optional menu toggles per department).

    Includes HOD / super admin (admin UI), and faculty accounts that are also Django
    staff/superuser or departmental admin — so privileged users keep the same controls
    while using the faculty portal sidebar.
    """
    if not request.user.is_authenticated:
        return False
    if not user_can_admin(request):
        return False
    if is_hod(request) or is_super_admin(request):
        return True
    if user_can_faculty(request) and (request.user.is_superuser or request.user.is_staff):
        return True
    try:
        rp = request.user.role_profile
        if rp.role == 'admin' and rp.department_id and user_can_faculty(request):
            return True
    except (UserRole.DoesNotExist, AttributeError):
        pass
    return False


def user_can_student(request):
    try:
        return request.user.role_profile.role == 'student'
    except (UserRole.DoesNotExist, AttributeError):
        return False


def user_can_exam_admin(request):
    try:
        return request.user.role_profile.role == 'exam_admin'
    except (UserRole.DoesNotExist, AttributeError):
        return False


def faculty_portal_feature_allowed(request, url_name):
    """Per-department toggles for optional faculty menu items (HOD / super admin). Default allow."""
    from core.faculty_scope import get_faculty_exam_context_department

    if not request.user.is_authenticated:
        return False
    faculty = get_faculty_user(request)
    if not faculty:
        return True
    _exam_urls = frozenset(
        {
            'faculty_supervision_duties',
            'faculty_exam_history_duties',
            'faculty_supervision_duty_complete',
            'faculty_paper_checking_completion_request',
            'faculty_paper_setting_completion_request',
            'faculty_exam_credits_analytics',
            'faculty_exam_history_credits_analytics',
        }
    )
    if url_name in _exam_urls:
        d = get_faculty_exam_context_department(request)
    else:
        d = get_faculty_working_department(request)
    if not d:
        if url_name in _exam_urls:
            return False
        if url_name in {'faculty_project_solving', 'faculty_project_students_data'}:
            return False
        return True
    mapping = {
        'faculty_attendance_entry': d.faculty_show_mark_attendance,
        'faculty_attendance_save': d.faculty_show_mark_attendance,
        'faculty_extra_lecture_requests': d.faculty_show_mark_attendance
        and getattr(d, 'faculty_show_extra_lecture_requests', True),
        'faculty_mentorship': d.faculty_show_mentorship,
        'faculty_doubt_solving': d.faculty_show_doubt_solving,
        'faculty_doubt_students_data': d.faculty_show_doubt_solving,
        'faculty_project_solving': d.faculty_show_project_solving,
        'faculty_project_students_data': d.faculty_show_project_solving,
        'faculty_dr_load': d.faculty_show_dr_weekly_load,
        'faculty_mark_analytics': d.faculty_show_mark_analytics,
        'faculty_mark_analytics_risk_excel': d.faculty_show_mark_analytics,
        'faculty_mark_analytics_risk_all_excel': d.faculty_show_mark_analytics,
        'faculty_mark_analytics_report_excel': d.faculty_show_mark_analytics,
        'faculty_marks_report': d.faculty_show_marks_report,
        'faculty_student_marksheet': d.faculty_show_student_marksheet,
        'faculty_supervision_duties': d.faculty_show_exam_duties,
        'faculty_exam_history_duties': d.faculty_show_exam_duties,
        'faculty_supervision_duty_complete': d.faculty_show_exam_duties,
        'faculty_paper_checking_completion_request': d.faculty_show_exam_duties,
        'faculty_paper_setting_completion_request': d.faculty_show_exam_duties,
        'faculty_exam_credits_analytics': d.faculty_show_exam_credits_analytics,
        'faculty_exam_history_credits_analytics': d.faculty_show_exam_credits_analytics,
        'faculty_student_analytics': d.faculty_show_student_analytics,
        'faculty_risk_student_info': d.faculty_show_risk_student_info,
        'faculty_risk_student_info_excel': d.faculty_show_risk_student_info,
        'faculty_risk_student_info_save': d.faculty_show_risk_student_info,
    }
    return mapping.get(url_name, True)


def _faculty_portal_guard_redirect(request, url_name):
    """If optional faculty feature is off, redirect to dashboard with message."""
    if not faculty_portal_feature_allowed(request, url_name):
        messages.error(
            request,
            'This section is turned off for your department. Contact your HOD if you need access.',
        )
        return redirect('core:faculty_dashboard')
    return None


def admin_risk_student_features_allowed(request) -> bool:
    """Per-department toggle for Risk student info + compiled Risk students Excel (admin sidebar)."""
    dept = get_admin_department(request)
    if not dept:
        return True
    return getattr(dept, 'faculty_show_risk_student_info', True)


def _admin_risk_student_features_guard_redirect(request):
    if admin_risk_student_features_allowed(request):
        return None
    messages.error(
        request,
        'Risk student tools are turned off for this department. A super admin or HOD can enable them under Management → Faculty portal.',
    )
    return redirect('core:admin_dashboard')


# ---------- Home & Dashboards ----------

def portal_root(request):
    """Redirect /portal/ to main app (role redirect or login)."""
    return redirect('accounts:role_redirect')


def home(request):
    if request.user.is_authenticated:
        return redirect('accounts:role_redirect')
    return redirect('accounts:login')


@login_required
def admin_dashboard(request):
    if not user_can_admin(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    super_admin = is_super_admin(request)
    from core.semester_scope import departments_for_admin_request

    from core.semester_scope import get_active_institute_semester
    from core.semester_scope import is_full_institute_super_admin, is_semester_super_admin

    active_sem = get_active_institute_semester(request) if super_admin else None
    admission_years_dashboard = []
    if super_admin:
        admission_years_dashboard = list(
            AdmissionYear.objects.order_by('-is_active', '-sort_order', 'name')
        )

    ctx = {
        'department': dept,
        'departments': list(departments_for_admin_request(request)) if super_admin else ([dept] if dept else []),
        'batch_count': Batch.objects.filter(department=dept).count() if dept else 0,
        'faculty_count': Faculty.objects.filter(department=dept).count() if dept else 0,
        'student_count': Student.objects.filter(department=dept).count() if dept else 0,
        'is_super_admin': super_admin,
        'is_full_institute_super_admin': is_full_institute_super_admin(request),
        'is_semester_super_admin': is_semester_super_admin(request),
        'active_institute_semester': active_sem,
        'admission_years_dashboard': admission_years_dashboard,
    }
    return render(request, 'core/admin/dashboard.html', ctx)


@login_required
def admin_admission_years(request):
    """List and create standalone admission intakes + portal logins (no academic semester link)."""
    if not user_can_admin(request) or not is_super_admin(request):
        messages.error(request, 'Access denied.')
        return redirect('core:admin_dashboard')

    if request.method == 'POST':
        name = (request.POST.get('name') or '').strip()
        portal_username = (request.POST.get('portal_username') or '').strip()
        portal_password = (request.POST.get('portal_password') or '').strip()
        is_act = request.POST.get('is_active') == 'on'
        if not name:
            messages.error(request, 'Intake name is required (e.g. Admission 2026 Regular).')
            return redirect('core:admin_admission_years')
        if not portal_username or not portal_password:
            messages.error(
                request,
                'Portal username and password are required — each intake gets its own admission portal login.',
            )
            return redirect('core:admin_admission_years')
        if User.objects.filter(username=portal_username).exists():
            messages.error(request, 'That username is already taken. Choose a different login name.')
            return redirect('core:admin_admission_years')
        try:
            with transaction.atomic():
                ay = AdmissionYear.objects.create(
                    name=name,
                    is_active=is_act,
                    sort_order=0,
                )
                user = User.objects.create_user(username=portal_username, password=portal_password)
                UserRole.objects.create(
                    user=user,
                    role='admission',
                    department_id=None,
                    admission_year=ay,
                    managed_institute_semester_id=None,
                    admission_can_manage_users=True,
                )
        except Exception as exc:
            messages.error(request, f'Could not create intake or login: {exc}')
            return redirect('core:admin_admission_years')
        messages.success(
            request,
            f'Admission intake “{name}” created. Portal login username: {portal_username}',
        )
        return redirect('core:admin_admission_years')

    year_list = list(AdmissionYear.objects.order_by('-is_active', '-sort_order', 'name'))
    year_pks = [y.pk for y in year_list]
    portal_by_year = {}
    for ur in (
        UserRole.objects.filter(role='admission', admission_year_id__in=year_pks)
        .select_related('user')
        .order_by('-admission_can_manage_users', 'pk')
    ):
        portal_by_year.setdefault(ur.admission_year_id, ur.user.username)
    admission_rows = [{'intake': y, 'portal_username': portal_by_year.get(y.pk)} for y in year_list]

    return render(
        request,
        'core/admin/admission_years.html',
        {
            'admission_rows': admission_rows,
        },
    )


@login_required
def attendance_lock_setting(request):
    """Admin: set lock time after which faculty in this department cannot edit attendance. Uses IST."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if request.method == 'POST' and request.POST.get('set_lock_department'):
        if not is_super_admin(request):
            return redirect('core:attendance_lock_setting')
        did = request.POST.get('department_id')
        if did:
            request.session['admin_department_id'] = did
            messages.success(request, 'Department selected. Settings below apply only to that department.')
        else:
            messages.error(request, 'Choose a department.')
        return redirect('core:attendance_lock_setting')
    dept = get_admin_department(request, super_admin_session_only=True)
    if not dept:
        if is_super_admin(request):
            minute_options = list(range(0, 60, 5))
            from core.semester_scope import departments_for_admin_request

            return render(request, 'core/admin/attendance_lock_setting.html', {
                'department': None,
                'lock_setting': None,
                'minute_options': minute_options,
                'is_super_admin': True,
                'all_departments': departments_for_admin_request(request).order_by('name'),
            })
        messages.error(request, 'No department in context. Open the Dashboard and select a department first.')
        return redirect('core:admin_dashboard')
    try:
        lock_setting, _ = AttendanceLockSetting.objects.get_or_create(
            department=dept,
            defaults={'lock_hour': 17, 'lock_minute': 0, 'enabled': False},
        )
    except OperationalError:
        messages.error(request, 'Run migrations first: python manage.py migrate')
        return redirect('core:admin_dashboard')
    if request.method == 'POST':
        lock_setting.enabled = request.POST.get('enabled') == 'on'
        try:
            lock_setting.lock_hour = int(request.POST.get('lock_hour', 17))
            lock_setting.lock_minute = int(request.POST.get('lock_minute', 0))
        except (TypeError, ValueError):
            pass
        lock_setting.lock_hour = max(0, min(23, lock_setting.lock_hour))
        lock_setting.lock_minute = max(0, min(59, lock_setting.lock_minute))
        lock_setting.save()
        messages.success(request, 'Lock time saved.')
        return redirect('core:attendance_lock_setting')
    minute_options = list(range(0, 60, 5))  # 0, 5, 10, ..., 55
    from core.semester_scope import departments_for_admin_request

    ctx = {
        'lock_setting': lock_setting,
        'minute_options': minute_options,
        'department': dept,
        'is_super_admin': is_super_admin(request),
        'all_departments': departments_for_admin_request(request).order_by('name') if is_super_admin(request) else [],
    }
    return render(request, 'core/admin/attendance_lock_setting.html', ctx)


def _dates_for_lecture_cancellation(dept):
    """Dates for lecture cancellation dropdown. Uses term phases if set; otherwise a reasonable range."""
    dates = _dates_for_department(dept)
    if dates:
        return dates
    # Fallback when no term phases: wide range (past 6 months + next 18 months), weekdays with schedule
    day_set = _effective_day_set_for_dept(dept, datetime.now().date())
    day_set = {d.lower() for d in day_set if d}
    if not day_set:
        return []
    today = datetime.now().date()
    out = []
    for offset in range(-180, 550):
        d = today + timedelta(days=offset)
        if d.strftime('%A').lower() in day_set:
            out.append(d)
    return sorted(out)


@login_required
def lecture_cancellation(request):
    """Admin: select date, list all lectures for that date, allow delete (cancel) each lecture."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first from Dashboard.')
        return redirect('core:admin_dashboard')

    available_dates = _dates_for_lecture_cancellation(dept)
    date_str = request.GET.get('date')
    selected_date = None
    lectures = []

    if date_str:
        try:
            selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
            if selected_date not in available_dates:
                available_dates = sorted(set(available_dates) | {selected_date})
        except Exception:
            pass

    if selected_date:
        cancelled_set = get_cancelled_lectures_set(dept)
        weekday = selected_date.strftime('%A')
        effective_slots = [s for s in _effective_slots_for_date(dept, selected_date) if s.day == weekday]
        seen = set()
        for slot in sorted(effective_slots, key=lambda s: (s.batch.name if s.batch else '', s.time_slot or '')):
            if (selected_date, slot.batch_id, slot.time_slot) in cancelled_set:
                continue
            seen.add((slot.batch_id, slot.time_slot))
            fac, subj = get_faculty_subject_for_slot(selected_date, slot.batch, slot.time_slot)
            lectures.append({
                'slot': slot,
                'faculty': fac or slot.faculty,
                'subject': subj or slot.subject,
                'batch': slot.batch,
            })
        for ex in ExtraLecture.objects.filter(date=selected_date, batch__department=dept).select_related('batch', 'faculty', 'subject'):
            if (ex.batch_id, ex.time_slot) in seen or (selected_date, ex.batch_id, ex.time_slot) in cancelled_set:
                continue
            seen.add((ex.batch_id, ex.time_slot))
            virtual_slot = type('Slot', (), {'batch': ex.batch, 'time_slot': ex.time_slot})()
            lectures.append({
                'slot': virtual_slot,
                'faculty': ex.faculty,
                'subject': ex.subject,
                'batch': ex.batch,
            })
        lectures.sort(key=lambda lec: (lec['batch'].name if lec.get('batch') else '', lec['slot'].time_slot or ''))

    cancellation_history = list(
        LectureCancellation.objects.filter(batch__department=dept)
        .select_related('batch')
        .order_by('-date', 'batch', 'time_slot')[:100]
    )

    ctx = {
        'department': dept,
        'available_dates': available_dates,
        'selected_date': selected_date,
        'lectures': lectures,
        'cancellation_history': cancellation_history,
    }
    return render(request, 'core/admin/lecture_cancellation.html', ctx)


@login_required
def lecture_cancellation_delete(request):
    """Cancel a lecture: create LectureCancellation, delete FacultyAttendance. Removes from all counts."""
    if not request.method == 'POST' or not user_can_admin(request):
        return redirect('core:lecture_cancellation')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:admin_dashboard')
    date_str = request.POST.get('date')
    batch_id = request.POST.get('batch_id')
    time_slot = request.POST.get('time_slot', '').strip()
    if not date_str or not batch_id or not time_slot:
        messages.error(request, 'Missing data.')
        return redirect('core:lecture_cancellation')
    try:
        selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
    except Exception:
        messages.error(request, 'Invalid date.')
        return redirect('core:lecture_cancellation')
    batch = Batch.objects.filter(pk=batch_id, department=dept).first()
    if not batch:
        messages.error(request, 'Invalid batch.')
        return redirect('core:lecture_cancellation')

    try:
        LectureCancellation.objects.get_or_create(date=selected_date, batch=batch, time_slot=time_slot)
        FacultyAttendance.objects.filter(date=selected_date, batch=batch, lecture_slot=time_slot).delete()
        ExtraLecture.objects.filter(date=selected_date, batch=batch, time_slot=time_slot).delete()
    except OperationalError:
        messages.error(request, 'Run migrations first: python manage.py migrate')
        return redirect('core:lecture_cancellation')
    messages.success(request, f'Lecture cancelled: {batch.name} {time_slot}. Removed from all records and counts.')
    url = reverse('core:lecture_cancellation') + f'?date={date_str}'
    return redirect(url)


# Shown for extra-lecture flows even when no timetable row uses this slot yet (faculty request + admin Add Extra Lecture).
_EXTRA_LECTURE_SLOT_OPTIONS_ALWAYS = frozenset(
    {
        '14:45-15:45',
    }
)


def _time_slots_for_department(dept):
    """Distinct time_slot values from ScheduleSlot for this department, plus configured extras."""
    if not dept:
        return []
    from_db = {
        str(x).strip()
        for x in ScheduleSlot.objects.filter(department=dept).values_list('time_slot', flat=True).distinct()
        if str(x or '').strip()
    }
    merged = from_db | {s.strip() for s in _EXTRA_LECTURE_SLOT_OPTIONS_ALWAYS if str(s or '').strip()}
    return sorted(merged)


@login_required
def extra_lecture(request):
    """Admin: Add extra lecture — select batch, date, time slot, subject, faculty, room."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first from Dashboard.')
        return redirect('core:admin_dashboard')

    batches = list(Batch.objects.filter(department=dept).order_by('name'))
    subjects = list(Subject.objects.filter(department=dept).order_by('name'))
    faculties = list(faculty_queryset_for_department_listing(dept))
    time_slots = _time_slots_for_department(dept)
    if not time_slots:
        time_slots = ['Lec 1', 'Lec 2', 'Lec 3', 'Lec 4', 'Lec 5', 'Lec 6', 'Lec 7', 'Lec 8']

    if request.method == 'POST':
        date_str = request.POST.get('date', '').strip()
        batch_id = request.POST.get('batch_id', '').strip()
        time_slot = request.POST.get('time_slot', '').strip()
        subject_id = request.POST.get('subject_id', '').strip()
        faculty_id = request.POST.get('faculty_id', '').strip()
        room_number = request.POST.get('room_number', '').strip()
        if not all([date_str, batch_id, time_slot, subject_id, faculty_id]):
            messages.error(request, 'Please fill Batch, Date, Time Slot, Subject, and Faculty.')
            return redirect('core:extra_lecture')
        try:
            selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
        except Exception:
            messages.error(request, 'Invalid date.')
            return redirect('core:extra_lecture')
        batch = Batch.objects.filter(pk=batch_id, department=dept).first()
        subject = Subject.objects.filter(pk=subject_id, department=dept).first()
        faculty = Faculty.objects.filter(pk=faculty_id).first()
        if not faculty or not faculty_has_department_access(faculty, dept):
            faculty = None
        if not batch or not subject or not faculty:
            messages.error(request, 'Invalid batch, subject, or faculty.')
            return redirect('core:extra_lecture')
        obj, created = ExtraLecture.objects.update_or_create(
            date=selected_date, batch=batch, time_slot=time_slot,
            defaults={'subject': subject, 'faculty': faculty, 'room_number': room_number}
        )
        if created:
            messages.success(request, f'Extra lecture added: {batch.name} {time_slot} — {subject.name} ({faculty.short_name})')
        else:
            messages.success(request, f'Extra lecture updated: {batch.name} {time_slot}')
        return redirect('core:extra_lecture')

    extra_list = list(
        ExtraLecture.objects.filter(batch__department=dept)
        .select_related('batch', 'subject', 'faculty')
        .order_by('-date', 'batch', 'time_slot')[:100]
    )

    ctx = {
        'department': dept,
        'batches': batches,
        'subjects': subjects,
        'faculties': faculties,
        'time_slots': time_slots,
        'extra_list': extra_list,
    }
    return render(request, 'core/admin/extra_lecture.html', ctx)


@login_required
def extra_lecture_delete(request):
    """Delete an extra lecture."""
    if request.method != 'POST' or not user_can_admin(request):
        return redirect('core:extra_lecture')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:admin_dashboard')
    pk = request.POST.get('id')
    obj = ExtraLecture.objects.filter(pk=pk, batch__department=dept).first()
    if obj:
        batch_name, time_slot = obj.batch.name, obj.time_slot
        d, bid = obj.date, obj.batch_id
        obj.delete()
        FacultyAttendance.objects.filter(date=d, batch_id=bid, lecture_slot=time_slot).delete()
        messages.success(request, f'Extra lecture removed: {batch_name} {time_slot}')
    return redirect('core:extra_lecture')


# ---------- Admin: Result / Exam Phases ----------

@login_required
def exam_phases_list(request):
    """Admin: List exam phases, add new phase."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first from Dashboard.')
        return redirect('core:admin_dashboard')

    if request.method == 'POST' and request.POST.get('action') == 'add_phase':
        name = (request.POST.get('name', '') or '').strip().upper()
        if name:
            obj, created = ExamPhase.objects.get_or_create(department=dept, name=name)
            if created:
                messages.success(request, f'Exam phase "{name}" created.')
            else:
                messages.info(request, f'Exam phase "{name}" already exists.')
        else:
            messages.error(request, 'Enter a phase name.')
        return redirect('core:exam_phases_list')

    if request.method == 'POST' and request.POST.get('action') == 'delete_phase':
        pk = request.POST.get('phase_id')
        obj = ExamPhase.objects.filter(pk=pk, department=dept).first()
        if obj:
            obj.delete()
            messages.success(request, f'Exam phase "{obj.name}" deleted.')
        return redirect('core:exam_phases_list')

    phases = sort_exam_phases(ExamPhase.objects.filter(department=dept))
    ctx = {'department': dept, 'phases': phases}
    return render(request, 'core/admin/exam_phases_list.html', ctx)


@login_required
def admin_performance_students(request):
    """Hub: links to result, marks, and attendance-performance tools (HOD / departmental admin / super admin)."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    return render(
        request,
        'core/admin/performance_students.html',
        {
            'department': dept,
            'is_super_admin': is_super_admin(request),
            'show_compiled_marksheets': _user_can_compiled_marksheet_excel(request),
        },
    )


def _student_data_export_rows_for_request(request):
    """Rows for student-data export scoped to HOD / super admin / semester super admin."""
    from core.semester_scope import departments_for_admin_request

    if not _user_can_compiled_marksheet_excel(request):
        return []

    if is_hod(request):
        dept = get_admin_department(request)
        if not dept:
            return []
        depts = [dept]
    else:
        depts = list(departments_for_admin_request(request).order_by('name'))
        if not depts:
            return []

    students = list(
        Student.objects.filter(department__in=depts)
        .select_related('batch', 'mentor', 'department')
    )
    students.sort(
        key=lambda s: (
            (s.department.name if s.department else ''),
            (s.branch or ''),
            (s.batch.name if s.batch else ''),
            _roll_sort_key(s),
        )
    )
    rows = []
    for s in students:
        rows.append(
            {
                'roll_no': (s.roll_no or '').strip(),
                'name': (s.name or '').strip(),
                'enrollment_no': (s.enrollment_no or '').strip(),
                'branch': (s.branch or '').strip(),
                'batch': (s.batch.name if s.batch else '').strip(),
                'mentor': ((s.mentor.short_name if s.mentor else '') or '').strip(),
                'student_phone': (s.student_phone_number or '').strip(),
                'parents_contact': (s.parents_contact_number or '').strip(),
            }
        )
    return rows


def _write_student_data_excel_sheet(ws, rows):
    headers = [
        'Roll No',
        'Name',
        'Enrollment No',
        'Branch',
        'Batch',
        'Mentor',
        'Student Phone',
        'Parents Contact',
    ]
    thin = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    hdr_fill = PatternFill(start_color='0F172A', end_color='0F172A', fill_type='solid')
    hdr_font = Font(bold=True, color='FFFFFF')
    for col_idx, title in enumerate(headers, start=1):
        c = ws.cell(1, col_idx, title)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.border = thin

    for row_idx, row in enumerate(rows, start=2):
        values = [
            row.get('roll_no', ''),
            row.get('name', ''),
            _student_data_numeric_like(row.get('enrollment_no', '')),
            row.get('branch', ''),
            row.get('batch', ''),
            row.get('mentor', ''),
            _student_data_numeric_like(row.get('student_phone', '')),
            _student_data_numeric_like(row.get('parents_contact', '')),
        ]
        for col_idx, value in enumerate(values, start=1):
            c = ws.cell(row_idx, col_idx, value)
            c.border = thin

    widths = [14, 30, 20, 14, 18, 14, 16, 18]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.freeze_panes = 'A2'


def _student_data_export_sheet_title(base: str) -> str:
    safe = re.sub(r'[\[\]\*:/\\?]+', '_', (base or '').strip())
    safe = safe[:31].strip()
    return safe or 'Sheet'


def _student_data_numeric_like(value: str):
    """Return int for digit-only values (for CSV/Excel numeric cells), else original trimmed text."""
    s = (value or '').strip()
    if not s:
        return ''
    digits = re.sub(r'\D+', '', s)
    if digits and digits == s:
        try:
            return int(digits)
        except Exception:
            return s
    return s


@login_required
def admin_export_student_data(request):
    """Export hub (CSV + Excel) for HOD / super admin / semester super admin."""
    if not user_can_admin(request) or not _user_can_compiled_marksheet_excel(request):
        messages.error(request, 'Access denied.')
        return redirect('core:admin_dashboard')
    rows = _student_data_export_rows_for_request(request)
    branches = sorted(
        {
            re.sub(r'\s+', ' ', (r.get('branch') or '').strip()).upper()
            for r in rows
            if (r.get('branch') or '').strip()
        }
    )
    return render(
        request,
        'core/admin/export_student_data.html',
        {
            'branch_filters': branches,
        },
    )


@login_required
def admin_export_student_data_csv(request):
    """Download scoped student data CSV."""
    if not user_can_admin(request) or not _user_can_compiled_marksheet_excel(request):
        return redirect('core:admin_dashboard')
    rows = _student_data_export_rows_for_request(request)
    branch_filter = re.sub(r'\s+', ' ', (request.GET.get('branch') or '').strip()).upper()
    if branch_filter:
        rows = [r for r in rows if re.sub(r'\s+', ' ', (r.get('branch') or '').strip()).upper() == branch_filter]
    if not rows:
        messages.error(request, 'No students found for your current scope.')
        return redirect('core:admin_export_student_data')

    resp = HttpResponse(content_type='text/csv; charset=utf-8')
    filename = 'student_data_export.csv'
    if branch_filter:
        bf = re.sub(r'[^\w\-.]+', '_', branch_filter).strip('_') or 'branch'
        filename = f'student_data_export_{bf}.csv'
    resp['Content-Disposition'] = f'attachment; filename="{filename}"'
    writer = csv.writer(resp)
    writer.writerow(['Roll No', 'Name', 'Enrollment No', 'Branch', 'Batch', 'Mentor', 'Student Phone', 'Parents Contact'])
    for r in rows:
        writer.writerow(
            [
                r.get('roll_no', ''),
                r.get('name', ''),
                _student_data_numeric_like(r.get('enrollment_no', '')),
                r.get('branch', ''),
                r.get('batch', ''),
                r.get('mentor', ''),
                _student_data_numeric_like(r.get('student_phone', '')),
                _student_data_numeric_like(r.get('parents_contact', '')),
            ]
        )
    return resp


@login_required
def admin_export_student_data_excel(request):
    """Download scoped student data Excel: combined first sheet + branch-wise sheets."""
    if not user_can_admin(request) or not _user_can_compiled_marksheet_excel(request):
        return redirect('core:admin_dashboard')
    rows = _student_data_export_rows_for_request(request)
    if not rows:
        messages.error(request, 'No students found for your current scope.')
        return redirect('core:admin_export_student_data')

    wb = Workbook()
    ws = wb.active
    ws.title = 'All Students'
    _write_student_data_excel_sheet(ws, rows)

    by_branch = defaultdict(list)
    for row in rows:
        bname = re.sub(r'\s+', ' ', (row.get('branch') or '').strip()).upper() or 'UNSPECIFIED'
        by_branch[bname].append(row)
    for bname in sorted(by_branch.keys()):
        bws = wb.create_sheet(_student_data_export_sheet_title(f'Branch-{bname}'))
        _write_student_data_excel_sheet(bws, by_branch[bname])

    resp = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = 'attachment; filename="student_data_export.xlsx"'
    wb.save(resp)
    return resp


@login_required
def admin_exam_management(request):
    """Super admin hub: exam section, DR facilities, paper duties, and credit reports."""
    if not is_super_admin(request):
        messages.error(request, 'Access denied.')
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    return render(request, 'core/admin/exam_management.html', {'department': dept})


@login_required
def admin_faculty_portal_management(request):
    """Toggle faculty portal options per department (HOD / super admin / privileged faculty)."""
    from core.faculty_scope import (
        faculty_accessible_departments_qs,
        get_faculty_working_department,
    )
    from core.semester_scope import departments_for_admin_request

    if not user_can_manage_faculty_portal_settings(request):
        messages.error(request, 'You do not have access to Faculty portal Management.')
        return redirect('accounts:role_redirect')

    fac = get_faculty_user(request)
    if is_super_admin(request) and not user_can_faculty(request):
        management_department_choices = list(departments_for_admin_request(request))
    elif user_can_faculty(request) and fac:
        management_department_choices = list(faculty_accessible_departments_qs(fac))
    else:
        management_department_choices = list(departments_for_admin_request(request))
    allowed_management_ids = {d.pk for d in management_department_choices}

    # Switch department via ?department_id= (validated against allowed list)
    if request.method == 'GET':
        raw_did = request.GET.get('department_id')
        if raw_did:
            switch_dept = get_department_if_in_active_institute_semester(request, raw_did)
            if (
                switch_dept
                and switch_dept.pk in allowed_management_ids
            ):
                request.session['admin_department_id'] = str(switch_dept.pk)
                messages.info(
                    request,
                    f'Managing faculty portal settings for "{switch_dept.name}".',
                )
            elif switch_dept:
                messages.error(request, 'You cannot manage portal settings for that department.')
            else:
                messages.error(request, 'Invalid department for the active academic semester.')
            return redirect('core:admin_faculty_portal_management')

    # Faculty / dept admin: keep admin session aligned with working department when unset
    if (
        user_can_faculty(request)
        and fac
        and not request.session.get('admin_department_id')
    ):
        wd = get_faculty_working_department(request)
        if wd and wd.pk in allowed_management_ids:
            request.session['admin_department_id'] = str(wd.pk)

    dept = get_admin_department(request)
    if dept and dept.pk not in allowed_management_ids:
        dept = None

    if not dept:
        if management_department_choices:
            return render(
                request,
                'core/admin/faculty_portal_management.html',
                {
                    'department': None,
                    'management_department_choices': management_department_choices,
                    'show_management_department_selector': True,
                    'show_pick_department_only': True,
                },
            )
        messages.error(
            request,
            'No departments available to manage. Check the active academic semester, or that your account can access at least one division.',
        )
        return redirect('core:faculty_dashboard' if user_can_faculty(request) else 'core:admin_dashboard')
    toggle_fields = (
        'faculty_show_mark_attendance',
        'faculty_show_extra_lecture_requests',
        'faculty_show_mentorship',
        'faculty_show_doubt_solving',
        'faculty_show_project_solving',
        'faculty_show_dr_weekly_load',
        'faculty_show_mark_analytics',
        'faculty_show_marks_report',
        'faculty_show_student_marksheet',
        'faculty_show_exam_duties',
        'faculty_show_exam_credits_analytics',
        'faculty_show_student_analytics',
        'faculty_show_risk_student_info',
    )
    if request.method == 'POST':
        if dept.pk not in allowed_management_ids:
            messages.error(request, 'You cannot change settings for that department.')
            return redirect('core:admin_faculty_portal_management')
        post_dept_id = request.POST.get('manage_department_id')
        if post_dept_id and str(dept.pk) != str(post_dept_id):
            messages.error(request, 'Department mismatch; reload the page and try again.')
            return redirect('core:admin_faculty_portal_management')
        for fn in toggle_fields:
            setattr(dept, fn, request.POST.get(fn) == 'on')
        dept.faculty_portal_enabled = request.POST.get('faculty_portal_enabled') == 'on'
        update_fields = list(toggle_fields) + ['faculty_portal_enabled']
        dept.save(update_fields=update_fields)
        sem = dept.institute_semester
        if sem is not None:
            sem.faculty_sif_enabled = request.POST.get('faculty_sif_enabled') == 'on'
            sem.save(update_fields=['faculty_sif_enabled'])
        messages.success(
            request,
            f'Faculty portal options for "{dept.name}" saved.',
        )
        return redirect(f'{reverse("core:admin_faculty_portal_management")}?department_id={dept.pk}')
    sem = dept.institute_semester
    return render(
        request,
        'core/admin/faculty_portal_management.html',
        {
            'department': dept,
            'institute_semester': sem,
            'faculty_sif_enabled': bool(getattr(sem, 'faculty_sif_enabled', True)) if sem else True,
            'management_department_choices': management_department_choices,
            'show_management_department_selector': len(management_department_choices) > 0,
            'show_pick_department_only': False,
        },
    )


@login_required
def admin_institute_risk_criteria(request):
    """Super admin: institute-wide attendance % threshold and per–exam-phase mark cutoffs."""
    if not is_super_admin(request):
        messages.error(request, 'Access denied.')
        return redirect('core:admin_dashboard')
    from core.risk_policy import phase_names_for_institute_semester
    from core.semester_scope import get_active_institute_semester

    sem = get_active_institute_semester(request)
    if not sem:
        messages.error(request, 'Set an active academic semester first.')
        return redirect('core:admin_dashboard')
    phase_names = phase_names_for_institute_semester(sem)

    if request.method == 'POST':
        try:
            sem.risk_attendance_min_percent = Decimal(
                str((request.POST.get('risk_attendance_min_percent') or '75').strip())
            )
            sem.save(update_fields=['risk_attendance_min_percent'])
        except Exception:
            messages.error(request, 'Invalid attendance percentage.')
            return redirect('core:admin_institute_risk_criteria')
        for pn in phase_names:
            raw = (request.POST.get(f'phase_mark_{pn}') or '').strip()
            if raw == '':
                InstituteExamPhaseRiskThreshold.objects.filter(
                    institute_semester=sem, phase_name__iexact=pn
                ).delete()
                continue
            try:
                val = Decimal(raw)
            except Exception:
                continue
            InstituteExamPhaseRiskThreshold.objects.update_or_create(
                institute_semester=sem,
                phase_name=pn,
                defaults={'fail_below_marks': val},
            )
        messages.success(request, 'Institute risk criteria saved.')
        return redirect('core:admin_institute_risk_criteria')

    thresh_map = {
        t.phase_name.upper(): t
        for t in InstituteExamPhaseRiskThreshold.objects.filter(institute_semester=sem)
    }
    phase_rows = []
    for pn in phase_names:
        t = thresh_map.get(pn.upper())
        phase_rows.append({'name': pn, 'value': t.fail_below_marks if t else Decimal('9')})
    return render(
        request,
        'core/admin/institute_risk_criteria.html',
        {'semester': sem, 'phase_rows': phase_rows},
    )


@login_required
def admin_department_risk_criteria(request):
    """HOD / super admin / departmental admin: department attendance override and per-phase mark cutoffs."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')

    phases = sort_exam_phases(ExamPhase.objects.filter(department=dept))
    phase_names = [p.name for p in phases]

    if request.method == 'POST':
        att_raw = (request.POST.get('risk_attendance_min_percent') or '').strip()
        if att_raw == '':
            dept.risk_attendance_min_percent = None
        else:
            try:
                dept.risk_attendance_min_percent = Decimal(att_raw)
            except Exception:
                messages.error(request, 'Invalid attendance percentage.')
                return redirect('core:admin_department_risk_criteria')
        dept.save(update_fields=['risk_attendance_min_percent'])
        for pn in phase_names:
            raw = (request.POST.get(f'phase_mark_{pn}') or '').strip()
            if raw == '':
                DepartmentExamPhaseRiskThreshold.objects.filter(
                    department=dept, phase_name__iexact=pn
                ).delete()
                continue
            try:
                val = Decimal(raw)
            except Exception:
                continue
            DepartmentExamPhaseRiskThreshold.objects.update_or_create(
                department=dept,
                phase_name=pn,
                defaults={'fail_below_marks': val},
            )
        messages.success(request, 'Department risk criteria saved.')
        return redirect('core:admin_department_risk_criteria')

    thresh_map = {
        t.phase_name.upper(): t for t in DepartmentExamPhaseRiskThreshold.objects.filter(department=dept)
    }
    phase_rows = []
    for pn in phase_names:
        t = thresh_map.get(pn.upper())
        phase_rows.append({
            'name': pn,
            'override': t.fail_below_marks if t else None,
            'effective': mark_fail_below_threshold(dept, pn),
        })
    return render(
        request,
        'core/admin/department_risk_criteria.html',
        {
            'department': dept,
            'phase_rows': phase_rows,
            'attendance_effective': attendance_risk_min_percent(dept),
            'semester_default_att': dept.institute_semester.risk_attendance_min_percent
            if dept.institute_semester
            else Decimal('75'),
        },
    )


@login_required
def exam_phase_detail(request, phase_id):
    """Admin: Phase detail — manage subjects, upload marksheet per subject."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:admin_dashboard')
    phase = ExamPhase.objects.filter(pk=phase_id, department=dept).first()
    if not phase:
        messages.error(request, 'Exam phase not found.')
        return redirect('core:exam_phases_list')

    dept_subjects = list(Subject.objects.filter(department=dept).order_by('name'))
    phase_subject_ids = set(ExamPhaseSubject.objects.filter(exam_phase=phase).values_list('subject_id', flat=True))
    phase_subjects = [s for s in dept_subjects if s.id in phase_subject_ids]
    available_to_add = [s for s in dept_subjects if s.id not in phase_subject_ids]

    if request.method == 'POST' and request.POST.get('action') == 'add_subject':
        sub_id = request.POST.get('subject_id')
        sub = Subject.objects.filter(pk=sub_id, department=dept).first()
        if sub:
            ExamPhaseSubject.objects.get_or_create(exam_phase=phase, subject=sub)
            messages.success(request, f'Added subject "{sub.name}" to phase.')
        return redirect('core:exam_phase_detail', phase_id=phase.id)

    if request.method == 'POST' and request.POST.get('action') == 'remove_subject':
        sub_id = request.POST.get('subject_id')
        ExamPhaseSubject.objects.filter(exam_phase=phase, subject_id=sub_id).delete()
        StudentMark.objects.filter(exam_phase=phase, subject_id=sub_id).delete()
        messages.success(request, 'Subject removed from phase.')
        return redirect('core:exam_phase_detail', phase_id=phase.id)

    if request.method == 'POST' and request.POST.get('action') == 'add_all_subjects':
        added = 0
        for s in dept_subjects:
            _, c = ExamPhaseSubject.objects.get_or_create(exam_phase=phase, subject=s)
            if c:
                added += 1
        messages.success(request, f'Added {added} subject(s) to phase.')
        return redirect('core:exam_phase_detail', phase_id=phase.id)

    batches = list(Batch.objects.filter(department=dept).order_by('name'))
    selected_subject_id = request.GET.get('subject_id')
    selected_batch_id = request.GET.get('batch_id')
    marks_list = []
    selected_subject = None
    if selected_subject_id and phase_subjects:
        sub = next((s for s in phase_subjects if str(s.id) == str(selected_subject_id)), None)
        if sub:
            selected_subject = sub
            qs = StudentMark.objects.filter(exam_phase=phase, subject=sub).select_related('student', 'student__batch')
            if selected_batch_id:
                qs = qs.filter(student__batch_id=selected_batch_id)
            marks_list = list(qs)
            marks_list.sort(key=lambda m: (m.student.batch.name if m.student.batch else '', _roll_sort_key(m.student)))

    subject_ids_with_marks = set(
        StudentMark.objects.filter(exam_phase=phase).values_list('subject_id', flat=True).distinct()
    )

    from core.semester_scope import departments_for_admin_request

    ctx = {
        'department': dept,
        'phase': phase,
        'phase_subjects': phase_subjects,
        'available_to_add': available_to_add,
        'batches': batches,
        'selected_subject_id': selected_subject_id,
        'selected_batch_id': selected_batch_id,
        'marks_list': marks_list,
        'selected_subject': selected_subject,
        'subject_ids_with_marks': subject_ids_with_marks,
        'is_super_admin': is_super_admin(request),
        'bulk_upload_departments': list(departments_for_admin_request(request).order_by('name'))
        if is_super_admin(request)
        else [],
    }
    return render(request, 'core/admin/exam_phase_detail.html', ctx)


@login_required
def exam_phase_upload_marks(request):
    """Admin: Upload marksheet Excel for a phase+subject. Map enrollment_no, save marks."""
    if request.method != 'POST' or not user_can_admin(request):
        return redirect('core:exam_phases_list')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:admin_dashboard')
    phase_id = request.POST.get('phase_id')
    subject_id = request.POST.get('subject_id')
    phase = ExamPhase.objects.filter(pk=phase_id, department=dept).first()
    subject = Subject.objects.filter(pk=subject_id, department=dept).first()
    if not phase or not subject:
        messages.error(request, 'Invalid phase or subject.')
        return redirect('core:exam_phases_list')
    if not ExamPhaseSubject.objects.filter(exam_phase=phase, subject=subject).exists():
        messages.error(request, 'Subject not in this phase.')
        return redirect('core:exam_phase_detail', phase_id=phase.id)

    from core.marksheet_excel import process_exam_marksheet_worksheet
    from core.semester_scope import departments_for_admin_request

    allowed_ids = set(departments_for_admin_request(request).values_list('pk', flat=True))
    if is_super_admin(request) and request.POST.get('bulk_multi_department') == '1':
        department_ids = []
        for x in request.POST.getlist('bulk_department_ids'):
            try:
                pid = int(x)
            except (TypeError, ValueError):
                continue
            if pid in allowed_ids:
                department_ids.append(pid)
        if not department_ids:
            messages.error(request, 'For bulk upload, select at least one department.')
            return redirect('core:exam_phase_detail', phase_id=phase.id)
    else:
        if dept.pk not in allowed_ids:
            messages.error(request, 'Invalid department scope.')
            return redirect('core:exam_phases_list')
        department_ids = [dept.pk]

    excel_file = request.FILES.get('marksheet_file')
    if not excel_file:
        messages.error(request, 'Select an Excel file.')
        return redirect('core:exam_phase_detail', phase_id=phase.id)

    try:
        wb = openpyxl.load_workbook(excel_file, read_only=True, data_only=True)
        ws = wb.active
    except Exception as e:
        messages.error(request, f'Invalid Excel file: {e}')
        return redirect('core:exam_phase_detail', phase_id=phase.id)

    try:
        stats = process_exam_marksheet_worksheet(
            ws,
            template_phase=phase,
            template_subject=subject,
            department_ids=department_ids,
        )
    finally:
        wb.close()

    messages.success(
        request,
        f'Marks uploaded: {stats["created"]} new, {stats["updated"]} updated. '
        f'{stats["skipped"]} row(s) skipped (enrollment not found or ambiguous). '
        f'{stats["skipped_no_target"]} skipped (no phase/subject link in that department). '
        f'{stats["branch_filled"]} student(s) had branch filled from the sheet.',
    )
    return redirect('core:exam_phase_detail', phase_id=phase.id)


@login_required
def faculty_student_marksheet(request):
    """Faculty: View mentorship students' marks — phase-wise, subject-wise (same format as attendance)."""
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_student_marksheet')
    if blocked:
        return blocked
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'Select a department from the header (or your access may be turned off).')
        return redirect('core:faculty_dashboard')
    m_ids = list(faculty_ids_equivalent_for_portal(faculty))
    phases = sort_exam_phases(ExamPhase.objects.filter(department=dept))
    phase_subjects_map = {}
    for p in phases:
        subs = list(ExamPhaseSubject.objects.filter(exam_phase=p).select_related('subject').order_by('subject__name'))
        phase_subjects_map[p.id] = subs

    mentorship_students = list(
        Student.objects.filter(mentor_id__in=m_ids, department=dept)
        .select_related('batch', 'mentor')
    )
    mentorship_students.sort(key=lambda s: (s.batch.name if s.batch else '', _roll_sort_key(s)))

    marks_data = []
    if mentorship_students:
        student_ids = [s.id for s in mentorship_students]
        marks_qs = StudentMark.objects.filter(
            student_id__in=student_ids
        ).select_related('exam_phase', 'subject', 'student')
        marks_map = defaultdict(lambda: defaultdict(dict))  # student_id -> phase_id -> {subject_id: marks}
        for m in marks_qs:
            marks_map[m.student_id][m.exam_phase_id][m.subject_id] = normalize_student_mark(m.marks_obtained)

    for student in mentorship_students:
        row = {
            'student': student,
            'phases': [],
        }
        for phase in phases:
            phase_subs = phase_subjects_map.get(phase.id, [])
            subj_marks = []
            for eps in phase_subs:
                m = marks_map.get(student.id, {}).get(phase.id, {}).get(eps.subject_id)
                subj_marks.append({'subject': eps.subject, 'marks': m})
            row['phases'].append({'phase': phase, 'subjects': subj_marks})
        marks_data.append(row)

    phase_with_subjects = [(p, phase_subjects_map.get(p.id, [])) for p in phases]

    ctx = {
        'faculty': faculty,
        'phases': phases,
        'phase_with_subjects': phase_with_subjects,
        'marks_data': marks_data,
    }
    return render(request, 'core/faculty/student_marksheet.html', ctx)


@login_required
def faculty_dashboard(request):
    if not user_can_faculty(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    faculty = get_faculty_user(request)
    if not faculty:
        messages.error(request, 'No faculty profile linked.')
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    fac_ids = list(faculty_ids_equivalent_for_portal(faculty)) if dept else []
    from datetime import date
    today = date.today()
    weekday = today.strftime('%A')
    today_slots = []
    if dept:
        today_slots = sorted(
            [s for s in _effective_slots_for_faculty_on_date(faculty, dept, today) if s.day == weekday],
            key=lambda s: s.time_slot or ''
        )
        extra_today = [
            {'time_slot': ex.time_slot, 'batch': ex.batch, 'subject': ex.subject}
            for ex in ExtraLecture.objects.filter(
                date=today, faculty_id__in=fac_ids, batch__department=dept
            ).select_related('batch', 'subject')
        ]
        for ex in extra_today:
            today_slots.append(type('Slot', (), {'time_slot': ex['time_slot'], 'batch': ex['batch'], 'subject': ex['subject']})())
        today_slots.sort(key=lambda s: s.time_slot or '')
    faculty_batches = list(
        Batch.objects.filter(scheduleslot__faculty_id__in=fac_ids, department=dept)
        .distinct().order_by('name')
    ) if dept else []
    ctx = {
        'faculty': faculty,
        'faculty_working_department': dept,
        'today_slots': today_slots,
        'today': today,
        'faculty_batches': faculty_batches,
    }
    return render(request, 'core/faculty/dashboard.html', ctx)


@login_required
def faculty_select_department(request):
    """Faculty: switch working department (session) when assigned to more than one."""
    if request.method != 'POST' or not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    fac = get_faculty_user(request)
    if not fac:
        return redirect('accounts:logout')
    nxt = (request.POST.get('next') or '').strip()
    try:
        did = int(request.POST.get('department_id'))
    except (TypeError, ValueError):
        messages.error(request, 'Invalid department.')
        return redirect('core:faculty_dashboard')
    if set_faculty_working_department(request, did):
        messages.success(request, 'Department context updated.')
    else:
        messages.error(request, 'You cannot use that department.')
    if nxt and nxt.startswith('/') and not nxt.startswith('//'):
        return redirect(nxt)
    return redirect('core:faculty_dashboard')


@login_required
def student_dashboard(request):
    if not user_can_student(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    student = get_student_user(request)
    if not student:
        messages.error(request, 'No student profile linked.')
        return redirect('accounts:logout')
    # Today's schedule for this batch (use adjusted faculty/subject if any)
    from datetime import date as date_type
    today = date_type.today()
    weekday = today.strftime('%A')
    slots = [s for s in _effective_slots_for_date(student.batch.department, today, extra_filters={'batch': student.batch}) if s.day == weekday]
    slots = sorted(slots, key=lambda s: s.time_slot or '')
    schedule = []
    for slot in slots:
        fac, subj = get_faculty_subject_for_slot(today, student.batch, slot.time_slot)
        schedule.append({
            'time_slot': slot.time_slot,
            'subject': subj.name if subj else (slot.subject.name if slot.subject else 'N/A'),
            'faculty': fac.short_name if fac else (slot.faculty.short_name if slot.faculty else '—'),
        })
    ctx = {'student': student, 'schedule': schedule}
    return render(request, 'core/student/dashboard.html', ctx)


# ---------- Admin: Department ----------

@login_required
def department_list(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    # Only super admin can switch department via form
    if is_super_admin(request) and request.method == 'POST' and request.POST.get('set_department'):
        request.session['admin_department_id'] = request.POST.get('department_id')
        return redirect('core:admin_dashboard')
    from core.semester_scope import departments_for_admin_request

    dept = get_admin_department(request)
    departments = (
        list(departments_for_admin_request(request)) if is_super_admin(request) else ([dept] if dept else [])
    )
    from core.semester_scope import get_active_institute_semester

    ctx = {
        'departments': departments,
        'department': dept,
        'is_super_admin': is_super_admin(request),
        'active_institute_semester': get_active_institute_semester(request) if is_super_admin(request) else None,
    }
    return render(request, 'core/admin/department_list.html', ctx)


@login_required
def department_add(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if not is_super_admin(request):
        messages.error(request, 'Only super admin can create departments.')
        return redirect('core:admin_dashboard')
    from core.semester_scope import get_active_institute_semester

    if request.method == 'POST':
        name = request.POST.get('name', '').strip()
        dr_lbl = request.POST.get('dr_export_semester_label', '').strip()
        include_x = request.POST.get('include_extra_lectures_in_attendance') == 'on'
        portal_en = request.POST.get('faculty_portal_enabled') == 'on'
        sem = get_active_institute_semester(request)
        if name:
            if not sem:
                messages.error(request, 'Create an academic semester first (Admin → Academic semesters).')
            else:
                Department.objects.create(
                    name=name,
                    institute_semester=sem,
                    dr_export_semester_label=dr_lbl,
                    include_extra_lectures_in_attendance=include_x,
                    faculty_portal_enabled=portal_en,
                )
                messages.success(request, 'Department added.')
                return redirect('core:department_list')
    return render(request, 'core/admin/department_form.html', {'form_type': 'add'})


@login_required
def department_edit(request, pk):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    obj = get_object_or_404(Department, pk=pk)
    if is_super_admin(request):
        from core.semester_scope import get_active_institute_semester

        sem = get_active_institute_semester(request)
        if sem and obj.institute_semester_id != sem.pk:
            messages.error(request, 'That department belongs to another academic semester.')
            return redirect('core:department_list')
    if not is_super_admin(request) and get_admin_department(request) != obj:
        messages.error(request, 'You can only edit your own department.')
        return redirect('core:department_list')
    if request.method == 'POST':
        obj.name = request.POST.get('name', '').strip() or obj.name
        obj.dr_export_semester_label = request.POST.get('dr_export_semester_label', '').strip()
        obj.include_extra_lectures_in_attendance = request.POST.get('include_extra_lectures_in_attendance') == 'on'
        obj.faculty_portal_enabled = request.POST.get('faculty_portal_enabled') == 'on'
        obj.save()
        messages.success(request, 'Department updated.')
        return redirect('core:department_list')
    return render(request, 'core/admin/department_form.html', {'obj': obj, 'form_type': 'edit'})


@login_required
def department_delete(request, pk):
    if not user_can_admin(request) or not is_super_admin(request):
        messages.error(request, 'Only super admin can delete departments.')
        return redirect('core:department_list')
    obj = get_object_or_404(Department, pk=pk)
    from core.semester_scope import get_active_institute_semester

    sem = get_active_institute_semester(request)
    if sem and obj.institute_semester_id != sem.pk:
        messages.error(request, 'That department belongs to another academic semester.')
        return redirect('core:department_list')
    name = obj.name
    obj.delete()
    messages.success(request, f'Department "{name}" deleted.')
    return redirect('core:department_list')


@login_required
def admin_institute_semester_list(request):
    """Super admin: switch active academic semester or create a new one. Semester-scoped admins: one fixed period + portal toggle."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if not is_super_admin(request):
        messages.error(request, 'Only super admin can manage academic semesters.')
        return redirect('core:admin_dashboard')

    from django.utils.text import slugify

    from core.models import InstituteSemester
    from core.semester_scope import (
        get_active_institute_semester,
        get_managed_institute_semester,
        is_full_institute_super_admin,
        set_active_institute_semester,
    )

    can_manage_all_semesters = is_full_institute_super_admin(request)
    managed = get_managed_institute_semester(request)

    if request.method == 'POST':
        if not can_manage_all_semesters:
            if request.POST.get('set_active') or request.POST.get('create_semester'):
                messages.error(request, 'You cannot create or switch institute periods for other semesters.')
                return redirect('core:admin_semester_list')
        if request.POST.get('set_active'):
            sid = request.POST.get('semester_id')
            try:
                sem = InstituteSemester.objects.filter(pk=int(sid)).first()
            except (TypeError, ValueError):
                sem = None
            if sem:
                set_active_institute_semester(request, sem)
                messages.success(request, f'Active academic semester is now: {sem.label}')
            else:
                messages.error(request, 'Invalid academic semester.')
            return redirect('core:admin_semester_list')
        if request.POST.get('create_semester'):
            label = (request.POST.get('label') or '').strip()
            code_raw = (request.POST.get('code') or '').strip()
            try:
                sort_order = int(request.POST.get('sort_order') or 0)
            except (TypeError, ValueError):
                sort_order = 0
            code = slugify(code_raw) if code_raw else slugify(label.replace(' ', '_'))
            if not label:
                messages.error(request, 'Label is required.')
            elif not code:
                messages.error(
                    request,
                    'Enter a short code (e.g. SY_EVEN_2026), or use a label with letters/numbers so a code can be generated.',
                )
            elif InstituteSemester.objects.filter(code=code).exists():
                messages.error(request, 'That code is already in use.')
            else:
                sem = InstituteSemester.objects.create(code=code, label=label, sort_order=sort_order)
                set_active_institute_semester(request, sem)
                messages.success(request, f'Created academic semester "{sem.label}". It is now active.')
            return redirect('core:admin_semester_list')
        if request.POST.get('toggle_faculty_portal'):
            sid = request.POST.get('semester_id')
            try:
                sem = InstituteSemester.objects.filter(pk=int(sid)).first()
            except (TypeError, ValueError):
                sem = None
            if sem:
                if managed and sem.pk != managed.pk:
                    messages.error(request, 'You can only change the faculty portal for your assigned academic semester.')
                    return redirect('core:admin_semester_list')
                sem.faculty_portal_active = request.POST.get('faculty_portal_active') == 'on'
                sem.save(update_fields=['faculty_portal_active'])
                messages.success(
                    request,
                    f'Faculty portal for "{sem.label}" is now {"open" if sem.faculty_portal_active else "closed"}.',
                )
            return redirect('core:admin_semester_list')
        if request.POST.get('toggle_faculty_sif'):
            sid = request.POST.get('semester_id')
            try:
                sem = InstituteSemester.objects.filter(pk=int(sid)).first()
            except (TypeError, ValueError):
                sem = None
            if sem:
                if managed and sem.pk != managed.pk:
                    messages.error(request, 'You can only change SIF for your assigned academic semester.')
                    return redirect('core:admin_semester_list')
                sem.faculty_sif_enabled = request.POST.get('faculty_sif_enabled') == 'on'
                sem.save(update_fields=['faculty_sif_enabled'])
                messages.success(
                    request,
                    f'SIF for faculty on "{sem.label}" is now {"on" if sem.faculty_sif_enabled else "off"}.',
                )
            return redirect('core:admin_semester_list')

    if managed:
        semesters = [managed]
    else:
        semesters = list(InstituteSemester.objects.order_by('-sort_order', '-pk'))
    active = get_active_institute_semester(request)
    return render(
        request,
        'core/admin/institute_semester_list.html',
        {
            'semesters': semesters,
            'active_institute_semester': active,
            'can_manage_all_semesters': can_manage_all_semesters,
            'is_semester_super_admin': bool(managed),
        },
    )


def _admin_can_edit_dr_effective_load_rules(request, institute_semester):
    from core.semester_scope import get_managed_institute_semester, is_full_institute_super_admin

    if not user_can_admin(request) or not is_super_admin(request):
        return False
    if is_full_institute_super_admin(request):
        return True
    managed = get_managed_institute_semester(request)
    return managed is not None and managed.pk == institute_semester.pk


def _parse_dr_effective_load_rule_post(request):
    """Parse add/update form. Returns (ok, payload_or_none, error_message_or_none)."""
    lt = (request.POST.get('lecture_type') or '').strip().upper()
    try:
        eff = float(request.POST.get('effective_load') or '')
    except (TypeError, ValueError):
        eff = None
    try:
        bmin = int(request.POST.get('batch_strength_min') or 0)
    except (TypeError, ValueError):
        bmin = None
    raw_max = (request.POST.get('batch_strength_max') or '').strip()
    bmax = None
    if raw_max:
        try:
            bmax = int(raw_max)
        except (TypeError, ValueError):
            bmax = -1
    valid_lt = {c[0] for c in DrEffectiveLoadRule.LECTURE_TYPE_CHOICES}
    if lt not in valid_lt or eff is None or bmin is None or bmin < 0:
        return False, None, 'Invalid lecture type, effective load, or student range.'
    if bmax == -1 or (bmax is not None and bmax < bmin):
        return False, None, 'Max students must be blank or greater than or equal to min.'
    name_lecture = (request.POST.get('name_of_lecture') or '').strip()[:120]
    return True, {
        'lecture_type': lt,
        'batch_strength_min': bmin,
        'batch_strength_max': bmax,
        'effective_load': eff,
        'name_of_lecture': name_lecture,
    }, None


@login_required
def admin_dr_effective_load_rules(request, semester_pk):
    """Per academic semester: DR weekly effective load by lecture type and batch strength (enrolled total)."""
    sem = get_object_or_404(InstituteSemester, pk=semester_pk)
    if not _admin_can_edit_dr_effective_load_rules(request, sem):
        messages.error(request, 'You do not have permission to edit DR effective load rules for this semester.')
        return redirect('core:admin_dashboard')

    if request.method == 'POST':
        if request.POST.get('update_rule'):
            try:
                rid = int(request.POST.get('rule_id') or 0)
            except (TypeError, ValueError):
                rid = 0
            rule = DrEffectiveLoadRule.objects.filter(pk=rid, institute_semester=sem).first()
            ok, payload, err = _parse_dr_effective_load_rule_post(request)
            if not rule:
                messages.error(request, 'Rule not found.')
            elif not ok:
                messages.error(request, err)
                return redirect(
                    f"{reverse('core:admin_dr_effective_load_rules', kwargs={'semester_pk': sem.pk})}?edit={rid}"
                )
            else:
                rule.lecture_type = payload['lecture_type']
                rule.batch_strength_min = payload['batch_strength_min']
                rule.batch_strength_max = payload['batch_strength_max']
                rule.effective_load = payload['effective_load']
                rule.name_of_lecture = payload['name_of_lecture']
                rule.save()
                _invalidate_dr_combine_cache_for_institute_semester(sem)
                messages.success(
                    request,
                    'Rule updated. Weekly DR load will update when someone opens the weekly load report or saves attendance.',
                )
            return redirect('core:admin_dr_effective_load_rules', semester_pk=sem.pk)
        if request.POST.get('add_rule'):
            ok, payload, err = _parse_dr_effective_load_rule_post(request)
            if not ok:
                messages.error(request, err)
            else:
                DrEffectiveLoadRule.objects.create(
                    institute_semester=sem,
                    lecture_type=payload['lecture_type'],
                    batch_strength_min=payload['batch_strength_min'],
                    batch_strength_max=payload['batch_strength_max'],
                    effective_load=payload['effective_load'],
                    name_of_lecture=payload['name_of_lecture'],
                )
                _invalidate_dr_combine_cache_for_institute_semester(sem)
                messages.success(
                    request,
                    'Rule saved. Weekly DR load will update when someone opens the weekly load report or saves attendance.',
                )
            return redirect('core:admin_dr_effective_load_rules', semester_pk=sem.pk)
        if request.POST.get('delete_rule'):
            try:
                rid = int(request.POST.get('rule_id') or 0)
            except (TypeError, ValueError):
                rid = 0
            rule = DrEffectiveLoadRule.objects.filter(pk=rid, institute_semester=sem).first()
            if rule:
                rule.delete()
                _invalidate_dr_combine_cache_for_institute_semester(sem)
                messages.success(
                    request,
                    'Rule removed. Weekly DR load will refresh on the next report view or attendance save.',
                )
            else:
                messages.error(request, 'Rule not found.')
            return redirect('core:admin_dr_effective_load_rules', semester_pk=sem.pk)

    edit_rule = None
    raw_edit = (request.GET.get('edit') or '').strip()
    if raw_edit:
        try:
            eid = int(raw_edit)
            edit_rule = DrEffectiveLoadRule.objects.filter(pk=eid, institute_semester=sem).first()
        except (TypeError, ValueError):
            edit_rule = None

    rules = DrEffectiveLoadRule.objects.filter(institute_semester=sem).order_by('lecture_type', 'batch_strength_min', 'pk')
    return render(
        request,
        'core/admin/dr_effective_load_rules.html',
        {
            'institute_semester': sem,
            'rules': rules,
            'lecture_type_choices': DrEffectiveLoadRule.LECTURE_TYPE_CHOICES,
            'edit_rule': edit_rule,
        },
    )


@login_required
def departmental_admin_list(request):
    """List departmental admins (admin users with a department). Super admin only."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if not is_super_admin(request):
        messages.error(request, 'Only super admin can manage departmental admins.')
        return redirect('core:admin_dashboard')
    from core.semester_scope import get_managed_institute_semester

    admins = UserRole.objects.filter(role='admin', department__isnull=False).select_related(
        'user', 'department', 'department__institute_semester'
    )
    managed = get_managed_institute_semester(request)
    if managed:
        admins = admins.filter(department__institute_semester=managed)
    admins = admins.order_by('department__name', 'user__username')
    ctx = {'admins': admins}
    return render(request, 'core/admin/departmental_admin_list.html', ctx)


@login_required
def departmental_admin_create(request):
    """Create a departmental admin: username, password, department. Super admin only."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if not is_super_admin(request):
        messages.error(request, 'Only super admin can create departmental admins.')
        return redirect('core:admin_dashboard')
    if request.method == 'POST':
        username = (request.POST.get('username') or '').strip()
        password = request.POST.get('password') or ''
        password2 = request.POST.get('password2') or ''
        department_id = request.POST.get('department_id')
        if not username:
            messages.error(request, 'Username is required.')
        elif User.objects.filter(username=username).exists():
            messages.error(request, 'That username is already taken.')
        elif not password or len(password) < 6:
            messages.error(request, 'Password must be at least 6 characters.')
        elif password != password2:
            messages.error(request, 'Passwords do not match.')
        elif not department_id:
            messages.error(request, 'Please select a department.')
        else:
            from core.semester_scope import departments_for_admin_request

            dept = departments_for_admin_request(request).filter(pk=department_id).first()
            if not dept:
                messages.error(request, 'Invalid department.')
            else:
                user = User.objects.create_user(username=username, password=password)
                UserRole.objects.create(user=user, role='admin', department=dept)
                messages.success(request, f'Departmental admin "{username}" created for {dept.name}.')
                return redirect('core:departmental_admin_list')
    from core.semester_scope import departments_for_admin_request

    ctx = {'departments': departments_for_admin_request(request).order_by('name')}
    return render(request, 'core/admin/departmental_admin_form.html', ctx)


@login_required
def departmental_hod_list(request):
    """List departmental HODs. Super admin only."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if not is_super_admin(request):
        messages.error(request, 'Only super admin can manage departmental HODs.')
        return redirect('core:admin_dashboard')
    from core.semester_scope import get_managed_institute_semester

    managed_early = get_managed_institute_semester(request)
    if request.method == 'POST' and request.POST.get('action') == 'unlock_all_departments':
        lock_q = HODWeekLock.objects.all()
        if managed_early:
            lock_q = lock_q.filter(department__institute_semester=managed_early)
        deleted, _ = lock_q.delete()
        messages.success(request, f'All {deleted} week lock(s) removed. All weeks are now unlocked by default.')
        return redirect('core:departmental_hod_list')

    hods = UserRole.objects.filter(role='hod', department__isnull=False).select_related(
        'user', 'department', 'department__institute_semester'
    )
    managed = managed_early
    if managed:
        hods = hods.filter(department__institute_semester=managed)
    hods = hods.order_by('department__name', 'user__username')
    lock_qs = HODWeekLock.objects.all()
    if managed:
        lock_qs = lock_qs.filter(department__institute_semester=managed)
    lock_count = lock_qs.count()
    ctx = {'hods': hods, 'lock_count': lock_count}
    return render(request, 'core/admin/departmental_hod_list.html', ctx)


@login_required
def departmental_hod_create(request):
    """Create a departmental HOD. Super admin only."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if not is_super_admin(request):
        messages.error(request, 'Only super admin can create departmental HODs.')
        return redirect('core:admin_dashboard')
    if request.method == 'POST':
        username = (request.POST.get('username') or '').strip()
        password = request.POST.get('password') or ''
        password2 = request.POST.get('password2') or ''
        department_id = request.POST.get('department_id')
        if not username:
            messages.error(request, 'Username is required.')
        elif User.objects.filter(username=username).exists():
            messages.error(request, 'That username is already taken.')
        elif not password or len(password) < 6:
            messages.error(request, 'Password must be at least 6 characters.')
        elif password != password2:
            messages.error(request, 'Passwords do not match.')
        elif not department_id:
            messages.error(request, 'Please select a department.')
        else:
            from core.semester_scope import departments_for_admin_request

            dept = departments_for_admin_request(request).filter(pk=department_id).first()
            if not dept:
                messages.error(request, 'Invalid department.')
            else:
                user = User.objects.create_user(username=username, password=password)
                UserRole.objects.create(user=user, role='hod', department=dept)
                messages.success(request, f'HOD "{username}" created for {dept.name}.')
                return redirect('core:departmental_hod_list')
    from core.semester_scope import departments_for_admin_request

    ctx = {'departments': departments_for_admin_request(request).order_by('name')}
    return render(request, 'core/admin/departmental_hod_form.html', ctx)


@login_required
def semester_super_admin_list(request):
    """Full institute super admin: list semester-scoped super admins (all departments in one academic period)."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    from core.semester_scope import is_full_institute_super_admin

    if not is_full_institute_super_admin(request):
        messages.error(request, 'Only full institute super admin can manage semester super admins.')
        return redirect('core:admin_dashboard')
    roles = (
        UserRole.objects.filter(role='admin', department__isnull=True, managed_institute_semester__isnull=False)
        .select_related('user', 'managed_institute_semester')
        .order_by('-managed_institute_semester__sort_order', 'managed_institute_semester_id', 'user__username')
    )
    return render(request, 'core/admin/semester_super_admin_list.html', {'roles': roles})


@login_required
def semester_super_admin_create(request):
    """Full institute super admin: create a login with super-admin features limited to one InstituteSemester."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    from core.models import InstituteSemester
    from core.semester_scope import is_full_institute_super_admin

    if not is_full_institute_super_admin(request):
        messages.error(request, 'Only full institute super admin can create semester super admins.')
        return redirect('core:admin_dashboard')
    semesters = list(InstituteSemester.objects.order_by('-sort_order', '-pk'))
    if request.method == 'POST':
        username = (request.POST.get('username') or '').strip()
        password = request.POST.get('password') or ''
        password2 = request.POST.get('password2') or ''
        raw_sid = (request.POST.get('institute_semester_id') or '').strip()
        try:
            sid = int(raw_sid)
        except (TypeError, ValueError):
            sid = None
        sem = InstituteSemester.objects.filter(pk=sid).first() if sid else None
        if not username:
            messages.error(request, 'Username is required.')
        elif User.objects.filter(username=username).exists():
            messages.error(request, 'That username is already taken.')
        elif not password or len(password) < 6:
            messages.error(request, 'Password must be at least 6 characters.')
        elif password != password2:
            messages.error(request, 'Passwords do not match.')
        elif not sem:
            messages.error(request, 'Select an academic semester.')
        else:
            user = User.objects.create_user(username=username, password=password)
            UserRole.objects.create(
                user=user,
                role='admin',
                department=None,
                managed_institute_semester=sem,
            )
            messages.success(request, f'Semester super admin "{username}" created for {sem.label}.')
            return redirect('core:semester_super_admin_list')
    return render(request, 'core/admin/semester_super_admin_form.html', {'semesters': semesters})


@login_required
def hod_lock_admin_weeks(request):
    """HOD or super admin: lock/unlock weeks for the current department only. When locked, departmental admins cannot edit manual attendance for that week (daily faculty time lock is unchanged)."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if not (is_hod(request) or is_super_admin(request)):
        messages.error(request, 'Only HOD or super admin can manage week locks.')
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first from the Dashboard.')
        return redirect('core:admin_dashboard')
    tp = TermPhase.objects.filter(department=dept).first()
    phases = ['T1', 'T2', 'T3', 'T4']
    week_map = {}
    for p in phases:
        weeks = _compile_phase_weeks_date_objects(dept, p)
        week_map[p] = weeks
    locked_set = set(
        HODWeekLock.objects.filter(department=dept).values_list('phase', 'week_index')
    )
    if request.method == 'POST':
        action = request.POST.get('action')
        if action == 'unlock_all':
            deleted, _ = HODWeekLock.objects.filter(department=dept).delete()
            messages.success(request, f'All {deleted} week(s) unlocked. Admin can now edit manual attendance for all weeks.')
            return redirect('core:hod_lock_admin_weeks')
        phase = request.POST.get('phase', '').strip()
        week_index_str = request.POST.get('week_index', '')
        if action and phase in phases and week_index_str != '':
            try:
                week_index = int(week_index_str)
                weeks = week_map.get(phase, [])
                if 0 <= week_index < len(weeks):
                    if action == 'lock':
                        HODWeekLock.objects.get_or_create(
                            department=dept, phase=phase, week_index=week_index
                        )
                        messages.success(request, f'{phase} Week {week_index + 1} locked. Admin cannot edit manual attendance for that week.')
                    elif action == 'unlock':
                        HODWeekLock.objects.filter(
                            department=dept, phase=phase, week_index=week_index
                        ).delete()
                        messages.success(request, f'{phase} Week {week_index + 1} unlocked.')
            except (ValueError, TypeError):
                pass
        return redirect('core:hod_lock_admin_weeks')
    phase_week_offsets = _get_phase_week_offsets(week_map)
    phase_weeks_list = []
    for p in phases:
        weeks = week_map.get(p, [])
        opts = [(i, phase_week_offsets.get(p, 0) + i + 1, (p, i) in locked_set, len(weeks[i]) if i < len(weeks) else 0) for i in range(len(weeks))]
        phase_weeks_list.append((p, opts, weeks))
    ctx = {
        'department': dept,
        'phases': phases,
        'phase_weeks_list': phase_weeks_list,
        'locked_set': locked_set,
        'is_super_admin': is_super_admin(request),
    }
    return render(request, 'core/admin/hod_lock_admin_weeks.html', ctx)


# ---------- Admin: Batch ----------

@login_required
def batch_list(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    batches = Batch.objects.filter(department=dept) if dept else []
    ctx = {'batches': batches, 'department': dept}
    return render(request, 'core/admin/batch_list.html', ctx)


@login_required
def batch_add(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    if request.method == 'POST':
        name = request.POST.get('name', '').strip()
        if name:
            Batch.objects.get_or_create(department=dept, name=name)
            messages.success(request, 'Batch added.')
            return redirect('core:batch_list')
    return render(request, 'core/admin/batch_form.html', {'form_type': 'add', 'department': dept})


@login_required
def batch_edit(request, pk):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    obj = get_object_or_404(Batch, pk=pk)
    dept = get_admin_department(request)
    if dept and obj.department != dept:
        messages.error(request, 'You can only edit batches in your department.')
        return redirect('core:batch_list')
    if request.method == 'POST':
        obj.name = request.POST.get('name', '').strip() or obj.name
        obj.save()
        messages.success(request, 'Batch updated.')
        return redirect('core:batch_list')
    return render(request, 'core/admin/batch_form.html', {'obj': obj, 'form_type': 'edit'})


@login_required
def batch_delete(request, pk):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    obj = get_object_or_404(Batch, pk=pk)
    dept = get_admin_department(request)
    if dept and obj.department != dept:
        messages.error(request, 'You can only manage batches in your department.')
        return redirect('core:batch_list')
    name = obj.name
    obj.delete()
    messages.success(request, f'Batch "{name}" deleted.')
    return redirect('core:batch_list')


# ---------- Admin: Subject ----------

@login_required
def subject_list(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    subjects = Subject.objects.filter(department=dept) if dept else []
    ctx = {
        'subjects': subjects,
        'department': dept,
        'show_subject_merge': bool(dept and can_merge_subjects(request)),
    }
    return render(request, 'core/admin/subject_list.html', ctx)


@login_required
def subject_add(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    if request.method == 'POST':
        name = request.POST.get('name', '').strip()
        code = request.POST.get('code', '').strip()
        if name:
            Subject.objects.get_or_create(department=dept, name=name, defaults={'code': code})
            messages.success(request, 'Subject added.')
            return redirect('core:subject_list')
    return render(request, 'core/admin/subject_form.html', {'form_type': 'add', 'department': dept})


@login_required
def subject_edit(request, pk):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    obj = get_object_or_404(Subject, pk=pk)
    dept = get_admin_department(request)
    if dept and obj.department != dept:
        messages.error(request, 'You can only edit subjects in your department.')
        return redirect('core:subject_list')
    if request.method == 'POST':
        obj.name = request.POST.get('name', '').strip() or obj.name
        obj.code = request.POST.get('code', '').strip()
        obj.save()
        messages.success(request, 'Subject updated.')
        return redirect('core:subject_list')
    return render(request, 'core/admin/subject_form.html', {'obj': obj, 'form_type': 'edit'})


@login_required
def subject_delete(request, pk):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    obj = get_object_or_404(Subject, pk=pk)
    dept = get_admin_department(request)
    if dept and obj.department != dept:
        messages.error(request, 'You can only manage subjects in your department.')
        return redirect('core:subject_list')
    name = obj.name
    obj.delete()
    messages.success(request, f'Subject "{name}" deleted.')
    return redirect('core:subject_list')


@login_required
@require_POST
def subject_merge(request):
    """Institute super admin: merge one subject into another for the active department (session)."""
    if not can_merge_subjects(request):
        messages.error(request, 'Only institute super admin can merge subjects.')
        return redirect('core:subject_list')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    from_name = (request.POST.get('merge_from') or '').strip()
    to_name = (request.POST.get('merge_to') or '').strip()
    if (request.POST.get('confirm_merge') or '').strip() != 'MERGE':
        messages.error(request, 'Type MERGE in the confirmation box to proceed.')
        return redirect('core:subject_list')
    try:
        stats = execute_subject_merge(dept, from_name, to_name)
    except SubjectMergeError as exc:
        messages.error(request, str(exc))
        return redirect('core:subject_list')
    summary = '; '.join(f'{k}: {v}' for k, v in sorted(stats.items()) if v)
    messages.success(
        request,
        f'Merged "{from_name}" into "{to_name}" in {dept.name}. {summary}',
    )
    return redirect('core:subject_list')


# ---------- Admin: Faculty ----------

@login_required
def faculty_list(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    faculties = faculty_queryset_for_department_listing(dept) if dept else Faculty.objects.none()
    ctx = {'faculties': faculties, 'department': dept}
    return render(request, 'core/admin/faculty_list.html', ctx)


@login_required
def faculty_add(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    if request.method == 'POST':
        full_name = request.POST.get('full_name', '').strip()
        short_name = request.POST.get('short_name', '').strip()
        email = request.POST.get('email', '').strip()
        mobile_no = request.POST.get('mobile_no', '').strip()[: Faculty._meta.get_field('mobile_no').max_length]
        raw_doj = request.POST.get('date_of_joining', '').strip()
        date_of_joining = None
        if raw_doj:
            try:
                date_of_joining = datetime.strptime(raw_doj, '%Y-%m-%d').date()
            except ValueError:
                messages.warning(request, 'Date of joining was ignored (invalid date).')
        if full_name and short_name:
            Faculty.objects.get_or_create(
                department=dept, short_name=short_name,
                defaults={
                    'full_name': full_name,
                    'email': email,
                    'mobile_no': mobile_no,
                    'date_of_joining': date_of_joining,
                },
            )
            messages.success(request, 'Faculty added.')
            return redirect('core:faculty_list')
    return render(request, 'core/admin/faculty_form.html', {'form_type': 'add', 'department': dept})


@login_required
def faculty_edit(request, pk):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    obj = get_object_or_404(Faculty, pk=pk)
    dept = get_admin_department(request)
    if dept and obj.department != dept and not faculty_has_department_access(obj, dept):
        messages.error(request, 'You can only edit faculty in your department.')
        return redirect('core:faculty_list')
    sem = obj.department.institute_semester if obj.department_id else None
    extra_depts = (
        Department.objects.filter(institute_semester=sem).exclude(pk=obj.department_id).order_by('name')
        if sem and is_super_admin(request)
        else Department.objects.none()
    )
    current_extra_ids = set(
        FacultyDepartmentMembership.objects.filter(faculty=obj)
        .exclude(department_id=obj.department_id)
        .values_list('department_id', flat=True)
    )
    show_portal_merge = is_super_admin(request) and not obj.user_id
    portal_merge_candidates = (
        list(
            Faculty.objects.exclude(pk=obj.pk)
            .filter(portal_canonical__isnull=True)
            .select_related('department')
            .order_by('department__name', 'full_name')
        )
        if show_portal_merge
        else []
    )
    if request.method == 'POST':
        obj.full_name = request.POST.get('full_name', '').strip() or obj.full_name
        obj.short_name = request.POST.get('short_name', '').strip() or obj.short_name
        obj.email = request.POST.get('email', '').strip()
        obj.mobile_no = request.POST.get('mobile_no', '').strip()[: Faculty._meta.get_field('mobile_no').max_length]
        raw_doj = request.POST.get('date_of_joining', '').strip()
        if raw_doj:
            try:
                obj.date_of_joining = datetime.strptime(raw_doj, '%Y-%m-%d').date()
            except ValueError:
                messages.warning(request, 'Date of joining was not updated (invalid date).')
        else:
            obj.date_of_joining = None
        if is_super_admin(request):
            if obj.user_id:
                obj.portal_canonical = None
            else:
                raw_pc = (request.POST.get('portal_canonical_id') or '').strip()
                if raw_pc.isdigit():
                    cid = int(raw_pc)
                    tgt = Faculty.objects.filter(pk=cid).exclude(pk=obj.pk).first()
                    if tgt and not tgt.portal_canonical_id:
                        obj.portal_canonical = tgt
                    else:
                        obj.portal_canonical = None
                else:
                    obj.portal_canonical = None
        obj.save()
        if is_super_admin(request) and sem:
            raw_ids = [x for x in request.POST.getlist('extra_department_ids') if str(x).strip().isdigit()]
            want = {int(x) for x in raw_ids if int(x) != obj.department_id}
            valid = set(extra_depts.values_list('pk', flat=True))
            want &= valid
            FacultyDepartmentMembership.objects.filter(faculty=obj).exclude(
                department_id=obj.department_id
            ).delete()
            for eid in want:
                FacultyDepartmentMembership.objects.get_or_create(faculty=obj, department_id=eid)
        messages.success(request, 'Faculty updated.')
        return redirect('core:faculty_list')
    return render(
        request,
        'core/admin/faculty_form.html',
        {
            'obj': obj,
            'form_type': 'edit',
            'extra_departments': extra_depts,
            'current_extra_department_ids': current_extra_ids,
            'show_extra_departments': extra_depts.exists(),
            'show_portal_merge': show_portal_merge,
            'portal_merge_candidates': portal_merge_candidates,
        },
    )


@login_required
def faculty_delete(request, pk):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    obj = get_object_or_404(Faculty, pk=pk)
    dept = get_admin_department(request)
    if dept and obj.department != dept and not faculty_has_department_access(obj, dept):
        messages.error(request, 'You can only manage faculties in your department.')
        return redirect('core:faculty_list')
    name = obj.full_name
    obj.delete()
    messages.success(request, f'Faculty "{name}" deleted.')
    return redirect('core:faculty_list')


def _faculty_excel_normalize_header(val):
    if val is None:
        return ''
    return str(val).strip().lower().replace(' ', '_').replace('-', '_')


def _sanitize_faculty_import_doj_text(s):
    """Strip labels like 'DOJ :' / 'Date of joining -' before parsing."""
    t = str(s).strip()
    if not t:
        return ''
    t = re.sub(
        r'^(?:doj|date\s*of\s*joining|joining\s*date|join\s*date)\s*[:.\-–—]?\s*',
        '',
        t,
        flags=re.I,
    ).strip()
    return t


def _parse_faculty_d_month_y_string(s):
    """Parse '1-Jul-2024', '14-Jul-2010', '01/Jul/2019' (1- or 2-digit day; 3-letter or full month)."""
    m = re.match(r'^(\d{1,2})[-/]([A-Za-z]+)[-/](\d{4})$', (s or '').strip(), re.I)
    if not m:
        return None
    day, mon_word, yr = int(m.group(1)), m.group(2).strip(), m.group(3)
    day_p = f'{day:02d}'
    mw = mon_word
    candidates = []
    if len(mw) >= 3:
        candidates.append(mw[:3].title())
    candidates.append(mw.title())
    seen = set()
    for mon in candidates:
        if mon in seen:
            continue
        seen.add(mon)
        for fmt in ('%d-%b-%Y', '%d-%B-%Y'):
            try:
                return datetime.strptime(f'{day_p}-{mon}-{yr}', fmt).date()
            except ValueError:
                continue
    return None


def _parse_faculty_doj_cell(value):
    """Parse date-of-joining from Excel/CSV cell (date, datetime, serial, or string)."""
    if value is None or value == '':
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            dt = openpyxl_from_excel(float(value))
            return dt.date() if isinstance(dt, datetime) else dt
        except Exception:
            pass
    s = _sanitize_faculty_import_doj_text(str(value).strip())
    if not s:
        return None
    parsed_my = _parse_faculty_d_month_y_string(s)
    if parsed_my:
        return parsed_my
    for fmt in ('%Y-%m-%d', '%d-%m-%Y', '%d/%m/%Y', '%m/%d/%Y', '%Y/%m/%d', '%d-%b-%Y', '%d-%B-%Y'):
        try:
            return datetime.strptime(s[:48].strip(), fmt).date()
        except ValueError:
            continue
    try:
        return _parse_faculty_doj_cell(float(s.replace(',', '.')))
    except (ValueError, TypeError):
        return None


def _sanitize_faculty_import_mobile(raw, max_len=20):
    """Extract digits from cells like 'Mb. : 9408754787' or '+91 98765 43210'."""
    if raw is None:
        return ''
    s = str(raw).strip()
    if not s:
        return ''
    s = re.sub(
        r'^(?:mb\.?|mob\.?|mobile|phone|cell|contact|tel)\s*[:.\-–—]?\s*',
        '',
        s,
        flags=re.I,
    ).strip()
    digits = re.sub(r'\D', '', s)
    if not digits:
        return ''
    if len(digits) >= 10:
        digits = digits[-10:]
    return digits[:max_len]


def _faculty_upload_load_matrix(uploaded_file):
    """
    Read first worksheet / CSV into a list of rows (each row is a tuple).
    Supports .xlsx, .xlsm, .xls, and .csv.
    """
    name = (uploaded_file.name or '').lower()
    raw = uploaded_file.read()
    if name.endswith('.csv'):
        text = raw.decode('utf-8-sig', errors='replace')
        reader = csv.reader(StringIO(text))
        return [tuple(row) for row in reader]
    if name.endswith('.xlsx') or name.endswith('.xlsm'):
        wb = openpyxl.load_workbook(BytesIO(raw), read_only=True, data_only=True)
        try:
            ws = wb.active
            return [tuple(r) for r in ws.iter_rows(values_only=True)]
        finally:
            wb.close()
    if name.endswith('.xls'):
        import xlrd

        book = xlrd.open_workbook(file_contents=raw)
        sheet = book.sheet_by_index(0)
        rows = []
        for ri in range(sheet.nrows):
            row = []
            for ci in range(sheet.ncols):
                cell = sheet.cell(ri, ci)
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        from xlrd.xldate import xldate_as_datetime

                        row.append(xldate_as_datetime(cell.value, book.datemode).date())
                    except Exception:
                        row.append(cell.value)
                else:
                    row.append(cell.value)
            rows.append(tuple(row))
        return rows
    raise ValueError('Use a .xlsx, .xlsm, .xls, or .csv file.')


def _faculty_excel_column_indices(header_row):
    """Map header row to column indices. Required: full + short."""
    headers = [_faculty_excel_normalize_header(c) for c in (header_row or [])]
    i_full = i_short = i_email = i_mobile = i_doj = None
    for i, h in enumerate(headers):
        if h in ('short_name', 'shortname', 'initials', 'faculty_short', 'initial', 'code'):
            i_short = i
        elif h in ('email', 'e_mail', 'email_id', 'mail'):
            i_email = i
        elif h in (
            'mobile',
            'mobile_no',
            'mobile_number',
            'phone',
            'phone_no',
            'phone_number',
            'contact',
            'cell',
            'contact_no',
        ):
            i_mobile = i
        elif h in ('doj', 'date_of_joining', 'joining_date', 'date_of_join', 'join_date'):
            i_doj = i
        elif h in ('full_name', 'fullname', 'faculty_name', 'name_of_faculty', 'professor_name'):
            i_full = i
        elif h == 'name' and i_full is None:
            i_full = i
    return i_full, i_short, i_email, i_mobile, i_doj


@login_required
def faculty_upload_excel_template(request):
    """Small .xlsx with header row for bulk faculty import."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if not get_admin_department(request):
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    wb = Workbook()
    ws = wb.active
    ws.title = 'Faculties'
    ws.append(['full_name', 'short_name', 'email', 'mobile_no', 'doj'])
    ws.append(['Example: Dr. A. B. Sample', 'ABS', '', '9876543210', '2020-07-01'])
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    resp = HttpResponse(
        buf.read(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    resp['Content-Disposition'] = 'attachment; filename="faculty_upload_template.xlsx"'
    return resp


@login_required
def faculty_upload_excel(request):
    """Bulk create or update faculty rows for the current admin department from .xlsx, .xlsm, .xls, or .csv."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')

    if request.method == 'POST':
        uploaded = request.FILES.get('excel_file')
        if not uploaded:
            messages.error(request, 'Select a file.')
            return redirect('core:faculty_upload_excel')
        name_l = (uploaded.name or '').lower()
        if not (
            name_l.endswith('.xlsx')
            or name_l.endswith('.xlsm')
            or name_l.endswith('.xls')
            or name_l.endswith('.csv')
        ):
            messages.error(request, 'Upload a .xlsx, .xlsm, .xls, or .csv file.')
            return redirect('core:faculty_upload_excel')
        try:
            matrix = _faculty_upload_load_matrix(uploaded)
        except Exception as e:
            messages.error(request, f'Could not read the file: {e}')
            return redirect('core:faculty_upload_excel')
        if not matrix:
            messages.error(request, 'The file has no rows.')
            return redirect('core:faculty_upload_excel')
        header = matrix[0]
        rows_iter = matrix[1:]
        i_full, i_short, i_email, i_mobile, i_doj = _faculty_excel_column_indices(header)
        if i_short is None:
            messages.error(
                request,
                'Missing a short-name column. Use a header such as: short_name, initials, or code.',
            )
            return redirect('core:faculty_upload_excel')
        if i_full is None:
            messages.error(
                request,
                'Missing a full-name column. Use: full_name, faculty_name, or name.',
            )
            return redirect('core:faculty_upload_excel')

        try:
            created = updated = skipped = 0
            row_messages = []
            sn_max = Faculty._meta.get_field('short_name').max_length
            fn_max = Faculty._meta.get_field('full_name').max_length
            mob_max = Faculty._meta.get_field('mobile_no').max_length

            def cell(row, idx):
                if idx is None or idx >= len(row):
                    return ''
                v = row[idx]
                if v is None:
                    return ''
                return str(v).strip()

            with transaction.atomic():
                for row_num, row in enumerate(rows_iter, start=2):
                    if not row:
                        continue
                    sn = cell(row, i_short)[:sn_max]
                    fn = cell(row, i_full)[:fn_max]
                    em_raw = cell(row, i_email) if i_email is not None else ''
                    if not sn and not fn:
                        continue
                    if not sn:
                        skipped += 1
                        row_messages.append(f'Row {row_num}: missing short name, skipped.')
                        continue
                    if not fn:
                        skipped += 1
                        row_messages.append(f'Row {row_num}: missing full name for "{sn}", skipped.')
                        continue
                    email_val = ''
                    if em_raw:
                        try:
                            validate_email(em_raw)
                            email_val = em_raw
                        except ValidationError:
                            row_messages.append(f'Row {row_num}: invalid email for "{sn}", left unchanged.')

                    mobile_val = ''
                    if i_mobile is not None:
                        raw_m = row[i_mobile] if i_mobile < len(row) else None
                        mobile_val = _sanitize_faculty_import_mobile(raw_m, mob_max)

                    doj_parsed = None
                    doj_from_file = False
                    if i_doj is not None:
                        raw_doj_cell = row[i_doj] if i_doj < len(row) else None
                        if raw_doj_cell is not None:
                            if isinstance(raw_doj_cell, str) and raw_doj_cell.strip() == '':
                                raw_doj_cell = None
                        if raw_doj_cell is not None:
                            doj_from_file = True
                            doj_parsed = _parse_faculty_doj_cell(raw_doj_cell)
                            if doj_parsed is None:
                                row_messages.append(f'Row {row_num}: could not parse DOJ for "{sn}", left unchanged.')

                    obj, is_new = Faculty.objects.get_or_create(
                        department=dept,
                        short_name=sn,
                        defaults={
                            'full_name': fn,
                            'email': email_val,
                            'mobile_no': mobile_val,
                            'date_of_joining': doj_parsed if (doj_from_file and doj_parsed is not None) else None,
                        },
                    )
                    if is_new:
                        created += 1
                    else:
                        u_fields = []
                        if fn and obj.full_name != fn:
                            obj.full_name = fn
                            u_fields.append('full_name')
                        if email_val and obj.email != email_val:
                            obj.email = email_val
                            u_fields.append('email')
                        if i_mobile is not None and mobile_val != obj.mobile_no:
                            obj.mobile_no = mobile_val
                            u_fields.append('mobile_no')
                        if doj_from_file and doj_parsed is not None and obj.date_of_joining != doj_parsed:
                            obj.date_of_joining = doj_parsed
                            u_fields.append('date_of_joining')
                        if u_fields:
                            obj.save(update_fields=u_fields)
                            updated += 1
            msg = f'Import finished: {created} added, {updated} updated.'
            if skipped:
                msg += f' {skipped} row(s) skipped.'
            messages.success(request, msg)
            for line in row_messages[:12]:
                messages.warning(request, line)
            if len(row_messages) > 12:
                messages.warning(
                    request,
                    f'…and {len(row_messages) - 12} more row messages (see recent warnings).',
                )
        except Exception as e:
            messages.error(request, f'Could not import the file: {e}')
        return redirect('core:faculty_list')

    return render(request, 'core/admin/faculty_upload_excel.html', {'department': dept})


@login_required
def generate_credentials_choice(request):
    """Choose whether to generate credentials for Students or Faculty."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first from Dashboard.')
        return redirect('core:admin_dashboard')
    ctx = {'department': dept}
    return render(request, 'core/admin/generate_credentials_choice.html', ctx)


@login_required
def faculty_generate_credentials(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first from Dashboard.')
        return redirect('core:admin_dashboard')

    if request.method == 'POST':
        if request.POST.get('action') in ('reset_passwords', 'reset_and_send_email'):
            faculties_with_user = Faculty.objects.filter(department=dept, user__isnull=False).select_related('user').order_by('short_name')
            if not faculties_with_user.exists():
                messages.warning(request, 'No faculty with credentials to reset.')
                return redirect('core:faculty_generate_credentials')
            rows = []
            for faculty in faculties_with_user:
                password = str(random.randint(0, 9999)).zfill(4)
                faculty.user.set_password(password)
                faculty.user.save()
                rows.append({
                    'department': dept.name,
                    'full_name': faculty.full_name,
                    'short_name': faculty.short_name,
                    'username': faculty.user.username,
                    'password': password,
                    'email': (faculty.email or getattr(faculty.user, 'email', '') or '').strip(),
                })
            cred_dir = os.path.join(settings.MEDIA_ROOT, 'credentials')
            os.makedirs(cred_dir, exist_ok=True)
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            safe_dept = re.sub(r'[^\w\-]', '_', dept.name)[:50]
            filename = f'faculty_credentials_reset_{safe_dept}_{timestamp}.csv'
            filepath = os.path.join(cred_dir, filename)
            with open(filepath, 'w', newline='', encoding='utf-8') as f:
                w = csv.DictWriter(f, fieldnames=['department', 'full_name', 'short_name', 'username', 'password', 'email'])
                w.writeheader()
                w.writerows(rows)
            if request.POST.get('action') == 'reset_and_send_email':
                login_url = (settings.SITE_URL + reverse('accounts:login')) if settings.SITE_URL else request.build_absolute_uri(reverse('accounts:login'))
                sent = 0
                skipped = []
                for row in rows:
                    email = row.get('email', '').strip()
                    if not email:
                        skipped.append(row.get('full_name', 'Unknown'))
                        continue
                    html = render(request, 'core/admin/email_faculty_credentials.html', {
                        'full_name': row.get('full_name', 'User'),
                        'username': row.get('username', ''),
                        'password': row.get('password', ''),
                        'login_url': login_url,
                    }).content.decode('utf-8')
                    try:
                        plain_msg = f"Username: {row.get('username', '')}\nPassword: {row.get('password', '')}\n\nSign in at: {login_url}\n\nKeep these credentials secure. Use Change Password on the login page to reset."
                        send_mail(
                            subject='Your LJIET Attendance Portal Login Credentials',
                            message=plain_msg,
                            from_email=settings.DEFAULT_FROM_EMAIL,
                            recipient_list=[email],
                            html_message=html,
                            fail_silently=False,
                        )
                        sent += 1
                    except Exception:
                        skipped.append(row.get('full_name', 'Unknown'))
                if sent:
                    messages.success(request, f'Passwords reset. Email sent to {sent} faculty with their new username and password.')
                if skipped:
                    messages.warning(request, f'Could not email {len(skipped)} (no email or failed): {", ".join(skipped[:5])}{"..." if len(skipped) > 5 else ""}')
            else:
                messages.success(request, f'Passwords reset for {len(rows)} faculty. Download the file below — it contains the new passwords.')
            request.session['credentials_filename'] = filename
            request.session['credentials_count'] = len(rows)
            request.session['credentials_type'] = 'faculty'
            return redirect('core:credentials_result')

        faculties_without_user = Faculty.objects.filter(department=dept, user__isnull=True).order_by('short_name')
        if not faculties_without_user.exists():
            messages.warning(request, 'All faculties in this department already have login credentials.')
            return redirect('core:generate_credentials_choice')

        rows = []
        for faculty in faculties_without_user:
            base_username = (faculty.short_name or 'f').strip().lower()
            base_username = re.sub(r'[^\w]', '', base_username)[:30] or 'f'
            username = base_username
            if User.objects.filter(username=username).exists():
                username = f"{base_username}{faculty.id}"
            while User.objects.filter(username=username).exists():
                username = f"{base_username}{faculty.id}_{random.randint(100, 999)}"
            password = str(random.randint(0, 9999)).zfill(4)
            user = User.objects.create_user(username=username, password=password)
            faculty.user = user
            faculty.save()
            UserRole.objects.get_or_create(user=user, defaults={'role': 'faculty'})
            rows.append({
                'department': dept.name,
                'full_name': faculty.full_name,
                'short_name': faculty.short_name,
                'username': username,
                'password': password,
                'email': faculty.email or '',
            })

        cred_dir = os.path.join(settings.MEDIA_ROOT, 'credentials')
        os.makedirs(cred_dir, exist_ok=True)
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        safe_dept = re.sub(r'[^\w\-]', '_', dept.name)[:50]
        filename = f'faculty_credentials_{safe_dept}_{timestamp}.csv'
        filepath = os.path.join(cred_dir, filename)

        with open(filepath, 'w', newline='', encoding='utf-8') as f:
            w = csv.DictWriter(f, fieldnames=['department', 'full_name', 'short_name', 'username', 'password', 'email'])
            w.writeheader()
            w.writerows(rows)

        request.session['credentials_filename'] = filename
        request.session['credentials_count'] = len(rows)
        request.session['credentials_type'] = 'faculty'
        messages.success(request, f'Credentials generated for {len(rows)} faculty. Download and store the file securely.')
        return redirect('core:credentials_result')

    faculties_without = Faculty.objects.filter(department=dept, user__isnull=True).count()
    faculties_total = Faculty.objects.filter(department=dept).count()
    ctx = {'department': dept, 'faculties_without': faculties_without, 'faculties_total': faculties_total}
    return render(request, 'core/admin/faculty_generate_credentials.html', ctx)


@login_required
def student_generate_credentials(request):
    """Generate login credentials for students: username = enrollment number, password = 4-digit random."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first from Dashboard.')
        return redirect('core:admin_dashboard')

    if request.method == 'POST':
        students_without_user = Student.objects.filter(department=dept, user__isnull=True).select_related('batch').annotate(roll_no_int=Cast('roll_no', IntegerField())).order_by('batch__name', 'roll_no_int', 'roll_no')
        if not students_without_user.exists():
            messages.warning(request, 'All students in this department already have login credentials.')
            return redirect('core:generate_credentials_choice')

        rows = []
        for student in students_without_user:
            base_username = (student.enrollment_no or '').strip()
            if not base_username:
                base_username = f'stu{student.id}'
            base_username = re.sub(r'[^\w]', '', base_username)[:30] or f'stu{student.id}'
            username = base_username
            if User.objects.filter(username=username).exists():
                username = f"{base_username}_{student.id}"
            while User.objects.filter(username=username).exists():
                username = f"{base_username}_{student.id}_{random.randint(100, 999)}"
            password = str(random.randint(0, 9999)).zfill(4)
            user = User.objects.create_user(username=username, password=password)
            student.user = user
            student.save()
            UserRole.objects.get_or_create(user=user, defaults={'role': 'student'})
            rows.append({
                'department': dept.name,
                'batch': student.batch.name,
                'roll_no': student.roll_no,
                'enrollment_no': student.enrollment_no or '',
                'name': student.name,
                'username': username,
                'password': password,
                'email': student.email or '',
            })

        cred_dir = os.path.join(settings.MEDIA_ROOT, 'credentials')
        os.makedirs(cred_dir, exist_ok=True)
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        safe_dept = re.sub(r'[^\w\-]', '_', dept.name)[:50]
        filename = f'student_credentials_{safe_dept}_{timestamp}.csv'
        filepath = os.path.join(cred_dir, filename)

        with open(filepath, 'w', newline='', encoding='utf-8') as f:
            w = csv.DictWriter(f, fieldnames=['department', 'batch', 'roll_no', 'enrollment_no', 'name', 'username', 'password', 'email'])
            w.writeheader()
            w.writerows(rows)

        request.session['credentials_filename'] = filename
        request.session['credentials_count'] = len(rows)
        request.session['credentials_type'] = 'student'
        messages.success(request, f'Credentials generated for {len(rows)} students. Download and store the file securely.')
        return redirect('core:credentials_result')

    students_without = Student.objects.filter(department=dept, user__isnull=True).count()
    students_total = Student.objects.filter(department=dept).count()
    ctx = {'department': dept, 'students_without': students_without, 'students_total': students_total}
    return render(request, 'core/admin/student_generate_credentials.html', ctx)


@login_required
def credentials_result(request):
    """Shared result page after generating faculty or student credentials."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    filename = request.session.pop('credentials_filename', None)
    count = request.session.pop('credentials_count', 0)
    cred_type = request.session.pop('credentials_type', 'faculty')
    if not filename:
        messages.info(request, 'No credentials file from this session.')
        return redirect('core:generate_credentials_choice')
    ctx = {'filename': filename, 'count': count, 'credentials_type': cred_type}
    return render(request, 'core/admin/credentials_result.html', ctx)


@login_required
def faculty_credentials_result(request):
    """Legacy URL: redirect to shared credentials result (session may already be consumed)."""
    return redirect('core:credentials_result')


@login_required
def download_credentials_file(request, filename):
    if not user_can_admin(request):
        raise Http404()
    if not filename or not re.match(r'^[a-zA-Z0-9_.\-]+\.csv$', filename):
        raise Http404()
    filepath = os.path.join(settings.MEDIA_ROOT, 'credentials', filename)
    if not os.path.isfile(filepath):
        raise Http404()
    with open(filepath, 'rb') as f:
        response = HttpResponse(f.read(), content_type='text/csv')
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response


@login_required
def download_credentials_excel(request, filename):
    """Download Excel from the credentials CSV (includes passwords - only available right after generation)."""
    if not user_can_admin(request):
        raise Http404()
    if not filename or not re.match(r'^[a-zA-Z0-9_.\-]+\.csv$', filename):
        raise Http404()
    filepath = os.path.join(settings.MEDIA_ROOT, 'credentials', filename)
    if not os.path.isfile(filepath):
        raise Http404()
    cred_type = 'Faculty' if 'faculty' in filename.lower() else 'Student'
    wb = Workbook()
    ws = wb.active
    ws.title = f'{cred_type} Credentials'
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    header_fill = PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid')
    header_font = Font(bold=True, color='FFFFFF')
    with open(filepath, 'r', encoding='utf-8-sig') as f:
        reader = csv.DictReader(f)
        rows = list(reader)
    if not rows:
        raise Http404()
    fieldnames = list(rows[0].keys())
    for c, h in enumerate(fieldnames, 1):
        cell = ws.cell(1, c, h.replace('_', ' ').title())
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
    for row_idx, row in enumerate(rows, 2):
        for col_idx, key in enumerate(fieldnames, 1):
            ws.cell(row_idx, col_idx, row.get(key, '')).border = thin_border
    for c in range(1, len(fieldnames) + 1):
        ws.column_dimensions[get_column_letter(c)].width = 18
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    xlsx_name = filename.replace('.csv', '.xlsx')
    resp = HttpResponse(bio.getvalue(), content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename="{xlsx_name}"'
    return resp


@login_required
def send_credentials_emails(request):
    """Send credentials email to each faculty/student from the CSV (after generation)."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if request.method != 'POST':
        return redirect('core:generate_credentials_choice')
    filename = request.POST.get('filename', '').strip()
    if not filename or not re.match(r'^[a-zA-Z0-9_.\-]+\.csv$', filename):
        messages.error(request, 'Invalid file.')
        return redirect('core:generate_credentials_choice')
    filepath = os.path.join(settings.MEDIA_ROOT, 'credentials', filename)
    if not os.path.isfile(filepath):
        messages.error(request, 'Credentials file not found.')
        return redirect('core:generate_credentials_choice')
    cred_type = 'faculty' if 'faculty' in filename.lower() else 'student'
    login_url = (settings.SITE_URL + reverse('accounts:login')) if settings.SITE_URL else request.build_absolute_uri(reverse('accounts:login'))
    sent = 0
    skipped = []
    try:
        with open(filepath, 'r', encoding='utf-8-sig') as f:
            reader = csv.DictReader(f)
            rows = list(reader)
        for row in rows:
            email = row.get('email', '').strip()
            if not email and cred_type == 'faculty':
                try:
                    user = User.objects.get(username=row.get('username', ''))
                    faculty = getattr(user, 'faculty_profile', None)
                    if faculty:
                        email = (faculty.email or getattr(user, 'email', '') or '').strip()
                except User.DoesNotExist:
                    pass
            if not email:
                skipped.append(row.get('full_name') or row.get('name', 'Unknown'))
                continue
            full_name = row.get('full_name') or row.get('name', 'User')
            username = row.get('username', '')
            password = row.get('password', '')
            if cred_type == 'faculty':
                html = render(request, 'core/admin/email_faculty_credentials.html', {
                    'full_name': full_name,
                    'username': username,
                    'password': password,
                    'login_url': login_url,
                }).content.decode('utf-8')
                subject = 'Your LJIET Attendance Portal Login Credentials'
            else:
                html = render(request, 'core/admin/email_student_credentials.html', {
                    'full_name': full_name,
                    'username': username,
                    'password': password,
                    'login_url': login_url,
                }).content.decode('utf-8')
                subject = 'Your LJIET Attendance Portal Login Credentials'
            try:
                plain_msg = f"Username: {username}\nPassword: {password}\n\nSign in at: {login_url}\n\nKeep these credentials secure. Use Change Password on the login page to reset."
                send_mail(
                    subject=subject,
                    message=plain_msg,
                    from_email=settings.DEFAULT_FROM_EMAIL,
                    recipient_list=[email],
                    html_message=html,
                    fail_silently=False,
                )
                sent += 1
            except Exception:
                skipped.append(full_name)
    except Exception as e:
        messages.error(request, f'Error: {e}')
        return redirect('core:generate_credentials_choice')
    if sent:
        messages.success(request, f'Email sent to {sent} {cred_type}(s).')
    if skipped:
        messages.warning(request, f'Skipped (no email or failed): {", ".join(skipped[:5])}{"..." if len(skipped) > 5 else ""}')
    return redirect('core:faculty_generate_credentials' if cred_type == 'faculty' else 'core:student_generate_credentials')


@login_required
def send_faculty_existing_emails(request):
    """Send username-only email to all faculty with credentials in the department."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:generate_credentials_choice')
    faculties = Faculty.objects.filter(department=dept, user__isnull=False).select_related('user')
    login_url = (settings.SITE_URL + reverse('accounts:login')) if settings.SITE_URL else request.build_absolute_uri(reverse('accounts:login'))
    sent = 0
    skipped = []
    for faculty in faculties:
        email = (faculty.email or getattr(faculty.user, 'email', '') or '').strip()
        if not email:
            skipped.append(faculty.full_name)
            continue
        html = render(request, 'core/admin/email_faculty_username_only.html', {
            'full_name': faculty.full_name,
            'username': faculty.user.username,
            'login_url': login_url,
        }).content.decode('utf-8')
        try:
            send_mail(
                subject='Your LJIET Attendance Portal Login',
                message='Please view this email in HTML format.',
                from_email=settings.DEFAULT_FROM_EMAIL,
                recipient_list=[email],
                html_message=html,
                fail_silently=False,
            )
            sent += 1
        except Exception:
            skipped.append(faculty.full_name)
    if sent:
        messages.success(request, f'Email sent to {sent} faculty.')
    if skipped:
        messages.warning(request, f'Skipped (no email or failed): {", ".join(skipped[:5])}{"..." if len(skipped) > 5 else ""}')
    return redirect('core:faculty_generate_credentials')


@login_required
def download_faculty_credentials_excel(request):
    """Download Excel of all faculty credentials (username, name, etc.) in the department. Passwords cannot be exported."""
    if not user_can_admin(request):
        raise Http404()
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first from Dashboard.')
        return redirect('core:generate_credentials_choice')
    faculties = Faculty.objects.filter(department=dept, user__isnull=False).select_related('user').order_by('short_name')
    wb = Workbook()
    ws = wb.active
    ws.title = 'Faculty Credentials'
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    header_fill = PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid')
    header_font = Font(bold=True, color='FFFFFF')
    headers = ['Department', 'Full Name', 'Short Name', 'Username', 'Password', 'Note']
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
    for row_idx, f in enumerate(faculties, 2):
        ws.cell(row_idx, 1, f.department.name).border = thin_border
        ws.cell(row_idx, 2, f.full_name).border = thin_border
        ws.cell(row_idx, 3, f.short_name or '').border = thin_border
        ws.cell(row_idx, 4, f.user.username).border = thin_border
        ws.cell(row_idx, 5, '—').border = thin_border  # Passwords are hashed, not retrievable
        ws.cell(row_idx, 6, 'Use Change Password on login page to reset.').border = thin_border
    ws.column_dimensions['A'].width = 18
    ws.column_dimensions['B'].width = 28
    ws.column_dimensions['C'].width = 14
    ws.column_dimensions['D'].width = 20
    ws.column_dimensions['E'].width = 12
    ws.column_dimensions['F'].width = 38
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    safe_dept = re.sub(r'[^\w\-]', '_', dept.name)[:50]
    fname = f'Faculty_Credentials_{safe_dept}.xlsx'
    resp = HttpResponse(bio.getvalue(), content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename="{fname}"'
    return resp


@login_required
def download_student_credentials_excel(request):
    """Download Excel of all student credentials (username, roll_no, name, etc.) in the department. Passwords cannot be exported."""
    if not user_can_admin(request):
        raise Http404()
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first from Dashboard.')
        return redirect('core:generate_credentials_choice')
    students = Student.objects.filter(department=dept, user__isnull=False).select_related('user', 'batch').annotate(roll_no_int=Cast('roll_no', IntegerField())).order_by('batch__name', 'roll_no_int', 'roll_no')
    wb = Workbook()
    ws = wb.active
    ws.title = 'Student Credentials'
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    header_fill = PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid')
    header_font = Font(bold=True, color='FFFFFF')
    headers = ['Department', 'Batch', 'Roll No', 'Enrollment No', 'Name', 'Username', 'Note']
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
    for row_idx, s in enumerate(students, 2):
        ws.cell(row_idx, 1, s.department.name).border = thin_border
        ws.cell(row_idx, 2, s.batch.name).border = thin_border
        ws.cell(row_idx, 3, s.roll_no).border = thin_border
        ws.cell(row_idx, 4, s.enrollment_no or '').border = thin_border
        ws.cell(row_idx, 5, s.name).border = thin_border
        ws.cell(row_idx, 6, s.user.username).border = thin_border
        ws.cell(row_idx, 7, 'Password set at creation. Use Change Password to reset.').border = thin_border
    ws.column_dimensions['A'].width = 18
    ws.column_dimensions['B'].width = 12
    ws.column_dimensions['C'].width = 12
    ws.column_dimensions['D'].width = 18
    ws.column_dimensions['E'].width = 28
    ws.column_dimensions['F'].width = 20
    ws.column_dimensions['G'].width = 42
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    safe_dept = re.sub(r'[^\w\-]', '_', dept.name)[:50]
    fname = f'Student_Credentials_{safe_dept}.xlsx'
    resp = HttpResponse(bio.getvalue(), content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename="{fname}"'
    return resp


# ---------- Admin: Students ----------

@login_required
def student_list(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    batch_id = request.GET.get('batch')
    q = request.GET.get('q', '').strip()
    students = Student.objects.filter(department=dept) if dept else Student.objects.none()
    if batch_id and dept:
        students = students.filter(batch_id=batch_id)
    if q:
        from django.db.models import Q
        students = students.filter(
            Q(roll_no__icontains=q)
            | Q(name__icontains=q)
            | Q(enrollment_no__icontains=q)
            | Q(merit_number__icontains=q)
            | Q(branch__icontains=q)
        )
    students = students.select_related('batch', 'mentor').annotate(
        roll_no_int=Cast('roll_no', IntegerField())
    ).order_by('batch__name', 'roll_no_int', 'roll_no')
    from django.core.paginator import Paginator
    paginator = Paginator(students, 25)
    page = request.GET.get('page', 1)
    try:
        page_obj = paginator.page(int(page))
    except (ValueError, Paginator.EmptyPage):
        page_obj = paginator.page(1)
    batches = Batch.objects.filter(department=dept) if dept else []
    ctx = {
        'students': page_obj,
        'page_obj': page_obj,
        'batches': batches,
        'department': dept,
        'selected_batch_id': batch_id,
        'search_q': q,
    }
    return render(request, 'core/admin/student_list.html', ctx)


@login_required
def student_upload(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    batches = Batch.objects.filter(department=dept)
    if request.method == 'POST':
        batch_id = request.POST.get('batch')
        file = request.FILES.get('file')
        if not batch_id or not file:
            messages.error(request, 'Select batch and upload CSV. See format info for required columns.')
            return redirect('core:student_upload')
        batch = Batch.objects.filter(pk=batch_id, department=dept).first()
        if not batch:
            messages.error(request, 'Invalid batch.')
            return redirect('core:student_upload')
        try:
            decoded = file.read().decode('utf-8-sig')
            reader = csv.DictReader(decoded.splitlines())
            rows = []
            faculties = list(Faculty.objects.filter(department=dept))

            def get_col(row, *names):
                for n in names:
                    for k in row:
                        if k.strip().lower().replace(' ', '_') == n.lower().replace(' ', '_'):
                            return (row.get(k) or '').strip()
                return ''

            for row in reader:
                rn = get_col(row, 'roll_no', 'roll no')
                nm = get_col(row, 'name')
                en = get_col(row, 'enrollment_no', 'enrollment no')
                br = get_col(row, 'branch')
                mentor_val = get_col(row, 'mentor')
                student_phone = get_col(row, 'student_phone_number', 'student phone number', 'student_phone')
                parents_contact = get_col(row, 'parents_contact_number', 'parents contact number', 'parents_contact')
                merit = get_col(
                    row,
                    'merit_number',
                    'merit_no',
                    'merit no',
                    'merit',
                    'acpc_merit',
                    'acpc merit',
                )
                mentor = None
                if mentor_val:
                    for f in faculties:
                        if mentor_val.lower() in (f.short_name.lower(), f.full_name.lower()):
                            mentor = f
                            break
                if rn and nm:
                    rows.append({
                        'roll_no': rn,
                        'name': nm,
                        'enrollment_no': en,
                        'merit_number': (merit or '')[:64],
                        'branch': (br or '')[:80],
                        'mentor': mentor,
                        'student_phone_number': student_phone,
                        'parents_contact_number': parents_contact,
                    })
            if not rows:
                messages.error(request, 'No valid rows (need roll_no, name).')
                return redirect('core:student_upload')
            from core.admission_views import copy_admission_draft_to_student, find_admission_draft
            from core.sif_enrollment_transfer import migrate_sif_by_enrollment_to_new_student

            Student.objects.filter(department=dept, batch=batch).delete()
            n_prefill = 0
            n_sif_carry = 0
            for r in rows:
                st = Student.objects.create(
                    department=dept,
                    batch=batch,
                    roll_no=r['roll_no'],
                    name=r['name'],
                    enrollment_no=r.get('enrollment_no', ''),
                    merit_number=r.get('merit_number') or '',
                    branch=r.get('branch', ''),
                    mentor=r.get('mentor'),
                    student_phone_number=r.get('student_phone_number', ''),
                    parents_contact_number=r.get('parents_contact_number', ''),
                )
                draft = find_admission_draft(dept, r.get('merit_number', ''))
                if draft and copy_admission_draft_to_student(st, draft):
                    n_prefill += 1
                moved, _donor = migrate_sif_by_enrollment_to_new_student(st)
                if moved:
                    n_sif_carry += 1
            extra = f' · {n_prefill} student(s) pre-filled from admission SIF (merit match).' if n_prefill else ''
            extra += (
                f' · {n_sif_carry} student(s): SIF copied from another department by same enrollment '
                f'(removed from old student rows).'
                if n_sif_carry
                else ''
            )
            messages.success(request, f'{len(rows)} students uploaded for {batch.name}.{extra}')
            return redirect('core:student_list')
        except Exception as e:
            messages.error(request, str(e))
    ctx = {'batches': batches, 'department': dept}
    return render(request, 'core/admin/student_upload.html', ctx)


@login_required
def student_add(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    batches = Batch.objects.filter(department=dept)
    faculties = Faculty.objects.filter(department=dept).order_by('short_name')
    if request.method == 'POST':
        roll_no = request.POST.get('roll_no', '').strip()
        name = request.POST.get('name', '').strip()
        batch_id = request.POST.get('batch_id', '').strip()
        enrollment_no = request.POST.get('enrollment_no', '').strip()
        merit_number = (request.POST.get('merit_number') or '').strip()[:64]
        mentor_id = request.POST.get('mentor_id', '').strip()
        student_phone = request.POST.get('student_phone_number', '').strip()
        parents_contact = request.POST.get('parents_contact_number', '').strip()
        branch = request.POST.get('branch', '').strip()[:80]
        if not roll_no or not name or not batch_id:
            messages.error(request, 'Roll No, Name, and Batch are required.')
            return redirect('core:student_add')
        batch = Batch.objects.filter(pk=batch_id, department=dept).first()
        if not batch:
            messages.error(request, 'Invalid batch.')
            return redirect('core:student_add')
        if Student.objects.filter(department=dept, batch=batch, roll_no=roll_no).exists():
            messages.error(request, f'Student with roll no {roll_no} already exists in batch {batch.name}.')
            return redirect('core:student_add')
        mentor = Faculty.objects.filter(pk=mentor_id, department=dept).first() if mentor_id else None
        st = Student.objects.create(
            department=dept,
            batch=batch,
            roll_no=roll_no,
            name=name,
            enrollment_no=enrollment_no,
            merit_number=merit_number,
            branch=branch,
            mentor=mentor,
            student_phone_number=student_phone,
            parents_contact_number=parents_contact,
        )
        from core.admission_views import copy_admission_draft_to_student, find_admission_draft
        from core.sif_enrollment_transfer import migrate_sif_by_enrollment_to_new_student

        d = find_admission_draft(dept, merit_number)
        if d and copy_admission_draft_to_student(st, d):
            msg = f'Student {name} added. First SIF pages filled from admission draft (merit match).'
        else:
            msg = f'Student {name} added.'
        moved, donor = migrate_sif_by_enrollment_to_new_student(st)
        if moved and donor:
            msg += f' SIF: {moved} section(s) moved from {donor.department.name} (same enrollment; cleared there).'
        messages.success(request, msg)
        return redirect('core:student_list')
    ctx = {'batches': batches, 'faculties': faculties, 'department': dept}
    return render(request, 'core/admin/student_form.html', {'form_type': 'add', **ctx})


@login_required
def student_edit(request, pk):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    obj = get_object_or_404(Student, pk=pk)
    dept = get_admin_department(request)
    if dept and obj.department != dept:
        messages.error(request, 'You can only edit students in your department.')
        return redirect('core:student_list')
    batches = Batch.objects.filter(department=obj.department)
    faculties = Faculty.objects.filter(department=obj.department).order_by('short_name')
    if request.method == 'POST':
        roll_no = request.POST.get('roll_no', '').strip()
        name = request.POST.get('name', '').strip()
        batch_id = request.POST.get('batch_id', '').strip()
        enrollment_no = request.POST.get('enrollment_no', '').strip()
        merit_number = (request.POST.get('merit_number') or '').strip()[:64]
        mentor_id = request.POST.get('mentor_id', '').strip()
        student_phone = request.POST.get('student_phone_number', '').strip()
        parents_contact = request.POST.get('parents_contact_number', '').strip()
        branch = request.POST.get('branch', '').strip()[:80]
        if not roll_no or not name or not batch_id:
            messages.error(request, 'Roll No, Name, and Batch are required.')
            return redirect('core:student_edit', pk=pk)
        batch = Batch.objects.filter(pk=batch_id, department=obj.department).first()
        if not batch:
            messages.error(request, 'Invalid batch.')
            return redirect('core:student_edit', pk=pk)
        dup = Student.objects.filter(department=obj.department, batch=batch, roll_no=roll_no).exclude(pk=pk)
        if dup.exists():
            messages.error(request, f'Student with roll no {roll_no} already exists in batch {batch.name}.')
            return redirect('core:student_edit', pk=pk)
        mentor = Faculty.objects.filter(pk=mentor_id, department=obj.department).first() if mentor_id else None
        obj.roll_no = roll_no
        obj.name = name
        obj.merit_number = merit_number
        obj.batch = batch
        obj.enrollment_no = enrollment_no
        obj.branch = branch
        obj.mentor = mentor
        obj.student_phone_number = student_phone
        obj.parents_contact_number = parents_contact
        obj.save()
        from core.admission_views import copy_admission_draft_to_student, find_admission_draft
        from core.sif_enrollment_transfer import migrate_sif_by_enrollment_to_new_student

        d = find_admission_draft(obj.department, merit_number)
        if d and copy_admission_draft_to_student(obj, d):
            msg = 'Student updated. First SIF pages refreshed from admission draft (merit match).'
        else:
            msg = 'Student updated.'
        moved, donor = migrate_sif_by_enrollment_to_new_student(obj)
        if moved and donor:
            msg += f' SIF: {moved} section(s) moved from {donor.department.name} (same enrollment; cleared there).'
        messages.success(request, msg)
        return redirect('core:student_list')
    ctx = {'obj': obj, 'batches': batches, 'faculties': faculties, 'department': obj.department}
    return render(request, 'core/admin/student_form.html', {'form_type': 'edit', **ctx})


@login_required
def student_delete(request, pk):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    obj = get_object_or_404(Student, pk=pk)
    dept = get_admin_department(request)
    if dept and obj.department != dept:
        messages.error(request, 'You can only manage students in your department.')
        return redirect('core:student_list')
    name = obj.name
    obj.delete()
    messages.success(request, f'Student "{name}" deleted.')
    return redirect('core:student_list')


# ---------- Admin: Schedule ----------

@login_required
def schedule_list(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    today = datetime.now().date()
    slots = sorted(
        _effective_slots_for_date(dept, today),
        key=lambda s: (s.day or '', s.time_slot or '')
    ) if dept else []
    ctx = {'slots': slots, 'department': dept}
    return render(request, 'core/admin/schedule_list.html', ctx)


@login_required
def schedule_add(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    if request.method == 'POST':
        faculty_id = request.POST.get('faculty')
        subject_id = request.POST.get('subject')
        batch_id = request.POST.get('batch')
        day = request.POST.get('day', '').strip()
        time_slot = request.POST.get('time_slot', '').strip()
        if faculty_id and subject_id and batch_id and day and time_slot:
            faculty = Faculty.objects.filter(pk=faculty_id).first()
            if faculty and not faculty_has_department_access(faculty, dept):
                faculty = None
            subject = Subject.objects.filter(pk=subject_id, department=dept).first()
            batch = Batch.objects.filter(pk=batch_id, department=dept).first()
            if faculty and subject and batch:
                ScheduleSlot.objects.get_or_create(
                    department=dept, batch=batch, day=day, time_slot=time_slot,
                    effective_from=datetime.now().date(),
                    defaults={'faculty': faculty, 'subject': subject}
                )
                messages.success(request, 'Schedule slot added.')
                return redirect('core:schedule_list')
    faculties = faculty_queryset_for_department_listing(dept)
    subjects = Subject.objects.filter(department=dept)
    batches = Batch.objects.filter(department=dept)
    days = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']
    ctx = {
        'department': dept, 'faculties': faculties, 'subjects': subjects,
        'batches': batches, 'days': days, 'slot': None,
    }
    return render(request, 'core/admin/schedule_form.html', ctx)


@login_required
def schedule_delete(request, pk):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    slot = get_object_or_404(ScheduleSlot, pk=pk)
    if slot.department != dept:
        messages.error(request, 'You can only manage schedule for your selected department.')
        return redirect('core:schedule_list')
    slot.delete()
    messages.success(request, 'Slot removed.')
    return redirect('core:schedule_list')


@login_required
def schedule_edit(request, pk):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    slot = get_object_or_404(ScheduleSlot, pk=pk)
    if slot.department != dept:
        messages.error(request, 'You can only edit schedule for your selected department.')
        return redirect('core:schedule_list')
    if request.method == 'POST':
        faculty_id = request.POST.get('faculty')
        subject_id = request.POST.get('subject')
        batch_id = request.POST.get('batch')
        day = request.POST.get('day', '').strip()
        time_slot = request.POST.get('time_slot', '').strip()
        if faculty_id and subject_id and batch_id and day and time_slot:
            faculty = Faculty.objects.filter(pk=faculty_id).first()
            if faculty and not faculty_has_department_access(faculty, dept):
                faculty = None
            subject = Subject.objects.filter(pk=subject_id, department=dept).first()
            batch = Batch.objects.filter(pk=batch_id, department=dept).first()
            if faculty and subject and batch:
                slot.faculty = faculty
                slot.subject = subject
                slot.batch = batch
                slot.day = day
                slot.time_slot = time_slot
                slot.save()
                messages.success(request, 'Schedule slot updated.')
                return redirect('core:schedule_list')
    faculties = faculty_queryset_for_department_listing(dept)
    subjects = Subject.objects.filter(department=dept)
    batches = Batch.objects.filter(department=dept)
    days = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']
    ctx = {
        'slot': slot,
        'department': dept,
        'faculties': faculties,
        'subjects': subjects,
        'batches': batches,
        'days': days,
    }
    return render(request, 'core/admin/schedule_form.html', ctx)


@login_required
def schedule_clear_all(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if request.method != 'POST':
        return redirect('core:schedule_list')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    deleted, _ = ScheduleSlot.objects.filter(department=dept).delete()
    messages.success(request, f'All schedule entries for {dept.name} have been deleted ({deleted} slot(s)).')
    return redirect('core:schedule_list')


# ---------- Admin: Lecture Adjustment ----------

@login_required
def lecture_adjustment(request):
    """Adjust lectures for a date (e.g. substitute faculty): select date, batch, then add changes and apply. History shown below."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')

    batches = Batch.objects.filter(department=dept).order_by('name')
    faculties = Faculty.objects.filter(department=dept).order_by('full_name')
    subjects = Subject.objects.filter(department=dept).order_by('name')

    # Pending changes in session: list of {time_slot, new_subject_id, new_faculty_id, ...}
    pending_key = 'lecture_adj_pending'
    pending = request.session.get(pending_key, [])
    merge_pending_key = 'lecture_merge_pending'
    merge_pending = request.session.get(merge_pending_key, [])

    if request.method == 'POST':
        action = request.POST.get('action')
        date_str = request.POST.get('date')
        batch_id = request.POST.get('batch')
        if action == 'add':
            time_slot = request.POST.get('time_slot', '').strip()
            new_subject_id = request.POST.get('new_subject')
            new_faculty_id = request.POST.get('new_faculty')
            if date_str and batch_id and time_slot and new_subject_id and new_faculty_id:
                # Remove any existing pending for same slot
                pending = [p for p in pending if p.get('time_slot') != time_slot or p.get('_date') != date_str or p.get('_batch_id') != batch_id]
                pending.append({
                    '_date': date_str, '_batch_id': batch_id,
                    'time_slot': time_slot,
                    'new_subject_id': new_subject_id,
                    'new_faculty_id': new_faculty_id,
                })
                request.session[pending_key] = pending
                request.session.modified = True
                messages.success(request, 'Change added. Add more or click "Apply changes" below.')
            return redirect(reverse('core:lecture_adjustment') + f'?date={date_str}&batch={batch_id}')
        if action == 'apply' and date_str and batch_id:
            try:
                selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
            except Exception:
                messages.error(request, 'Invalid date.')
                return redirect('core:lecture_adjustment')
            batch = Batch.objects.filter(pk=batch_id, department=dept).first()
            if not batch:
                messages.error(request, 'Invalid batch.')
                return redirect('core:lecture_adjustment')
            weekday = selected_date.strftime('%A')
            to_apply = [p for p in pending if p.get('_date') == date_str and str(p.get('_batch_id')) == str(batch_id)]
            for p in to_apply:
                slots = [s for s in _effective_slots_for_date(dept, selected_date, extra_filters={'batch': batch}) if s.day == weekday and s.time_slot == p.get('time_slot')]
                slot = slots[0] if slots else None
                if not slot:
                    continue
                new_faculty = Faculty.objects.filter(pk=p.get('new_faculty_id'), department=dept).first()
                new_subject = Subject.objects.filter(pk=p.get('new_subject_id'), department=dept).first()
                if not new_faculty or not new_subject:
                    continue
                LectureAdjustment.objects.update_or_create(
                    date=selected_date,
                    batch=batch,
                    time_slot=slot.time_slot,
                    defaults={
                        'original_faculty': slot.faculty,
                        'original_subject': slot.subject,
                        'new_faculty': new_faculty,
                        'new_subject': new_subject,
                    },
                )
            pending = [p for p in pending if not (p.get('_date') == date_str and str(p.get('_batch_id')) == str(batch_id))]
            request.session[pending_key] = pending
            request.session.modified = True
            messages.success(request, f'Applied {len(to_apply)} adjustment(s). They will reflect in all Excel and displays.')
            return redirect(reverse('core:lecture_adjustment') + f'?date={date_str}&batch={batch_id}')
        if action == 'clear_pending':
            request.session[pending_key] = []
            request.session.modified = True
            return redirect('core:lecture_adjustment')
        if action == 'merge_add':
            host_ts = request.POST.get('host_time_slot', '').strip()
            guest_slot = request.POST.get('guest_slot', '')
            guest_bid, guest_ts = '', ''
            if '###' in (guest_slot or ''):
                guest_bid, guest_ts = guest_slot.split('###', 1)
                guest_bid = guest_bid.strip()
                guest_ts = (guest_ts or '').strip()
            if date_str and batch_id and host_ts and guest_bid and guest_ts:
                merge_pending = [
                    p
                    for p in merge_pending
                    if not (
                        p.get('_date') == date_str
                        and str(p.get('_host_batch_id')) == str(batch_id)
                        and (p.get('host_time_slot') or '').strip() == host_ts
                    )
                ]
                merge_pending.append(
                    {
                        '_date': date_str,
                        '_host_batch_id': batch_id,
                        'host_time_slot': host_ts,
                        'guest_batch_id': guest_bid,
                        'guest_time_slot': guest_ts,
                    }
                )
                request.session[merge_pending_key] = merge_pending
                request.session.modified = True
                messages.success(request, 'Merged lecture added to pending. Click "Apply merge" to save.')
            redir = reverse('core:lecture_adjustment')
            if date_str and batch_id:
                redir += f'?date={date_str}&batch={batch_id}'
            return redirect(redir)
        if action == 'merge_apply' and date_str and batch_id:
            try:
                merge_date = datetime.strptime(date_str, '%Y-%m-%d').date()
            except Exception:
                messages.error(request, 'Invalid date.')
                return redirect('core:lecture_adjustment')
            host_batch = Batch.objects.filter(pk=batch_id, department=dept).first()
            if not host_batch:
                messages.error(request, 'Invalid batch.')
                return redirect('core:lecture_adjustment')
            cancelled_merge = get_cancelled_lectures_set(dept)
            to_merge = [
                p
                for p in merge_pending
                if p.get('_date') == date_str and str(p.get('_host_batch_id')) == str(batch_id)
            ]
            n_ok = 0
            for p in to_merge:
                host_ts = (p.get('host_time_slot') or '').strip()
                guest_ts = (p.get('guest_time_slot') or '').strip()
                if host_ts != guest_ts:
                    messages.warning(request, 'Merged lectures require the same time slot for host and guest.')
                    continue
                guest_batch = Batch.objects.filter(pk=p.get('guest_batch_id'), department=dept).first()
                if not guest_batch or guest_batch.pk == host_batch.pk:
                    continue
                if (merge_date, host_batch.pk, host_ts) in cancelled_merge or (
                    merge_date, guest_batch.pk, guest_ts
                ) in cancelled_merge:
                    messages.warning(request, 'Cannot merge a cancelled lecture slot.')
                    continue
                if ExtraLecture.objects.filter(date=merge_date, batch=guest_batch, time_slot=guest_ts).exists():
                    messages.warning(
                        request,
                        f'Cannot merge {guest_batch.name}: that slot is an extra lecture.',
                    )
                    continue
                gf, gs = get_faculty_subject_for_slot(merge_date, guest_batch, guest_ts)
                if not gf or not gs:
                    messages.warning(
                        request,
                        f'Could not resolve scheduled lecture for guest batch {guest_batch.name}.',
                    )
                    continue
                gfac_ids = list(faculty_ids_equivalent_for_portal(gf))
                FacultyAttendance.objects.filter(
                    date=merge_date,
                    batch=guest_batch,
                    lecture_slot=guest_ts,
                    faculty_id__in=gfac_ids,
                ).delete()
                FacultyCombineDrCache.objects.filter(
                    date=merge_date,
                    batch=guest_batch,
                    lecture_slot=guest_ts,
                    faculty_id__in=gfac_ids,
                ).delete()
                LectureMerge.objects.update_or_create(
                    date=merge_date,
                    guest_batch=guest_batch,
                    guest_time_slot=guest_ts,
                    defaults={
                        'host_batch': host_batch,
                        'host_time_slot': host_ts,
                        'guest_original_faculty': gf,
                        'guest_original_subject': gs,
                    },
                )
                n_ok += 1
            merge_pending = [
                p
                for p in merge_pending
                if not (p.get('_date') == date_str and str(p.get('_host_batch_id')) == str(batch_id))
            ]
            request.session[merge_pending_key] = merge_pending
            request.session.modified = True
            messages.success(
                request,
                f'Applied {n_ok} merged lecture(s). Host faculty marks attendance for the guest batch; DR shows a Merged row.',
            )
            redir = reverse('core:lecture_adjustment') + f'?date={date_str}&batch={batch_id}'
            return redirect(redir)
        if action == 'merge_clear_pending':
            request.session[merge_pending_key] = [
                p
                for p in merge_pending
                if not (p.get('_date') == date_str and str(p.get('_host_batch_id')) == str(batch_id))
            ]
            request.session.modified = True
            redir = reverse('core:lecture_adjustment')
            if date_str and batch_id:
                redir += f'?date={date_str}&batch={batch_id}'
            return redirect(redir)

    selected_date = None
    selected_batch = None
    day_slots = []
    date_str = request.GET.get('date')
    batch_id = request.GET.get('batch')
    if date_str and batch_id:
        try:
            selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
        except Exception:
            pass
        selected_batch = Batch.objects.filter(pk=batch_id, department=dept).first()
        if selected_date and selected_batch:
            weekday = selected_date.strftime('%A')
            slots = [s for s in _effective_slots_for_date(dept, selected_date, extra_filters={'batch': selected_batch}) if s.day == weekday]
            slots = sorted(slots, key=lambda s: s.time_slot or '')
            # Check existing adjustments for this date/batch
            existing_adj = {a.time_slot: (a.new_faculty, a.new_subject) for a in
                           LectureAdjustment.objects.filter(date=selected_date, batch=selected_batch).select_related('new_faculty', 'new_subject')}
            for i, slot in enumerate(slots, 1):
                fac, subj = existing_adj.get(slot.time_slot, (slot.faculty, slot.subject))
                day_slots.append({
                    'lecture_num': i,
                    'time_slot': slot.time_slot,
                    'subject': subj.name,
                    'faculty': fac.short_name,
                    'original_subject': slot.subject.name,
                    'original_faculty': slot.faculty.short_name,
                    'is_adjusted': slot.time_slot in existing_adj,
                })

    merge_pending = request.session.get(merge_pending_key, [])
    guest_slot_options = []
    merged_guest_keys = set()
    if selected_date:
        merged_guest_keys = {
            (m.guest_batch_id, (m.guest_time_slot or '').strip())
            for m in LectureMerge.objects.filter(
                date=selected_date, guest_batch__department=dept
            ).only('guest_batch_id', 'guest_time_slot')
        }
    if selected_date and selected_batch:
        weekday = selected_date.strftime('%A')
        pending_guest_keys = {
            (str(p.get('guest_batch_id') or '').strip(), (p.get('guest_time_slot') or '').strip())
            for p in merge_pending
            if p.get('_date') == date_str and str(p.get('_host_batch_id')) == str(batch_id)
        }
        for gb in batches:
            if gb.id == selected_batch.id:
                continue
            slots_g = [
                s
                for s in _effective_slots_for_date(dept, selected_date, extra_filters={'batch': gb})
                if s.day == weekday
            ]
            for j, s in enumerate(sorted(slots_g, key=lambda x: x.time_slot or ''), 1):
                gts = (s.time_slot or '').strip()
                if (gb.id, gts) in merged_guest_keys:
                    continue
                if (str(gb.pk), gts) in pending_guest_keys:
                    continue
                subjn = s.subject.name if s.subject else '—'
                facn = s.faculty.short_name if s.faculty else '—'
                guest_slot_options.append(
                    {
                        'guest_batch_id': gb.id,
                        'guest_batch_name': gb.name,
                        'time_slot': s.time_slot,
                        'label': f'{gb.name} — L{j} — {s.time_slot} ({subjn}, {facn})',
                    }
                )

    # Pending for this page's date/batch
    pending_for_page = [p for p in pending if p.get('_date') == date_str and str(p.get('_batch_id')) == str(batch_id)] if date_str and batch_id else []
    for p in pending_for_page:
        new_f = Faculty.objects.filter(pk=p.get('new_faculty_id')).first()
        new_s = Subject.objects.filter(pk=p.get('new_subject_id')).first()
        p['new_faculty_name'] = new_f.short_name if new_f else '—'
        p['new_subject_name'] = new_s.name if new_s else '—'

    merge_pending_for_page = (
        [p for p in merge_pending if p.get('_date') == date_str and str(p.get('_host_batch_id')) == str(batch_id)]
        if date_str and batch_id
        else []
    )
    for p in merge_pending_for_page:
        gb = Batch.objects.filter(pk=p.get('guest_batch_id')).first()
        p['guest_batch_name'] = gb.name if gb else '—'

    # History: recent adjustments (for this dept)
    batch_ids = list(batches.values_list('pk', flat=True))
    history = LectureAdjustment.objects.filter(
        batch_id__in=batch_ids
    ).select_related('batch', 'new_faculty', 'new_subject', 'original_faculty', 'original_subject').order_by('-date', '-created_at')[:50]
    merge_history = (
        LectureMerge.objects.filter(Q(host_batch_id__in=batch_ids) | Q(guest_batch_id__in=batch_ids))
        .select_related(
            'host_batch',
            'guest_batch',
            'guest_original_faculty',
            'guest_original_subject',
        )
        .order_by('-date', '-created_at')[:50]
    )

    ctx = {
        'department': dept,
        'batches': batches,
        'faculties': faculties,
        'subjects': subjects,
        'selected_date': selected_date,
        'date_str': date_str or '',
        'selected_batch': selected_batch,
        'batch_id': batch_id or '',
        'day_slots': day_slots,
        'pending': pending_for_page,
        'history': history,
        'guest_slot_options': guest_slot_options,
        'merge_pending': merge_pending_for_page,
        'merge_history': merge_history,
    }
    return render(request, 'core/admin/lecture_adjustment.html', ctx)


# ---------- Admin: Upload Timetable (Excel) ----------

def _looks_like_timing_header(val):
    """Return True if header cell looks like timing/time/slot, not a batch name."""
    if not val:
        return True
    s = str(val).strip().lower()
    if not s:
        return True
    if s in ('timing', 'time', 'slot', 'slots', 'lecture', 'lec', 'period', 'sr no', 's.no', 'no.'):
        return True
    if re.match(r'^lec\s*\d+$', s):
        return True
    if re.match(r'^\d{1,2}:\d{2}\s*[-–—to]+\s*\d{1,2}:\d{2}', s):
        return True
    if re.match(r'^\d{1,2}-\d{1,2}$', s):
        return True
    return False


def _normalize_day(excel_day):
    """Map Mon, Tue, ... to Monday, Tuesday, ..."""
    if not excel_day or not str(excel_day).strip():
        return None
    s = str(excel_day).strip().lower()[:3]
    day_map = {
        'mon': 'Monday', 'tue': 'Tuesday', 'wed': 'Wednesday',
        'thu': 'Thursday', 'fri': 'Friday', 'sat': 'Saturday', 'sun': 'Sunday',
    }
    return day_map.get(s, str(excel_day).strip().capitalize())


def _normalize_time_slot(val):
    """Normalize time slot string (e.g. 08:45-09:45, 8:45 to 9:45, Lec 1)."""
    if not val:
        return None
    t = str(val).strip().replace('to', '-').replace('–', '-').replace('—', '-').replace(' ', '')
    if t:
        return t
    return str(val).strip()


def _batch_date_lecture_labels(dept, batch, d):
    """Map time_slot -> 'Lec N' — same ordering as Lecture Adjustment (that weekday's slots for batch, sorted by time_slot), then ExtraLecture times."""
    weekday = d.strftime('%A')
    base_slots = sorted(
        [s for s in _effective_slots_for_date(dept, d, extra_filters={'batch': batch}) if s.day == weekday],
        key=lambda s: s.time_slot or ''
    )
    labels = {}
    for i, s in enumerate(base_slots, start=1):
        ts = (s.time_slot or '').strip()
        if ts:
            labels[ts] = f'Lec {i}'
    scheduled = set(labels.keys())
    extra_times = sorted(
        set(ExtraLecture.objects.filter(date=d, batch=batch).values_list('time_slot', flat=True))
        - scheduled
    )
    n = len(labels)
    for j, ts in enumerate(extra_times):
        ts = (ts or '').strip()
        if ts:
            labels[ts] = f'Lec {n + j + 1}'
    return labels


def _lecture_label_for_slot(dept, batch, d, time_slot_str, fallback_index=1):
    """Excel column header label: Lec 1, Lec 2, … matching Lecture Adjustment; extra slots continue numbering."""
    labels = _batch_date_lecture_labels(dept, batch, d)
    ts = (time_slot_str or '').strip()
    if ts in labels:
        return labels[ts]
    if ts:
        return ts
    return f'Lec {fallback_index}'


def _lecture_display_number(dept, batch, d, time_slot_str, fallback_index=1):
    """Integer for batchwise Excel headers: 'Lec 3' -> 3; otherwise first digits in label or fallback_index."""
    label = _lecture_label_for_slot(dept, batch, d, time_slot_str, fallback_index)
    m = re.match(r'^\s*Lec\s*(\d+)\s*$', str(label), re.IGNORECASE)
    if m:
        return int(m.group(1))
    m2 = re.search(r'(\d+)', str(label))
    if m2:
        return int(m2.group(1))
    return int(fallback_index)


# (week banner, sq row, date row, lecture number row) — distinct hue per week, cycles if many weeks
_BATCHWISE_WEEK_COLUMN_STYLES = (
    ('2E7D32', 'E8F5E9', 'C8E6C9', '388E3C'),
    ('1565C0', 'E3F2FD', 'BBDEFB', '1976D2'),
    ('6A1B9A', 'F3E5F5', 'E1BEE7', '8E24AA'),
    ('E65100', 'FFF3E0', 'FFE0B2', 'F57C00'),
    ('00695C', 'E0F2F1', 'B2DFDB', '00796B'),
    ('5D4037', 'EFEBE9', 'D7CCC8', '6D4C41'),
    ('C62828', 'FFEBEE', 'FFCDD2', 'E53935'),
    ('4527A0', 'EDE7F6', 'D1C4E9', '512DA8'),
)


def _batchwise_week_style(palette_index):
    """PatternFill + Font for batchwise Excel rows 1–4 for one week stripe."""
    h, sq, da, lc = _BATCHWISE_WEEK_COLUMN_STYLES[palette_index % len(_BATCHWISE_WEEK_COLUMN_STYLES)]
    return {
        'head_fill': PatternFill(start_color=h, end_color=h, fill_type='solid'),
        'head_font': Font(bold=True, color='FFFFFF'),
        'sq_fill': PatternFill(start_color=sq, end_color=sq, fill_type='solid'),
        'sq_font': Font(bold=True, color='37474F'),
        'date_fill': PatternFill(start_color=da, end_color=da, fill_type='solid'),
        'date_font': Font(bold=True, color='263238'),
        'lec_fill': PatternFill(start_color=lc, end_color=lc, fill_type='solid'),
        'lec_font': Font(bold=True, color='FFFFFF'),
    }


def _user_can_daily_report(request):
    """HOD or Super Admin only (not departmental admin)."""
    if not request.user.is_authenticated:
        return False
    return is_hod(request) or is_super_admin(request)


def _user_can_compiled_marksheet_excel(request):
    """Compiled marksheet/download exports: HOD, institute super admin, or semester super admin."""
    from core.semester_scope import is_semester_super_admin

    if not request.user.is_authenticated:
        return False
    return is_hod(request) or is_super_admin(request) or is_semester_super_admin(request)


# Roman numerals for Daily Report semester (user-selected on export form).
DR_SEMESTER_ROMAN_OPTIONS = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII']
_DR_SEMESTER_ROMAN_CHOICES = frozenset(DR_SEMESTER_ROMAN_OPTIONS)


def _dr_normalize_semester(value):
    """Return trimmed semester label or '' if invalid."""
    if value is None:
        return ''
    s = re.sub(r'\s+', '', str(value).strip().upper())
    if not s:
        return ''
    romans = {
        '1': 'I', '2': 'II', '3': 'III', '4': 'IV', '5': 'V', '6': 'VI',
        '7': 'VII', '8': 'VIII', '9': 'IX', '10': 'X', '11': 'XI', '12': 'XII',
    }
    if s.isdigit() and s in romans:
        s = romans[s]
    return s if s in _DR_SEMESTER_ROMAN_CHOICES else ''


def _dr_semester_for_department(dept):
    """Display semester for DR exports (from Department.dr_export_semester_label)."""
    if not dept:
        return '—'
    raw = (getattr(dept, 'dr_export_semester_label', None) or '').strip()
    if not raw:
        return '—'
    norm = _dr_normalize_semester(raw)
    return norm if norm else raw[:20]


def _dr_faculty_display_name(faculty):
    return (faculty.full_name or '').strip()


def _dr_faculty_name_cell_text(faculty, *, include_initials_line: bool = True):
    """
    Multi-line text for DR 'Name of Faculty' cells: full name, optional initials line,
    then DOJ and mobile when stored on Faculty.
    """
    if not faculty:
        return ''
    fn = (getattr(faculty, 'full_name', None) or '').strip()
    sn = (getattr(faculty, 'short_name', None) or '').strip()
    line1 = fn if fn else sn
    if not line1:
        return ''
    lines = [line1]
    if include_initials_line and sn and (not fn or sn != fn):
        lines.append(sn)
    dj = getattr(faculty, 'date_of_joining', None)
    if dj:
        lines.append(f'DOJ : {dj.strftime("%d-%b-%Y")}')
    mob = (getattr(faculty, 'mobile_no', None) or '').strip()
    if mob:
        lines.append(f'Mb. : {mob}')
    return '\n'.join(lines)


def _dr_slots_for_batch_on_date(dept, batch, d, *, extras_by_batch_id=None):
    """Schedule + extra lectures for this batch/date, sorted by time_slot; excludes cancellations."""
    cancelled = get_cancelled_lectures_set(dept)
    weekday = d.strftime('%A')
    slots = [s for s in _effective_slots_for_date(dept, d, extra_filters={'batch': batch}) if s.day == weekday]
    seen = {(s.time_slot or '').strip() for s in slots if s.time_slot}
    if extras_by_batch_id is not None:
        ex_iter = extras_by_batch_id.get(batch.id, [])
    else:
        ex_iter = ExtraLecture.objects.filter(date=d, batch=batch)
    for ex in ex_iter:
        ts = (ex.time_slot or '').strip()
        if not ts or ts in seen:
            continue
        if (d, batch.id, ex.time_slot) in cancelled:
            continue
        seen.add(ts)
        virtual = type('S', (), {'time_slot': ex.time_slot, 'subject': ex.subject, 'faculty': ex.faculty})()
        slots.append(virtual)
    slots.sort(key=lambda s: (s.time_slot or ''))
    return [s for s in slots if (d, batch.id, s.time_slot) not in cancelled]


def _dr_lec_no_from_label(lec_label):
    s = (lec_label or '').strip()
    low = s.lower()
    if low.startswith('lec'):
        parts = s.split()
        if len(parts) >= 2:
            try:
                return int(parts[1])
            except ValueError:
                pass
    return 0


DR_FIXED_LECTURE_ROWS = 5


def _dr_vacated_timetable_lec_nums_by_faculty(dept, d, pref):
    """Faculty ids whose timetable slot in this dept/date is taught elsewhere (adjustment or guest-merge)."""
    from collections import defaultdict

    out = defaultdict(set)
    if not dept or not d or not pref:
        return out
    for fac_id, slots in _dr_vacated_slot_info_by_faculty(dept, d, pref).items():
        out[fac_id].update(slots.keys())
    return out


def _dr_vacated_slot_info_by_faculty(dept, d, pref):
    """
    Original faculty → lec no (1–5) → DIV / subject / proxy for slots taught by someone else.
    Shown on vacated (red) DR rows under the original teacher's block.
    """
    from collections import defaultdict

    out = defaultdict(dict)
    if not dept or not d or not pref:
        return out
    for adj in pref.get('adj_by_batch_ts', {}).values():
        of = adj.original_faculty
        nf = adj.new_faculty
        if not of or not nf or not getattr(adj, 'batch_id', None):
            continue
        if adj.batch.department_id != dept.id:
            continue
        ln = _lecture_display_number(dept, adj.batch, d, adj.time_slot)
        if not (1 <= ln <= DR_FIXED_LECTURE_ROWS):
            continue
        tsn = _dr_norm_slot_ts(adj.time_slot)
        sl = pref['slot_by_batch_ts'].get((adj.batch_id, tsn))
        orig_sub = sl.subject if sl else None
        if not orig_sub:
            orig_sub = adj.new_subject
        if not orig_sub:
            _nf, orig_sub = _dr_get_faculty_subject_slot_prefetch(d, adj.batch, adj.time_slot, pref)
        out[of.id][ln] = {
            'div': adj.batch.name,
            'sub_name': (orig_sub.name if orig_sub else ''),
            'proxy': (nf.short_name or '')[:20],
        }
    for m in pref.get('merges_guest_vacate') or ():
        gf = m.guest_original_faculty
        if not gf:
            continue
        ln = _lecture_display_number(dept, m.guest_batch, d, m.guest_time_slot)
        if not (1 <= ln <= DR_FIXED_LECTURE_ROWS):
            continue
        hf, hs = _dr_get_faculty_subject_slot_prefetch(d, m.host_batch, m.host_time_slot, pref)
        sub = m.guest_original_subject or hs
        out[gf.id][ln] = {
            'div': m.guest_batch.name,
            'sub_name': (sub.name if sub else ''),
            'proxy': (hf.short_name if hf else '')[:20],
        }
    return out


def _dr_apply_vacated_row_fields(row_dict, fac_id, lec_i, vac_info):
    if not row_dict.get('is_blank') or not row_dict.get('is_blank_reassigned'):
        return
    info = (vac_info or {}).get(fac_id, {}).get(lec_i, {})
    if not info:
        return
    row_dict['div'] = info.get('div', '')
    row_dict['sub_name'] = info.get('sub_name', '')
    row_dict['proxy'] = info.get('proxy', '')
    row_dict['lecture_type'] = 'PTL'
    row_dict['dr_base_lecture_code'] = DrEffectiveLoadRule.LECTURE_PTL


def _dr_week_dates_range_label(week_dates):
    dates = sorted({d for d in (week_dates or []) if d})
    if not dates:
        return ''
    if len(dates) == 1:
        return dates[0].strftime('%d-%b-%Y')
    return f'{dates[0].strftime("%d-%b-%Y")} to {dates[-1].strftime("%d-%b-%Y")}'


def _dr_expand_fixed_rows_per_faculty(sorted_rows, dept, d, pref):
    """
    Exactly DR_FIXED_LECTURE_ROWS numbered rows per faculty (Lec. 1–5), then any merged-lecture
    rows immediately after their host lecture row (same displayed lec. no.).
    """
    from itertools import groupby
    if not sorted_rows:
        return []
    out = []
    dr = DR_FIXED_LECTURE_ROWS
    vac_by_fac = _dr_vacated_timetable_lec_nums_by_faculty(dept, d, pref)
    vac_info = _dr_vacated_slot_info_by_faculty(dept, d, pref)
    for _fac_id, group in groupby(sorted_rows, key=lambda r: r['faculty'].id):
        group = list(group)
        fac = group[0]['faculty']
        sem = group[0].get('sem') or '—'
        dept_label = group[0].get('dept') or ''
        merged_only = [r for r in group if r.get('is_merged_lecture')]
        main_group = [r for r in group if not r.get('is_merged_lecture')]
        by_slot = []
        no_num = []
        for r in main_group:
            ln = int(r.get('dr_timetable_lec_no') or r.get('lec_no') or 0)
            if 1 <= ln <= dr:
                by_slot.append((ln, r))
            elif ln > dr:
                by_slot.append((dr, r))
            else:
                no_num.append(r)
        by_slot.sort(key=lambda x: (x[0], (x[1]['batch'].name if x[1].get('batch') else '')))
        placed = {}
        for ln, r in by_slot:
            slot = ln
            while slot <= dr and slot in placed:
                slot += 1
            if slot > dr:
                free = next((i for i in range(1, dr + 1) if i not in placed), None)
                if free is not None:
                    placed[free] = r
                else:
                    placed[dr] = r
            else:
                placed[slot] = r
        for r in sorted(no_num, key=lambda x: (x['batch'].name if x.get('batch') else '')):
            free = next((i for i in range(1, dr + 1) if i not in placed), None)
            if free is not None:
                placed[free] = r
            else:
                placed[dr] = r
        attached_merge_ids = set()
        for i in range(1, dr + 1):
            if i in placed:
                row = dict(placed[i])
                anchor = row.get('dr_timetable_lec_no')
                if anchor is None or int(anchor or 0) == 0:
                    anchor = row.get('lec_no')
                try:
                    anchor = int(anchor)
                except (TypeError, ValueError):
                    anchor = 0
                row['lec_no'] = i
                row['lec_label'] = f'Lec {i}'
                src = placed[i]
                if src.get('is_blank'):
                    row['is_blank'] = True
                    row['is_blank_reassigned'] = i in vac_by_fac.get(fac.id, set())
                else:
                    row['is_blank'] = False
                    row.pop('is_blank_reassigned', None)
                _dr_apply_vacated_row_fields(row, fac.id, i, vac_info)
                out.append(row)
                attached = [
                    m for m in merged_only
                    if id(m) not in attached_merge_ids and int(m.get('merge_anchor_lec_no') or 0) == anchor
                ]
                attached.sort(key=lambda x: (x['batch'].name if x.get('batch') else ''))
                for mrow in attached:
                    attached_merge_ids.add(id(mrow))
                    mr = dict(mrow)
                    mr['lec_no'] = i
                    mr['lec_label'] = f'Lec {i}'
                    out.append(mr)
            else:
                vac = vac_by_fac.get(fac.id, set())
                blank_row = {
                    'faculty': fac,
                    'batch': None,
                    'subject': None,
                    'lec_no': i,
                    'lec_label': f'Lec {i}',
                    'initials': fac.short_name,
                    'course': '',
                    'dept': dept_label,
                    'sem': sem,
                    'div': '',
                    'sub_name': '',
                    'lecture_type': '',
                    'dr_base_lecture_code': '',
                    'proxy': '',
                    'present': '',
                    'total': '',
                    'eff': 0,
                    'attendance_filled': False,
                    'is_extra_lecture': False,
                    'is_blank': True,
                    'is_blank_reassigned': i in vac,
                }
                _dr_apply_vacated_row_fields(blank_row, fac.id, i, vac_info)
                out.append(blank_row)
        leftovers = [m for m in merged_only if id(m) not in attached_merge_ids]
        for mrow in sorted(leftovers, key=lambda x: (int(x.get('merge_anchor_lec_no') or 99), x['batch'].name if x.get('batch') else '')):
            anchor = int(mrow.get('merge_anchor_lec_no') or 0)
            disp = anchor if 1 <= anchor <= dr else dr
            mr = dict(mrow)
            mr['lec_no'] = disp
            mr['lec_label'] = f'Lec {disp}'
            out.append(mr)
    return out


def _dr_norm_slot_ts(ts):
    return (ts or '').strip()


def _dr_build_prefetch_for_collect_rows(dept, d):
    """Batch-load rows and maps used by _dr_collect_rows_for_date (cuts per-slot SQL)."""
    weekday = d.strftime('%A')
    strength = dict(
        Student.objects.filter(batch__department=dept)
        .values('batch_id')
        .annotate(c=Count('id'))
        .values_list('batch_id', 'c')
    )
    att_fac = {}
    att_any = {}
    for att in (
        FacultyAttendance.objects.filter(date=d, batch__department=dept)
        .select_related('batch', 'faculty')
        .order_by('pk')
    ):
        bid = att.batch_id
        ts = _dr_norm_slot_ts(att.lecture_slot)
        fid = att.faculty_id
        att_fac[(bid, ts, fid)] = att
        k2 = (bid, ts)
        if k2 not in att_any:
            att_any[k2] = att
    adj_by_batch_ts = {}
    for adj in (
        LectureAdjustment.objects.filter(date=d, batch__department=dept)
        .select_related('original_faculty', 'new_faculty', 'batch')
        .order_by('pk')
    ):
        bid = adj.batch_id
        tsn = _dr_norm_slot_ts(adj.time_slot)
        k = (bid, tsn)
        if k not in adj_by_batch_ts:
            adj_by_batch_ts[k] = adj
    extra_by_batch_ts = {}
    extras_by_batch_id = defaultdict(list)
    for ex in ExtraLecture.objects.filter(date=d, batch__department=dept).select_related(
        'faculty', 'subject', 'batch'
    ).order_by('pk'):
        tsn = _dr_norm_slot_ts(ex.time_slot)
        k = (ex.batch_id, tsn)
        if k not in extra_by_batch_ts:
            extra_by_batch_ts[k] = ex
        extras_by_batch_id[ex.batch_id].append(ex)
    extra_linked_info = {}
    lg_groups = defaultdict(list)
    for ex in ExtraLecture.objects.filter(
        date=d, batch__department=dept, linked_group_id__isnull=False
    ).select_related('batch'):
        tsn = _dr_norm_slot_ts(ex.time_slot)
        lg_groups[(ex.linked_group_id, tsn)].append(ex.batch_id)
    for (_lg, tsn), bids in lg_groups.items():
        bids_u = sorted(set(bids))
        if len(bids_u) < 2:
            continue
        info = {'canon': bids_u[0], 'members': bids_u}
        for b in bids_u:
            extra_linked_info[(b, tsn)] = info
    slot_by_batch_ts = {}
    for sl in (
        ScheduleSlot.objects.filter(
            batch__department=dept,
            day=weekday,
            effective_from__lte=d,
        )
        .select_related('faculty', 'subject', 'batch')
        .order_by('batch_id', 'time_slot', '-effective_from')
    ):
        bid = sl.batch_id
        tsn = _dr_norm_slot_ts(sl.time_slot)
        k = (bid, tsn)
        if k not in slot_by_batch_ts:
            slot_by_batch_ts[k] = sl
    merge_guest_keys = set()
    merge_by_host = defaultdict(list)
    lm_guest = {}
    merges_guest_vacate = []
    for m in (
        LectureMerge.objects.filter(
            Q(host_batch__department=dept) | Q(guest_batch__department=dept)
        )
        .filter(date=d)
        .select_related('host_batch', 'guest_batch', 'guest_original_faculty', 'guest_original_subject')
        .order_by('pk')
    ):
        ht = _dr_norm_slot_ts(m.host_time_slot)
        gt = _dr_norm_slot_ts(m.guest_time_slot)
        merge_by_host[(m.host_batch_id, ht)].append(m)
        merge_guest_keys.add((m.guest_batch_id, gt))
        gk = (m.guest_batch_id, gt)
        if gk not in lm_guest:
            lm_guest[gk] = m
        if m.guest_batch_id and m.guest_batch.department_id == dept.id:
            merges_guest_vacate.append(m)
    return {
        'strength': strength,
        'att_fac': att_fac,
        'att_any': att_any,
        'adj_by_batch_ts': adj_by_batch_ts,
        'extra_by_batch_ts': extra_by_batch_ts,
        'extras_by_batch_id': extras_by_batch_id,
        'slot_by_batch_ts': slot_by_batch_ts,
        'lm_guest': lm_guest,
        'merge_guest_keys': merge_guest_keys,
        'merge_by_host': merge_by_host,
        'merges_guest_vacate': merges_guest_vacate,
        'extra_linked_info': extra_linked_info,
    }


def _dr_pick_attendance_prefetch(pref, batch_id, ts, fac_eq):
    ts = _dr_norm_slot_ts(ts)
    if fac_eq:
        for fid in sorted(fac_eq):
            att = pref['att_fac'].get((batch_id, ts, fid))
            if att:
                return att
    return pref['att_any'].get((batch_id, ts))


def _dr_get_faculty_subject_slot_prefetch(date, batch, time_slot, pref, depth=0):
    """Resolve faculty/subject like get_faculty_subject_for_slot using prefetch maps (ORMD fallback)."""
    if depth > 12:
        return get_faculty_subject_for_slot(date, batch, time_slot)
    ts = _dr_norm_slot_ts(time_slot)
    k = (batch.id, ts)
    if k in pref['extra_by_batch_ts']:
        ex = pref['extra_by_batch_ts'][k]
        return ex.faculty, ex.subject
    lm = pref['lm_guest'].get(k)
    if lm:
        host_ts = _dr_norm_slot_ts(lm.host_time_slot)
        hf, _hs = _dr_get_faculty_subject_slot_prefetch(date, lm.host_batch, host_ts, pref, depth + 1)
        if hf:
            return hf, lm.guest_original_subject
        return None, None
    adj = pref['adj_by_batch_ts'].get(k)
    if adj:
        return adj.new_faculty, adj.new_subject
    sl = pref['slot_by_batch_ts'].get(k)
    if sl:
        return sl.faculty, sl.subject
    return get_faculty_subject_for_slot(date, batch, time_slot)


def _dr_collect_rows_for_date(dept, d):
    """Teaching rows for date, then expanded to 5 numbered rows per faculty plus merged-lecture follow-ups."""
    sem = _dr_semester_for_department(dept)
    dept_label = (dept.name or '')[:80]
    pref = _dr_build_prefetch_for_collect_rows(dept, d)
    strength = pref['strength']
    merge_guest_keys = pref['merge_guest_keys']
    merge_by_host = pref['merge_by_host']
    extras_by_batch_id = pref['extras_by_batch_id']
    rows = []
    for batch in Batch.objects.filter(department=dept).order_by('name'):
        labels = _batch_date_lecture_labels(dept, batch, d)
        for slot in _dr_slots_for_batch_on_date(dept, batch, d, extras_by_batch_id=extras_by_batch_id):
            ts = _dr_norm_slot_ts(slot.time_slot)
            if not ts:
                continue
            if (batch.id, ts) in merge_guest_keys:
                continue
            fac, subj = _dr_get_faculty_subject_slot_prefetch(d, batch, ts, pref)
            if not fac or not subj:
                continue
            lec_label = labels.get(ts) or _lecture_label_for_slot(dept, batch, d, ts)
            lec_no = _dr_lec_no_from_label(lec_label)
            is_extra = (batch.id, ts) in pref['extra_by_batch_ts']
            link = pref.get('extra_linked_info', {}).get((batch.id, ts))
            if is_extra and link and batch.id != link['canon']:
                continue
            adj = pref['adj_by_batch_ts'].get((batch.id, ts))
            if is_extra:
                proxy = ''
            else:
                proxy = adj.original_faculty.short_name if adj and adj.original_faculty else ''
            assigned_faculty = adj.original_faculty if adj and adj.original_faculty else fac
            if is_extra:
                base_lt = DrEffectiveLoadRule.LECTURE_ETL
            elif (batch.id, ts) in pref['adj_by_batch_ts']:
                base_lt = DrEffectiveLoadRule.LECTURE_PTL
            else:
                base_lt = DrEffectiveLoadRule.LECTURE_TL
            fac_eq = faculty_ids_equivalent_for_portal(fac)
            if is_extra and link:
                batch_ids = link['members']
                tot = sum(strength.get(bid, 0) for bid in batch_ids)
                name_map = dict(
                    Batch.objects.filter(pk__in=batch_ids, department=dept).order_by('name').values_list('id', 'name')
                )
                div_label = ' + '.join(name_map[bid] for bid in sorted(batch_ids, key=lambda x: name_map.get(x, '')))
                present_n = 0
                attendance_filled = True
                for bid in batch_ids:
                    att_b = _dr_pick_attendance_prefetch(pref, bid, ts, fac_eq)
                    if not att_b:
                        attendance_filled = False
                        break
                    tot_b = strength.get(bid, 0)
                    absent_nb = len([x for x in (att_b.absent_roll_numbers or '').split(',') if x.strip()])
                    present_n += tot_b - absent_nb
                if attendance_filled:
                    present_disp = 'Mass Bunk' if present_n <= 0 else present_n
                    present = present_disp
                else:
                    present = '—'
                    present_n = 0
                    present_disp = present
            else:
                tot = strength.get(batch.id, 0)
                att = _dr_pick_attendance_prefetch(pref, batch.id, ts, fac_eq)
                attendance_filled = att is not None
                if attendance_filled:
                    absent_n = len([x for x in (att.absent_roll_numbers or '').split(',') if x.strip()])
                    present = tot - absent_n
                    present_n = present
                    present_disp = 'Mass Bunk' if present_n <= 0 else present
                else:
                    present = '—'
                    present_n = 0
                    present_disp = present
                div_label = batch.name
            eff, lec_type_display = _dr_effective_load_and_lecture_type_display(
                dept.institute_semester, base_lt, tot, attendance_filled, is_extra, present_n
            )
            rows.append({
                'faculty': fac,
                'assigned_faculty': assigned_faculty,
                'batch': batch,
                'subject': subj,
                'lec_no': lec_no,
                'dr_timetable_lec_no': lec_no,
                'lec_label': lec_label,
                'initials': fac.short_name,
                'course': 'UG',
                'dept': dept_label,
                'sem': sem,
                'div': div_label,
                'sub_name': subj.name,
                'lecture_type': lec_type_display,
                'dr_base_lecture_code': base_lt,
                'proxy': proxy,
                'present': present_disp,
                'present_count_num': present_n,
                'total': tot,
                'eff': eff,
                'attendance_filled': attendance_filled,
                'is_extra_lecture': is_extra,
                'is_blank': False,
                'is_merged_lecture': False,
            })
            for m in merge_by_host.get((batch.id, ts), []):
                guest_ts = _dr_norm_slot_ts(m.guest_time_slot)
                guest_tot = strength.get(m.guest_batch_id, 0)
                att_m = _dr_pick_attendance_prefetch(pref, m.guest_batch_id, guest_ts, fac_eq)
                attendance_filled_m = att_m is not None
                if attendance_filled_m:
                    absent_m = len([x for x in (att_m.absent_roll_numbers or '').split(',') if x.strip()])
                    present_m = guest_tot - absent_m
                    present_m_n = present_m
                    present_m_disp = 'Mass Bunk' if present_m_n <= 0 else present_m
                else:
                    present_m = '—'
                    present_m_n = 0
                    present_m_disp = present_m
                eff_m = _dr_effective_load_merged(attendance_filled_m, present_m_n)
                rows.append({
                    'faculty': fac,
                    'assigned_faculty': m.guest_original_faculty if m.guest_original_faculty else fac,
                    'batch': m.guest_batch,
                    # Merged rows follow host lecture accounting, so display host subject in DR.
                    'subject': subj,
                    'lec_no': lec_no,
                    'dr_timetable_lec_no': lec_no,
                    'lec_label': lec_label,
                    'initials': fac.short_name,
                    'course': 'UG',
                    'dept': dept_label,
                    'sem': sem,
                    'div': m.guest_batch.name,
                    'sub_name': (subj.name if subj else (m.guest_original_subject.name if m.guest_original_subject else '')),
                    'lecture_type': 'Merged',
                    'dr_base_lecture_code': 'MERGED',
                    'proxy': m.guest_original_faculty.short_name,
                    'present': present_m_disp,
                    'present_count_num': present_m_n,
                    'total': guest_tot,
                    'eff': eff_m,
                    'attendance_filled': attendance_filled_m,
                    'is_extra_lecture': False,
                    'is_blank': False,
                    'is_merged_lecture': True,
                    'merge_anchor_lec_no': lec_no,
                })
    # Every department faculty appears on the DR, even with zero teaching rows that day
    # (e.g. timetable slot adjusted away and no other classes).
    fac_ids_present = {r['faculty'].id for r in rows if r.get('faculty')}
    for fac in Faculty.objects.filter(department=dept).order_by('full_name', 'pk'):
        if fac.id in fac_ids_present:
            continue
        for i in range(1, DR_FIXED_LECTURE_ROWS + 1):
            rows.append({
                'faculty': fac,
                'assigned_faculty': fac,
                'batch': None,
                'subject': None,
                'lec_no': i,
                'dr_timetable_lec_no': i,
                'lec_label': f'Lec {i}',
                'initials': fac.short_name,
                'course': '',
                'dept': dept_label,
                'sem': sem,
                'div': '',
                'sub_name': '',
                'lecture_type': '',
                'dr_base_lecture_code': '',
                'proxy': '',
                'present': '',
                'present_count_num': 0,
                'total': '',
                'eff': 0,
                'attendance_filled': False,
                'is_extra_lecture': False,
                'is_blank': True,
                'is_merged_lecture': False,
            })
    rows.sort(
        key=lambda r: (
            r['faculty'].full_name.lower(),
            int(r.get('dr_timetable_lec_no') or r.get('lec_no') or 0) or 999,
            1 if r.get('is_merged_lecture') else 0,
            (r['batch'].name if r.get('batch') else ''),
        )
    )
    return _dr_expand_fixed_rows_per_faculty(rows, dept, d, pref)


def _dr_doubt_timing_and_hours_for_day(dept, d, faculty):
    """HOD-accepted doubt sessions for this department/date (portal faculty equivalents)."""
    if not dept or not faculty or not d:
        return {'timing': '', 'hours': 0.0}
    fac_ids = list(faculty_ids_equivalent_for_portal(faculty))
    if not fac_ids:
        fac_ids = [faculty.pk]
    qs = (
        FacultyDoubtRequest.objects.filter(
            department=dept,
            date=d,
            status=FacultyDoubtRequest.STATUS_ACCEPTED,
            faculty_id__in=fac_ids,
        )
        .order_by('start_time', 'pk')
    )
    times = []
    hours = 0.0
    for dr in qs:
        st = dr.start_time.strftime('%H:%M') if dr.start_time else ''
        et = dr.end_time.strftime('%H:%M') if dr.end_time else ''
        times.append(f'{st}–{et}')
        hours += float(dr.nominal_ds_hours())
    return {'timing': '; '.join(times), 'hours': round(hours, 2)}


def _dr_iso_week_keys_from_dates(dates):
    keys = set()
    for d in (dates or []):
        if not d:
            continue
        iso = d.isocalendar()
        keys.add((iso.year, iso.week))
    return keys


def _dr_filter_qs_for_same_iso_weeks(qs, dates):
    """Filter queryset rows so entries on non-lecture days in same ISO week are included."""
    dates_list = [d for d in (dates or []) if d]
    week_keys = _dr_iso_week_keys_from_dates(dates_list)
    if not week_keys:
        return []
    q = qs
    if dates_list:
        q = q.filter(
            date__gte=min(dates_list) - timedelta(days=6),
            date__lte=max(dates_list) + timedelta(days=6),
        )
    out = []
    for obj in q:
        iso = obj.date.isocalendar()
        if (iso.year, iso.week) in week_keys:
            out.append(obj)
    return out


def _dr_doubt_hours_for_faculty_on_dates(dept, faculty, dates):
    """Sum nominal DS hours (HOD-accepted) for faculty across dates."""
    if not dept or not faculty or not dates:
        return 0.0
    fac_ids = list(faculty_ids_equivalent_for_portal(faculty))
    if not fac_ids:
        fac_ids = [faculty.pk]
    s = 0.0
    dr_qs = FacultyDoubtRequest.objects.filter(
        department=dept,
        status=FacultyDoubtRequest.STATUS_ACCEPTED,
        faculty_id__in=fac_ids,
    )
    for dr in _dr_filter_qs_for_same_iso_weeks(dr_qs, dates):
        s += float(dr.nominal_ds_hours())
    return round(s, 4)


def _dr_doubt_hours_for_faculty_on_dates_departments(departments, faculty, dates):
    """Sum HOD-accepted doubt hours for faculty across departments and dates."""
    if not departments or not faculty or not dates:
        return 0.0
    fac_ids = list(faculty_ids_equivalent_for_portal(faculty))
    if not fac_ids:
        fac_ids = [faculty.pk]
    dept_pks = [d.pk for d in departments if d]
    if not dept_pks:
        return 0.0
    s = 0.0
    dr_qs = FacultyDoubtRequest.objects.filter(
        department_id__in=dept_pks,
        status=FacultyDoubtRequest.STATUS_ACCEPTED,
        faculty_id__in=fac_ids,
    )
    for dr in _dr_filter_qs_for_same_iso_weeks(dr_qs, dates):
        s += float(dr.nominal_ds_hours())
    return round(s, 4)


def _dr_doubt_hours_for_faculty_group_departments(departments, faculty_id_set: set[int], fac_objs: dict, dates):
    """Sum HOD-accepted doubt hours for merged faculty (same short form / portal-linked PKs)."""
    if not departments or not faculty_id_set or not dates:
        return 0.0
    dept_pks = [d.pk for d in departments if d]
    if not dept_pks:
        return 0.0
    expanded: set[int] = set()
    for fid in faculty_id_set:
        expanded.add(fid)
        f = fac_objs.get(fid)
        if f:
            expanded |= faculty_ids_equivalent_for_portal(f)
    if not expanded:
        return 0.0
    seen: set[int] = set()
    s = 0.0
    dr_qs = FacultyDoubtRequest.objects.filter(
        department_id__in=dept_pks,
        status=FacultyDoubtRequest.STATUS_ACCEPTED,
        faculty_id__in=list(expanded),
    )
    for dr in _dr_filter_qs_for_same_iso_weeks(dr_qs, dates):
        if dr.pk in seen:
            continue
        seen.add(dr.pk)
        s += float(dr.nominal_ds_hours())
    return round(s, 4)


def _dr_doubt_hours_for_faculty_group_prefetched(drs, faculty_id_set: set[int], fac_objs: dict):
    """Like _dr_doubt_hours_for_faculty_group_departments but uses pre-fetched DR rows (no SQL per group)."""
    if not drs or not faculty_id_set:
        return 0.0
    expanded: set[int] = set()
    for fid in faculty_id_set:
        expanded.add(fid)
        f = fac_objs.get(fid)
        if f:
            expanded |= faculty_ids_equivalent_for_portal(f)
    if not expanded:
        return 0.0
    seen: set[int] = set()
    s = 0.0
    for dr in drs:
        if dr.faculty_id in expanded and dr.pk not in seen:
            seen.add(dr.pk)
            s += float(dr.nominal_ds_hours())
    return round(s, 4)


def _dr_project_timing_and_hours_for_day(dept, d, faculty):
    """HOD-accepted project sessions for this department/date (portal faculty equivalents)."""
    if not dept or not faculty or not d:
        return {'timing': '', 'hours': 0.0}
    fac_ids = list(faculty_ids_equivalent_for_portal(faculty))
    if not fac_ids:
        fac_ids = [faculty.pk]
    qs = (
        FacultyProjectRequest.objects.filter(
            department=dept,
            date=d,
            status=FacultyProjectRequest.STATUS_ACCEPTED,
            faculty_id__in=fac_ids,
        )
        .order_by('start_time', 'pk')
    )
    times = []
    hours = 0.0
    for pr in qs:
        st = pr.start_time.strftime('%H:%M') if pr.start_time else ''
        et = pr.end_time.strftime('%H:%M') if pr.end_time else ''
        times.append(f'{st}–{et}')
        hours += float(pr.nominal_project_hours())
    return {'timing': '; '.join(times), 'hours': round(hours, 2)}


def _dr_project_hours_for_faculty_on_dates(dept, faculty, dates):
    """Sum project hours (HOD-accepted) for faculty across dates."""
    if not dept or not faculty or not dates:
        return 0.0
    fac_ids = list(faculty_ids_equivalent_for_portal(faculty))
    if not fac_ids:
        fac_ids = [faculty.pk]
    s = 0.0
    pr_qs = FacultyProjectRequest.objects.filter(
        department=dept,
        status=FacultyProjectRequest.STATUS_ACCEPTED,
        faculty_id__in=fac_ids,
    )
    for pr in _dr_filter_qs_for_same_iso_weeks(pr_qs, dates):
        s += float(pr.nominal_project_hours())
    return round(s, 4)


def _dr_project_hours_for_faculty_group_departments(departments, faculty_id_set: set[int], fac_objs: dict, dates):
    """Sum HOD-accepted project hours for merged faculty (same short form / portal-linked PKs)."""
    if not departments or not faculty_id_set or not dates:
        return 0.0
    dept_pks = [d.pk for d in departments if d]
    if not dept_pks:
        return 0.0
    expanded: set[int] = set()
    for fid in faculty_id_set:
        expanded.add(fid)
        f = fac_objs.get(fid)
        if f:
            expanded |= faculty_ids_equivalent_for_portal(f)
    if not expanded:
        return 0.0
    seen: set[int] = set()
    s = 0.0
    pr_qs = FacultyProjectRequest.objects.filter(
        department_id__in=dept_pks,
        status=FacultyProjectRequest.STATUS_ACCEPTED,
        faculty_id__in=list(expanded),
    )
    for pr in _dr_filter_qs_for_same_iso_weeks(pr_qs, dates):
        if pr.pk in seen:
            continue
        seen.add(pr.pk)
        s += float(pr.nominal_project_hours())
    return round(s, 4)


def _dr_project_hours_for_faculty_group_prefetched(prs, faculty_id_set: set[int], fac_objs: dict):
    """Like _dr_project_hours_for_faculty_group_departments but uses pre-fetched rows (no SQL per group)."""
    if not prs or not faculty_id_set:
        return 0.0
    expanded: set[int] = set()
    for fid in faculty_id_set:
        expanded.add(fid)
        f = fac_objs.get(fid)
        if f:
            expanded |= faculty_ids_equivalent_for_portal(f)
    if not expanded:
        return 0.0
    seen: set[int] = set()
    s = 0.0
    for pr in prs:
        if pr.faculty_id in expanded and pr.pk not in seen:
            seen.add(pr.pk)
            s += float(pr.nominal_project_hours())
    return round(s, 4)


def _dr_write_daily_sheet(ws, dept, d, college_name):
    """One date tab: DR layout with merged faculty blocks."""
    thin = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    block_side = Side(style='medium', color='5C6B7A')
    thick_sep = Side(style='thick', color='1F2937')
    hdr_fill = PatternFill(start_color='FFD966', end_color='FFD966', fill_type='solid')
    present_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
    eff_fill = PatternFill(start_color='D9D2E9', end_color='D9D2E9', fill_type='solid')
    band_fills = [
        PatternFill(start_color='F7F9FC', end_color='F7F9FC', fill_type='solid'),
        PatternFill(start_color='E8EDF5', end_color='E8EDF5', fill_type='solid'),
    ]
    # Extra-lecture rows: darker navy (was 1F497D) so they read clearly vs alternating band rows.
    etl_row_fill = PatternFill(start_color='082F6B', end_color='082F6B', fill_type='solid')
    etl_data_font = Font(name='Calibri', size=12, color='FFFFFF')
    etl_num_font = Font(name='Calibri', size=12, color='FFFFFF', bold=True)
    ptl_row_fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
    ptl_data_font = Font(name='Calibri', size=12, color='006100', bold=True)
    ptl_num_font = Font(name='Calibri', size=12, color='006100', bold=True)
    mass_bunk_row_fill = PatternFill(start_color='FFCDD2', end_color='FFCDD2', fill_type='solid')
    mass_bunk_data_font = Font(name='Calibri', size=12, color='7F1D1D')
    mass_bunk_num_font = Font(name='Calibri', size=12, color='7F1D1D', bold=True)
    reassigned_blank_row_fill = PatternFill(start_color='DC2626', end_color='DC2626', fill_type='solid')
    reassigned_blank_font = Font(name='Calibri', size=12, color='FFFFFF', bold=True)
    title_font = Font(name='Calibri', size=14, bold=True)
    subtitle_font = Font(name='Calibri', size=11, bold=True)
    hdr_font = Font(name='Calibri', size=12, bold=True)
    data_font = Font(name='Calibri', size=12)
    num_font = Font(name='Calibri', size=12)
    present_missing_font = Font(name='Calibri', size=12, bold=True, color='CC0000')
    faculty_name_cell_font = Font(name='Calibri', size=12, bold=True)
    dr_cell_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ds_fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
    term_phase_dates = _dr_term_phase_dates_set(dept)
    rows = _dr_collect_rows_for_date(dept, d) if d in term_phase_dates else []

    doubt_ids = set(
        FacultyDoubtRequest.objects.filter(
            department=dept,
            date=d,
            status=FacultyDoubtRequest.STATUS_ACCEPTED,
        )
        .values_list('faculty_id', flat=True)
        .distinct()
    )
    project_ids = set(
        FacultyProjectRequest.objects.filter(
            department=dept,
            date=d,
            status=FacultyProjectRequest.STATUS_ACCEPTED,
        )
        .values_list('faculty_id', flat=True)
        .distinct()
    )
    support_ids = sorted(doubt_ids | project_ids)
    if support_ids:
        sem = _dr_semester_for_department(dept)
        dept_label = (dept.name or '')[:80]
        existing_faculty_ids = {r['faculty'].id for r in rows if r.get('faculty')}
        missing_support_ids = [fid for fid in support_ids if fid not in existing_faculty_ids]
        fac_map = Faculty.objects.in_bulk(missing_support_ids)
        support_only_rows = []
        for fid in missing_support_ids:
            fac = fac_map.get(fid)
            if not fac:
                continue
            for i in range(1, 6):
                support_only_rows.append({
                    'faculty': fac,
                    'batch': None,
                    'subject': None,
                    'lec_no': i,
                    'lec_label': f'Lec {i}',
                    'initials': fac.short_name,
                    'course': '',
                    'dept': dept_label,
                    'sem': sem,
                    'div': '',
                    'sub_name': '',
                    'lecture_type': '',
                    'dr_base_lecture_code': '',
                    'proxy': '',
                    'present': '',
                    'total': '',
                    'eff': 0,
                    'attendance_filled': False,
                    'is_extra_lecture': False,
                    'is_blank': True,
                })
        if support_only_rows:
            rows.extend(support_only_rows)
    ncols = 19
    COL_NAME = 2
    COL_SUB = 9
    COL_LT = 10
    COL_PROXY = 11
    COL_PRESENT = 12
    COL_TOTAL = 13
    COL_DS_TIME, COL_DS_H = 14, 15
    COL_PS_TIME, COL_PS_H = 16, 17
    COL_EFF, COL_DAY_TOTAL = 18, 19
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(1, 1, value=f'COLLEGE NAME : {college_name}')
    c.font = title_font
    c.alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    c2 = ws.cell(2, 1, value=f'DAILY REPORT — {d.strftime("%A")}, {d.strftime("%d-%b-%Y")} — Sem {_dr_semester_for_department(dept)}')
    c2.font = subtitle_font
    c2.alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=2)
    ws.cell(3, 1, value='FACULTY DETAILS').font = hdr_font
    ws.cell(3, 1).fill = hdr_fill
    ws.cell(3, 1).alignment = Alignment(horizontal='center', vertical='center')
    ws.merge_cells(start_row=3, start_column=3, end_row=3, end_column=ncols)
    ws.cell(3, 3, value='LECTURE DETAILS').font = hdr_font
    ws.cell(3, 3).fill = hdr_fill
    ws.cell(3, 3).alignment = Alignment(horizontal='center', vertical='center')

    hdrs = [
        'Sr No', 'Name of Faculty', 'Lec. No', 'Faculty Initials',
        'Course (UG/PG)', 'Dept', 'SEM (Roman)', 'Div', 'Sub.', 'Lecture type', 'Faculty Initials for Proxy',
        'No. of Students Present', 'Total Students',
        'Doubt solving timing', 'Doubt solving eff. (h)',
        'Project solving timing', 'Project solving eff. (h)',
        'Effective Load', "Today's Eff. Load Taken",
    ]
    for col, h in enumerate(hdrs, start=1):
        cell = ws.cell(4, col, value=h)
        cell.font = hdr_font
        cell.border = thin
        cell.alignment = dr_cell_align
        if col >= COL_PRESENT and col <= COL_TOTAL:
            cell.fill = present_fill
        elif col in (COL_DS_TIME, COL_DS_H, COL_PS_TIME, COL_PS_H):
            cell.fill = ds_fill
        elif col in (COL_EFF, COL_DAY_TOTAL):
            cell.fill = eff_fill

    if not rows:
        msg = ws.cell(
            5, 1,
            value='No faculty in this department, or no teaching-phase data for this date.',
        )
        msg.font = data_font
        msg.alignment = dr_cell_align
        for col_letter, w in zip(
            'ABCDEFGHIJKLMNOPQRS',
            (6, 38, 8, 10, 8, 12, 8, 10, 22, 8, 12, 12, 10, 18, 11, 18, 11, 10, 12),
        ):
            ws.column_dimensions[col_letter].width = w
        return

    rows.sort(
        key=lambda r: (
            r['faculty'].full_name.lower(),
            int(r.get('dr_timetable_lec_no') or r.get('lec_no') or 0) or 999,
            1 if r.get('is_merged_lecture') else 0,
            (r['batch'].name if r.get('batch') else ''),
        )
    )

    from itertools import groupby
    data_row = 5
    sr_fac = 0
    group_idx = 0
    grand_lecture_rows = 0
    grand_eff = 0.0
    grand_doubt_h = 0.0
    grand_project_h = 0.0
    grand_allotted = 0.0
    for fac_id, group in groupby(rows, key=lambda r: r['faculty'].id):
        group = list(group)
        sr_fac += 1
        band_fill = band_fills[group_idx % len(band_fills)]
        group_idx += 1
        ds_info = _dr_doubt_timing_and_hours_for_day(dept, d, group[0]['faculty'])
        ps_info = _dr_project_timing_and_hours_for_day(dept, d, group[0]['faculty'])
        lec_eff_sum = sum(r['eff'] for r in group if not r.get('is_blank'))
        day_total = lec_eff_sum + float(ds_info['hours'] or 0) + float(ps_info['hours'] or 0)
        grand_eff += float(lec_eff_sum)
        grand_doubt_h += float(ds_info['hours'] or 0)
        grand_project_h += float(ps_info['hours'] or 0)
        grand_allotted += float(day_total)
        for _r in group:
            if not _r.get('is_blank'):
                grand_lecture_rows += 1
        first_r = data_row
        for r in group:
            is_blank = r.get('is_blank')
            lt_raw = r.get('lecture_type')
            base_code = (r.get('dr_base_lecture_code') or lt_raw or 'TL') if not is_blank else ''
            is_mass_bunk = False
            if not is_blank and r.get('attendance_filled'):
                try:
                    is_mass_bunk = int(r.get('present_count_num') or 0) <= 0
                except (TypeError, ValueError):
                    is_mass_bunk = False
            if is_blank:
                lt_disp = ''
                is_ex = is_ptl = False
                row_fill = reassigned_blank_row_fill if r.get('is_blank_reassigned') else band_fill
            else:
                lt_disp = lt_raw or 'TL'
                is_ex = bool(r.get('is_extra_lecture'))
                is_ptl = base_code == 'PTL'
                if is_mass_bunk:
                    row_fill = mass_bunk_row_fill
                elif is_ex:
                    row_fill = etl_row_fill
                elif is_ptl:
                    row_fill = ptl_row_fill
                else:
                    row_fill = band_fill
            ws.cell(data_row, 1, value=sr_fac)
            ws.cell(data_row, COL_NAME, value=_dr_faculty_name_cell_text(r['faculty'], include_initials_line=True))
            ws.cell(data_row, 3, value=r['lec_no'] if r['lec_no'] else r['lec_label'])
            ws.cell(data_row, 4, value=r['initials'])
            ws.cell(data_row, 5, value='' if is_blank else r['course'])
            ws.cell(data_row, 6, value=r['dept'])
            ws.cell(data_row, 7, value=r['sem'])
            show_vacated_info = bool(r.get('is_blank_reassigned'))
            ws.cell(data_row, 8, value=r['div'] if (not is_blank or show_vacated_info) else '')
            ws.cell(data_row, COL_SUB, value=r['sub_name'] if (not is_blank or show_vacated_info) else '')
            ws.cell(data_row, COL_LT, value=lt_disp if not is_blank else (r.get('lecture_type') or ''))
            ws.cell(data_row, COL_PROXY, value=r['proxy'] if (not is_blank or show_vacated_info) else '')
            ws.cell(data_row, COL_PRESENT, value='' if is_blank else r['present'])
            ws.cell(data_row, COL_TOTAL, value='' if is_blank else r['total'])
            ws.cell(data_row, COL_EFF, value='' if is_blank else r['eff'])
            for col in range(1, ncols + 1):
                if col in (COL_DS_TIME, COL_DS_H, COL_PS_TIME, COL_PS_H, COL_DAY_TOTAL) and data_row > first_r:
                    continue
                cell = ws.cell(data_row, col)
                cell.border = thin
                if col in (1, COL_NAME):
                    cell.fill = band_fill
                    cell.font = num_font if col == 1 else faculty_name_cell_font
                elif is_blank:
                    cell.font = reassigned_blank_font if r.get('is_blank_reassigned') else data_font
                    cell.fill = reassigned_blank_row_fill if r.get('is_blank_reassigned') else band_fill
                elif col == COL_PRESENT:
                    if r.get('attendance_filled'):
                        if is_mass_bunk:
                            cell.font = mass_bunk_num_font
                        elif is_ex:
                            cell.font = etl_num_font
                        elif is_ptl:
                            cell.font = ptl_num_font
                        else:
                            cell.font = num_font
                    else:
                        cell.font = present_missing_font
                    cell.fill = row_fill
                elif col in (3, COL_TOTAL, COL_EFF, COL_DAY_TOTAL):
                    if is_mass_bunk:
                        cell.font = mass_bunk_num_font
                    elif is_ex:
                        cell.font = etl_num_font
                    elif is_ptl:
                        cell.font = ptl_num_font
                    else:
                        cell.font = num_font
                    cell.fill = row_fill
                else:
                    if is_mass_bunk:
                        cell.font = mass_bunk_data_font
                    elif is_ex:
                        cell.font = etl_data_font
                    elif is_ptl:
                        cell.font = ptl_data_font
                    else:
                        cell.font = data_font
                    cell.fill = row_fill
                cell.alignment = dr_cell_align
            data_row += 1
        last_r = data_row - 1
        if last_r > first_r:
            ws.merge_cells(start_row=first_r, start_column=1, end_row=last_r, end_column=1)
            ws.merge_cells(start_row=first_r, start_column=COL_NAME, end_row=last_r, end_column=COL_NAME)
            ws.merge_cells(start_row=first_r, start_column=COL_DS_TIME, end_row=last_r, end_column=COL_DS_TIME)
            ws.merge_cells(start_row=first_r, start_column=COL_DS_H, end_row=last_r, end_column=COL_DS_H)
            ws.merge_cells(start_row=first_r, start_column=COL_PS_TIME, end_row=last_r, end_column=COL_PS_TIME)
            ws.merge_cells(start_row=first_r, start_column=COL_PS_H, end_row=last_r, end_column=COL_PS_H)
            ws.merge_cells(start_row=first_r, start_column=COL_DAY_TOTAL, end_row=last_r, end_column=COL_DAY_TOTAL)
        ws.cell(first_r, COL_DS_TIME, value=ds_info['timing'] or '—').fill = ds_fill
        ws.cell(first_r, COL_DS_TIME).font = Font(name='Calibri', size=12, bold=True)
        ws.cell(first_r, COL_DS_TIME).alignment = dr_cell_align
        ds_h_val = round(float(ds_info.get('hours') or 0), 2)
        ds_h_cell = ws.cell(first_r, COL_DS_H, value=ds_h_val)
        ds_h_cell.fill = ds_fill
        ds_h_cell.font = Font(name='Calibri', size=12, bold=True)
        ds_h_cell.alignment = dr_cell_align
        ws.cell(first_r, COL_PS_TIME, value=ps_info['timing'] or '—').fill = ds_fill
        ws.cell(first_r, COL_PS_TIME).font = Font(name='Calibri', size=12, bold=True)
        ws.cell(first_r, COL_PS_TIME).alignment = dr_cell_align
        ps_h_val = round(float(ps_info.get('hours') or 0), 2)
        ps_h_cell = ws.cell(first_r, COL_PS_H, value=ps_h_val)
        ps_h_cell.fill = ds_fill
        ps_h_cell.font = Font(name='Calibri', size=12, bold=True)
        ps_h_cell.alignment = dr_cell_align
        tot_cell = ws.cell(first_r, COL_DAY_TOTAL, value=round(day_total, 2))
        tot_cell.fill = eff_fill
        tot_cell.font = Font(name='Calibri', size=12, bold=True)
        tot_cell.alignment = dr_cell_align
        ws.cell(first_r, 1).alignment = dr_cell_align
        ws.cell(first_r, 2).alignment = dr_cell_align
        for rr in range(first_r, last_r + 1):
            for cc in range(1, ncols + 1):
                b_kw = {'left': thin.left, 'right': thin.right, 'top': thin.top, 'bottom': thin.bottom}
                if rr == first_r:
                    b_kw['top'] = block_side
                if rr == last_r:
                    b_kw['bottom'] = thick_sep
                elif rr < last_r:
                    b_kw['bottom'] = thin.bottom
                if cc == 1:
                    b_kw['left'] = block_side
                if cc == ncols:
                    b_kw['right'] = block_side
                ws.cell(rr, cc).border = Border(**b_kw)

    tot_r = data_row
    ws.row_dimensions[tot_r].height = 26
    grand_top = Side(style='double', color='1E3A8A')
    grand_bottom = Side(style='thick', color='1E3A8A')
    grand_side = Side(style='medium', color='1E3A8A')

    total_lbl_fill = PatternFill(start_color='1E40AF', end_color='1E40AF', fill_type='solid')
    total_lbl_font = Font(name='Calibri', size=12, bold=True, color='FFFFFF')
    total_mid_fill = PatternFill(start_color='FEF3C7', end_color='FEF3C7', fill_type='solid')
    total_mid_font = Font(name='Calibri', size=12, bold=True, color='78350F')
    total_lec_fill = PatternFill(start_color='FBBF24', end_color='FBBF24', fill_type='solid')
    total_lec_font = Font(name='Calibri', size=12, bold=True, color='451A03')
    total_ds_fill = PatternFill(start_color='34D399', end_color='34D399', fill_type='solid')
    total_ds_font = Font(name='Calibri', size=12, bold=True, color='064E3B')
    total_ps_fill = PatternFill(start_color='2DD4BF', end_color='2DD4BF', fill_type='solid')
    total_ps_font = Font(name='Calibri', size=12, bold=True, color='134E4A')
    total_eff_fill = PatternFill(start_color='A78BFA', end_color='A78BFA', fill_type='solid')
    total_eff_font = Font(name='Calibri', size=12, bold=True, color='312E81')
    total_allot_fill = PatternFill(start_color='F59E0B', end_color='F59E0B', fill_type='solid')
    total_allot_font = Font(name='Calibri', size=12, bold=True, color='78350F')

    ws.merge_cells(start_row=tot_r, start_column=1, end_row=tot_r, end_column=COL_SUB)
    ctot = ws.cell(tot_r, 1, value='Grand total')
    ctot.font = total_lbl_font
    ctot.fill = total_lbl_fill
    ctot.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ctot.border = Border(top=grand_top, left=grand_side, bottom=grand_bottom, right=thin.right)

    c11 = ws.cell(tot_r, COL_LT, value=f'{grand_lecture_rows} lecture row(s)')
    c11.font = total_lec_font
    c11.fill = total_lec_fill
    c11.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    c11.border = Border(top=grand_top, left=thin.left, bottom=grand_bottom, right=thin.right)

    for col in (COL_PROXY, COL_PRESENT, COL_TOTAL, COL_DS_TIME, COL_PS_TIME):
        cell = ws.cell(tot_r, col, value='')
        cell.fill = total_mid_fill
        cell.font = total_mid_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = Border(top=grand_top, left=thin.left, bottom=grand_bottom, right=thin.right)

    ds_tot = ws.cell(tot_r, COL_DS_H, value=round(float(grand_doubt_h), 2))
    ds_tot.font = total_ds_font
    ds_tot.fill = total_ds_fill
    ds_tot.alignment = Alignment(horizontal='center', vertical='center')
    ds_tot.border = Border(top=grand_top, left=thin.left, bottom=grand_bottom, right=thin.right)

    ps_tot = ws.cell(tot_r, COL_PS_H, value=round(float(grand_project_h), 2))
    ps_tot.font = total_ps_font
    ps_tot.fill = total_ps_fill
    ps_tot.alignment = Alignment(horizontal='center', vertical='center')
    ps_tot.border = Border(top=grand_top, left=thin.left, bottom=grand_bottom, right=thin.right)

    eff_tot = ws.cell(tot_r, COL_EFF, value=round(grand_eff, 2))
    eff_tot.font = total_eff_font
    eff_tot.fill = total_eff_fill
    eff_tot.alignment = Alignment(horizontal='center', vertical='center')
    eff_tot.border = Border(top=grand_top, left=thin.left, bottom=grand_bottom, right=thin.right)

    allot_tot = ws.cell(tot_r, COL_DAY_TOTAL, value=round(grand_allotted, 2))
    allot_tot.font = total_allot_font
    allot_tot.fill = total_allot_fill
    allot_tot.alignment = Alignment(horizontal='center', vertical='center')
    allot_tot.border = Border(top=grand_top, left=thin.left, bottom=grand_bottom, right=grand_side)

    for col_letter, w in zip(
        'ABCDEFGHIJKLMNOPQRS',
        (6, 38, 8, 10, 8, 12, 8, 10, 22, 8, 12, 12, 10, 18, 11, 18, 11, 10, 12),
    ):
        ws.column_dimensions[col_letter].width = w


def _dr_term_phase_dates_set(dept):
    """All lecture-calendar dates that belong to configured teaching phases T1..T4."""
    out = set()
    if not dept:
        return out
    for ph in ('T1', 'T2', 'T3', 'T4'):
        for week in _compile_phase_weeks_date_objects(dept, ph):
            out.update(week)
    return out


def _dr_assigned_effective_for_row(row, institute_semester):
    """
    Assigned effective load for a scheduled row (independent of attendance save).
    Uses configured DR effective-load rules with full batch strength as present.
    """
    if not row or row.get('is_blank'):
        return 0.0
    total = int(row.get('total') or 0)
    if row.get('is_merged_lecture'):
        return float(_dr_effective_load_merged(True, total))
    base_lt = row.get('dr_base_lecture_code') or DrEffectiveLoadRule.LECTURE_TL
    is_extra = bool(row.get('is_extra_lecture'))
    eff, _ = _dr_effective_load_and_lecture_type_display(
        institute_semester, base_lt, total, True, is_extra, total
    )
    return float(eff)


def _dr_assigned_taken_metrics_by_faculty(departments, dates):
    """
    Returns faculty-wise DR metrics for summary export.
    across selected cumulative dates.
    """
    out = defaultdict(lambda: {
        'assigned_original_lectures': 0,
        'cancelled_tt_lectures': 0,
        'taken_lectures': 0,
        'taken_original_lectures': 0,
        'taken_adjusted_lectures': 0,
        'taken_extra_lectures': 0,
        'taken_merged_lectures': 0,
        'mass_bunk_lectures': 0,
        'assigned_effective': 0.0,
        'taken_effective': 0.0,
    })
    if not departments or not dates:
        return out
    dates_sorted = sorted(set(dates))
    for dept in [d for d in departments if d]:
        term_dates = _dr_term_phase_dates_set(dept)
        if not term_dates:
            continue
        for d in dates_sorted:
            if d not in term_dates:
                continue
            pref_cancel = _dr_build_prefetch_for_collect_rows(dept, d)
            merge_guest_keys = pref_cancel['merge_guest_keys']
            extra_by_batch_ts = pref_cancel['extra_by_batch_ts']
            adj_by_batch_ts = pref_cancel['adj_by_batch_ts']
            for lc in LectureCancellation.objects.filter(batch__department=dept, date=d).select_related('batch'):
                batch = lc.batch
                ts = _dr_norm_slot_ts(lc.time_slot)
                if not batch or not ts:
                    continue
                if (batch.id, ts) in merge_guest_keys:
                    continue
                if (batch.id, ts) in extra_by_batch_ts:
                    continue
                fac, subj = _dr_get_faculty_subject_slot_prefetch(d, batch, ts, pref_cancel)
                if not fac or not subj:
                    continue
                adj = adj_by_batch_ts.get((batch.id, ts))
                assigned_faculty = adj.original_faculty if adj and adj.original_faculty else fac
                if not assigned_faculty:
                    continue
                out[assigned_faculty.id]['cancelled_tt_lectures'] += 1
            for r in _dr_collect_rows_for_date(dept, d):
                if r.get('is_blank'):
                    continue
                fac_taken = r.get('faculty')
                fac_assigned = r.get('assigned_faculty') or fac_taken
                if not fac_taken or not fac_assigned:
                    continue
                is_merged = bool(r.get('is_merged_lecture'))
                is_extra = bool(r.get('is_extra_lecture'))
                base_code = (r.get('dr_base_lecture_code') or '').strip().upper()
                is_adjusted = (base_code == DrEffectiveLoadRule.LECTURE_PTL) and (not is_merged) and (not is_extra)
                is_original = (not is_merged) and (not is_extra) and (not is_adjusted)
                # Assigned (TT) should stay with original timetable faculty for all
                # scheduled timetable lectures (both normal + adjusted proxy cases).
                is_tt_assigned_slot = (not is_merged) and (not is_extra)
                if is_tt_assigned_slot:
                    out[fac_assigned.id]['assigned_original_lectures'] += 1
                    out[fac_assigned.id]['assigned_effective'] += _dr_assigned_effective_for_row(
                        r, dept.institute_semester
                    )
                if r.get('attendance_filled'):
                    out[fac_taken.id]['taken_lectures'] += 1
                    out[fac_taken.id]['taken_effective'] += float(r.get('eff') or 0.0)
                    if is_merged:
                        out[fac_taken.id]['taken_merged_lectures'] += 1
                    elif is_extra:
                        out[fac_taken.id]['taken_extra_lectures'] += 1
                    elif is_adjusted:
                        out[fac_taken.id]['taken_adjusted_lectures'] += 1
                    else:
                        out[fac_taken.id]['taken_original_lectures'] += 1
                    try:
                        if int(r.get('present_count_num') or 0) <= 0:
                            out[fac_taken.id]['mass_bunk_lectures'] += 1
                    except (TypeError, ValueError):
                        pass
    return out


def _dr_aggregate_week(dept, week_dates):
    """(fac_id, batch_id, subj_id) -> {'n': lecture count, 'eff': sum effective load} (attendance marked only)."""
    agg = defaultdict(lambda: {'n': 0, 'eff': 0.0})
    term_phase_dates = _dr_term_phase_dates_set(dept)
    for d in week_dates:
        if d not in term_phase_dates:
            continue
        for r in _dr_collect_rows_for_date(dept, d):
            if r.get('is_blank') or not r.get('attendance_filled'):
                continue
            b, s = r.get('batch'), r.get('subject')
            if b is None or s is None:
                continue
            key = (r['faculty'].id, b.id, s.id)
            agg[key]['n'] += 1
            agg[key]['eff'] += float(r.get('eff') or 0)
    return agg


def _dr_aggregate_week_departments(departments, week_dates):
    """Merge _dr_aggregate_week across departments (same keys: fac_id, batch_id, subj_id)."""
    agg = defaultdict(lambda: {'n': 0, 'eff': 0.0})
    if not departments or not week_dates:
        return agg
    for dept in departments:
        for k, v in _dr_aggregate_week(dept, week_dates).items():
            agg[k]['n'] += int(v['n'])
            agg[k]['eff'] += float(v['eff'])
    return agg


def _dr_daily_teaching_agg_for_date(dept, d):
    """Single-day slice of _dr_aggregate_week (attendance marked only)."""
    term_phase_dates = _dr_term_phase_dates_set(dept)
    if d not in term_phase_dates:
        return {}
    agg = {}
    for r in _dr_collect_rows_for_date(dept, d):
        if r.get('is_blank') or not r.get('attendance_filled'):
            continue
        b, s = r.get('batch'), r.get('subject')
        if b is None or s is None:
            continue
        key = (r['faculty'].id, b.id, s.id)
        if key not in agg:
            agg[key] = {'n': 0, 'eff': 0.0}
        agg[key]['n'] += 1
        agg[key]['eff'] += float(r.get('eff') or 0)
    return agg


def _dr_build_daily_teaching_agg_cache(departments, dates):
    """(department_id, date) -> partial teaching agg. Call _dr_collect_rows_for_date once per dept-day."""
    cache = {}
    dept_list = [d for d in (departments or []) if d]
    for d in sorted(set(dates or [])):
        for dept in dept_list:
            cache[(dept.pk, d)] = _dr_daily_teaching_agg_for_date(dept, d)
    return cache


def _dr_aggregate_week_departments_from_daily_cache(departments, week_dates, daily_cache):
    """Sum cached daily aggs — avoids re-running _dr_collect_rows_for_date for each export sheet."""
    agg = defaultdict(lambda: {'n': 0, 'eff': 0.0})
    if not departments or not week_dates or not daily_cache:
        return agg
    for dept in departments:
        if not dept:
            continue
        for d in week_dates:
            part = daily_cache.get((dept.pk, d))
            if not part:
                continue
            for k, v in part.items():
                agg[k]['n'] += int(v['n'])
                agg[k]['eff'] += float(v['eff'])
    return agg


def _iter_dr_global_week_specs_upto(calendar_dept, end_phase, end_week_1based):
    """Yield (phase, week_index_0based, week_dates, global_week_num) from T1 W1 through cutoff."""
    week_map = _dr_phase_weeks_map_with_after_phases(calendar_dept)
    phases = list(week_map.keys())
    if not phases:
        return
    if end_phase not in phases:
        end_phase = phases[0]
    end_idx = phases.index(end_phase)
    try:
        end_week_1based = max(1, int(end_week_1based))
    except (TypeError, ValueError):
        end_week_1based = 1
    phase_week_offsets = _get_phase_week_offsets(week_map)
    for pi, phase in enumerate(phases):
        if pi > end_idx:
            break
        weeks = week_map.get(phase, [])
        if not weeks:
            continue
        if pi < end_idx:
            wi_range = range(len(weeks))
        else:
            wi_range = range(min(end_week_1based, len(weeks)))
        for wi in wi_range:
            gwn = phase_week_offsets.get(phase, 0) + wi + 1
            yield phase, wi, weeks[wi], gwn


def _dr_write_combine_sheet(
    ws,
    dept,
    week_dates,
    phase,
    global_week_num,
    college_name,
    *,
    counts_override=None,
    title_line1=None,
    subtitle_line3=None,
    hdr_lectures='Total lectures (week)',
    hdr_overall='Weekly overall effective',
):
    thin = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    block_side = Side(style='medium', color='5C6B7A')
    thick_sep = Side(style='thick', color='1F2937')
    hdr_fill = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
    hdr_font = Font(name='Calibri', size=12, bold=True, color='FFFFFF')
    title_font = Font(name='Calibri', size=14, bold=True)
    subtitle_font = Font(name='Calibri', size=11, bold=True)
    data_font = Font(name='Calibri', size=12)
    num_font = Font(name='Calibri', size=12)
    band_fills = [
        PatternFill(start_color='F7F9FC', end_color='F7F9FC', fill_type='solid'),
        PatternFill(start_color='E8EDF5', end_color='E8EDF5', fill_type='solid'),
    ]
    total_label_fill = PatternFill(start_color='1F2937', end_color='1F2937', fill_type='solid')
    total_value_fill = PatternFill(start_color='FEF3C7', end_color='FEF3C7', fill_type='solid')
    total_label_font = Font(name='Calibri', size=12, bold=True, color='FFFFFF')
    total_value_font = Font(name='Calibri', size=12, bold=True, color='7C2D12')
    agg = counts_override if counts_override is not None else _dr_aggregate_week(dept, week_dates)
    fac_objs = {f.id: f for f in Faculty.objects.filter(department=dept)}
    batch_objs = {b.id: b for b in Batch.objects.filter(department=dept)}
    sub_objs = {s.id: s for s in Subject.objects.filter(department=dept)}
    dept_label = (dept.name or '')[:80]
    sem = _dr_semester_for_department(dept)

    keys_sorted = sorted(
        agg.keys(),
        key=lambda k: (
            fac_objs[k[0]].full_name.lower() if k[0] in fac_objs else '',
            batch_objs[k[1]].name if k[1] in batch_objs else '',
            sub_objs[k[2]].name.lower() if k[2] in sub_objs else '',
        ),
    )
    doubt_fac_ids = {
        dr.faculty_id
        for dr in _dr_filter_qs_for_same_iso_weeks(
            FacultyDoubtRequest.objects.filter(
                department=dept,
                status=FacultyDoubtRequest.STATUS_ACCEPTED,
            ),
            week_dates,
        )
    }
    project_fac_ids = {
        pr.faculty_id
        for pr in _dr_filter_qs_for_same_iso_weeks(
            FacultyProjectRequest.objects.filter(
                department=dept,
                status=FacultyProjectRequest.STATUS_ACCEPTED,
            ),
            week_dates,
        )
    }
    for fid in doubt_fac_ids:
        if fid not in fac_objs:
            fo = Faculty.objects.filter(pk=fid).select_related('department').first()
            if fo:
                fac_objs[fid] = fo
    for fid in project_fac_ids:
        if fid not in fac_objs:
            fo = Faculty.objects.filter(pk=fid).select_related('department').first()
            if fo:
                fac_objs[fid] = fo

    if title_line1 is None:
        title_line1 = 'WEEKLY REPORT — COMBINE'
    if subtitle_line3 is None:
        week_range = _dr_week_dates_range_label(week_dates)
        subtitle_line3 = f'{_dr_phase_label(phase)} — Week {global_week_num} — Sem {sem} ({week_range})'

    ncols = 13
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    ws.cell(1, 1, value=title_line1).font = title_font
    ws.cell(1, 1).alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    ws.cell(2, 1, value=f'COLLEGE NAME : {college_name}').font = subtitle_font
    ws.cell(2, 1).alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=ncols)
    ws.cell(3, 1, value=subtitle_line3).font = subtitle_font
    ws.cell(3, 1).alignment = Alignment(horizontal='center', vertical='center')

    hdrs = [
        'Sr No', 'Name of Faculty', 'Short Form', 'Course', 'DEPT', 'SEM', 'DIV', 'SUBJECT',
        hdr_lectures, 'Total effective load (0.75×)', 'Doubt solving (h)', 'Project solving (h)', hdr_overall,
    ]
    for col, h in enumerate(hdrs, start=1):
        cell = ws.cell(4, col, value=h)
        cell.font = hdr_font
        cell.fill = hdr_fill
        cell.border = thin
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    if not keys_sorted and not doubt_fac_ids and not project_fac_ids:
        ws.cell(5, 1, value='No data for this week.').font = data_font
        return

    fac_ids_order = sorted(
        set(k[0] for k in keys_sorted) | set(doubt_fac_ids) | set(project_fac_ids),
        key=lambda fid: (
            fac_objs[fid].full_name.lower() if fid in fac_objs else '',
            (fac_objs[fid].short_name or '') if fid in fac_objs else '',
        ),
    )

    row = 5
    sr = 0
    group_idx = 0
    grand_lectures = 0.0
    grand_eff = 0.0
    grand_ds = 0.0
    grand_ps = 0.0
    for fac_id in fac_ids_order:
        fac_keys = sorted(
            [k for k in keys_sorted if k[0] == fac_id],
            key=lambda k: (
                batch_objs[k[1]].name if k[1] in batch_objs else '',
                sub_objs[k[2]].name.lower() if k[2] in sub_objs else '',
            ),
        )
        fac = fac_objs.get(fac_id)
        ds_w = round(float(_dr_doubt_hours_for_faculty_on_dates(dept, fac, week_dates) if fac else 0.0), 2)
        ps_w = round(float(_dr_project_hours_for_faculty_on_dates(dept, fac, week_dates) if fac else 0.0), 2)
        week_sum = sum(agg[k]['eff'] for k in fac_keys)
        if not fac_keys and ds_w <= 0 and ps_w <= 0:
            continue
        sr += 1
        grand_lectures += sum(agg[k]['n'] for k in fac_keys)
        grand_eff += float(week_sum)
        grand_ds += float(ds_w)
        grand_ps += float(ps_w)
        band_fill = band_fills[group_idx % len(band_fills)]
        group_idx += 1
        first_r = row

        if not fac_keys:
            ws.cell(row, 1, value=sr)
            ws.cell(row, 2, value=_dr_faculty_name_cell_text(fac, include_initials_line=False) if fac else '')
            ws.cell(row, 3, value=fac.short_name if fac else '')
            ws.cell(row, 4, value='UG')
            ws.cell(row, 5, value=dept_label)
            ws.cell(row, 6, value=sem)
            ws.cell(row, 7, value='—')
            ws.cell(row, 8, value='Doubt/Project solving')
            ws.cell(row, 9, value=0)
            ws.cell(row, 10, value=0.0)
            for col in range(1, ncols + 1):
                cell = ws.cell(row, col)
                cell.border = thin
                cell.fill = band_fill
                cell.font = num_font if col in (1, 9, 10, 11, 12, 13) else data_font
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            row += 1
        else:
            for (fid, bid, sid) in fac_keys:
                cell_agg = agg[(fid, bid, sid)]
                nlec = cell_agg['n']
                row_eff = cell_agg['eff']
                b = batch_objs.get(bid)
                su = sub_objs.get(sid)
                ws.cell(row, 1, value=sr)
                ws.cell(row, 2, value=_dr_faculty_name_cell_text(fac, include_initials_line=False) if fac else '')
                ws.cell(row, 3, value=fac.short_name if fac else '')
                ws.cell(row, 4, value='UG')
                ws.cell(row, 5, value=dept_label)
                ws.cell(row, 6, value=sem)
                ws.cell(row, 7, value=b.name if b else '')
                ws.cell(row, 8, value=su.name if su else '')
                ws.cell(row, 9, value=nlec)
                ws.cell(row, 10, value=round(row_eff, 2))
                for col in range(1, ncols + 1):
                    cell = ws.cell(row, col)
                    cell.border = thin
                    cell.fill = band_fill
                    cell.font = num_font if col in (1, 9, 10, 11, 12, 13) else data_font
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                row += 1
        last_r = row - 1
        overall = round(week_sum + ds_w + ps_w, 2)
        if last_r > first_r:
            ws.merge_cells(start_row=first_r, start_column=1, end_row=last_r, end_column=1)
            ws.merge_cells(start_row=first_r, start_column=2, end_row=last_r, end_column=2)
            ws.merge_cells(start_row=first_r, start_column=3, end_row=last_r, end_column=3)
            ws.merge_cells(start_row=first_r, start_column=11, end_row=last_r, end_column=11)
            ws.merge_cells(start_row=first_r, start_column=12, end_row=last_r, end_column=12)
            ws.merge_cells(start_row=first_r, start_column=13, end_row=last_r, end_column=13)
        tot_ds = ws.cell(first_r, 11, value=ds_w)
        tot_ds.font = Font(name='Calibri', size=12, bold=True)
        tot_ds.alignment = Alignment(horizontal='center', vertical='center')
        tot_ps = ws.cell(first_r, 12, value=ps_w)
        tot_ps.font = Font(name='Calibri', size=12, bold=True)
        tot_ps.alignment = Alignment(horizontal='center', vertical='center')
        tot = ws.cell(first_r, 13, value=overall)
        tot.font = Font(name='Calibri', size=12, bold=True)
        tot.alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(first_r, 1).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.cell(first_r, 2).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.cell(first_r, 3).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        for rr in range(first_r, last_r + 1):
            for cc in range(1, ncols + 1):
                b_kw = {'left': thin.left, 'right': thin.right, 'top': thin.top, 'bottom': thin.bottom}
                if rr == first_r:
                    b_kw['top'] = block_side
                if rr == last_r:
                    b_kw['bottom'] = thick_sep
                elif rr < last_r:
                    b_kw['bottom'] = thin.bottom
                if cc == 1:
                    b_kw['left'] = block_side
                if cc == ncols:
                    b_kw['right'] = block_side
                ws.cell(rr, cc).border = Border(**b_kw)

    total_row = row + 1
    ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=8)
    t_lbl = ws.cell(total_row, 1, value='GRAND TOTAL')
    t_lbl.fill = total_label_fill
    t_lbl.font = total_label_font
    t_lbl.alignment = Alignment(horizontal='center', vertical='center')
    grand_overall = round(grand_eff + grand_ds + grand_ps, 2)
    total_values = (
        round(grand_lectures, 2),
        round(grand_eff, 2),
        round(grand_ds, 2),
        round(grand_ps, 2),
        grand_overall,
    )
    for col, val in zip((9, 10, 11, 12, 13), total_values):
        tc = ws.cell(total_row, col, value=val)
        tc.fill = total_value_fill
        tc.font = total_value_font
        tc.alignment = Alignment(horizontal='center', vertical='center')
    for cc in range(1, ncols + 1):
        cell = ws.cell(total_row, cc)
        b_kw = {'left': thin.left, 'right': thin.right, 'top': thick_sep, 'bottom': block_side}
        if cc == 1:
            b_kw['left'] = block_side
        if cc == ncols:
            b_kw['right'] = block_side
        cell.border = Border(**b_kw)
    ws.row_dimensions[total_row].height = 24

    for col_letter, w in zip(
        'ABCDEFGHIJKLM',
        (6, 38, 10, 8, 12, 8, 10, 24, 12, 14, 12, 12, 14),
    ):
        ws.column_dimensions[col_letter].width = w


def _dr_write_combine_sheet_departments(
    ws,
    departments,
    week_dates,
    phase,
    global_week_num,
    college_name,
    *,
    calendar_dept,
    counts_override=None,
    title_line1=None,
    subtitle_line3=None,
    hdr_lectures='Total lectures (week)',
    hdr_overall='Weekly overall effective',
    doubt_requests_prefetch=None,
    project_requests_prefetch=None,
):
    """WEEKLY COMBINE layout: attendance rows merged across multiple departments (per-row DEPT/SEM from batch).

    doubt_requests_prefetch/project_requests_prefetch: optional accepted rows for date__in week_dates
    (same depts as export); avoids one SQL query per faculty block when exporting many sheets.
    """
    thin = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    block_side = Side(style='medium', color='4338CA')
    thick_sep = Side(style='thick', color='1E293B')
    title_fill = PatternFill(start_color='3730A3', end_color='3730A3', fill_type='solid')
    title_font = Font(name='Calibri', size=16, bold=True, color='FFFFFF')
    college_fill = PatternFill(start_color='0D9488', end_color='0D9488', fill_type='solid')
    college_font = Font(name='Calibri', size=12, bold=True, color='FFFFFF')
    meta_fill = PatternFill(start_color='FEF3C7', end_color='FEF3C7', fill_type='solid')
    meta_font = Font(name='Calibri', size=11, bold=True, color='78350F')
    hdr_fill_left = PatternFill(start_color='1E40AF', end_color='1E40AF', fill_type='solid')
    hdr_fill_right = PatternFill(start_color='047857', end_color='047857', fill_type='solid')
    hdr_font = Font(name='Calibri', size=12, bold=True, color='FFFFFF')
    data_font = Font(name='Calibri', size=12, color='1F2937')
    fac_font = Font(name='Calibri', size=12, bold=True, color='1E3A8A')
    num_font = Font(name='Calibri', size=12, color='111827')
    num_bold_font = Font(name='Calibri', size=12, bold=True, color='111827')
    band_fills = [
        PatternFill(start_color='EFF6FF', end_color='EFF6FF', fill_type='solid'),
        PatternFill(start_color='ECFDF5', end_color='ECFDF5', fill_type='solid'),
    ]
    doubt_total_fill = PatternFill(start_color='D1FAE5', end_color='D1FAE5', fill_type='solid')
    overall_fill = PatternFill(start_color='FDE047', end_color='FDE047', fill_type='solid')
    doubt_total_font = Font(name='Calibri', size=12, bold=True, color='065F46')
    overall_font = Font(name='Calibri', size=12, bold=True, color='854D0E')
    total_label_fill = PatternFill(start_color='111827', end_color='111827', fill_type='solid')
    total_value_fill = PatternFill(start_color='FDE68A', end_color='FDE68A', fill_type='solid')
    total_label_font = Font(name='Calibri', size=12, bold=True, color='FFFFFF')
    total_value_font = Font(name='Calibri', size=12, bold=True, color='7C2D12')
    dept_list = [d for d in (departments or []) if d]
    dept_pks = [d.pk for d in dept_list]
    agg = (
        counts_override
        if counts_override is not None
        else _dr_aggregate_week_departments(dept_list, week_dates)
    )
    fac_ids = {k[0] for k in agg.keys()}
    batch_ids = {k[1] for k in agg.keys()}
    subj_ids = {k[2] for k in agg.keys()}
    fac_objs = {f.id: f for f in Faculty.objects.filter(pk__in=fac_ids).select_related('department')}
    batch_objs = {b.id: b for b in Batch.objects.filter(pk__in=batch_ids).select_related('department')}
    sub_objs = {s.id: s for s in Subject.objects.filter(pk__in=subj_ids).select_related('department')}
    sem_calendar = _dr_semester_for_department(calendar_dept) if calendar_dept else ''

    keys_sorted = sorted(
        agg.keys(),
        key=lambda k: (
            fac_objs[k[0]].full_name.lower() if k[0] in fac_objs else '',
            batch_objs[k[1]].name if k[1] in batch_objs else '',
            sub_objs[k[2]].name.lower() if k[2] in sub_objs else '',
        ),
    )
    week_iso_keys = _dr_iso_week_keys_from_dates(week_dates)
    if doubt_requests_prefetch is not None:
        doubt_rows_for_week = [
            dr for dr in doubt_requests_prefetch
            if dr.date and ((dr.date.isocalendar().year, dr.date.isocalendar().week) in week_iso_keys)
        ]
        doubt_fac_ids = {dr.faculty_id for dr in doubt_rows_for_week}
    else:
        doubt_rows_for_week = _dr_filter_qs_for_same_iso_weeks(
            FacultyDoubtRequest.objects.filter(
                department_id__in=dept_pks,
                status=FacultyDoubtRequest.STATUS_ACCEPTED,
            ),
            week_dates,
        )
        doubt_fac_ids = {dr.faculty_id for dr in doubt_rows_for_week}
    if project_requests_prefetch is not None:
        project_rows_for_week = [
            pr for pr in project_requests_prefetch
            if pr.date and ((pr.date.isocalendar().year, pr.date.isocalendar().week) in week_iso_keys)
        ]
        project_fac_ids = {pr.faculty_id for pr in project_rows_for_week}
    else:
        project_rows_for_week = _dr_filter_qs_for_same_iso_weeks(
            FacultyProjectRequest.objects.filter(
                department_id__in=dept_pks,
                status=FacultyProjectRequest.STATUS_ACCEPTED,
            ),
            week_dates,
        )
        project_fac_ids = {pr.faculty_id for pr in project_rows_for_week}
    for fid in doubt_fac_ids:
        if fid not in fac_objs:
            fo = Faculty.objects.filter(pk=fid).select_related('department').first()
            if fo:
                fac_objs[fid] = fo
    for fid in project_fac_ids:
        if fid not in fac_objs:
            fo = Faculty.objects.filter(pk=fid).select_related('department').first()
            if fo:
                fac_objs[fid] = fo

    if title_line1 is None:
        title_line1 = 'WEEKLY REPORT — COMBINE'
    if subtitle_line3 is None:
        week_range = _dr_week_dates_range_label(week_dates)
        subtitle_line3 = (
            f'{_dr_phase_label(phase)} — Week {global_week_num} — Sem {sem_calendar} '
            f'({week_range})'
        )

    ncols = 13
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    _t1 = ws.cell(1, 1, value=title_line1)
    _t1.font = title_font
    _t1.fill = title_fill
    _t1.alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    _t2 = ws.cell(2, 1, value=f'COLLEGE NAME : {college_name}')
    _t2.font = college_font
    _t2.fill = college_fill
    _t2.alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=ncols)
    _t3 = ws.cell(3, 1, value=subtitle_line3)
    _t3.font = meta_font
    _t3.fill = meta_fill
    _t3.alignment = Alignment(horizontal='center', vertical='center')

    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 28
    ws.row_dimensions[3].height = 26

    hdrs = [
        'Sr No', 'Name of Faculty', 'Short Form', 'Course', 'DEPT', 'SEM', 'DIV', 'SUBJECT',
        hdr_lectures, 'Total effective load (0.75×)', 'Doubt solving (h)', 'Project solving (h)', hdr_overall,
    ]
    for col, h in enumerate(hdrs, start=1):
        cell = ws.cell(4, col, value=h)
        cell.font = hdr_font
        cell.fill = hdr_fill_right if col >= 9 else hdr_fill_left
        cell.border = thin
        cell.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
    ws.row_dimensions[4].height = 32

    if not keys_sorted and not doubt_fac_ids and not project_fac_ids:
        _empty = ws.cell(5, 1, value='No data for this week.')
        _empty.font = Font(name='Calibri', size=11, italic=True, color='64748B')
        _empty.fill = PatternFill(start_color='F1F5F9', end_color='F1F5F9', fill_type='solid')
        return

    all_fac_ids = set(k[0] for k in keys_sorted) | set(doubt_fac_ids) | set(project_fac_ids)
    merge_groups: dict[str, set[int]] = defaultdict(set)
    for fid in all_fac_ids:
        fac_m = fac_objs.get(fid)
        if not fac_m:
            merge_groups[f'#{fid}'].add(fid)
        else:
            merge_groups[_dr_faculty_short_merge_key(fac_m)].add(fid)

    def _group_sort_key(mk: str) -> tuple:
        fids_g = merge_groups[mk]
        names = [
            (fac_objs[gf].full_name or '').lower()
            for gf in fids_g
            if fac_objs.get(gf)
        ]
        shorts = [
            (fac_objs[gf].short_name or '').upper()
            for gf in fids_g
            if fac_objs.get(gf)
        ]
        return (min(names) if names else '', min(shorts) if shorts else mk, mk)

    group_keys_order = sorted(merge_groups.keys(), key=_group_sort_key)

    def _rep_faculty_combine(group_fids: set[int]) -> Faculty | None:
        facs = [fac_objs[fid] for fid in group_fids if fac_objs.get(fid)]
        if not facs:
            return None
        return min(facs, key=lambda f: ((f.full_name or '').lower(), f.pk))

    row = 5
    sr = 0
    group_idx = 0
    fallback_dept = (dept_list[0].name or '')[:80] if dept_list else ''
    grand_lectures = 0.0
    grand_eff = 0.0
    grand_ds = 0.0
    grand_ps = 0.0

    for mk in group_keys_order:
        ids_in_group = merge_groups[mk]
        fac_keys = sorted(
            [k for k in keys_sorted if k[0] in ids_in_group],
            key=lambda k: (
                batch_objs[k[1]].name if k[1] in batch_objs else '',
                sub_objs[k[2]].name.lower() if k[2] in sub_objs else '',
            ),
        )
        fac = _rep_faculty_combine(ids_in_group)
        if doubt_requests_prefetch is not None:
            ds_w = round(
                float(_dr_doubt_hours_for_faculty_group_prefetched(doubt_rows_for_week, ids_in_group, fac_objs)),
                2,
            )
        else:
            ds_w = round(
                float(_dr_doubt_hours_for_faculty_group_departments(dept_list, ids_in_group, fac_objs, week_dates)),
                2,
            )
        if project_requests_prefetch is not None:
            ps_w = round(
                float(_dr_project_hours_for_faculty_group_prefetched(project_rows_for_week, ids_in_group, fac_objs)),
                2,
            )
        else:
            ps_w = round(
                float(_dr_project_hours_for_faculty_group_departments(dept_list, ids_in_group, fac_objs, week_dates)),
                2,
            )
        week_sum = sum(agg[k]['eff'] for k in fac_keys)
        if not fac_keys and ds_w <= 0 and ps_w <= 0:
            continue
        sr += 1
        grand_lectures += sum(agg[k]['n'] for k in fac_keys)
        grand_eff += float(week_sum)
        grand_ds += float(ds_w)
        grand_ps += float(ps_w)
        band_fill = band_fills[group_idx % len(band_fills)]
        group_idx += 1
        first_r = row

        if not fac_keys:
            dname = (fac.department.name if fac and fac.department else fallback_dept)
            sname = (
                _dr_semester_for_department(fac.department)
                if fac and fac.department
                else sem_calendar
            )
            ws.cell(row, 1, value=sr)
            ws.cell(row, 2, value=_dr_faculty_name_cell_text(fac, include_initials_line=False) if fac else '')
            ws.cell(row, 3, value=fac.short_name if fac else '')
            ws.cell(row, 4, value='UG')
            ws.cell(row, 5, value=dname)
            ws.cell(row, 6, value=sname)
            ws.cell(row, 7, value='—')
            ws.cell(row, 8, value='Doubt/Project solving')
            ws.cell(row, 9, value=0)
            ws.cell(row, 10, value=0.0)
            for col in range(1, ncols + 1):
                cell = ws.cell(row, col)
                cell.border = thin
                cell.fill = band_fill
                if col in (2, 3):
                    cell.font = fac_font
                elif col == 1 or col in (9, 10):
                    cell.font = num_bold_font
                elif col in (11, 12, 13):
                    cell.font = num_bold_font
                else:
                    cell.font = data_font
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            row += 1
        else:
            for (fid, bid, sid) in fac_keys:
                cell_agg = agg[(fid, bid, sid)]
                nlec = cell_agg['n']
                row_eff = cell_agg['eff']
                b = batch_objs.get(bid)
                su = sub_objs.get(sid)
                bd = b.department if b else None
                dname = (bd.name if bd else fallback_dept)[:80]
                sname = _dr_semester_for_department(bd) if bd else sem_calendar
                ws.cell(row, 1, value=sr)
                ws.cell(row, 2, value=_dr_faculty_name_cell_text(fac, include_initials_line=False) if fac else '')
                ws.cell(row, 3, value=fac.short_name if fac else '')
                ws.cell(row, 4, value='UG')
                ws.cell(row, 5, value=dname)
                ws.cell(row, 6, value=sname)
                ws.cell(row, 7, value=b.name if b else '')
                ws.cell(row, 8, value=su.name if su else '')
                ws.cell(row, 9, value=nlec)
                ws.cell(row, 10, value=round(row_eff, 2))
                for col in range(1, ncols + 1):
                    cell = ws.cell(row, col)
                    cell.border = thin
                    cell.fill = band_fill
                    if col in (2, 3):
                        cell.font = fac_font
                    elif col == 1 or col in (9, 10):
                        cell.font = num_bold_font
                    elif col in (11, 12, 13):
                        cell.font = num_bold_font
                    else:
                        cell.font = data_font
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                row += 1
        last_r = row - 1
        overall = round(week_sum + ds_w + ps_w, 2)
        if last_r > first_r:
            ws.merge_cells(start_row=first_r, start_column=1, end_row=last_r, end_column=1)
            ws.merge_cells(start_row=first_r, start_column=2, end_row=last_r, end_column=2)
            ws.merge_cells(start_row=first_r, start_column=3, end_row=last_r, end_column=3)
            ws.merge_cells(start_row=first_r, start_column=11, end_row=last_r, end_column=11)
            ws.merge_cells(start_row=first_r, start_column=12, end_row=last_r, end_column=12)
            ws.merge_cells(start_row=first_r, start_column=13, end_row=last_r, end_column=13)
        tot_ds = ws.cell(first_r, 11, value=ds_w)
        tot_ds.font = doubt_total_font
        tot_ds.fill = doubt_total_fill
        tot_ds.alignment = Alignment(horizontal='center', vertical='center')
        tot_ps = ws.cell(first_r, 12, value=ps_w)
        tot_ps.font = doubt_total_font
        tot_ps.fill = doubt_total_fill
        tot_ps.alignment = Alignment(horizontal='center', vertical='center')
        tot = ws.cell(first_r, 13, value=overall)
        tot.font = overall_font
        tot.fill = overall_fill
        tot.alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(first_r, 1).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.cell(first_r, 2).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.cell(first_r, 3).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        for rr in range(first_r, last_r + 1):
            for cc in range(1, ncols + 1):
                b_kw = {'left': thin.left, 'right': thin.right, 'top': thin.top, 'bottom': thin.bottom}
                if rr == first_r:
                    b_kw['top'] = block_side
                if rr == last_r:
                    b_kw['bottom'] = thick_sep
                elif rr < last_r:
                    b_kw['bottom'] = thin.bottom
                if cc == 1:
                    b_kw['left'] = block_side
                if cc == ncols:
                    b_kw['right'] = block_side
                ws.cell(rr, cc).border = Border(**b_kw)

    total_row = row + 1
    ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=8)
    t_lbl = ws.cell(total_row, 1, value='GRAND TOTAL')
    t_lbl.fill = total_label_fill
    t_lbl.font = total_label_font
    t_lbl.alignment = Alignment(horizontal='center', vertical='center')
    grand_overall = round(grand_eff + grand_ds + grand_ps, 2)
    total_values = (
        round(grand_lectures, 2),
        round(grand_eff, 2),
        round(grand_ds, 2),
        round(grand_ps, 2),
        grand_overall,
    )
    for col, val in zip((9, 10, 11, 12, 13), total_values):
        tc = ws.cell(total_row, col, value=val)
        tc.fill = total_value_fill
        tc.font = total_value_font
        tc.alignment = Alignment(horizontal='center', vertical='center')
    for cc in range(1, ncols + 1):
        cell = ws.cell(total_row, cc)
        b_kw = {'left': thin.left, 'right': thin.right, 'top': thick_sep, 'bottom': block_side}
        if cc == 1:
            b_kw['left'] = block_side
        if cc == ncols:
            b_kw['right'] = block_side
        cell.border = Border(**b_kw)
    ws.row_dimensions[total_row].height = 24

    for col_letter, w in zip(
        'ABCDEFGHIJKLM',
        (6, 38, 10, 8, 12, 8, 10, 24, 12, 14, 12, 12, 14),
    ):
        ws.column_dimensions[col_letter].width = w


def _build_daily_report_phase_workbook(dept, phase):
    """One sheet per week in phase (weekly combine only) + final phase-wide combined sheet."""
    college_name = getattr(settings, 'COLLEGE_DISPLAY_NAME', 'L.J. INSTITUTE OF ENGINEERING AND TECHNOLOGY')
    week_map = _dr_phase_weeks_map_with_after_phases(dept)
    phase_week_offsets = _get_phase_week_offsets(week_map)
    weeks_in_phase = week_map.get(phase, [])
    wb = Workbook()
    wb.remove(wb.active)
    all_phase_dates = []
    sem = _dr_semester_for_department(dept)
    for week_idx, week_dates in enumerate(weeks_in_phase):
        global_week_num = phase_week_offsets.get(phase, 0) + week_idx + 1
        ws = wb.create_sheet(title=_dr_week_sheet_title(phase, week_idx))
        _dr_write_combine_sheet(
            ws,
            dept,
            week_dates,
            phase,
            global_week_num,
            college_name,
            title_line1='WEEKLY COMBINE',
            subtitle_line3=(
                f'{_dr_phase_label(phase)} — Week {global_week_num} — Sem {sem} '
                f'({_dr_week_dates_range_label(week_dates)})'
            ),
        )
        all_phase_dates.extend(week_dates)
    all_phase_dates = sorted(set(all_phase_dates))
    counts_phase = _dr_aggregate_week(dept, all_phase_dates)
    ws_p = wb.create_sheet(title='Combined'[:31])
    _dr_write_combine_sheet(
        ws_p,
        dept,
        all_phase_dates,
        phase,
        0,
        college_name,
        counts_override=counts_phase,
        title_line1='PHASE COMBINE — ALL WEEKS',
        subtitle_line3=(
            f'{_dr_phase_label(phase)} — Full phase — Sem {sem} '
            f'({_dr_week_dates_range_label(all_phase_dates)}, {len(weeks_in_phase)} week(s))'
        ),
        hdr_lectures='Total lectures (phase)',
        hdr_overall='Phase overall effective',
    )
    return wb


def _build_daily_report_phases_range_workbook(dept, phases_included):
    """One combine sheet per week (global Week-1…N) across consecutive phases, then one Combined for the full date range."""
    college_name = getattr(settings, 'COLLEGE_DISPLAY_NAME', 'L.J. INSTITUTE OF ENGINEERING AND TECHNOLOGY')
    week_map = _dr_phase_weeks_map_with_after_phases(dept)
    phase_week_offsets = _get_phase_week_offsets(week_map)
    wb = Workbook()
    wb.remove(wb.active)
    all_range_dates = []
    sem = _dr_semester_for_department(dept)
    label_range = ' + '.join(_dr_phase_label(p) for p in phases_included)
    for phase in phases_included:
        for week_idx, week_dates in enumerate(week_map.get(phase, [])):
            global_week_num = phase_week_offsets.get(phase, 0) + week_idx + 1
            ws = wb.create_sheet(title=_dr_week_sheet_title(phase, week_idx))
            _dr_write_combine_sheet(
                ws,
                dept,
                week_dates,
                phase,
                global_week_num,
                college_name,
                title_line1='WEEKLY COMBINE',
                subtitle_line3=(
                    f'{_dr_phase_label(phase)} — Week {global_week_num} — Sem {sem} '
                    f'({_dr_week_dates_range_label(week_dates)})'
                ),
            )
            all_range_dates.extend(week_dates)
    all_range_dates = sorted(set(all_range_dates))
    n_weeks = sum(len(week_map.get(p, [])) for p in phases_included)
    counts_range = _dr_aggregate_week(dept, all_range_dates)
    ws_p = wb.create_sheet(title='Combined'[:31])
    _dr_write_combine_sheet(
        ws_p,
        dept,
        all_range_dates,
        phases_included[-1],
        0,
        college_name,
        counts_override=counts_range,
        title_line1='MULTI-PHASE COMBINE',
        subtitle_line3=(
            f'{label_range} — Sem {sem} '
            f'({_dr_week_dates_range_label(all_range_dates)}, {n_weeks} week(s))'
        ),
        hdr_lectures='Total lectures (range)',
        hdr_overall='Range overall effective',
    )
    return wb


def _build_daily_report_workbook(dept, phase, week_index, week_dates, global_week_num):
    college_name = getattr(settings, 'COLLEGE_DISPLAY_NAME', 'L.J. INSTITUTE OF ENGINEERING AND TECHNOLOGY')
    wb = Workbook()
    wb.remove(wb.active)
    for d in week_dates:
        title = d.strftime('%d-%b-%y')
        ws = wb.create_sheet(title=title[:31])
        _dr_write_daily_sheet(ws, dept, d, college_name)
    combine_title = f'Combine W{global_week_num}'
    ws_c = wb.create_sheet(title=combine_title[:31])
    _dr_write_combine_sheet(ws_c, dept, week_dates, phase, global_week_num, college_name)
    return wb


@login_required
def daily_report_export(request):
    """HOD / Super Admin: page to download phase/week Daily Report Excel."""
    from core.semester_scope import departments_for_admin_request

    if not _user_can_daily_report(request):
        messages.error(request, 'Only HOD or Super Admin can download the Daily Report.')
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    if is_super_admin(request):
        dept_override = request.GET.get('department_id')
        if dept_override:
            alt = get_department_if_in_active_institute_semester(request, dept_override)
            if alt:
                dept = alt
    week_map = _dr_phase_weeks_map_with_after_phases(dept)
    phases = list(week_map.keys())
    phase_week_offsets = _get_phase_week_offsets(week_map)
    week_map_serial = {p: [[d.isoformat() for d in w] for w in week_map[p]] for p in phases}
    phase_weeks_list = []
    for p in phases:
        weeks = week_map.get(p, [])
        opts = [
            (i, phase_week_offsets.get(p, 0) + i + 1, len(weeks[i]) if i < len(weeks) else 0)
            for i in range(len(weeks))
        ]
        phase_weeks_list.append((p, opts))
    ctx = {
        'department': dept,
        'phases': phases,
        'phase_options': [{'value': p, 'label': _dr_phase_label(p)} for p in phases],
        'phase_weeks_list': phase_weeks_list,
        'week_map_json': json.dumps(week_map_serial),
        'phase_week_offsets_json': json.dumps(phase_week_offsets),
        'departments': list(departments_for_admin_request(request)) if is_super_admin(request) else [],
        'is_super_admin': is_super_admin(request),
    }
    return render(request, 'core/admin/daily_report_export.html', ctx)


@login_required
def daily_report_excel(request):
    """Download DR workbook: one sheet per date in week + Combine sheet."""
    if not _user_can_daily_report(request):
        messages.error(request, 'Only HOD or Super Admin can download the Daily Report.')
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:daily_report_export')
    if is_super_admin(request):
        dept_override = request.GET.get('department_id')
        if dept_override:
            alt = get_department_if_in_active_institute_semester(request, dept_override)
            if alt:
                dept = alt

    week_map_all = _dr_phase_weeks_map_with_after_phases(dept)
    phases = list(week_map_all.keys())
    safe_dept = re.sub(r'[^\w\-]+', '_', (dept.name or 'dept')[:40])
    sem_tag = re.sub(r'[^\w\-]+', '', _dr_semester_for_department(dept)) or 'Sem'
    report_scope = (request.GET.get('report_scope') or 'week').lower().strip()

    range_scope_phases = {
        'range_t1_t2': ['T1', 'AFTER_T1', 'T2'],
        'range_t1_t2_t3': ['T1', 'AFTER_T1', 'T2', 'AFTER_T2', 'T3'],
        'range_all': ['T1', 'AFTER_T1', 'T2', 'AFTER_T2', 'T3', 'AFTER_T3', 'T4', 'AFTER_T4'],
    }
    range_fname_tag = {
        'range_t1_t2': 'T1plusT2',
        'range_t1_t2_t3': 'T1plusT2plusT3',
        'range_all': 'AllT1toT4',
    }

    if report_scope in range_scope_phases:
        phases_subset = range_scope_phases[report_scope]
        week_map_chk = week_map_all
        if sum(len(week_map_chk.get(p, [])) for p in phases_subset) == 0:
            messages.error(
                request,
                'No weeks in the selected range. Set term phases and schedule.',
            )
            return redirect('core:daily_report_export')
        wb = _build_daily_report_phases_range_workbook(dept, phases_subset)
        fname = f'DR_{safe_dept}_{range_fname_tag[report_scope]}_{sem_tag}.xlsx'
    else:
        phase = (request.GET.get('phase') or '').upper().strip()
        if phase not in phases:
            messages.error(request, 'Invalid phase.')
            return redirect('core:daily_report_export')

        if report_scope == 'phase':
            week_map_chk = week_map_all
            if not week_map_chk.get(phase):
                messages.error(request, 'No weeks in this phase. Set term phases and schedule.')
                return redirect('core:daily_report_export')
            wb = _build_daily_report_phase_workbook(dept, phase)
            fname = f'DR_{safe_dept}_{phase}_FullPhase_{sem_tag}.xlsx'
        else:
            week_index_str = request.GET.get('week_index', '').strip()
            try:
                week_index = int(week_index_str)
            except (TypeError, ValueError):
                messages.error(request, 'Select a week.')
                return redirect('core:daily_report_export')
            week_map = week_map_all
            weeks = week_map.get(phase, [])
            if not weeks:
                messages.error(request, 'No weeks in this phase. Set term phases and schedule.')
                return redirect('core:daily_report_export')
            if not (0 <= week_index < len(weeks)):
                messages.error(request, 'Invalid week for this phase.')
                return redirect('core:daily_report_export')
            week_dates = weeks[week_index]
            phase_week_offsets = _get_phase_week_offsets(week_map)
            global_week_num = phase_week_offsets.get(phase, 0) + week_index + 1
            wb = _build_daily_report_workbook(dept, phase, week_index, week_dates, global_week_num)
            fname = f'DR_{safe_dept}_{phase}_Week{global_week_num}_{sem_tag}.xlsx'

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    resp = HttpResponse(
        bio.getvalue(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    resp['Content-Disposition'] = f'attachment; filename="{fname}"'
    return resp


def _parse_cell_faculty_subject(cell_value):
    """
    Parse timetable cell to get (faculty_short_name, subject_name).
    Formats: "Subject (Faculty) (Room)", "Subject (Faculty) (Lab) (Lab)", "FAC-SUB-310", "FAC-SUB-408(L)"
    """
    if not cell_value or str(cell_value).strip() == '':
        return None, None
    text = str(cell_value).strip()
    # New format: DE (UMS) (301) or FSD-1 (DKU) (408-A) (Lab)
    new_pattern = r'^(.+?)\s*\(([^)]+)\)\s*\(([^)]+)\)'
    match = re.match(new_pattern, text)
    if match:
        subject = match.group(1).strip()
        faculty = match.group(2).strip()
        return faculty, subject
    # Old format: PHA-FSD_2-408-A(L) or PSK-DM-310
    parts = text.split('-')
    if len(parts) >= 2:
        faculty = parts[0].strip()
        subject = parts[1].strip()
        return faculty, subject
    return None, None


@login_required
def upload_timetable(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first from Dashboard.')
        return redirect('core:admin_dashboard')

    if request.method == 'POST':
        file = request.FILES.get('excel_file')
        replace_schedule = request.POST.get('replace_schedule') == 'on'
        effective_date_str = request.POST.get('effective_date', '').strip()
        if not file:
            messages.error(request, 'Please select an Excel file.')
            return redirect('core:upload_timetable')
        try:
            effective_date = datetime.strptime(effective_date_str, '%Y-%m-%d').date() if effective_date_str else datetime.now().date()
        except (ValueError, TypeError):
            effective_date = datetime.now().date()
        if not file.name.lower().endswith(('.xlsx', '.xls')):
            messages.error(request, 'Upload a valid Excel file (.xlsx or .xls).')
            return redirect('core:upload_timetable')
        try:
            wb = openpyxl.load_workbook(file, data_only=True)
        except Exception as e:
            messages.error(request, f'Could not read Excel: {e}')
            return redirect('core:upload_timetable')

        sheet = None
        for name in ['TT-CLASSWISE', 'TT CLASSWISE', 'Timetable', 'Sheet1']:
            if name in wb.sheetnames:
                sheet = wb[name]
                break
        if not sheet:
            sheet = wb.active
        if not sheet:
            messages.error(request, 'No sheet found in the workbook.')
            return redirect('core:upload_timetable')

        # Header row: row 3 (1-based) = batch names from column C onwards
        header_row = next(sheet.iter_rows(min_row=3, max_row=3, values_only=True), None)
        if not header_row:
            messages.error(request, 'Could not read header row (row 3). Expected batch names in columns from C.')
            return redirect('core:upload_timetable')

        batches = []
        for col_idx in range(2, len(header_row)):
            val = header_row[col_idx]
            if not val or not str(val).strip():
                continue
            batch_name = str(val).strip()
            if _looks_like_timing_header(batch_name):
                continue
            batches.append((col_idx, batch_name))

        if not batches:
            messages.error(request, 'No batch columns found in row 3 (columns C onwards).')
            return redirect('core:upload_timetable')

        for _, bname in batches:
            Batch.objects.get_or_create(department=dept, name=bname)

        # When replace: delete existing slots with this effective_from, then add new (replaces that version)
        # When add: only add new slots (keep existing)
        if replace_schedule:
            deleted, _ = ScheduleSlot.objects.filter(department=dept, effective_from=effective_date).delete()
            if deleted:
                messages.info(request, f'Replaced {deleted} existing slot(s) with effective date {effective_date}.')
        current_day = None
        created_slots = 0
        for row in sheet.iter_rows(min_row=4, values_only=True):
            first_col = row[0] if len(row) > 0 else None
            time_val = row[1] if len(row) > 1 else None
            if first_col and isinstance(first_col, str) and first_col.strip().upper() not in ('', 'RECESS'):
                current_day = _normalize_day(first_col)
            if not current_day or not time_val:
                continue
            if len(row) > 2 and isinstance(row[2], str) and row[2].strip().upper() == 'RECESS':
                continue
            time_slot = _normalize_time_slot(time_val)
            if not time_slot:
                continue
            for col_idx, batch_name in batches:
                if col_idx >= len(row):
                    continue
                cell_val = row[col_idx]
                fac, subj = _parse_cell_faculty_subject(cell_val)
                if not fac or not subj:
                    continue
                faculty_obj, _ = Faculty.objects.get_or_create(
                    department=dept,
                    short_name=fac,
                    defaults={'full_name': fac}
                )
                subject_obj, _ = Subject.objects.get_or_create(
                    department=dept,
                    name=subj,
                    defaults={}
                )
                batch_obj = Batch.objects.get(department=dept, name=batch_name)
                _, created = ScheduleSlot.objects.get_or_create(
                    department=dept,
                    batch=batch_obj,
                    day=current_day,
                    time_slot=time_slot,
                    effective_from=effective_date,
                    defaults={'faculty': faculty_obj, 'subject': subject_obj}
                )
                if created:
                    created_slots += 1

        # Exact counts after import (from database)
        slots_qs = ScheduleSlot.objects.filter(department=dept)  # All versions for summary count
        total_entries = slots_qs.count()
        total_days = slots_qs.values_list('day', flat=True).distinct().count()
        total_time_slots = slots_qs.values_list('time_slot', flat=True).distinct().count()
        total_batches = Batch.objects.filter(department=dept).count()
        total_subjects = Subject.objects.filter(department=dept).count()
        total_faculties = Faculty.objects.filter(department=dept).count()
        per_batch_raw = slots_qs.values('batch__name').annotate(count=Count('id')).order_by('batch__name')
        per_batch = [{'batch_name': r['batch__name'], 'count': r['count']} for r in per_batch_raw]
        import_summary = {
            'total_batches': total_batches,
            'total_days': total_days,
            'total_time_slots': total_time_slots,
            'total_subjects': total_subjects,
            'total_faculties': total_faculties,
            'total_entries': total_entries,
            'new_slots_added': created_slots,
            'replace_schedule': replace_schedule,
            'effective_date': effective_date,
            'per_batch': per_batch,
        }
        messages.success(request, 'Timetable imported successfully. See summary below.')
        from core.semester_scope import departments_for_admin_request

        departments = list(departments_for_admin_request(request))
        ctx = {
            'department': dept,
            'departments': departments,
            'import_summary': import_summary,
            'today': datetime.now().date(),
        }
        return render(request, 'core/admin/upload_timetable.html', ctx)

    from core.semester_scope import departments_for_admin_request

    departments = list(departments_for_admin_request(request))
    ctx = {
        'department': dept,
        'departments': departments,
        'today': datetime.now().date(),
    }
    return render(request, 'core/admin/upload_timetable.html', ctx)


# ---------- Admin: Term Phases ----------

def _parse_holiday_dates(text, phase_start, phase_end):
    """Parse holiday date string (newline or comma separated YYYY-MM-DD). Return list of date objects within phase range."""
    from datetime import datetime
    out = []
    if not text or not phase_start or not phase_end:
        return out
    # Ensure phase_start and phase_end are date objects (POST/model can give strings)
    try:
        if isinstance(phase_start, str):
            phase_start = datetime.strptime(phase_start, '%Y-%m-%d').date()
        if isinstance(phase_end, str):
            phase_end = datetime.strptime(phase_end, '%Y-%m-%d').date()
    except (ValueError, TypeError):
        return out
    for part in text.replace(',', '\n').split():
        part = part.strip()
        if not part:
            continue
        try:
            d = datetime.strptime(part, '%Y-%m-%d').date()
            if phase_start <= d <= phase_end:
                out.append(d)
        except ValueError:
            continue
    return sorted(set(out))


@login_required
def term_phases(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    tp, _ = TermPhase.objects.get_or_create(department=dept)
    if request.method == 'POST':
        for i in range(1, 5):
            setattr(tp, f't{i}_start', request.POST.get(f't{i}_start') or None)
            setattr(tp, f't{i}_end', request.POST.get(f't{i}_end') or None)
        tp.save()
        # Save holidays per phase (only dates within phase start–end)
        for i in range(1, 5):
            phase = f'T{i}'
            start = getattr(tp, f't{i}_start', None)
            end = getattr(tp, f't{i}_end', None)
            PhaseHoliday.objects.filter(department=dept, phase=phase).delete()
            raw = request.POST.get(f't{i}_holidays', '') or ''
            dates = _parse_holiday_dates(raw, start, end)
            for d in dates:
                PhaseHoliday.objects.get_or_create(department=dept, phase=phase, date=d)
        messages.success(request, 'Term phases and holidays saved.')
        return redirect('core:term_phases')
    # Load existing holidays per phase for the form
    holiday_lists = {}
    for i in range(1, 5):
        phase = f'T{i}'
        dates = list(
            PhaseHoliday.objects.filter(department=dept, phase=phase).order_by('date').values_list('date', flat=True)
        )
        holiday_lists[f't{i}_holidays_list'] = dates
        holiday_lists[f't{i}_holidays'] = '\n'.join(d.strftime('%Y-%m-%d') for d in dates)
    ctx = {'term_phase': tp, 'department': dept, **holiday_lists}
    return render(request, 'core/admin/term_phases.html', ctx)


# ---------- Admin: Daily Absent ----------

def _valid_dates(dept, term_phase):
    """Lecture days across all phases, excluding holidays. Uses get_all_schedule_days for versioned timetables."""
    if not term_phase:
        return []
    from core.schedule_utils import get_all_schedule_days
    days_set = get_all_schedule_days(dept) or _effective_day_set_for_dept(dept, datetime.now().date())
    days_set = {d.lower() for d in days_set if d}
    holidays = get_all_holiday_dates(dept)
    out = []
    for i in range(1, 5):
        start = getattr(term_phase, f't{i}_start', None)
        end = getattr(term_phase, f't{i}_end', None)
        if not start or not end:
            continue
        cur = start
        while cur <= end:
            if cur not in holidays and cur.strftime('%A').lower() in days_set:
                out.append(cur)
            cur += timedelta(days=1)
    return sorted(out)


def _global_week_no_for_department_date(dept, d):
    """1-based global week index (T1 weeks, then T2, …) if ``d`` falls in a configured phase week; else None."""
    phases = ['T1', 'T2', 'T3', 'T4']
    week_map = {p: _compile_phase_weeks_date_objects(dept, p) for p in phases}
    offsets = _get_phase_week_offsets(week_map)
    for p in phases:
        weeks = week_map.get(p) or []
        for i, week_dates in enumerate(weeks):
            if d in week_dates:
                return offsets.get(p, 0) + i + 1
    return None


def _daily_absent_lectures_for_date(dept, selected_date):
    """Scheduled lectures for a date (schedule + extra), grouped by batch name."""
    lectures_by_batch = defaultdict(list)
    if not selected_date:
        return {}
    cancelled_set = get_cancelled_lectures_set(dept)
    weekday = selected_date.strftime('%A')
    slots = [s for s in _effective_slots_for_date(dept, selected_date) if s.day == weekday]
    slots = sorted(slots, key=lambda s: (s.batch.name if s.batch else '', s.time_slot or ''))
    seen = set()
    for s in slots:
        if (selected_date, s.batch_id, s.time_slot) not in cancelled_set:
            seen.add((s.batch_id, s.time_slot))
            lectures_by_batch[s.batch.name].append(s)
    for ex in ExtraLecture.objects.filter(date=selected_date, batch__department=dept).select_related(
        'batch', 'subject', 'faculty'
    ):
        if (selected_date, ex.batch_id, ex.time_slot) in cancelled_set or (ex.batch_id, ex.time_slot) in seen:
            continue
        seen.add((ex.batch_id, ex.time_slot))
        virtual = type('Slot', (), {'batch': ex.batch, 'time_slot': ex.time_slot, 'subject': ex.subject, 'faculty': ex.faculty})()
        lectures_by_batch[ex.batch.name].append(virtual)
    return dict(lectures_by_batch)


def _daily_absent_enrich_and_missing(dept, selected_date, lectures_by_batch):
    """Attach absent_list to slots; return list of (faculty, batch, slot) missing attendance."""
    missing = []
    for batch_name, lectures in lectures_by_batch.items():
        for slot in lectures:
            fac, subj = get_faculty_subject_for_slot(selected_date, slot.batch, slot.time_slot)
            effective_faculty = fac if fac is not None else slot.faculty
            if subj is not None:
                slot.subject = subj
            if fac is not None:
                slot.faculty = fac
            att_qs = FacultyAttendance.objects.filter(
                date=selected_date, batch_id=slot.batch.id, lecture_slot=slot.time_slot
            )
            rec = att_qs.filter(faculty=effective_faculty).first() or att_qs.first()
            slot.absent_list = (
                [x.strip() for x in (rec.absent_roll_numbers or '').split(',') if x.strip()] if rec else []
            )
            if not rec:
                missing.append((effective_faculty.full_name, batch_name, slot.time_slot))
    return missing


def _daily_absent_attendance_for_lecture(selected_date, lec, fac=None):
    """FacultyAttendance row for a lecture (same lookup order as Excel export)."""
    att = FacultyAttendance.objects.filter(
        date=selected_date, batch=lec.batch, lecture_slot=lec.time_slot
    ).first()
    if fac and not att:
        att = FacultyAttendance.objects.filter(
            faculty=fac, date=selected_date, batch=lec.batch, lecture_slot=lec.time_slot
        ).first()
    if not att:
        att = FacultyAttendance.objects.filter(
            faculty=lec.faculty, date=selected_date, batch=lec.batch, lecture_slot=lec.time_slot
        ).first()
    return att


def _daily_absent_rows_for_batch(selected_date, lec_list):
    """
    Build export rows for one batch (No / Subject / Faculty / Absent Nos),
    with black/red/blue absent styling matching ``daily_absent_excel``.
    """
    from django.utils.html import escape

    lec_absents = []
    rows_raw = []
    for idx, lec in enumerate(lec_list, 1):
        fac, subj = get_faculty_subject_for_slot(selected_date, lec.batch, lec.time_slot)
        subj_name = subj.name if subj else lec.subject.name
        fac_name = fac.full_name if fac else lec.faculty.full_name
        att = _daily_absent_attendance_for_lecture(selected_date, lec, fac)
        absent_nos = (att.absent_roll_numbers or '').strip() if att else ''
        absents = [a.strip() for a in absent_nos.split(',') if a.strip()]
        lec_absents.append(set(absents))
        rows_raw.append({
            'no': idx,
            'subject': subj_name,
            'faculty': fac_name,
            'absents': absents,
            'att': att,
        })

    num_lects = len(lec_absents)
    all_absent = set()
    for s in lec_absents:
        all_absent.update(s)
    absent_in_all = (
        {r for r in all_absent if sum(1 for lec in lec_absents if r in lec) == num_lects}
        if num_lects
        else set()
    )
    absent_in_some = all_absent - absent_in_all

    out = []
    for row in rows_raw:
        if not row['absents']:
            out.append({
                'no': row['no'],
                'subject': row['subject'],
                'faculty': row['faculty'],
                'absent_html': 'NIL',
            })
            continue
        reasons = {}
        att = row['att']
        if att and att.absent_reasons:
            try:
                reasons = json.loads(att.absent_reasons)
            except Exception:
                pass
        parts = []
        for j, r in enumerate(row['absents']):
            reason = reasons.get(str(r), 'general')
            if reason != 'general':
                text = f'{escape(r)} ({escape(reason)})'
                parts.append(f'<span class="da-abs-blue">{text}</span>')
            elif r in absent_in_some:
                parts.append(f'<span class="da-abs-red">{escape(r)}</span>')
            else:
                parts.append(f'<span class="da-abs-black">{escape(r)}</span>')
            if j < len(row['absents']) - 1:
                parts.append(', ')
        out.append({
            'no': row['no'],
            'subject': row['subject'],
            'faculty': row['faculty'],
            'absent_html': ''.join(parts),
        })
    return out


def _daily_absent_pdf_pair_blocks(selected_date, lectures_by_batch):
    """Two batches per block, equal row heights — mirrors Excel grid layout."""
    empty = {'no': '', 'subject': '', 'faculty': '', 'absent_html': ''}
    batch_names = sorted(lectures_by_batch.keys())
    pairs = [batch_names[i:i + 2] for i in range(0, len(batch_names), 2)]
    blocks = []
    for pair in pairs:
        batches = []
        for name in pair:
            batches.append({
                'name': name,
                'rows': _daily_absent_rows_for_batch(selected_date, lectures_by_batch[name]),
            })
        max_rows = max(len(b['rows']) for b in batches) if batches else 0
        for b in batches:
            while len(b['rows']) < max_rows:
                b['rows'].append(dict(empty))
        grid_rows = []
        for ridx in range(max_rows):
            left = batches[0]['rows'][ridx]
            right = batches[1]['rows'][ridx] if len(batches) > 1 else dict(empty)
            grid_rows.append({'left': left, 'right': right})
        blocks.append({'batches': batches, 'grid_rows': grid_rows})
    return blocks


@login_required
def daily_absent(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    tp = TermPhase.objects.filter(department=dept).first()
    valid_dates = _valid_dates(dept, tp)
    date_str = request.GET.get('date')
    selected_date = None
    if date_str:
        try:
            selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
            if selected_date not in valid_dates:
                selected_date = valid_dates[0] if valid_dates else None
        except Exception:
            selected_date = valid_dates[0] if valid_dates else None
    else:
        selected_date = valid_dates[0] if valid_dates else None

    lectures_by_batch = _daily_absent_lectures_for_date(dept, selected_date) if selected_date else {}

    attendance_map = defaultdict(lambda: defaultdict(list))
    if selected_date:
        atts = FacultyAttendance.objects.filter(
            faculty__department=dept, date=selected_date
        )
        for a in atts:
            for r in (a.absent_roll_numbers or '').split(','):
                if r.strip():
                    attendance_map[a.batch.id][a.lecture_slot].append(r.strip())

    missing = _daily_absent_enrich_and_missing(dept, selected_date, lectures_by_batch) if selected_date else []

    can_generate = not missing and bool(lectures_by_batch)
    ctx = {
        'valid_dates': valid_dates, 'selected_date': selected_date,
        'lectures_by_batch': dict(lectures_by_batch),
        'attendance_map': dict(attendance_map),
        'missing_entries': missing, 'can_generate_report': can_generate,
        'department': dept,
    }
    return render(request, 'core/admin/daily_absent.html', ctx)


@login_required
def daily_absent_excel(request):
    """Export daily absent report: title, 2 batches per row, No/Subject/Faculty/Absent Nos (all absent numbers in one cell per lecture, with wrap text)."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    date_str = request.GET.get('date')
    if not date_str or not dept:
        return redirect('core:daily_absent')
    try:
        selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
    except Exception:
        return redirect('core:daily_absent')
    if selected_date in get_all_holiday_dates(dept):
        messages.warning(request, 'Selected date is a holiday; no lectures scheduled.')
        return redirect('core:daily_absent')
    lectures_by_batch = _daily_absent_lectures_for_date(dept, selected_date)
    from core.daily_absent_export import build_daily_absent_workbook, workbook_to_xlsx_bytes

    wb = build_daily_absent_workbook(dept, selected_date, lectures_by_batch)
    bio_val = workbook_to_xlsx_bytes(wb)
    resp = HttpResponse(bio_val, content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename=DailyAbsent_{selected_date:%Y-%m-%d}.xlsx'
    return resp


@login_required
def daily_absent_pdf(request):
    """Single-page landscape PDF: all batches on one sheet (like on-screen daily absent view)."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    date_str = request.GET.get('date')
    if not date_str or not dept:
        return redirect('core:daily_absent')
    try:
        selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
    except Exception:
        return redirect('core:daily_absent')
    if selected_date in get_all_holiday_dates(dept):
        messages.warning(request, 'Selected date is a holiday; no lectures scheduled.')
        return redirect('core:daily_absent')

    lectures_by_batch = _daily_absent_lectures_for_date(dept, selected_date)
    missing = _daily_absent_enrich_and_missing(dept, selected_date, lectures_by_batch)
    if missing:
        messages.warning(request, 'Cannot generate PDF until all lectures have attendance marked.')
        return redirect(f'{reverse("core:daily_absent")}?date={selected_date:%Y-%m-%d}')
    if not lectures_by_batch:
        messages.warning(request, 'No lectures for this date.')
        return redirect('core:daily_absent')

    try:
        from core.daily_absent_export import build_daily_absent_workbook, daily_absent_workbook_to_pdf_bytes

        wb = build_daily_absent_workbook(dept, selected_date, lectures_by_batch)
        pdf_bytes = daily_absent_workbook_to_pdf_bytes(wb)
        pdf_err = None
    except Exception as exc:
        import logging

        logging.getLogger(__name__).exception('Daily Absent PDF view failed')
        messages.error(request, f'Could not generate PDF: {exc}')
        return redirect(f'{reverse("core:daily_absent")}?date={selected_date:%Y-%m-%d}')

    if not pdf_bytes:
        messages.error(request, pdf_err or 'Could not generate PDF.')
        return redirect(f'{reverse("core:daily_absent")}?date={selected_date:%Y-%m-%d}')

    response = HttpResponse(pdf_bytes, content_type='application/pdf')
    response['Content-Disposition'] = f'attachment; filename=DailyAbsent_{selected_date:%Y-%m-%d}.pdf'
    return response


# ---------- Admin: Attendance Sheet Manager ----------

@login_required
def attendance_sheet_manager(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    tp = TermPhase.objects.filter(department=dept).first()
    batches = Batch.objects.filter(department=dept)
    phases = ['T1', 'T2', 'T3', 'T4']
    week_map = {}
    for p in phases:
        start = getattr(tp, f'{p.lower()}_start', None) if tp else None
        end = getattr(tp, f'{p.lower()}_end', None) if tp else None
        if not start or not end:
            week_map[p] = []
            continue
        from core.schedule_utils import get_all_schedule_days
        days_set = get_all_schedule_days(dept) or _effective_day_set_for_dept(dept, datetime.now().date())
        days_set = {d.lower() for d in days_set if d}
        dates = []
        cur = start
        while cur <= end:
            if cur.strftime('%A').lower() in days_set:
                dates.append(cur)
            cur += timedelta(days=1)
        # chunk by week
        weeks = []
        week = []
        last_w = None
        for d in sorted(dates):
            w = d.isocalendar()[1]
            if last_w is not None and w != last_w and week:
                weeks.append(week)
                week = []
            week.append(d)
            last_w = w
        if week:
            weeks.append(week)
        week_map[p] = [[d.isoformat() for d in w] for w in weeks]
    # All lecture dates for daily picker (any phase)
    all_dates = []
    for p in phases:
        for week_dates in week_map.get(p, []):
            for d_str in week_dates:
                try:
                    all_dates.append(datetime.strptime(d_str, '%Y-%m-%d').date())
                except Exception:
                    pass
    available_dates = sorted(set(all_dates))
    phase_week_offsets = _get_phase_week_offsets(week_map)
    ctx = {
        'department': dept, 'batches': batches, 'phases': phases,
        'week_map': week_map, 'week_map_json': json.dumps(week_map),
        'phase_week_offsets_json': json.dumps(phase_week_offsets),
        'available_dates': available_dates,
    }
    return render(request, 'core/admin/attendance_sheet_manager.html', ctx)


def _build_date_slots_list_for_batch(dept, batch, dates):
    """Return [(date, slots), ...] for this batch and list of dates (excluding holidays, excluding cancelled)."""
    cancelled_set = get_cancelled_lectures_set(dept)
    out = []
    for d in dates:
        weekday = d.strftime('%A')
        slots = [s for s in _effective_slots_for_date(dept, d, extra_filters={'batch': batch}) if s.day == weekday]
        slots = sorted(slots, key=lambda s: s.time_slot or '')
        slots = [s for s in slots if (d, batch.id, s.time_slot) not in cancelled_set]
        seen_slots = {s.time_slot for s in slots if s.time_slot}
        for ex in ExtraLecture.objects.filter(date=d, batch=batch).select_related('subject', 'faculty'):
            if (d, batch.id, ex.time_slot) in cancelled_set or ex.time_slot in seen_slots:
                continue
            seen_slots.add(ex.time_slot)
            virtual = type('Slot', (), {'time_slot': ex.time_slot, 'subject': ex.subject, 'faculty': ex.faculty})()
            slots.append(virtual)
        slots.sort(key=lambda s: s.time_slot or '')
        out.append((d, slots))
    return out


def _filter_date_slots_by_subject(date_slots_list, subject_id):
    """Filter date_slots_list to only slots for the given subject. Returns [(date, slots), ...]."""
    return [(d, [s for s in slots if s.subject_id == subject_id]) for d, slots in date_slots_list]


def _write_all_batches_combined_sheet(
    ws,
    batches,
    all_students,
    date_slots_union,
    batch_att_map,
    batch_date_slots_set,
    styles,
    overall_segments_per_batch,
    *,
    att_risk_min_pct: float = 75.0,
):
    """Write one sheet with all batches combined. Roll No, Name, Batch, then (date, slot) columns, then Overall.
    date_slots_union: [(d, slots), ...] slots have .time_slot. batch_date_slots_set: batch_id -> set of (d, time_slot).
    overall_segments_per_batch: [(batch, [(label, seg), ...]), ...]
    """
    thin_border = styles['thin_border']
    date_fill = styles['date_fill']
    date_font = styles['date_font']
    date_align = styles['date_align']
    header_font = styles['header_font']
    lect_fill = styles['lect_fill']
    lect_font = styles['lect_font']
    lect_align = styles['lect_align']
    red_font = styles['red_font']
    ws.title = 'All Batches'[:31]
    ws.cell(1, 1, 'Roll No').font = header_font
    ws.cell(1, 2, 'Student Name').font = header_font
    ws.cell(1, 3, 'Batch').font = header_font
    for c in range(1, 4):
        ws.cell(1, c).border = thin_border
        ws.cell(2, c).border = thin_border
    col = 4
    for d, slots in date_slots_union:
        n_lec = max(len(slots), 1)
        if n_lec > 1:
            ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + n_lec - 1)
        for c in range(col, col + n_lec):
            cell = ws.cell(row=1, column=c, value=d.strftime('%d-%b') if c == col else None)
            cell.border = thin_border
            cell.fill = date_fill
            cell.font = date_font
            cell.alignment = date_align
        for i, slot in enumerate(slots, start=1):
            subj_name = getattr(slot, 'subject', None) and getattr(slot.subject, 'name', None) or 'Lec'
            cell = ws.cell(row=2, column=col + i - 1, value=f'Lect {i}\n{subj_name}')
            cell.alignment = lect_align
            cell.fill = lect_fill
            cell.font = lect_font
            cell.border = thin_border
        if not slots:
            ws.cell(2, col, '').border = thin_border
        col += n_lec
    n_overall = len(overall_segments_per_batch[0][1]) * 3 if overall_segments_per_batch else 0
    if n_overall:
        overall_col_start = col
        ws.merge_cells(start_row=1, start_column=overall_col_start, end_row=1, end_column=overall_col_start + n_overall - 1)
        cell = ws.cell(row=1, column=overall_col_start, value='Overall Attendance')
        cell.border = thin_border
        cell.fill = date_fill
        cell.font = date_font
        cell.alignment = date_align
        seg_col = overall_col_start
        for label, _ in overall_segments_per_batch[0][1]:
            ws.merge_cells(start_row=2, start_column=seg_col, end_row=2, end_column=seg_col + 2)
            c = ws.cell(row=2, column=seg_col, value=label)
            c.border = thin_border
            c.fill = lect_fill
            c.font = lect_font
            c.alignment = date_align
            for i, sub in enumerate(('Total Lecture', 'Attended', '%')):
                cc = ws.cell(row=3, column=seg_col + i, value=sub)
                cc.border = thin_border
                cc.fill = lect_fill
                cc.font = lect_font
                cc.alignment = lect_align
            seg_col += 3
        col = overall_col_start + n_overall
    data_start_row = 4 if n_overall else 3
    for idx, s in enumerate(all_students, start=data_start_row):
        ws.cell(idx, 1, s.roll_no).border = thin_border
        ws.cell(idx, 2, s.name).border = thin_border
        ws.cell(idx, 3, s.batch.name).border = thin_border
        str_roll = str(s.roll_no)
        bid = s.batch_id
        att_map = batch_att_map.get(bid, {})
        batch_has = batch_date_slots_set.get(bid, set())
        c = 4
        for d, slots in date_slots_union:
            for slot in slots:
                key = (d, slot.time_slot)
                if key not in batch_has:
                    val = '—'
                elif key not in att_map:
                    val = '—'
                else:
                    val = 'A' if str_roll in att_map[key] else 'P'
                cell = ws.cell(idx, c, value=val)
                cell.border = thin_border
                if val == 'A':
                    cell.font = red_font
                c += 1
            if not slots:
                ws.cell(idx, c, '').border = thin_border
                c += 1
        if n_overall and overall_segments_per_batch:
            segs = next((segs for b, segs in overall_segments_per_batch if b.id == bid), [])
            for label, date_slots_seg in segs:
                held, attended = _student_held_attended_for_segment(date_slots_seg, att_map, str_roll)
                pct = round(attended / held * 100, 2) if held else 0
                ws.cell(idx, c, held).border = thin_border
                ws.cell(idx, c + 1, attended).border = thin_border
                pct_cell = ws.cell(idx, c + 2, f'{pct:.2f}%')
                pct_cell.border = thin_border
                if held and pct < att_risk_min_pct:
                    pct_cell.font = Font(color='FFFFFF', bold=True)
                    pct_cell.fill = PatternFill(start_color='DC3545', end_color='DC3545', fill_type='solid')
                c += 3
    ws.column_dimensions['A'].width = 10
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 10
    ws.freeze_panes = f'D{data_start_row}'


def _write_subject_all_batches_sheet(
    ws,
    subject_name,
    batches,
    all_students,
    batch_date_slots_subject,
    batch_att_map,
    styles,
    build_overall_fn,
    *,
    att_risk_min_pct: float = 75.0,
):
    """Write one sheet per subject with students from all batches. Same format as individual batch subject sheet.
    Roll No, Name, Batch (extra), date+lecture columns (date merged when multiple lectures), Overall.
    Only difference from individual: Batch column + all batches' students in one sheet."""
    # Build date_slots_union: [(date, n_lec), ...] - same structure as individual batch, n_lec = max slots per date
    date_to_nlec = {}
    for batch in batches:
        for d, slots in batch_date_slots_subject.get(batch.id, []):
            if slots:
                date_to_nlec[d] = max(date_to_nlec.get(d, 0), len(slots))
    date_slots_union = [(d, date_to_nlec[d]) for d in sorted(date_to_nlec.keys())]
    if not date_slots_union:
        return False
    # batch_slots_by_date: batch_id -> date -> [slot1, slot2, ...] for attendance lookup
    batch_slots_by_date = {}
    for batch in batches:
        d2slots = {}
        for d, slots in batch_date_slots_subject.get(batch.id, []):
            d2slots[d] = list(slots)
        batch_slots_by_date[batch.id] = d2slots
    thin_border = styles['thin_border']
    date_fill = styles['date_fill']
    date_font = styles['date_font']
    date_align = styles['date_align']
    header_font = styles['header_font']
    lect_fill = styles['lect_fill']
    lect_font = styles['lect_font']
    lect_align = styles['lect_align']
    red_font = styles['red_font']
    ws.title = (subject_name[:31] if subject_name else 'Subject')
    ws.cell(1, 1, 'Roll No').font = header_font
    ws.cell(1, 2, 'Student Name').font = header_font
    ws.cell(1, 3, 'Batch').font = header_font
    for c in range(1, 4):
        ws.cell(1, c).border = thin_border
        ws.cell(2, c).border = thin_border
        ws.cell(3, c).border = thin_border
    col = 4
    for d, n_lec in date_slots_union:
        if n_lec == 1:
            ws.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)
            cell = ws.cell(row=1, column=col, value=f"{d.strftime('%d-%b')}\nLect 1")
            cell.border = thin_border
            cell.fill = date_fill
            cell.font = date_font
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        else:
            if n_lec > 1:
                ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + n_lec - 1)
            for c in range(col, col + n_lec):
                cell = ws.cell(row=1, column=c, value=d.strftime('%d-%b') if c == col else None)
                cell.border = thin_border
                cell.fill = date_fill
                cell.font = date_font
                cell.alignment = date_align
            for i in range(1, n_lec + 1):
                cell = ws.cell(row=2, column=col + i - 1, value=f'Lect {i}\n{subject_name}')
                cell.alignment = lect_align
                cell.fill = lect_fill
                cell.font = lect_font
                cell.border = thin_border
        col += n_lec
    overall_segments_per_batch = []
    for batch in batches:
        segs = build_overall_fn(batch)
        if segs:
            overall_segments_per_batch.append((batch, segs))
    n_overall = len(overall_segments_per_batch[0][1]) * 3 if overall_segments_per_batch else 0
    if n_overall:
        overall_col_start = col
        for c in range(4, overall_col_start):
            ws.cell(3, c, '').border = thin_border
        ws.merge_cells(start_row=1, start_column=overall_col_start, end_row=1, end_column=overall_col_start + n_overall - 1)
        cell = ws.cell(row=1, column=overall_col_start, value='Overall Attendance')
        cell.border = thin_border
        cell.fill = date_fill
        cell.font = date_font
        cell.alignment = date_align
        seg_col = overall_col_start
        for label, _ in overall_segments_per_batch[0][1]:
            ws.merge_cells(start_row=2, start_column=seg_col, end_row=2, end_column=seg_col + 2)
            c = ws.cell(row=2, column=seg_col, value=label)
            c.border = thin_border
            c.fill = lect_fill
            c.font = lect_font
            c.alignment = date_align
            for i, sub in enumerate(('Total Lecture', 'Attended', '%')):
                cc = ws.cell(row=3, column=seg_col + i, value=sub)
                cc.border = thin_border
                cc.fill = lect_fill
                cc.font = lect_font
                cc.alignment = lect_align
            seg_col += 3
        col = overall_col_start + n_overall
    data_start_row = 4 if n_overall else 3
    for idx, s in enumerate(all_students, start=data_start_row):
        ws.cell(idx, 1, s.roll_no).border = thin_border
        ws.cell(idx, 2, s.name).border = thin_border
        ws.cell(idx, 3, s.batch.name).border = thin_border
        str_roll = str(s.roll_no)
        bid = s.batch_id
        att_map = batch_att_map.get(bid, {})
        batch_slots = batch_slots_by_date.get(bid, {})
        c = 4
        for d, n_lec in date_slots_union:
            slots_for_date = batch_slots.get(d, [])
            for col_idx in range(n_lec):
                if col_idx < len(slots_for_date):
                    slot = slots_for_date[col_idx]
                    key = (d, slot.time_slot)
                    val = '—' if key not in att_map else ('A' if str_roll in att_map[key] else 'P')
                else:
                    val = '—'
                cell = ws.cell(idx, c, value=val)
                cell.border = thin_border
                if val == 'A':
                    cell.font = red_font
                c += 1
        if n_overall and overall_segments_per_batch:
            segs = next((segs for b, segs in overall_segments_per_batch if b.id == bid), [])
            for label, date_slots_seg in segs:
                held, attended = _student_held_attended_for_segment(date_slots_seg, att_map, str_roll)
                pct = round(attended / held * 100, 2) if held else 0
                ws.cell(idx, c, held).border = thin_border
                ws.cell(idx, c + 1, attended).border = thin_border
                pct_cell = ws.cell(idx, c + 2, f'{pct:.2f}%')
                pct_cell.border = thin_border
                if held and pct < att_risk_min_pct:
                    pct_cell.font = Font(color='FFFFFF', bold=True)
                    pct_cell.fill = PatternFill(start_color='DC3545', end_color='DC3545', fill_type='solid')
                c += 3
    ws.column_dimensions['A'].width = 10
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 10
    ws.freeze_panes = f'D{data_start_row}'
    return True


def _attendance_sheet_dates_for_period(dept, period_type, phase, week_index=None, single_date=None):
    """Return list of dates for the chosen period (excluding holidays). week_index is 0-based index into week_map[phase].
    Uses get_all_schedule_days for versioned timetables."""
    tp = TermPhase.objects.filter(department=dept).first()
    from core.schedule_utils import get_all_schedule_days
    days_set = get_all_schedule_days(dept) or _effective_day_set_for_dept(dept, datetime.now().date())
    days_set = {d.lower() for d in days_set if d}
    if period_type == 'daily' and single_date:
        holidays = get_all_holiday_dates(dept)
        if single_date in holidays:
            return []
        return [single_date] if single_date.strftime('%A').lower() in days_set else []
    if period_type == 'weekly' and phase and week_index is not None:
        start = getattr(tp, f'{phase.lower()}_start', None) if tp else None
        end = getattr(tp, f'{phase.lower()}_end', None) if tp else None
        if not start or not end:
            return []
        holidays = get_phase_holidays(dept, phase)
        dates = []
        cur = start
        while cur <= end:
            if cur not in holidays and cur.strftime('%A').lower() in days_set:
                dates.append(cur)
            cur += timedelta(days=1)
        weeks = []
        week = []
        last_w = None
        for d in sorted(dates):
            w = d.isocalendar()[1]
            if last_w is not None and w != last_w and week:
                weeks.append(week)
                week = []
            week.append(d)
            last_w = w
        if week:
            weeks.append(week)
        if 0 <= week_index < len(weeks):
            return weeks[week_index]
        return []
    if period_type == 'phase' and phase:
        start = getattr(tp, f'{phase.lower()}_start', None) if tp else None
        end = getattr(tp, f'{phase.lower()}_end', None) if tp else None
        if not start or not end:
            return []
        holidays = get_phase_holidays(dept, phase)
        dates = []
        cur = start
        while cur <= end:
            if cur not in holidays and cur.strftime('%A').lower() in days_set:
                dates.append(cur)
            cur += timedelta(days=1)
        return sorted(dates)
    return []


def _student_held_attended_for_segment(date_slots_segment, att_map, str_roll):
    """For one segment (list of (date, slots)), return (held, attended) for one student.
    held = total scheduled (excluding holidays). attended = only where attendance was taken AND student present."""
    held = attended = 0
    for d, slots in date_slots_segment:
        for slot in slots:
            held += 1
            key = (d, slot.time_slot)
            if key in att_map and str_roll not in att_map[key]:
                attended += 1
    return held, attended


def _write_one_batch_attendance_sheet(
    ws,
    batch,
    date_slots_list,
    students,
    att_map,
    styles,
    overall_segments=None,
    sheet_title=None,
    *,
    att_risk_min_pct: float = 75.0,
):
    """Write one batch's attendance data into worksheet ws. If overall_segments is given, append Overall Attendance block.
    overall_segments: list of (label, date_slots_sub_list) e.g. [('Week 1', w1_list), ('Week 2', w2_list), ('Overall', all_list)].
    sheet_title: optional custom title for the sheet (default: batch.name).
    Only includes dates that have lectures (skips dates with no slots).
    """
    date_slots_list = [(d, s) for d, s in date_slots_list if s]
    if overall_segments:
        overall_segments = [(label, [(d, s) for d, s in seg if s]) for label, seg in overall_segments]
    thin_border = styles['thin_border']
    date_fill = styles['date_fill']
    date_font = styles['date_font']
    date_align = styles['date_align']
    header_font = styles['header_font']
    lect_fill = styles['lect_fill']
    lect_font = styles['lect_font']
    lect_align = styles['lect_align']
    red_font = styles['red_font']

    data_start_row = 3
    header_rows = 2
    if overall_segments:
        header_rows = 3
        data_start_row = 4

    ws.title = ((sheet_title or batch.name or 'Sheet')[:31])
    ws.cell(1, 1, 'Roll No').font = header_font
    ws.cell(1, 2, 'Student Name').font = header_font
    ws.cell(1, 1).border = thin_border
    ws.cell(1, 2).border = thin_border
    ws.cell(2, 1, '').border = thin_border
    ws.cell(2, 2, '').border = thin_border
    if overall_segments:
        ws.cell(3, 1, '').border = thin_border
        ws.cell(3, 2, '').border = thin_border
    col = 3
    is_subject_sheet = bool(sheet_title)
    for d, slots in date_slots_list:
        n_lec = max(len(slots), 1)
        if is_subject_sheet and n_lec == 1:
            ws.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)
            cell = ws.cell(row=1, column=col, value=f"{d.strftime('%d-%b')}\nLect 1")
            cell.border = thin_border
            cell.fill = date_fill
            cell.font = date_font
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        else:
            if n_lec > 1:
                ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + n_lec - 1)
            for c in range(col, col + n_lec):
                cell = ws.cell(row=1, column=c, value=d.strftime('%d-%b') if c == col else None)
                cell.border = thin_border
                cell.fill = date_fill
                cell.font = date_font
                cell.alignment = date_align
            for i, slot in enumerate(slots, start=1):
                fac, subj = get_faculty_subject_for_slot(d, batch, slot.time_slot)
                subj_name = subj.name if subj else (slot.subject.name if slot.subject else 'N/A')
                cell = ws.cell(row=2, column=col + i - 1, value=f'Lect {i}\n{subj_name}')
                cell.alignment = lect_align
                cell.fill = lect_fill
                cell.font = lect_font
                cell.border = thin_border
            if not slots:
                ws.cell(2, col, '').border = thin_border
        col += n_lec

    if overall_segments:
        for c in range(3, col):
            ws.cell(3, c, '').border = thin_border

    # Overall Attendance block: merged header, then per-segment label row and (Total Lecture, Attended, %)
    if overall_segments:
        overall_col_start = col
        n_overall_cols = len(overall_segments) * 3
        ws.merge_cells(start_row=1, start_column=overall_col_start, end_row=1, end_column=overall_col_start + n_overall_cols - 1)
        cell = ws.cell(row=1, column=overall_col_start, value='Overall Attendance')
        cell.border = thin_border
        cell.fill = date_fill
        cell.font = date_font
        cell.alignment = date_align
        seg_col = overall_col_start
        for label, _ in overall_segments:
            ws.merge_cells(start_row=2, start_column=seg_col, end_row=2, end_column=seg_col + 2)
            c = ws.cell(row=2, column=seg_col, value=label)
            c.border = thin_border
            c.fill = lect_fill
            c.font = lect_font
            c.alignment = date_align
            for i, sub in enumerate(('Total Lecture', 'Attended', '%')):
                cc = ws.cell(row=3, column=seg_col + i, value=sub)
                cc.border = thin_border
                cc.fill = lect_fill
                cc.font = lect_font
                cc.alignment = lect_align
            seg_col += 3
        col = overall_col_start + n_overall_cols

    for idx, s in enumerate(students, start=data_start_row):
        ws.cell(idx, 1, s.roll_no).border = thin_border
        ws.cell(idx, 2, s.name).border = thin_border
        str_roll = str(s.roll_no)
        c = 3
        for d, slots in date_slots_list:
            for slot in slots:
                key = (d, slot.time_slot)
                if key not in att_map:
                    val = '—'
                else:
                    val = 'A' if str_roll in att_map[key] else 'P'
                cell = ws.cell(idx, c, value=val)
                cell.border = thin_border
                if val == 'A':
                    cell.font = red_font
                c += 1
            if not slots:
                ws.cell(idx, c, '').border = thin_border
                c += 1
        if overall_segments:
            for label, date_slots_seg in overall_segments:
                held, attended = _student_held_attended_for_segment(date_slots_seg, att_map, str_roll)
                pct = round(attended / held * 100, 2) if held else 0
                ws.cell(idx, c, held).border = thin_border
                ws.cell(idx, c + 1, attended).border = thin_border
                pct_cell = ws.cell(idx, c + 2, f'{pct:.2f}%')
                pct_cell.border = thin_border
                if held and pct < att_risk_min_pct:
                    pct_cell.font = Font(color='FFFFFF', bold=True)
                    pct_cell.fill = PatternFill(start_color='DC3545', end_color='DC3545', fill_type='solid')
                c += 3
    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 20
    ws.freeze_panes = f'C{data_start_row}'


@login_required
def attendance_sheet_excel(request):
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    batch_id = request.GET.get('batch')
    period_type = request.GET.get('period_type', 'phase')
    phase = request.GET.get('phase')
    week_index = request.GET.get('week')
    date_str = request.GET.get('date')
    if not dept:
        return redirect('core:attendance_sheet_manager')
    if not batch_id:
        return redirect('core:attendance_sheet_manager')

    all_batches = batch_id == 'all'
    if all_batches:
        batches = list(Batch.objects.filter(department=dept).order_by('name'))
        if not batches:
            messages.error(request, 'No batches in this department.')
            return redirect('core:attendance_sheet_manager')
    else:
        batch = Batch.objects.filter(pk=batch_id, department=dept).first()
        if not batch:
            return redirect('core:attendance_sheet_manager')
        batches = [batch]

    single_date = None
    if period_type == 'daily' and date_str:
        try:
            single_date = datetime.strptime(date_str, '%Y-%m-%d').date()
        except Exception:
            pass
    week_idx = None
    if period_type == 'weekly' and week_index is not None:
        try:
            week_idx = int(week_index)
        except Exception:
            pass
    if period_type in ('weekly', 'phase') and not phase:
        return redirect('core:attendance_sheet_manager')

    # For weekly we want "through week N" (weeks 0..week_idx) so the sheet shows all those weeks and Overall block has W1, W2, ... Overall
    phases_order = ['T1', 'T2', 'T3', 'T4']
    week_map = {p: _compile_phase_weeks_date_objects(dept, p) for p in phases_order} if phase else {}
    phase_week_offsets = _get_phase_week_offsets(week_map) if week_map else {}
    weeks_current_phase = week_map.get(phase, [])
    if period_type == 'weekly' and week_idx is not None and 0 <= week_idx < len(weeks_current_phase):
        dates = []
        for w in weeks_current_phase[: week_idx + 1]:
            dates.extend(w)
        dates = sorted(set(dates))
    else:
        dates = _attendance_sheet_dates_for_period(dept, period_type, phase, week_idx, single_date)
    if not dates:
        messages.error(request, 'No dates in selected period.')
        return redirect('core:attendance_sheet_manager')

    def build_overall_segments(batch, date_slots_list, att_map_batch):
        """Build list of (label, date_slots_sub_list) for Overall Attendance block. att_map_batch must cover all dates in any segment."""
        segments = []
        if period_type == 'daily':
            segments = [('Overall', date_slots_list)]
        elif period_type == 'weekly' and weeks_current_phase:
            # Previous phase overall when phase is T2, T3, T4
            phase_order = ['T1', 'T2', 'T3', 'T4']
            try:
                pi = phase_order.index(phase)
            except ValueError:
                pi = 0
            if pi > 0:
                for prev_i in range(pi):
                    prev_phase = phase_order[prev_i]
                    prev_weeks = _compile_phase_weeks_date_objects(dept, prev_phase)
                    prev_dates = []
                    for w in prev_weeks:
                        prev_dates.extend(w)
                    prev_dates = sorted(set(prev_dates))
                    prev_slots = _build_date_slots_list_for_batch(dept, batch, prev_dates)
                    segments.append((f'{prev_phase} Overall', prev_slots))
            offset = phase_week_offsets.get(phase, 0)
            for i in range(week_idx + 1):
                w_dates = weeks_current_phase[i]
                w_slots = _build_date_slots_list_for_batch(dept, batch, w_dates)
                label = f'Week {offset + i + 1}'
                segments.append((label, w_slots))
            segments.append(('Overall', date_slots_list))
        elif period_type == 'phase' and weeks_current_phase:
            offset = phase_week_offsets.get(phase, 0)
            for i, w in enumerate(weeks_current_phase):
                w_slots = _build_date_slots_list_for_batch(dept, batch, w)
                segments.append((f'Week {offset + i + 1}', w_slots))
            segments.append(('Overall', date_slots_list))
        return segments

    styles = {
        'thin_border': Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin')
        ),
        'date_fill': PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid'),
        'date_font': Font(bold=True, color='FFFFFF'),
        'date_align': Alignment(horizontal='center', vertical='center'),
        'header_font': Font(bold=True),
        'lect_fill': PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid'),
        'lect_font': Font(bold=True, color='FFFFFF'),
        'lect_align': Alignment(horizontal='center', vertical='center', wrap_text=True),
        'red_font': Font(color='FF0000'),
    }
    sheet_att_min = float(attendance_risk_min_percent(dept))

    wb = Workbook()
    first = True
    for batch in batches:
        if first:
            ws = wb.active
            first = False
        else:
            ws = wb.create_sheet(title=(batch.name[:31] if batch.name else 'Sheet'))

        students = list(Student.objects.filter(department=dept, batch=batch))
        students.sort(key=_roll_sort_key)
        date_slots_list = _build_date_slots_list_for_batch(dept, batch, dates)
        overall_segments = build_overall_segments(batch, date_slots_list, None)

        # att_map must cover all dates in main grid and in any segment (e.g. T1 when phase is T2)
        all_dates_for_att = set(d for d, _ in date_slots_list)
        for label, seg_slots in overall_segments:
            for d, _ in seg_slots:
                all_dates_for_att.add(d)
        att_map = {}
        for d in all_dates_for_att:
            for att in FacultyAttendance.objects.filter(batch=batch, date=d):
                key = (d, att.lecture_slot)
                att_map[key] = set(x.strip() for x in (att.absent_roll_numbers or '').split(',') if x.strip())

        _write_one_batch_attendance_sheet(
            ws, batch, date_slots_list, students, att_map, styles,
            overall_segments=overall_segments, att_risk_min_pct=sheet_att_min,
        )

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    global_week_num = phase_week_offsets.get(phase, 0) + week_idx + 1 if (period_type == 'weekly' and week_idx is not None and weeks_current_phase) else None
    if all_batches:
        if period_type == 'daily':
            fname = f'Attendance_All_{dates[0]:%Y-%m-%d}.xlsx'
        elif period_type == 'weekly' and global_week_num:
            fname = f'Attendance_All_{phase}_week{global_week_num}.xlsx'
        else:
            fname = f'Attendance_All_{phase}.xlsx'
    else:
        batch = batches[0]
        if period_type == 'daily':
            fname = f'Attendance_{batch.name}_{dates[0]:%Y-%m-%d}.xlsx'
        elif period_type == 'weekly' and global_week_num:
            fname = f'Attendance_{batch.name}_{phase}_week{global_week_num}.xlsx'
        else:
            fname = f'Attendance_{batch.name}_{phase}.xlsx'
    resp = HttpResponse(bio.getvalue(), content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename={fname}'
    return resp


@login_required
def attendance_sheet_subjectwise_manager(request):
    """Admin: Subject-wise Attendance — same form as Attendance Sheet but Excel has one tab per subject."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    tp = TermPhase.objects.filter(department=dept).first()
    batches = Batch.objects.filter(department=dept)
    phases = ['T1', 'T2', 'T3', 'T4']
    week_map = {}
    for p in phases:
        start = getattr(tp, f'{p.lower()}_start', None) if tp else None
        end = getattr(tp, f'{p.lower()}_end', None) if tp else None
        if not start or not end:
            week_map[p] = []
            continue
        from core.schedule_utils import get_all_schedule_days
        days_set = get_all_schedule_days(dept) or _effective_day_set_for_dept(dept, datetime.now().date())
        days_set = {d.lower() for d in days_set if d}
        dates = []
        cur = start
        while cur <= end:
            if cur.strftime('%A').lower() in days_set:
                dates.append(cur)
            cur += timedelta(days=1)
        weeks = []
        week = []
        last_w = None
        for d in sorted(dates):
            w = d.isocalendar()[1]
            if last_w is not None and w != last_w and week:
                weeks.append(week)
                week = []
            week.append(d)
            last_w = w
        if week:
            weeks.append(week)
        week_map[p] = [[d.isoformat() for d in w] for w in weeks]
    all_dates = []
    for p in phases:
        for week_dates in week_map.get(p, []):
            for d_str in week_dates:
                try:
                    all_dates.append(datetime.strptime(d_str, '%Y-%m-%d').date())
                except Exception:
                    pass
    available_dates = sorted(set(all_dates))
    phase_week_offsets = _get_phase_week_offsets(week_map)
    ctx = {
        'department': dept, 'batches': batches, 'phases': phases,
        'week_map': week_map, 'week_map_json': json.dumps(week_map),
        'phase_week_offsets_json': json.dumps(phase_week_offsets),
        'available_dates': available_dates,
    }
    return render(request, 'core/admin/attendance_sheet_subjectwise.html', ctx)


@login_required
def attendance_sheet_subjectwise_excel(request):
    """Export subject-wise attendance: one Excel tab per subject for the selected batch."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    batch_id = request.GET.get('batch')
    period_type = request.GET.get('period_type', 'phase')
    phase = request.GET.get('phase')
    week_index = request.GET.get('week')
    date_str = request.GET.get('date')
    if not dept or not batch_id:
        messages.error(request, 'Select a batch.')
        return redirect('core:attendance_sheet_subjectwise_manager')
    all_batches = batch_id == 'all'
    if all_batches:
        batches = list(Batch.objects.filter(department=dept).order_by('name'))
        if not batches:
            messages.error(request, 'No batches in this department.')
            return redirect('core:attendance_sheet_subjectwise_manager')
    else:
        batch = Batch.objects.filter(pk=batch_id, department=dept).first()
        if not batch:
            return redirect('core:attendance_sheet_subjectwise_manager')
        batches = [batch]
    single_date = None
    if period_type == 'daily' and date_str:
        try:
            single_date = datetime.strptime(date_str, '%Y-%m-%d').date()
        except Exception:
            pass
    week_idx = None
    if period_type == 'weekly' and week_index is not None:
        try:
            week_idx = int(week_index)
        except Exception:
            pass
    if period_type in ('weekly', 'phase') and not phase:
        return redirect('core:attendance_sheet_subjectwise_manager')
    phases_order = ['T1', 'T2', 'T3', 'T4']
    week_map = {p: _compile_phase_weeks_date_objects(dept, p) for p in phases_order} if phase else {}
    phase_week_offsets = _get_phase_week_offsets(week_map) if week_map else {}
    weeks_current_phase = week_map.get(phase, [])
    if period_type == 'weekly' and week_idx is not None and 0 <= week_idx < len(weeks_current_phase):
        dates = []
        for w in weeks_current_phase[: week_idx + 1]:
            dates.extend(w)
        dates = sorted(set(dates))
    else:
        dates = _attendance_sheet_dates_for_period(dept, period_type, phase, week_idx, single_date)
    if not dates:
        messages.error(request, 'No dates in selected period.')
        return redirect('core:attendance_sheet_subjectwise_manager')
    styles = {
        'thin_border': Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin')
        ),
        'date_fill': PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid'),
        'date_font': Font(bold=True, color='FFFFFF'),
        'date_align': Alignment(horizontal='center', vertical='center'),
        'header_font': Font(bold=True),
        'lect_fill': PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid'),
        'lect_font': Font(bold=True, color='FFFFFF'),
        'lect_align': Alignment(horizontal='center', vertical='center', wrap_text=True),
        'red_font': Font(color='FF0000'),
    }
    sheet_att_min = float(attendance_risk_min_percent(dept))

    def build_overall_segments_subject(batch, date_slots_list, subject_id):
        base_segments = []
        if period_type == 'daily':
            base_segments = [('Overall', date_slots_list)]
        elif period_type == 'weekly' and weeks_current_phase:
            phase_order = ['T1', 'T2', 'T3', 'T4']
            try:
                pi = phase_order.index(phase)
            except ValueError:
                pi = 0
            if pi > 0:
                for prev_i in range(pi):
                    prev_phase = phase_order[prev_i]
                    prev_weeks = _compile_phase_weeks_date_objects(dept, prev_phase)
                    prev_dates = []
                    for w in prev_weeks:
                        prev_dates.extend(w)
                    prev_dates = sorted(set(prev_dates))
                    prev_slots = _build_date_slots_list_for_batch(dept, batch, prev_dates)
                    base_segments.append((f'{prev_phase} Overall', prev_slots))
            offset = phase_week_offsets.get(phase, 0)
            for i in range(week_idx + 1):
                w_dates = weeks_current_phase[i]
                w_slots = _build_date_slots_list_for_batch(dept, batch, w_dates)
                label = f'Week {offset + i + 1}'
                base_segments.append((label, w_slots))
            base_segments.append(('Overall', date_slots_list))
        elif period_type == 'phase' and weeks_current_phase:
            offset = phase_week_offsets.get(phase, 0)
            for i, w in enumerate(weeks_current_phase):
                w_slots = _build_date_slots_list_for_batch(dept, batch, w)
                base_segments.append((f'Week {offset + i + 1}', w_slots))
            base_segments.append(('Overall', date_slots_list))
        return [(label, _filter_date_slots_by_subject(seg, subject_id) if subject_id else seg) for label, seg in base_segments]

    wb = Workbook()
    first = True
    if all_batches:
        all_students = []
        batch_date_slots = {}
        batch_att_map = {}
        batch_date_slots_set = {}
        all_date_slots_pairs = set()
        slot_by_key = {}
        overall_segments_per_batch = []
        subjects_all = set()
        for batch in batches:
            date_slots_list = _build_date_slots_list_for_batch(dept, batch, dates)
            date_slots_list = [(d, s) for d, s in date_slots_list if s]
            batch_date_slots[batch.id] = date_slots_list
            students = list(Student.objects.filter(department=dept, batch=batch))
            students.sort(key=_roll_sort_key)
            all_students.extend(students)
            s_set = set()
            for d, slots in date_slots_list:
                for slot in slots:
                    key = (d, slot.time_slot)
                    all_date_slots_pairs.add(key)
                    if key not in slot_by_key:
                        slot_by_key[key] = slot
                    s_set.add(key)
            batch_date_slots_set[batch.id] = s_set
            all_dates_for_att = set(d for d, _ in date_slots_list)
            att_map = {}
            for d in all_dates_for_att:
                for att in FacultyAttendance.objects.filter(batch=batch, date=d):
                    key = (d, att.lecture_slot)
                    att_map[key] = set(x.strip() for x in (att.absent_roll_numbers or '').split(',') if x.strip())
            batch_att_map[batch.id] = att_map
            segs = build_overall_segments_subject(batch, date_slots_list, None)
            if segs:
                segs = [(label, [(d, s) for d, s in seg if s]) for label, seg in segs]
            overall_segments_per_batch.append((batch, segs or []))
            for d, slots in date_slots_list:
                for slot in slots:
                    if slot.subject_id:
                        subjects_all.add((slot.subject_id, slot.subject.name if slot.subject else 'Subject'))
        all_students.sort(key=lambda s: (s.batch.name, _roll_sort_key(s)))
        date_slots_union = [(d, [slot_by_key[(d, t)]]) for (d, t) in sorted(all_date_slots_pairs)]
        if date_slots_union:
            ws = wb.active
            first = False
            _write_all_batches_combined_sheet(
                ws, batches, all_students, date_slots_union, batch_att_map, batch_date_slots_set,
                styles, overall_segments_per_batch, att_risk_min_pct=sheet_att_min,
            )
        for subject_id, subject_name in sorted(subjects_all, key=lambda x: x[1]):
            batch_date_slots_subject = {}
            for batch in batches:
                dsl = batch_date_slots.get(batch.id, [])
                batch_date_slots_subject[batch.id] = [(d, s) for d, s in _filter_date_slots_by_subject(dsl, subject_id) if s]
            if not any(batch_date_slots_subject.values()):
                continue
            def build_fn(b):
                return build_overall_segments_subject(b, batch_date_slots.get(b.id, []), subject_id)
            ws_subj = wb.create_sheet(title=(subject_name[:31] if subject_name else 'Subject'))
            _write_subject_all_batches_sheet(
                ws_subj, subject_name, batches, all_students, batch_date_slots_subject, batch_att_map, styles, build_fn,
                att_risk_min_pct=sheet_att_min,
            )
    else:
        batch = batches[0]
        date_slots_list = _build_date_slots_list_for_batch(dept, batch, dates)
        subjects_in_batch = set()
        for d, slots in date_slots_list:
            for s in slots:
                if s.subject_id:
                    subjects_in_batch.add((s.subject_id, s.subject.name if s.subject else 'Subject'))
        subjects_in_batch = sorted(subjects_in_batch, key=lambda x: x[1])
        students = list(Student.objects.filter(department=dept, batch=batch))
        students.sort(key=_roll_sort_key)
        all_dates_for_att = set(d for d, _ in date_slots_list)
        att_map = {}
        for d in all_dates_for_att:
            for att in FacultyAttendance.objects.filter(batch=batch, date=d):
                key = (d, att.lecture_slot)
                att_map[key] = set(x.strip() for x in (att.absent_roll_numbers or '').split(',') if x.strip())
        for subject_id, subject_name in subjects_in_batch:
            date_slots_subject = _filter_date_slots_by_subject(date_slots_list, subject_id)
            if not any(slots for _, slots in date_slots_subject):
                continue
            overall_segments = build_overall_segments_subject(batch, date_slots_list, subject_id)
            if first:
                ws = wb.active
                first = False
            else:
                ws = wb.create_sheet(title=(subject_name[:31] if subject_name else 'Sheet'))
            _write_one_batch_attendance_sheet(
                ws, batch, date_slots_subject, students, att_map, styles,
                overall_segments=overall_segments, sheet_title=subject_name, att_risk_min_pct=sheet_att_min,
            )
    if first:
        messages.warning(request, 'No subject data found for the selected period.')
        return redirect('core:attendance_sheet_subjectwise_manager')
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    batch_label = 'All' if all_batches else batches[0].name
    global_week_num = phase_week_offsets.get(phase, 0) + week_idx + 1 if (period_type == 'weekly' and week_idx is not None and weeks_current_phase) else None
    if period_type == 'daily':
        fname = f'Attendance_Subjectwise_{batch_label}_{dates[0]:%Y-%m-%d}.xlsx'
    elif period_type == 'weekly' and global_week_num:
        fname = f'Attendance_Subjectwise_{batch_label}_{phase}_week{global_week_num}.xlsx'
    else:
        fname = f'Attendance_Subjectwise_{batch_label}_{phase}.xlsx'
    resp = HttpResponse(bio.getvalue(), content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename={fname}'
    return resp


def _admin_analytics_data(dept, phase=None, week=None):
    """Compute analytics for admin dashboard: at-risk students, batch-wise, subject-wise, weekly trend, heat map.
    week: None or 'all' = all weeks; int (0-based) = cumulative through that week."""
    att_min = float(attendance_risk_min_percent(dept))
    tp = TermPhase.objects.filter(department=dept).first()
    phases = ['T1', 'T2', 'T3', 'T4']
    if not phase or phase not in phases:
        phase = next((p for p in phases if getattr(tp, f'{p.lower()}_start', None) and getattr(tp, f'{p.lower()}_end', None)), 'T1')
    week_map = {p: _compile_phase_weeks_date_objects(dept, p) for p in phases} if tp else {}
    phase_week_offsets = _get_phase_week_offsets(week_map) if week_map else {}
    weeks = week_map.get(phase, [])
    all_dates = set()
    if week is not None and week != 'all' and isinstance(week, int) and 0 <= week < len(weeks):
        for i in range(week + 1):
            all_dates.update(weeks[i])
    else:
        for w in weeks:
            all_dates.update(w)
    all_dates = sorted(all_dates)
    if not all_dates:
        return {
            'at_risk_students': [], 'batch_wise': [], 'subject_wise': [],
            'weekly_trend': [], 'heat_map': [], 'heat_map_slots': [], 'phase': phase, 'phases': phases,
            'weeks': weeks, 'num_weeks': len(weeks), 'phase_week_offsets': phase_week_offsets,
        }
    batches = list(Batch.objects.filter(department=dept).select_related('department'))
    students = list(Student.objects.filter(department=dept).select_related('batch', 'mentor'))
    students.sort(key=lambda s: (s.batch.name if s.batch else '', _roll_sort_key(s)))
    cancelled_set = get_cancelled_lectures_set(dept)
    batch_scheduled = defaultdict(set)
    for batch in batches:
        _add_batch_schedule_pairs_for_attendance(dept, batch, all_dates, batch_scheduled[batch.id], cancelled_set)
    batch_att_map = defaultdict(lambda: defaultdict(set))
    for batch in batches:
        for att in FacultyAttendance.objects.filter(batch=batch, date__in=all_dates):
            key = (att.date, att.lecture_slot)
            batch_att_map[batch.id][key] = set(x.strip() for x in (att.absent_roll_numbers or '').split(',') if x.strip())
    at_risk = []
    batch_pcts = defaultdict(list)
    subject_totals = defaultdict(lambda: {'held': 0, 'attended': 0})
    heat_map = defaultdict(lambda: defaultdict(lambda: {'held': 0, 'attended': 0}))
    batch_sizes = {b.id: sum(1 for st in students if st.batch_id == b.id) for b in batches}
    batch_held = {}
    for b in batches:
        scheduled = batch_scheduled.get(b.id, set())
        batch_held[b.id] = len(scheduled)
    for s in students:
        str_roll = str(s.roll_no)
        scheduled = batch_scheduled.get(s.batch_id, set())
        held = batch_held.get(s.batch_id, 0)
        attended = sum(1 for (d, slot) in scheduled if (d, slot) in batch_att_map[s.batch_id] and str_roll not in batch_att_map[s.batch_id][(d, slot)])
        pct = round(attended / held * 100, 2) if held else 0
        if held and pct < att_min:
            at_risk.append({'student': s, 'held': held, 'attended': attended, 'pct': pct})
        batch_pcts[s.batch_id].append(pct)
    for b in batches:
        sz = batch_sizes.get(b.id, 0)
        for (d, slot) in batch_scheduled.get(b.id, set()):
            day_name = d.strftime('%A')
            heat_map[day_name][slot]['held'] += sz
            attended_count = sum(1 for st in students if st.batch_id == b.id and (d, slot) in batch_att_map[b.id] and str(st.roll_no) not in batch_att_map[b.id][(d, slot)])
            heat_map[day_name][slot]['attended'] += attended_count
            fac, subj = get_faculty_subject_for_slot(d, b, slot)
            subj_name = subj.name if subj else 'N/A'
            subject_totals[subj_name]['held'] += sz
            subject_totals[subj_name]['attended'] += attended_count
    batch_wise = []
    for b in batches:
        pcts = batch_pcts.get(b.id, [])
        avg_pct = round(sum(pcts) / len(pcts), 2) if pcts else 0
        total_held = batch_held.get(b.id, 0) * len(pcts)
        total_attended = sum(
            sum(1 for (d, slot) in batch_scheduled.get(b.id, set())
                if (d, slot) in batch_att_map[b.id] and str(st.roll_no) not in batch_att_map[b.id][(d, slot)])
            for st in students if st.batch_id == b.id
        )
        batch_wise.append({'batch': b, 'held': total_held, 'attended': total_attended, 'pct': avg_pct})
    subject_wise = []
    for name in sorted(subject_totals.keys()):
        t = subject_totals[name]
        pct = round(t['attended'] / t['held'] * 100, 2) if t['held'] else 0
        subject_wise.append({'name': name, 'held': t['held'], 'attended': t['attended'], 'pct': pct})
    offset = phase_week_offsets.get(phase, 0)
    weekly_trend = []
    for i, week_dates in enumerate(weeks):
        if week is not None and week != 'all' and isinstance(week, int) and i > week:
            break
        w_held = w_attended = 0
        for s in students:
            str_roll = str(s.roll_no)
            for (d, slot) in batch_scheduled.get(s.batch_id, set()):
                if d not in week_dates:
                    continue
                w_held += 1
                if (d, slot) in batch_att_map[s.batch_id] and str_roll not in batch_att_map[s.batch_id][(d, slot)]:
                    w_attended += 1
        pct = round(w_attended / w_held * 100, 2) if w_held else 0
        weekly_trend.append({'week': offset + i + 1, 'held': w_held, 'attended': w_attended, 'pct': pct})
    heat_map_list = []
    days_order = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']
    slots_order = sorted(set(slot for day_data in heat_map.values() for slot in day_data.keys()))
    for day in days_order:
        if day not in heat_map:
            continue
        row = {'day': day, 'slots': []}
        for slot in slots_order:
            t = heat_map[day].get(slot, {'held': 0, 'attended': 0})
            pct = round(t['attended'] / t['held'] * 100, 2) if t['held'] else None
            row['slots'].append({'slot': slot, 'pct': pct, 'held': t['held']})
        heat_map_list.append(row)
    return {
        'at_risk_students': sorted(at_risk, key=lambda x: x['pct']),
        'batch_wise': batch_wise,
        'subject_wise': subject_wise,
        'weekly_trend': weekly_trend,
        'heat_map': heat_map_list,
        'heat_map_slots': slots_order,
        'phase': phase,
        'phases': phases,
        'weeks': weeks,
        'num_weeks': len(weeks),
        'phase_week_offsets': phase_week_offsets,
    }


@login_required
def admin_analytics_dashboard(request):
    """Admin analytics: charts, at-risk students, heat map."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    phase = request.GET.get('phase', 'T1')
    week_param = request.GET.get('week', 'all')
    week = None
    if week_param and week_param != 'all':
        try:
            week = int(week_param)
        except ValueError:
            week = None
    data = _admin_analytics_data(dept, phase, week)
    batch_wise_serial = [{'name': b['batch'].name, 'held': b['held'], 'attended': b['attended'], 'pct': b['pct']} for b in data['batch_wise']]
    phase_week_offsets = data.get('phase_week_offsets', {})
    week_options = [(i, phase_week_offsets.get(phase, 0) + i + 1) for i in range(data.get('num_weeks', 0))]
    selected_week_global_num = (phase_week_offsets.get(phase, 0) + week + 1) if week is not None and 0 <= week < data.get('num_weeks', 0) else None
    ctx = {
        'department': dept,
        'is_super_admin': is_super_admin(request),
        'selected_week': week_param,
        'week_options': week_options,
        'selected_week_global_num': selected_week_global_num,
        'att_risk_min_pct': float(attendance_risk_min_percent(dept)),
        **data,
        'weekly_trend_json': json.dumps(data['weekly_trend']),
        'subject_wise_json': json.dumps(data['subject_wise']),
        'batch_wise_json': json.dumps(batch_wise_serial),
    }
    return render(request, 'core/admin/analytics_dashboard.html', ctx)


@login_required
def admin_analytics_at_risk_excel(request):
    """Download at-risk students (below 75%) as Excel."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:admin_dashboard')
    phase = request.GET.get('phase', 'T1')
    week_param = request.GET.get('week', 'all')
    week = None
    if week_param and week_param != 'all':
        try:
            week = int(week_param)
        except ValueError:
            week = None
    data = _admin_analytics_data(dept, phase, week)
    at_risk = data['at_risk_students']
    phase_week_offsets = data.get('phase_week_offsets', {})
    global_week_num = (phase_week_offsets.get(phase, 0) + week + 1) if week is not None and 0 <= week < data.get('num_weeks', 0) else None
    wb = Workbook()
    ws = wb.active
    ws.title = 'At-Risk Students'
    headers = ['Roll No', 'Name', 'Enrollment', 'Mentor Name', 'Batch', 'Lectures Held', 'Attended', 'Attendance %']
    for col, h in enumerate(headers, 1):
        cell = ws.cell(1, col, h)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid')
        cell.font = Font(bold=True, color='FFFFFF')
    for row_idx, r in enumerate(at_risk, 2):
        s = r['student']
        ws.cell(row_idx, 1, s.roll_no)
        ws.cell(row_idx, 2, s.name)
        ws.cell(row_idx, 3, s.enrollment_no or '')
        ws.cell(row_idx, 4, (s.mentor.short_name if s.mentor else '') or '')
        ws.cell(row_idx, 5, s.batch.name)
        ws.cell(row_idx, 6, r['held'])
        ws.cell(row_idx, 7, r['attended'])
        ws.cell(row_idx, 8, f"{r['pct']:.2f}%")
    for col in range(1, 9):
        ws.column_dimensions[get_column_letter(col)].width = 16
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    fname = f'At_Risk_Students_{dept.name}_{phase}'
    if global_week_num:
        fname += f'_Week{global_week_num}'
    fname += '.xlsx'
    resp = HttpResponse(bio.getvalue(), content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename="{fname}"'
    return resp


def _get_phase_week_offsets(week_map):
    """Return {phase: offset} so global week num = offset + week_idx + 1. T1=1,2,3; T2=4,5,6...; sequential across phases."""
    phases = ['T1', 'T2', 'T3', 'T4']
    if not all(p in week_map for p in phases):
        phases = list(week_map.keys())
    offsets = {}
    cum = 0
    for p in phases:
        offsets[p] = cum
        cum += len(week_map.get(p, []))
    return offsets


def _build_date_to_week_map(dept):
    """Return {date: global_week_num} for all lecture dates in term phases. Used for Week header row in Excel."""
    phases = ['T1', 'T2', 'T3', 'T4']
    week_map = {p: _compile_phase_weeks_date_objects(dept, p) for p in phases}
    phase_week_offsets = _get_phase_week_offsets(week_map)
    date_to_week = {}
    for phase in phases:
        offset = phase_week_offsets.get(phase, 0)
        for i, week_dates in enumerate(week_map.get(phase, [])):
            gw = offset + i + 1
            for d in week_dates:
                date_to_week[d] = gw
    return date_to_week


def _compile_phase_weeks_date_objects(dept, phase):
    """Return list of weeks, each week = list of date objects (lecture days only, excluding holidays)."""
    tp = TermPhase.objects.filter(department=dept).first()
    if not tp:
        return []
    start = getattr(tp, f'{phase.lower()}_start', None)
    end = getattr(tp, f'{phase.lower()}_end', None)
    if not start or not end:
        return []
    from core.schedule_utils import get_all_schedule_days
    days_set = get_all_schedule_days(dept) or _effective_day_set_for_dept(dept, datetime.now().date())
    days_set = {d.lower() for d in days_set if d}
    holidays = get_phase_holidays(dept, phase)
    dates = []
    cur = start
    while cur <= end:
        if cur not in holidays and cur.strftime('%A').lower() in days_set:
            dates.append(cur)
        cur += timedelta(days=1)
    dates = sorted(dates)
    weeks = []
    week = []
    last_w = None
    for d in dates:
        w = d.isocalendar()[1]
        if last_w is not None and w != last_w and week:
            weeks.append(week)
            week = []
        week.append(d)
        last_w = w
    if week:
        weeks.append(week)
    return weeks


def _add_months(d: date, months: int) -> date:
    """Add calendar months while clamping day to month end."""
    m = d.month - 1 + int(months)
    y = d.year + (m // 12)
    m = (m % 12) + 1
    day = min(d.day, calendar.monthrange(y, m)[1])
    return date(y, m, day)


def _dr_phase_label(phase: str) -> str:
    labels = {
        'AFTER_T1': 'After T1',
        'AFTER_T2': 'After T2',
        'AFTER_T3': 'After T3',
        'AFTER_T4': 'After T4',
    }
    return labels.get(phase, phase)


def _dr_week_sheet_title(phase: str, week_index_0based: int) -> str:
    """
    Excel tab title for DR week sheets.
    Example: 'After T1 - Week 1'
    """
    try:
        week_num = int(week_index_0based) + 1
    except (TypeError, ValueError):
        week_num = 1
    return f'{_dr_phase_label(phase)} - Week {week_num}'[:31]


def _dr_phase_weeks_map_with_after_phases(dept):
    """
    DR-only phase weeks:
    T1, After T1, T2, After T2, T3, After T3, T4, After T4(+3 months).
    """
    tp = TermPhase.objects.filter(department=dept).first()
    out = OrderedDict(
        (k, []) for k in ('T1', 'AFTER_T1', 'T2', 'AFTER_T2', 'T3', 'AFTER_T3', 'T4', 'AFTER_T4')
    )
    if not tp:
        return out

    from core.schedule_utils import get_all_schedule_days

    days_set = get_all_schedule_days(dept) or _effective_day_set_for_dept(dept, datetime.now().date())
    days_set = {d.lower() for d in days_set if d}
    if not days_set:
        return out
    holidays = get_all_holiday_dates(dept)

    def _collect_weeks(start_d, end_d, *, combine_as_single=False):
        if not start_d or not end_d or end_d < start_d:
            return []
        dates = []
        cur = start_d
        while cur <= end_d:
            if cur not in holidays and cur.strftime('%A').lower() in days_set:
                dates.append(cur)
            cur += timedelta(days=1)
        dates = sorted(dates)
        if combine_as_single:
            return [dates] if dates else []
        weeks = []
        week = []
        last_w = None
        for d0 in dates:
            w = d0.isocalendar()[1]
            if last_w is not None and w != last_w and week:
                weeks.append(week)
                week = []
            week.append(d0)
            last_w = w
        if week:
            weeks.append(week)
        return weeks

    t1s, t1e = tp.t1_start, tp.t1_end
    t2s, t2e = tp.t2_start, tp.t2_end
    t3s, t3e = tp.t3_start, tp.t3_end
    t4s, t4e = tp.t4_start, tp.t4_end

    out['T1'] = _collect_weeks(t1s, t1e)
    out['AFTER_T1'] = _collect_weeks(
        t1e + timedelta(days=1) if t1e else None,
        t2s - timedelta(days=1) if t2s else None,
        combine_as_single=True,
    )
    out['T2'] = _collect_weeks(t2s, t2e)
    out['AFTER_T2'] = _collect_weeks(
        t2e + timedelta(days=1) if t2e else None,
        t3s - timedelta(days=1) if t3s else None,
        combine_as_single=True,
    )
    out['T3'] = _collect_weeks(t3s, t3e)
    out['AFTER_T3'] = _collect_weeks(
        t3e + timedelta(days=1) if t3e else None,
        t4s - timedelta(days=1) if t4s else None,
        combine_as_single=True,
    )
    out['T4'] = _collect_weeks(t4s, t4e)
    out['AFTER_T4'] = _collect_weeks(
        t4e + timedelta(days=1) if t4e else None,
        _add_months(t4e, 3) if t4e else None,
        combine_as_single=True,
    )
    return out


@login_required
def compile_attendance(request):
    """Compile attendance page: select phase and week, download single-sheet Excel (all students, week-wise + compile columns)."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    tp = TermPhase.objects.filter(department=dept).first()
    phases = ['T1', 'T2', 'T3', 'T4']
    week_map = {}
    for p in phases:
        start = getattr(tp, f'{p.lower()}_start', None) if tp else None
        end = getattr(tp, f'{p.lower()}_end', None) if tp else None
        if not start or not end:
            week_map[p] = []
            continue
        from core.schedule_utils import get_all_schedule_days
        days_set = get_all_schedule_days(dept) or _effective_day_set_for_dept(dept, datetime.now().date())
        days_set = {d.lower() for d in days_set if d}
        holidays = get_phase_holidays(dept, p)
        dates = []
        cur = start
        while cur <= end:
            if cur not in holidays and cur.strftime('%A').lower() in days_set:
                dates.append(cur)
            cur += timedelta(days=1)
        weeks = []
        week = []
        last_w = None
        for d in sorted(dates):
            w = d.isocalendar()[1]
            if last_w is not None and w != last_w and week:
                weeks.append(week)
                week = []
            week.append(d)
            last_w = w
        if week:
            weeks.append(week)
        week_map[p] = [[d.isoformat() for d in w] for w in weeks]
    phase_week_offsets = _get_phase_week_offsets(week_map)
    ctx = {
        'department': dept,
        'phases': phases,
        'week_map': week_map,
        'week_map_json': json.dumps(week_map),
        'phase_week_offsets_json': json.dumps(phase_week_offsets),
    }
    return render(request, 'core/admin/compile_attendance.html', ctx)


def _admin_notifications_build_mentor_data(dept, phase, week_idx):
    """Build list of mentors with their at-risk mentees (below configured attendance %) and full attendance report.
    Returns: [(mentor, [{'student': s, 'held': n, 'attended': n, 'pct': x, 'week_wise': [...], 'subject_wise': [...]}]), ...]
    """
    att_min = float(attendance_risk_min_percent(dept))
    weeks = _compile_phase_weeks_date_objects(dept, phase)
    if not weeks:
        return []
    cum_dates = set()
    for i in range(len(weeks)):
        cum_dates.update(weeks[i])
        if i == week_idx:
            break
    students = list(
        Student.objects.filter(department=dept, mentor__isnull=False)
        .select_related('batch', 'mentor')
        .annotate(roll_no_int=Cast('roll_no', IntegerField()))
        .order_by('mentor__full_name', 'batch__name', 'roll_no_int', 'roll_no')
    )
    if not students:
        return []
    cancelled_set = get_cancelled_lectures_set(dept)
    batch_scheduled = defaultdict(set)
    for s in students:
        batch = s.batch
        _add_batch_schedule_pairs_for_attendance(dept, batch, cum_dates, batch_scheduled[batch.id], cancelled_set)
    batch_att_map = defaultdict(lambda: defaultdict(set))
    for batch_id in {s.batch_id for s in students}:
        batch = next(b for b in students if b.batch_id == batch_id).batch
        for att in FacultyAttendance.objects.filter(batch=batch, date__in=cum_dates):
            key = (att.date, att.lecture_slot)
            batch_att_map[batch_id][key] = set(x.strip() for x in (att.absent_roll_numbers or '').split(',') if x.strip())
    mentor_data = defaultdict(list)
    for s in students:
        scheduled = batch_scheduled.get(s.batch_id, set())
        str_roll = str(s.roll_no)
        held = len(scheduled)
        attended = sum(1 for (d, slot) in scheduled if (d, slot) in batch_att_map[s.batch_id] and str_roll not in batch_att_map[s.batch_id][(d, slot)])
        pct = round(attended / held * 100, 2) if held else 0
        if held and pct < att_min:
            week_wise = []
            cum_held = cum_attended = 0
            for i, week_dates in enumerate(weeks):
                if i > week_idx:
                    break
                week_set = set(week_dates)
                w_held = sum(1 for (d, slot) in scheduled if d in week_set)
                w_attended = sum(1 for (d, slot) in scheduled if d in week_set and (d, slot) in batch_att_map[s.batch_id] and str_roll not in batch_att_map[s.batch_id][(d, slot)])
                w_pct = round(w_attended / w_held * 100, 2) if w_held else 0
                cum_held += w_held
                cum_attended += w_attended
                cum_pct = round(cum_attended / cum_held * 100, 2) if cum_held else 0
                week_wise.append({'week': i + 1, 'held': w_held, 'attended': w_attended, 'pct': w_pct, 'cum_held': cum_held, 'cum_attended': cum_attended, 'cum_pct': cum_pct})
            subject_wise = defaultdict(lambda: {'held': 0, 'attended': 0})
            for (d, slot) in scheduled:
                fac, subj = get_faculty_subject_for_slot(d, s.batch, slot)
                subj_name = subj.name if subj else 'N/A'
                subject_wise[subj_name]['held'] += 1
                if (d, slot) in batch_att_map[s.batch_id] and str_roll not in batch_att_map[s.batch_id][(d, slot)]:
                    subject_wise[subj_name]['attended'] += 1
            subj_list = [{'name': n, 'held': t['held'], 'attended': t['attended'], 'pct': round(t['attended'] / t['held'] * 100, 2) if t['held'] else 0} for n, t in sorted(subject_wise.items())]
            mentor_data[s.mentor].append({
                'student': s, 'held': held, 'attended': attended, 'pct': pct,
                'week_wise': week_wise, 'subject_wise': subj_list,
            })
    return [(mentor, data) for mentor, data in mentor_data.items() if data]


@login_required
def admin_notifications(request):
    """Admin: Notifications — list students below 75% (phase/week), grouped by mentor. Email to mentor with full report."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    tp = TermPhase.objects.filter(department=dept).first()
    phases = ['T1', 'T2', 'T3', 'T4']
    phase = request.GET.get('phase') or request.POST.get('phase', 'T1')
    week_str = request.GET.get('week') or request.POST.get('week')
    week_map = {}
    for p in phases:
        start = getattr(tp, f'{p.lower()}_start', None) if tp else None
        end = getattr(tp, f'{p.lower()}_end', None) if tp else None
        if not start or not end:
            week_map[p] = []
            continue
        from core.schedule_utils import get_all_schedule_days
        days_set = get_all_schedule_days(dept) or _effective_day_set_for_dept(dept, datetime.now().date())
        days_set = {d.lower() for d in days_set if d}
        holidays = get_phase_holidays(dept, p)
        dates = []
        cur = start
        while cur <= end:
            if cur not in holidays and cur.strftime('%A').lower() in days_set:
                dates.append(cur)
            cur += timedelta(days=1)
        weeks = []
        week = []
        last_w = None
        for d in sorted(dates):
            w = d.isocalendar()[1]
            if last_w is not None and w != last_w and week:
                weeks.append(week)
                week = []
            week.append(d)
            last_w = w
        if week:
            weeks.append(week)
        week_map[p] = weeks
    weeks_list = week_map.get(phase, [])
    phase_week_offsets = _get_phase_week_offsets(week_map)
    week_idx = 0
    if week_str is not None:
        try:
            week_idx = int(week_str)
            if week_idx < 0 or week_idx >= len(weeks_list):
                week_idx = max(0, len(weeks_list) - 1)
        except ValueError:
            week_idx = 0
    if weeks_list and week_idx >= len(weeks_list):
        week_idx = len(weeks_list) - 1
    global_week_num = phase_week_offsets.get(phase, 0) + week_idx + 1 if weeks_list else 0
    att_risk_min_pct = float(attendance_risk_min_percent(dept))
    mentor_data = []
    if weeks_list:
        mentor_data = _admin_notifications_build_mentor_data(dept, phase, week_idx)
    if request.method == 'POST' and request.POST.get('action') == 'email_mentor':
        mentor_id = request.POST.get('mentor_id')
        if mentor_id:
            mentor = Faculty.objects.filter(pk=mentor_id, department=dept).first()
            if mentor:
                mentor_data_full = _admin_notifications_build_mentor_data(dept, phase, week_idx)
                mentor_entry = next((m for m in mentor_data_full if m[0].id == mentor.id), None)
                if mentor_entry:
                    mentor_fac, at_risk_list = mentor_entry
                    email = mentor_fac.email or (mentor_fac.user.email if mentor_fac.user else None)
                    if email:
                        html = render(request, 'core/admin/email_mentor_attendance_report.html', {
                            'mentor': mentor_fac,
                            'phase': phase,
                            'week_num': global_week_num,
                            'at_risk_list': at_risk_list,
                            'department': dept,
                            'att_risk_min_pct': att_risk_min_pct,
                        }).content.decode('utf-8')
                        try:
                            send_mail(
                                subject=f'LJIET Attendance: {len(at_risk_list)} mentee(s) below {att_risk_min_pct:g}% — Week {global_week_num}',
                                message='Please view this email in HTML format.',
                                from_email=settings.DEFAULT_FROM_EMAIL,
                                recipient_list=[email],
                                html_message=html,
                                fail_silently=False,
                            )
                            messages.success(request, f'Email sent to {mentor_fac.full_name} ({mentor_fac.email or mentor_fac.user.email}).')
                        except Exception as e:
                            err_str = str(e)
                            if '535' in err_str or 'BadCredentials' in err_str or 'Username and Password' in err_str:
                                msg = (
                                    'Email failed: Gmail rejected the login. '
                                    'Use an App Password (not your regular password). '
                                    'Enable 2-Step Verification at myaccount.google.com, then create an App Password at myaccount.google.com/apppasswords. '
                                    'Update EMAIL_HOST_PASSWORD in .env and restart the server.'
                                )
                            else:
                                msg = f'Failed to send email: {e}'
                            messages.error(request, msg)
                    else:
                        messages.error(request, f'No email address for {mentor_fac.full_name}. Add email in Faculty profile.')
                else:
                    messages.error(request, 'Mentor not found in at-risk list.')
            else:
                messages.error(request, 'Invalid mentor.')
        url = reverse('core:admin_notifications') + f'?phase={phase}&week={week_idx}'
        return redirect(url)
    if request.method == 'POST' and request.POST.get('action') == 'email_all':
        mentor_data_full = _admin_notifications_build_mentor_data(dept, phase, week_idx)
        sent = 0
        failed = []
        for mentor_fac, at_risk_list in mentor_data_full:
            email = mentor_fac.email or (mentor_fac.user.email if mentor_fac.user else None)
            if not email:
                failed.append(f'{mentor_fac.full_name} (no email)')
                continue
            html = render(request, 'core/admin/email_mentor_attendance_report.html', {
                'mentor': mentor_fac,
                'phase': phase,
                'week_num': global_week_num,
                'at_risk_list': at_risk_list,
                'department': dept,
                'att_risk_min_pct': att_risk_min_pct,
            }).content.decode('utf-8')
            try:
                send_mail(
                    subject=f'LJIET Attendance: {len(at_risk_list)} mentee(s) below {att_risk_min_pct:g}% — Week {global_week_num}',
                    message='Please view this email in HTML format.',
                    from_email=settings.DEFAULT_FROM_EMAIL,
                    recipient_list=[email],
                    html_message=html,
                    fail_silently=False,
                )
                sent += 1
            except Exception:
                failed.append(mentor_fac.full_name)
        if sent:
            messages.success(request, f'Email sent to {sent} mentor(s).')
        if failed:
            messages.warning(request, f'Could not email: {", ".join(failed[:5])}{"..." if len(failed) > 5 else ""}')
        url = reverse('core:admin_notifications') + f'?phase={phase}&week={week_idx}'
        return redirect(url)
    week_range = list(range(len(weeks_list)))
    week_offset = phase_week_offsets.get(phase, 0)
    week_options = [(i, week_offset + i + 1) for i in week_range]
    ctx = {
        'department': dept,
        'phases': phases,
        'phase': phase,
        'week_idx': week_idx,
        'global_week_num': global_week_num,
        'att_risk_min_pct': att_risk_min_pct,
        'week_range': week_range,
        'week_options': week_options,
        'mentor_data': mentor_data,
    }
    return render(request, 'core/admin/notifications.html', ctx)


def _build_slot_subject_cache(batch, cum_dates, batch_scheduled):
    """Pre-build (date, slot) -> subject_name to avoid N queries. Returns dict.
    Must filter by s.day == weekday so slots from other days don't overwrite correct mapping."""
    cache = {}
    if not batch_scheduled:
        return cache
    slot_to_subj = {}
    all_slots = set(slot for (d, slot) in batch_scheduled)
    for d in cum_dates:
        weekday = d.strftime('%A')
        slots = [s for s in _effective_slots_for_date(batch.department, d, extra_filters={'batch': batch}) if s.day == weekday]
        for s in slots:
            if s.time_slot:
                slot_to_subj[(d, s.time_slot)] = (s.subject.name if s.subject else 'N/A')
    adj_list = list(LectureAdjustment.objects.filter(
        batch=batch, date__in=cum_dates, time_slot__in=all_slots
    ).select_related('new_subject').values('date', 'time_slot', 'new_subject__name'))
    adj_map = {(a['date'], a['time_slot']): (a['new_subject__name'] or 'N/A') for a in adj_list}
    extra_list = list(ExtraLecture.objects.filter(batch=batch, date__in=cum_dates).select_related('subject').values('date', 'time_slot', 'subject__name'))
    extra_map = {(a['date'], a['time_slot']): (a['subject__name'] or 'N/A') for a in extra_list}
    merge_map = {}
    merge_rows = list(
        LectureMerge.objects.filter(
            date__in=cum_dates,
            guest_batch=batch,
            guest_time_slot__in=all_slots,
        ).select_related('host_batch', 'guest_original_subject')
    )
    for m in merge_rows:
        host_ts = (m.host_time_slot or '').strip()
        guest_ts = (m.guest_time_slot or '').strip()
        _hf, host_subj = get_faculty_subject_for_slot(m.date, m.host_batch, host_ts)
        merge_map[(m.date, guest_ts)] = (
            host_subj.name if host_subj else (m.guest_original_subject.name if m.guest_original_subject else 'N/A')
        )
    for (d, slot) in batch_scheduled:
        key = (d, slot)
        if key in extra_map:
            cache[key] = extra_map[key]
        elif key in merge_map:
            cache[key] = merge_map[key]
        elif key in adj_map:
            cache[key] = adj_map[key]
        else:
            cache[key] = slot_to_subj.get((d, slot), 'N/A')
    return cache


def _student_analytics_build_data(dept, phase, week_idx, batch_id, roll_search=None):
    """Build student analytics for a batch: list of {student, held, attended, pct, week_wise, subject_wise}.
    Cumulative phases: T2 = T1+T2, T3 = T1+T2+T3, T4 = T1+T2+T3+T4. Optimized for speed."""
    batch = Batch.objects.filter(pk=batch_id, department=dept).first()
    if not batch:
        return [], []
    week_map, _, phase_dates = _student_phase_weeks_and_dates(dept, batch)
    phases = ['T1', 'T2', 'T3', 'T4']
    phase_order_idx = phases.index(phase) if phase in phases else 0
    weeks = week_map.get(phase, [])
    if not weeks:
        return [], []
    if week_idx < 0 or week_idx >= len(weeks):
        week_idx = len(weeks) - 1
    cum_dates = set()
    for i in range(phase_order_idx + 1):
        cum_dates.update(phase_dates.get(phases[i], []))
    if week_idx is not None and weeks:
        cum_dates = set()
        for i in range(phase_order_idx):
            cum_dates.update(phase_dates.get(phases[i], []))
        for i in range(week_idx + 1):
            cum_dates.update(weeks[i])
    students = Student.objects.filter(department=dept, batch=batch).select_related('batch', 'mentor').annotate(roll_no_int=Cast('roll_no', IntegerField())).order_by('roll_no_int', 'roll_no')
    if roll_search:
        q = Q(roll_no__icontains=roll_search) | Q(name__icontains=roll_search) | Q(enrollment_no__icontains=roll_search)
        students = students.filter(q)
    students = list(students)
    if not students:
        return [], []
    cancelled_set = get_cancelled_lectures_set(dept)
    batch_scheduled = set()
    _add_batch_schedule_pairs_for_attendance(dept, batch, cum_dates, batch_scheduled, cancelled_set)
    batch_att_map = {}
    for att in FacultyAttendance.objects.filter(batch=batch, date__in=cum_dates).only('date', 'lecture_slot', 'absent_roll_numbers'):
        key = (att.date, att.lecture_slot)
        batch_att_map[key] = set(x.strip() for x in (att.absent_roll_numbers or '').split(',') if x.strip())
    slot_subj_cache = _build_slot_subject_cache(batch, cum_dates, batch_scheduled)
    prev_dates_list = [set(phase_dates.get(phases[i], [])) for i in range(phase_order_idx)]
    phase_offsets = _get_phase_week_offsets(week_map)
    week_offset = phase_offsets.get(phase, 0)
    result = []
    for s in students:
        str_roll = str(s.roll_no)
        held = len(batch_scheduled)
        attended = sum(1 for (d, slot) in batch_scheduled if (d, slot) in batch_att_map and str_roll not in batch_att_map[(d, slot)])
        pct = round(attended / held * 100, 2) if held else 0
        week_wise = []
        cum_held = cum_attended = 0
        for prev_idx in range(phase_order_idx):
            prev_dates = prev_dates_list[prev_idx]
            prev_held = sum(1 for (d, slot) in batch_scheduled if d in prev_dates)
            prev_attended = sum(1 for (d, slot) in batch_scheduled if d in prev_dates and (d, slot) in batch_att_map and str_roll not in batch_att_map[(d, slot)])
            prev_pct = round(prev_attended / prev_held * 100, 2) if prev_held else 0
            cum_held += prev_held
            cum_attended += prev_attended
            cum_pct = round(cum_attended / cum_held * 100, 2) if cum_held else 0
            week_wise.append({'label': f'{phases[prev_idx]} Overall', 'held': prev_held, 'attended': prev_attended, 'pct': prev_pct, 'cum_held': cum_held, 'cum_attended': cum_attended, 'cum_pct': cum_pct})
        weeks_to_show = range(len(weeks)) if week_idx is None else range(min(week_idx + 1, len(weeks)))
        for i in weeks_to_show:
            week_set = set(weeks[i])
            w_held = sum(1 for (d, slot) in batch_scheduled if d in week_set)
            w_attended = sum(1 for (d, slot) in batch_scheduled if d in week_set and (d, slot) in batch_att_map and str_roll not in batch_att_map[(d, slot)])
            w_pct = round(w_attended / w_held * 100, 2) if w_held else 0
            cum_held += w_held
            cum_attended += w_attended
            cum_pct = round(cum_attended / cum_held * 100, 2) if cum_held else 0
            global_week = week_offset + i + 1
            week_wise.append({'label': f'Week {global_week}', 'week': global_week, 'held': w_held, 'attended': w_attended, 'pct': w_pct, 'cum_held': cum_held, 'cum_attended': cum_attended, 'cum_pct': cum_pct})
        subject_wise = defaultdict(lambda: {'held': 0, 'attended': 0})
        for (d, slot) in batch_scheduled:
            subj_name = slot_subj_cache.get((d, slot), 'N/A')
            subject_wise[subj_name]['held'] += 1
            if (d, slot) in batch_att_map and str_roll not in batch_att_map[(d, slot)]:
                subject_wise[subj_name]['attended'] += 1
        subj_list = [{'name': n, 'held': t['held'], 'attended': t['attended'], 'pct': round(t['attended'] / t['held'] * 100, 2) if t['held'] else 0} for n, t in sorted(subject_wise.items())]
        result.append({'student': s, 'held': held, 'attended': attended, 'pct': pct, 'week_wise': week_wise, 'subject_wise': subj_list})
    batches = list(Batch.objects.filter(department=dept).order_by('name'))
    return result, batches


def _student_analytics_build_data_by_roll_search(dept, phase, week_idx, roll_search):
    """Search students by roll/name/enrollment across ALL batches. Return (result, batches)."""
    batches = list(Batch.objects.filter(department=dept).order_by('name'))
    if not roll_search:
        return [], batches
    weeks = _compile_phase_weeks_date_objects(dept, phase)
    if not weeks or week_idx < 0 or week_idx >= len(weeks):
        return [], batches
    q = Q(roll_no__icontains=roll_search) | Q(name__icontains=roll_search) | Q(enrollment_no__icontains=roll_search)
    students = list(Student.objects.filter(department=dept).filter(q).select_related('batch', 'mentor').annotate(roll_no_int=Cast('roll_no', IntegerField())).order_by('batch__name', 'roll_no_int', 'roll_no'))
    if not students:
        return [], batches
    result = []
    for bid in {s.batch_id for s in students}:
        part, _ = _student_analytics_build_data(dept, phase, week_idx, bid, roll_search)
        result.extend(part)
    result.sort(key=lambda x: (x['student'].batch.name, _roll_sort_key(x['student'])))
    return result, batches


@login_required
def student_analytics(request):
    """Admin & Faculty: Student-wise, batch-wise, phase/week analytics. Filter by batch, search by roll no."""
    from core.semester_scope import departments_for_admin_request, departments_for_institute_semester, get_active_institute_semester

    dept = None
    is_admin = user_can_admin(request)
    if is_admin:
        # Super admin can set department via POST
        if is_super_admin(request) and request.method == 'POST' and request.POST.get('set_department'):
            request.session['admin_department_id'] = request.POST.get('department_id')
            base = 'core:admin_student_analytics'
            params = request.GET.urlencode()
            url = reverse(base)
            return redirect(f"{url}?{params}" if params else url)
        dept = get_admin_department(request)
        if not dept:
            messages.error(request, 'Select a department first.')
            return redirect('core:admin_dashboard')
    elif user_can_faculty(request):
        faculty = get_faculty_user(request)
        if faculty:
            dept = get_faculty_working_department(request)
        if not dept:
            messages.error(request, 'No department context. Use the department switcher in the header or contact admin.')
            return redirect('core:faculty_dashboard')
        blocked = _faculty_portal_guard_redirect(request, 'faculty_student_analytics')
        if blocked:
            return blocked
    else:
        return redirect('accounts:role_redirect')
    phases = ['T1', 'T2', 'T3', 'T4']
    phase = (request.GET.get('phase', 'T1') or 'T1').strip().upper()
    if phase not in phases:
        phase = 'T1'
    week_str = request.GET.get('week')
    batch_id = request.GET.get('batch_id')
    roll_search = request.GET.get('roll_search', '').strip()
    # Performance: compute only phases needed for current selection (T1..selected phase),
    # instead of all four phases on every sidebar click.
    phase_idx = phases.index(phase)
    needed_phases = phases[: phase_idx + 1]
    week_map = {p: _compile_phase_weeks_date_objects(dept, p) for p in needed_phases}
    weeks_list = week_map.get(phase, [])
    phase_week_offsets = {}
    _offset = 0
    for p in phases:
        phase_week_offsets[p] = _offset
        _offset += len(week_map.get(p, []))
    week_idx = 0
    if week_str is not None:
        try:
            week_idx = int(week_str)
            if week_idx < 0 or week_idx >= len(weeks_list):
                week_idx = max(0, len(weeks_list) - 1)
        except ValueError:
            week_idx = 0
    if weeks_list and week_idx >= len(weeks_list):
        week_idx = len(weeks_list) - 1
    student_data = []
    batches = list(Batch.objects.filter(department=dept).select_related('department').order_by('name'))
    batches_from_all_depts = False
    if not batches:
        if is_admin and is_super_admin(request):
            sem = get_active_institute_semester(request)
            d_ids = departments_for_institute_semester(sem).values_list('pk', flat=True)
            batches = list(
                Batch.objects.filter(department_id__in=d_ids)
                .select_related('department')
                .order_by('department__name', 'name')
            )
        else:
            batches = list(Batch.objects.select_related('department').order_by('department__name', 'name'))
        batches_from_all_depts = bool(batches)
    if weeks_list:
        if roll_search and not batch_id:
            student_data, _batches = _student_analytics_build_data_by_roll_search(dept, phase, week_idx, roll_search)
            if not batches_from_all_depts:
                batches = _batches
        elif batch_id:
            batch = Batch.objects.filter(pk=batch_id).select_related('department').first()
            if batch:
                effective_dept = batch.department
                student_data, _batches = _student_analytics_build_data(effective_dept, phase, week_idx, batch_id, roll_search or None)
                if not batches_from_all_depts:
                    batches = _batches
    week_range = list(range(len(weeks_list)))
    week_offset = phase_week_offsets.get(phase, 0)
    global_week_num = week_offset + week_idx + 1 if weeks_list else 0
    week_options = [(i, week_offset + i + 1) for i in week_range]
    departments = list(departments_for_admin_request(request)) if is_admin and is_super_admin(request) else []
    ctx = {
        'department': dept,
        'departments': departments,
        'is_super_admin': is_admin and is_super_admin(request),
        'phases': phases,
        'phase': phase,
        'week_idx': week_idx,
        'global_week_num': global_week_num,
        'week_range': week_range,
        'week_options': week_options,
        'batches': batches,
        'batches_from_all_depts': batches_from_all_depts,
        'selected_batch_id': batch_id,
        'roll_search': roll_search,
        'student_data': student_data,
        'is_admin': is_admin,
    }
    return render(request, 'core/student_analytics.html', ctx)


def _mark_analytics_build_data_from_students(students, dept):
    """Build phase_wise marks data for a given student list. Returns list of {student, phase_wise}."""
    if not students:
        return []
    exam_phases = sort_exam_phases(ExamPhase.objects.filter(department=dept))
    phase_subjects = {}
    for ep in exam_phases:
        phase_subjects[ep.id] = list(ExamPhaseSubject.objects.filter(exam_phase=ep).select_related('subject').order_by('subject__name'))
    marks_qs = StudentMark.objects.filter(
        student__in=students,
        exam_phase__department=dept
    ).select_related('subject', 'exam_phase')
    marks_by_student_phase = defaultdict(lambda: defaultdict(dict))
    for m in marks_qs:
        marks_by_student_phase[m.student_id][m.exam_phase_id][m.subject.name] = normalize_student_mark(
            m.marks_obtained
        )
    result = []
    for s in students:
        phase_wise = []
        for ep in exam_phases:
            subs = phase_subjects.get(ep.id, [])
            subject_marks = []
            for eps in subs:
                marks_val = marks_by_student_phase[s.id][ep.id].get(eps.subject.name)
                thr = float(mark_fail_below_threshold(dept, ep.name))
                is_low = marks_val is not None and float(marks_val) < thr
                subject_marks.append({'name': eps.subject.name, 'marks': marks_val, 'is_low': is_low})
            phase_wise.append({'phase_name': ep.name, 'subjects': subject_marks})
        result.append({'student': s, 'phase_wise': phase_wise})
    return result


def _mark_analytics_build_data(dept, batch_id, roll_search=None):
    """Build mark analytics for students: list of {student, phase_wise: [{phase_name, subjects: [{name, marks}]}]}."""
    batch = Batch.objects.filter(pk=batch_id, department=dept).first()
    if not batch:
        return [], []
    qs = Student.objects.filter(department=dept, batch=batch).select_related('batch')
    if roll_search:
        q = Q(roll_no__icontains=roll_search) | Q(name__icontains=roll_search) | Q(enrollment_no__icontains=roll_search)
        qs = qs.filter(q)
    students = list(qs)
    students.sort(key=lambda s: (s.batch.name if s.batch else '', _roll_sort_key(s)))
    result = _mark_analytics_build_data_from_students(students, dept)
    batches = list(Batch.objects.filter(department=dept).order_by('name'))
    return result, batches


def _mark_analytics_build_risk_data(student_data, dept=None):
    """From student_data, extract subject-wise at-risk students (marks < phase threshold)."""
    risk_data = []
    subject_map = {}
    for item in student_data:
        d = dept or item.get('department')
        if not d:
            continue
        for phase in item['phase_wise']:
            thr = float(mark_fail_below_threshold(d, phase['phase_name']))
            for s in phase['subjects']:
                v = normalize_student_mark(s.get('marks'))
                if v is not None and float(v) < thr:
                    subj_name = s['name']
                    if subj_name not in subject_map:
                        subject_map[subj_name] = {'subject_name': subj_name, 'at_risk': []}
                    subject_map[subj_name]['at_risk'].append({
                        'student': item['student'],
                        'phase_name': phase['phase_name'],
                        'marks': v,
                    })
    for subj_name in sorted(subject_map.keys()):
        entries = subject_map[subj_name]['at_risk']
        entries.sort(key=lambda x: (x['student'].batch.name if x['student'].batch else '', _roll_sort_key(x['student'])))
        risk_data.append(subject_map[subj_name])
    return risk_data


def _mark_analytics_build_data_by_roll_search(dept, roll_search):
    """Search students by roll/name/enrollment across all batches. Return (result, batches)."""
    batches = list(Batch.objects.filter(department=dept).order_by('name'))
    if not roll_search:
        return [], batches
    q = Q(roll_no__icontains=roll_search) | Q(name__icontains=roll_search) | Q(enrollment_no__icontains=roll_search)
    students = list(Student.objects.filter(department=dept).filter(q).select_related('batch'))
    if not students:
        return [], batches
    result = []
    for bid in {s.batch_id for s in students}:
        part, _ = _mark_analytics_build_data(dept, str(bid), roll_search)
        result.extend(part)
    result.sort(key=lambda x: (x['student'].batch.name if x['student'].batch else '', _roll_sort_key(x['student'])))
    return result, batches


@login_required
def mark_analytics(request):
    """Admin: Mark analytics — same design as Student Analytics. Phase-wise: T1, T2, T3, SEE. Each phase shows Subject | Marks."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    batch_id = request.GET.get('batch_id')
    roll_search = request.GET.get('roll_search', '').strip()
    selected_phase = request.GET.get('phase', '').strip()
    student_data = []
    batches = list(Batch.objects.filter(department=dept).select_related('department').order_by('name'))
    if not batches:
        batches = list(Batch.objects.select_related('department').order_by('department__name', 'name'))
    if roll_search and not batch_id:
        student_data, _ = _mark_analytics_build_data_by_roll_search(dept, roll_search)
    elif batch_id == 'all' or (batch_id and batch_id != 'all'):
        if batch_id == 'all':
            qs = Student.objects.filter(department=dept).select_related('batch')
            if roll_search:
                q = Q(roll_no__icontains=roll_search) | Q(name__icontains=roll_search) | Q(enrollment_no__icontains=roll_search)
                qs = qs.filter(q)
            students = list(qs)
            students.sort(key=lambda s: (s.batch.name if s.batch else '', _roll_sort_key(s)))
            student_data = _mark_analytics_build_data_from_students(students, dept)
        else:
            student_data, batches = _mark_analytics_build_data(dept, batch_id, roll_search or None)
    risk_data = _mark_analytics_build_risk_data(student_data, dept)
    if selected_phase:
        for item in student_data:
            item['phase_wise'] = [p for p in item['phase_wise'] if p['phase_name'] == selected_phase]
        _risk_filtered = []
        for r in risk_data:
            filtered_at_risk = [e for e in r['at_risk'] if e['phase_name'] == selected_phase]
            if filtered_at_risk:
                _risk_filtered.append({'subject_name': r['subject_name'], 'at_risk': filtered_at_risk})
        risk_data = _risk_filtered
    exam_phases = sort_exam_phases(ExamPhase.objects.filter(department=dept))
    ctx = {
        'department': dept,
        'batches': batches,
        'exam_phases': exam_phases,
        'selected_batch_id': batch_id,
        'selected_phase': selected_phase,
        'roll_search': roll_search,
        'student_data': student_data,
        'risk_data': risk_data,
        'is_admin': True,
        'is_super_admin': is_super_admin(request),
        'show_compiled_marksheets': _user_can_compiled_marksheet_excel(request),
    }
    return render(request, 'core/admin/mark_analytics.html', ctx)


@login_required
def faculty_mark_analytics(request):
    """Faculty: Mark analytics — same design as admin, but only mentorship students."""
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_mark_analytics')
    if blocked:
        return blocked
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')
    m_ids = list(faculty_ids_equivalent_for_portal(faculty))
    batch_id = request.GET.get('batch_id')
    roll_search = request.GET.get('roll_search', '').strip()
    selected_phase = request.GET.get('phase', '').strip()
    qs = Student.objects.filter(mentor_id__in=m_ids, department=dept).select_related('batch')
    if batch_id and batch_id != 'all':
        qs = qs.filter(batch_id=batch_id)
    if roll_search:
        q = Q(roll_no__icontains=roll_search) | Q(name__icontains=roll_search) | Q(enrollment_no__icontains=roll_search)
        qs = qs.filter(q)
    students = list(qs)
    students.sort(key=lambda s: (s.batch.name if s.batch else '', _roll_sort_key(s)))
    student_data = _mark_analytics_build_data_from_students(students, dept)
    batches = list(Batch.objects.filter(
        id__in=Student.objects.filter(mentor_id__in=m_ids, department=dept).values_list('batch_id', flat=True).distinct()
    ).order_by('name'))
    risk_data = _mark_analytics_build_risk_data(student_data, dept)
    risk_student_data = []
    if selected_phase:
        for item in student_data:
            item['phase_wise'] = [p for p in item['phase_wise'] if p['phase_name'] == selected_phase]
        _risk_filtered = []
        for r in risk_data:
            filtered_at_risk = [e for e in r['at_risk'] if e['phase_name'] == selected_phase]
            if filtered_at_risk:
                _risk_filtered.append({'subject_name': r['subject_name'], 'at_risk': filtered_at_risk})
        risk_data = _risk_filtered
        for item in student_data:
            has_low = any(
                (v := normalize_student_mark(s.get('marks'))) is not None
                and float(v) < float(mark_fail_below_threshold(dept, p['phase_name']))
                for p in item['phase_wise']
                for s in p['subjects']
            )
            if has_low:
                risk_student_data.append(item)
    else:
        for item in student_data:
            has_low = any(
                (v := normalize_student_mark(s.get('marks'))) is not None
                and float(v) < float(mark_fail_below_threshold(dept, p['phase_name']))
                for p in item['phase_wise']
                for s in p['subjects']
            )
            if has_low:
                risk_student_data.append(item)
    exam_phases = sort_exam_phases(ExamPhase.objects.filter(department=dept))
    ctx = {
        'faculty': faculty,
        'department': dept,
        'batches': batches,
        'exam_phases': exam_phases,
        'selected_batch_id': batch_id,
        'selected_phase': selected_phase,
        'roll_search': roll_search,
        'student_data': student_data,
        'risk_student_data': risk_student_data,
        'risk_data': risk_data,
        'is_admin': False,
        'show_compiled_marksheets': False,
    }
    return render(request, 'core/admin/mark_analytics.html', ctx)


def _faculty_full_name_from_timetable(dept, batch_name, subject_name):
    """Primary teacher from active ScheduleSlot rows for this batch × subject (today's timetable version)."""
    if not dept or not batch_name or batch_name == '—' or not subject_name:
        return ''
    batch = Batch.objects.filter(department=dept, name=batch_name).first()
    subj = Subject.objects.filter(department=dept, name=subject_name).first()
    if not batch or not subj:
        return ''
    ref_date = timezone.localdate()
    slots = get_effective_slots_for_date(dept, ref_date, extra_filters={'batch': batch})
    faculties = [s.faculty for s in slots if s.subject_id == subj.id]
    if not faculties:
        return ''
    if len(faculties) == 1:
        f = faculties[0]
        return (f.full_name or f.short_name or '').strip()
    top_id = Counter(f.id for f in faculties).most_common(1)[0][0]
    f = next(x for x in faculties if x.id == top_id)
    return (f.full_name or f.short_name or '').strip()


def _faculty_display_for_batch_subject_row(dept, batch_name, subject_name, fallback_short=''):
    """Excel row: full name from timetable; else resolve fallback_short to Faculty.full_name; else initials."""
    name = _faculty_full_name_from_timetable(dept, batch_name, subject_name)
    if name:
        return name
    if fallback_short:
        fb = Faculty.objects.filter(department=dept, short_name__iexact=fallback_short.strip()).first()
        if fb and (fb.full_name or '').strip():
            return fb.full_name.strip()
    return (fallback_short or '').strip()


def _build_detailed_mark_analytics(dept, phase_id=None, subject_id=None, batch_id=None):
    """Build detailed mark analytics: top 10, highest, avg, batch-wise avg, batch pass/fail/absent per phase×subject."""
    pass_marks = 9.0
    qs = StudentMark.objects.filter(
        student__department=dept,
        exam_phase__department=dept
    ).select_related('student', 'student__batch', 'student__mentor', 'exam_phase', 'subject')
    if phase_id:
        qs = qs.filter(exam_phase_id=phase_id)
    if subject_id:
        qs = qs.filter(subject_id=subject_id)
    if batch_id and batch_id != 'all':
        qs = qs.filter(student__batch_id=batch_id)
    marks_list = list(qs)
    phase_subject_data = defaultdict(lambda: defaultdict(list))
    for m in marks_list:
        val = normalize_student_mark(m.marks_obtained)
        mentor = getattr(m.student, 'mentor', None)
        phase_subject_data[m.exam_phase.name][m.subject.name].append({
            'student': m.student,
            'marks': val,
            'batch_name': m.student.batch.name if m.student.batch else '',
            'mentor_short': (mentor.short_name if mentor else '') or '',
        })
    result = []
    for phase_name in sorted(phase_subject_data.keys(), key=exam_phase_name_sort_key):
        for subj_name in sorted(phase_subject_data[phase_name].keys()):
            bucket = phase_subject_data[phase_name][subj_name]
            entries = [e for e in bucket if e['marks'] is not None]
            entries_sorted = sorted(entries, key=lambda x: (-x['marks'], x['batch_name'], _roll_sort_key(x['student'])))
            top_10 = entries_sorted[:10]
            vals = [e['marks'] for e in entries]
            highest = max(vals) if vals else None
            avg = sum(vals) / len(vals) if vals else None
            batch_totals = defaultdict(list)
            for e in entries:
                batch_totals[e['batch_name']].append(e['marks'])
            batch_avg = {b: sum(v) / len(v) for b, v in batch_totals.items()}
            batch_avg_sorted = sorted(batch_avg.items(), key=lambda x: (-x[1], x[0]))

            by_batch = defaultdict(lambda: {
                'total': 0, 'pass': 0, 'fail': 0, 'absent': 0, 'marks_vals': [], 'mentor_shorts': [],
            })
            for e in bucket:
                bname = e['batch_name'] if e['batch_name'] else '—'
                rec = by_batch[bname]
                rec['total'] += 1
                if e['marks'] is None:
                    rec['absent'] += 1
                else:
                    rec['marks_vals'].append(e['marks'])
                    if e['marks'] >= pass_marks:
                        rec['pass'] += 1
                    else:
                        rec['fail'] += 1
                    if e['mentor_short']:
                        rec['mentor_shorts'].append(e['mentor_short'])
            batch_pass_fail = []
            for bname in sorted(by_batch.keys(), key=lambda x: (x == '—', x)):
                rec = by_batch[bname]
                fac_short = ''
                if rec['mentor_shorts']:
                    fac_short = Counter(rec['mentor_shorts']).most_common(1)[0][0]
                fac_display = _faculty_display_for_batch_subject_row(dept, bname, subj_name, fac_short)
                appeared = rec['pass'] + rec['fail']
                pct = (100.0 * rec['pass'] / appeared) if appeared else 0.0
                bavg = sum(rec['marks_vals']) / len(rec['marks_vals']) if rec['marks_vals'] else None
                batch_pass_fail.append({
                    'batch': bname,
                    'total': rec['total'],
                    'pass': rec['pass'],
                    'fail': rec['fail'],
                    'absent': rec['absent'],
                    'faculty': fac_display,
                    'pct_result': pct,
                    'avg_marks': bavg,
                })
            t_pass = sum(r['pass'] for r in batch_pass_fail)
            t_fail = sum(r['fail'] for r in batch_pass_fail)
            t_absent = sum(r['absent'] for r in batch_pass_fail)
            t_total = sum(r['total'] for r in batch_pass_fail)
            t_appeared = t_pass + t_fail
            total_pct = (100.0 * t_pass / t_appeared) if t_appeared else 0.0
            total_avg = avg
            batch_pass_fail_totals = {
                'total': t_total,
                'pass': t_pass,
                'fail': t_fail,
                'absent': t_absent,
                'pct_result': total_pct,
                'avg_marks': total_avg,
            }

            result.append({
                'phase_name': phase_name,
                'subject_name': subj_name,
                'top_10': top_10,
                'highest': highest,
                'avg': avg,
                'count': len(entries),
                'batch_avg': batch_avg_sorted,
                'batch_pass_fail': batch_pass_fail,
                'batch_pass_fail_totals': batch_pass_fail_totals,
            })
    return result


@login_required
def detailed_mark_analytics(request):
    """Admin: Detailed Mark Analytics — top 10, highest, avg, batch-wise avg per phase×subject."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    phase_id = request.GET.get('phase_id', '').strip()
    subject_id = request.GET.get('subject_id', '').strip()
    batch_id = request.GET.get('batch_id', 'all')
    if phase_id:
        try:
            phase_id = int(phase_id)
        except ValueError:
            phase_id = None
    if subject_id:
        try:
            subject_id = int(subject_id)
        except ValueError:
            subject_id = None
    analytics = _build_detailed_mark_analytics(dept, phase_id, subject_id, batch_id)
    exam_phases = sort_exam_phases(ExamPhase.objects.filter(department=dept))
    all_subjects = list(Subject.objects.filter(department=dept).order_by('name'))
    batches = list(Batch.objects.filter(department=dept).select_related('department').order_by('name'))
    ctx = {
        'department': dept,
        'analytics': analytics,
        'exam_phases': exam_phases,
        'all_subjects': all_subjects,
        'batches': batches,
        'selected_phase_id': phase_id or '',
        'selected_subject_id': subject_id or '',
        'selected_batch_id': batch_id,
        'is_super_admin': is_super_admin(request),
        'show_compiled_marksheets': _user_can_compiled_marksheet_excel(request),
    }
    return render(request, 'core/admin/detailed_mark_analytics.html', ctx)


@login_required
def detailed_mark_analytics_excel(request):
    """Admin: Download Detailed Mark Analytics as Excel."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:admin_dashboard')
    phase_id = request.GET.get('phase_id', '').strip()
    subject_id = request.GET.get('subject_id', '').strip()
    batch_id = request.GET.get('batch_id', 'all')
    if phase_id:
        try:
            phase_id = int(phase_id)
        except ValueError:
            phase_id = None
    if subject_id:
        try:
            subject_id = int(subject_id)
        except ValueError:
            subject_id = None
    analytics = _build_detailed_mark_analytics(dept, phase_id, subject_id, batch_id)
    wb = Workbook()
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    header_font_white = Font(bold=True, color='FFFFFF', size=11)
    header_bottom = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='medium', color='1E293B'),
    )
    center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    peach_fill = PatternFill(start_color='F8CBAD', end_color='F8CBAD', fill_type='solid')
    yellow_fill = PatternFill(start_color='FFE699', end_color='FFE699', fill_type='solid')
    zebra_a = PatternFill(start_color='E2E8F0', end_color='E2E8F0', fill_type='solid')
    zebra_b = PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type='solid')
    summary_label_fill = PatternFill(start_color='EEF2FF', end_color='EEF2FF', fill_type='solid')
    summary_value_fill = PatternFill(start_color='F8FAFC', end_color='F8FAFC', fill_type='solid')
    summary_label_font = Font(bold=True, color='3730A3', size=11)
    summary_value_font = Font(color='0F172A', size=11)
    top10_header_styles = [
        ('047857', 'Rank'),
        ('1D4ED8', 'Roll No'),
        ('6D28D9', 'Name'),
        ('C2410C', 'Batch'),
        ('0E7490', 'Marks'),
    ]
    top10_data_fill_a = PatternFill(start_color='F1F5F9', end_color='F1F5F9', fill_type='solid')
    top10_data_fill_b = PatternFill(start_color='FAFBFC', end_color='FAFBFC', fill_type='solid')
    batch_avg_header_fills = [
        PatternFill(start_color='0369A1', end_color='0369A1', fill_type='solid'),
        PatternFill(start_color='0F766E', end_color='0F766E', fill_type='solid'),
    ]
    pf_header_colors = (
        'CA8A04', 'EA580C', 'DC2626', '9333EA', '4F46E5', '059669', '2563EB', 'BE185D',
    )
    for idx, block in enumerate(analytics):
        sheet_title = (block['phase_name'] + '_' + block['subject_name']).replace('/', '-')[:31]
        ws = wb.active if idx == 0 else wb.create_sheet(title=sheet_title)
        if idx == 0:
            ws.title = sheet_title
        row = 1
        hi = block['highest']
        summary_rows = [
            ('Phase', block['phase_name']),
            ('Subject', block['subject_name']),
            ('Highest', f'{hi:.2f}' if hi is not None else '-'),
            ('Avg', f"{block['avg']:.2f}" if block['avg'] is not None else '-'),
            ('Count', block['count']),
        ]
        for h, v in summary_rows:
            c1 = ws.cell(row, 1, h)
            c1.fill = summary_label_fill
            c1.font = summary_label_font
            c1.border = thin_border
            c1.alignment = center_align
            c2 = ws.cell(row, 2, str(v) if v is not None else '-')
            c2.fill = summary_value_fill
            c2.font = summary_value_font
            c2.border = thin_border
            c2.alignment = center_align
            row += 1
        row += 1
        for c, (hex_color, hdr_label) in enumerate(top10_header_styles, 1):
            cell = ws.cell(row, c, hdr_label)
            cell.font = header_font_white
            cell.fill = PatternFill(start_color=hex_color, end_color=hex_color, fill_type='solid')
            cell.border = header_bottom
            cell.alignment = center_align
        row += 1
        for i, e in enumerate(block['top_10'], 1):
            s = e['student']
            values = [i, s.roll_no, s.name, e['batch_name'], e['marks']]
            data_fill = top10_data_fill_a if i % 2 == 1 else top10_data_fill_b
            for c, v in enumerate(values, 1):
                cell = ws.cell(row, c, v)
                cell.border = thin_border
                cell.fill = data_fill
                if c == 5 and v is not None:
                    cell.value = float(v)
                    cell.number_format = '0.00'
                cell.alignment = center_align
            row += 1
        row += 1
        for c, h in enumerate(['Batch', 'Avg Marks'], 1):
            cell = ws.cell(row, c, h)
            cell.font = header_font_white
            cell.fill = batch_avg_header_fills[c - 1]
            cell.border = header_bottom
            cell.alignment = center_align
        row += 1
        for r_i, (b, avg) in enumerate(block['batch_avg']):
            row_fill = zebra_a if r_i % 2 == 0 else zebra_b
            cell_b = ws.cell(row, 1, b)
            cell_b.border = thin_border
            cell_b.fill = row_fill
            cell_a = ws.cell(row, 2, float(avg))
            cell_a.number_format = '0.00'
            cell_a.border = thin_border
            cell_a.fill = row_fill
            cell_b.alignment = center_align
            cell_a.alignment = center_align
            row += 1

        row += 1
        pf_cols = 8
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=pf_cols)
        title_cell = ws.cell(row, 1, f"SUBJECT: {block['subject_name']} {block['phase_name']}")
        title_cell.font = Font(bold=True, size=12, color='7C2D12')
        title_cell.fill = PatternFill(start_color='FDBA74', end_color='FDBA74', fill_type='solid')
        title_cell.alignment = center_align
        title_cell.border = thin_border
        row += 1
        pf_headers = [
            'Batch', 'Total Students', 'Pass', 'Fail', 'Absent', 'Faculty', '% Result', 'Average Marks',
        ]
        for c, h in enumerate(pf_headers, 1):
            cell = ws.cell(row, c, h)
            cell.font = header_font_white
            cell.border = header_bottom
            cell.alignment = center_align
            hc = pf_header_colors[c - 1]
            cell.fill = PatternFill(start_color=hc, end_color=hc, fill_type='solid')
        row += 1
        for r_i, br in enumerate(block.get('batch_pass_fail') or []):
            row_fill = zebra_a if r_i % 2 == 0 else zebra_b
            vals = [
                br['batch'],
                br['total'],
                br['pass'],
                br['fail'],
                br['absent'],
                br['faculty'],
                br['pct_result'],
                br['avg_marks'] if br['avg_marks'] is not None else '-',
            ]
            for c, v in enumerate(vals, 1):
                cell = ws.cell(row, c, v)
                cell.border = thin_border
                cell.fill = row_fill
                cell.alignment = center_align
                if c in (7,) and isinstance(v, (int, float)):
                    cell.number_format = '0.00'
                if c == 8 and isinstance(v, (int, float)):
                    cell.number_format = '0.00'
            row += 1
        tot = block.get('batch_pass_fail_totals') or {}
        total_vals = [
            'Total',
            tot.get('total', 0),
            tot.get('pass', 0),
            tot.get('fail', 0),
            tot.get('absent', 0),
            '',
            tot.get('pct_result', 0),
            tot.get('avg_marks') if tot.get('avg_marks') is not None else '-',
        ]
        for c, v in enumerate(total_vals, 1):
            cell = ws.cell(row, c, v)
            cell.font = Font(bold=True)
            cell.fill = peach_fill
            cell.border = thin_border
            cell.alignment = center_align
            if c == 7 and isinstance(v, (int, float)):
                cell.number_format = '0.00'
            if c == 8 and isinstance(v, (int, float)):
                cell.number_format = '0.00'
        row += 1
        ws.column_dimensions['A'].width = 10
        ws.column_dimensions['B'].width = 12
        ws.column_dimensions['C'].width = 40
        ws.column_dimensions['D'].width = 10
        ws.column_dimensions['E'].width = 12
        ws.column_dimensions['F'].width = 40
        ws.column_dimensions['G'].width = 12
        ws.column_dimensions['H'].width = 14
    if not analytics:
        ws = wb.active
        ws.title = 'No Data'
        ws.cell(1, 1, 'No marks data for the selected filters.')
    resp = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = 'attachment; filename="detailed_mark_analytics.xlsx"'
    wb.save(resp)
    return resp


@login_required
def marks_report(request):
    """Admin: Report Generation — phase, subject, batch selection for marks Excel download."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    exam_phases = sort_exam_phases(ExamPhase.objects.filter(department=dept))
    all_subjects = list(Subject.objects.filter(department=dept).order_by('name'))
    batches = list(Batch.objects.filter(department=dept).select_related('department').order_by('name'))
    ctx = {'department': dept, 'exam_phases': exam_phases, 'all_subjects': all_subjects, 'batches': batches, 'is_admin': True}
    return render(request, 'core/admin/marks_report.html', ctx)


@login_required
def faculty_marks_report(request):
    """Faculty: Report Generation (mentorship students only)."""
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_marks_report')
    if blocked:
        return blocked
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')
    m_ids = list(faculty_ids_equivalent_for_portal(faculty))
    exam_phases = sort_exam_phases(ExamPhase.objects.filter(department=dept))
    all_subjects = list(Subject.objects.filter(department=dept).order_by('name'))
    batches = list(Batch.objects.filter(
        id__in=Student.objects.filter(mentor_id__in=m_ids, department=dept).values_list('batch_id', flat=True).distinct()
    ).order_by('name'))
    ctx = {'faculty': faculty, 'department': dept, 'exam_phases': exam_phases, 'all_subjects': all_subjects, 'batches': batches, 'is_admin': False}
    return render(request, 'core/admin/marks_report.html', ctx)


@login_required
def mark_analytics_risk_excel(request):
    """Admin: Download at-risk Excel for a specific subject (or all from current filter)."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:admin_dashboard')
    subject_name = request.GET.get('subject', '').strip()
    batch_id = request.GET.get('batch_id', 'all')
    if batch_id == 'all':
        students = list(Student.objects.filter(department=dept).select_related('batch', 'mentor'))
    else:
        students = list(Student.objects.filter(department=dept, batch_id=batch_id).select_related('batch', 'mentor'))
    students.sort(key=lambda s: (s.batch.name if s.batch else '', _roll_sort_key(s)))
    student_data = _mark_analytics_build_data_from_students(students, dept)
    risk_data = _mark_analytics_build_risk_data(student_data, dept)
    if subject_name:
        risk_data = [r for r in risk_data if r['subject_name'] == subject_name]
    if not risk_data:
        messages.error(request, 'No at-risk data for this selection.')
        return redirect('core:admin_mark_analytics')
    from django.http import HttpResponse
    wb = Workbook()
    ws = wb.active
    ws.title = subject_name or 'At Risk'
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    header_fill = PatternFill(start_color='DC2626', end_color='DC2626', fill_type='solid')
    header_font = Font(bold=True, color='FFFFFF')
    red_fill = PatternFill(start_color='FECACA', end_color='FECACA', fill_type='solid')
    for c, h in enumerate(['Roll No', 'Mentor', 'Name', 'Batch', 'Enrollment', 'Phase', 'Marks'], 1):
        cell = ws.cell(1, c, h)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
    row = 2
    for subj_data in risk_data:
        for entry in subj_data['at_risk']:
            s = entry['student']
            vals = [s.roll_no, s.mentor.short_name if s.mentor else '', s.name, s.batch.name if s.batch else '', s.enrollment_no or '', entry['phase_name'], entry['marks']]
            fail_below = float(mark_fail_below_threshold(dept, entry['phase_name']))
            for c, val in enumerate(vals, 1):
                cell = ws.cell(row, c, str(val) if val is not None else '')
                cell.border = thin_border
                mv = normalize_student_mark(val) if c == 7 else None
                if mv is not None and mv < fail_below:
                    cell.fill = red_fill
            row += 1
    resp = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename="at_risk_{(subject_name or "all").replace(" ", "_")}.xlsx"'
    wb.save(resp)
    return resp


@login_required
def mark_analytics_risk_all_excel(request):
    """Admin: Download ALL batches, ALL at-risk students. Phase selector. Two-row header: Phase (merged), subject names. Red for < 9."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:admin_dashboard')
    phase_param = request.GET.get('phase', 'all')
    students = list(Student.objects.filter(department=dept).select_related('batch', 'mentor'))
    students.sort(key=lambda s: (s.batch.name if s.batch else '', _roll_sort_key(s)))
    student_data = _mark_analytics_build_data_from_students(students, dept)
    risk_data = _mark_analytics_build_risk_data(student_data, dept)
    exam_phases = sort_exam_phases(ExamPhase.objects.filter(department=dept))
    phase_subjects = {ep.name: [eps.subject.name for eps in ExamPhaseSubject.objects.filter(exam_phase=ep).select_related('subject').order_by('subject__name')] for ep in exam_phases}
    selected_phases = [p for p in exam_phases if p.name == phase_param] if phase_param and phase_param != 'all' else exam_phases
    marks_by_student_phase_subj = defaultdict(lambda: defaultdict(dict))
    for item in student_data:
        for ph in item['phase_wise']:
            for s in ph['subjects']:
                mv = normalize_student_mark(s.get('marks'))
                if mv is not None:
                    marks_by_student_phase_subj[item['student'].id][ph['phase_name']][s['name']] = mv
    at_risk_ids = set()
    for r in risk_data:
        for entry in r['at_risk']:
            at_risk_ids.add(entry['student'].id)
    from django.http import HttpResponse
    wb = Workbook()
    ws = wb.active
    ws.title = 'All At Risk'
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    header_fill = PatternFill(start_color='DC2626', end_color='DC2626', fill_type='solid')
    phase_fill = PatternFill(start_color='B91C1C', end_color='B91C1C', fill_type='solid')
    header_font = Font(bold=True, color='FFFFFF')
    red_fill = PatternFill(start_color='FECACA', end_color='FECACA', fill_type='solid')
    col = 1
    for h in ['Mentor', 'Roll No', 'Enrollment', 'Name', 'Batch']:
        cell = ws.cell(1, col, h)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')
        ws.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)
        col += 1
    for ep in selected_phases:
        subs = phase_subjects.get(ep.name, [])
        if not subs:
            continue
        start_col = col
        for sub in subs:
            cell = ws.cell(2, col, sub)
            cell.font = header_font
            cell.fill = phase_fill
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            col += 1
        cell = ws.cell(1, start_col, ep.name)
        cell.font = header_font
        cell.fill = phase_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')
        ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=col - 1)
    thresh_by_col = {}
    cci = 6
    for ep in selected_phases:
        t = float(mark_fail_below_threshold(dept, ep.name))
        for subj in phase_subjects.get(ep.name, []):
            thresh_by_col[cci] = t
            cci += 1
    row = 3
    for item in student_data:
        if item['student'].id not in at_risk_ids:
            continue
        s = item['student']
        cols = [s.mentor.short_name if s.mentor else '', s.roll_no, s.enrollment_no or '', s.name, s.batch.name if s.batch else '']
        for ep in selected_phases:
            fail_below = float(mark_fail_below_threshold(dept, ep.name))
            for subj in phase_subjects.get(ep.name, []):
                m = marks_by_student_phase_subj[s.id].get(ep.name, {}).get(subj)
                if m is not None and m < fail_below:
                    cols.append(str(m))
                else:
                    cols.append('-')
        for c, val in enumerate(cols, 1):
            cell = ws.cell(row, c, val)
            cell.border = thin_border
            if c >= 6 and val != '-' and val:
                cv = normalize_student_mark(val)
                thr = thresh_by_col.get(c, float(mark_fail_below_threshold(dept, '')))
                if cv is not None and cv < thr:
                    cell.fill = red_fill
        row += 1
    resp = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename="all_batches_all_students_at_risk_{phase_param or "all"}.xlsx"'
    wb.save(resp)
    return resp


@login_required
def faculty_mark_analytics_risk_excel(request):
    """Faculty: Download at-risk Excel for a specific subject (mentorship students only)."""
    if not user_can_faculty(request):
        return redirect('core:faculty_mark_analytics')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_mark_analytics_risk_excel')
    if blocked:
        return blocked
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context.')
        return redirect('core:faculty_dashboard')
    m_ids = list(faculty_ids_equivalent_for_portal(faculty))
    subject_name = request.GET.get('subject', '').strip()
    batch_id = request.GET.get('batch_id', 'all')
    qs = Student.objects.filter(mentor_id__in=m_ids, department=dept).select_related('batch', 'mentor')
    if batch_id and batch_id != 'all':
        qs = qs.filter(batch_id=batch_id)
    students = list(qs)
    students.sort(key=lambda s: (s.batch.name if s.batch else '', _roll_sort_key(s)))
    student_data = _mark_analytics_build_data_from_students(students, dept)
    risk_data = _mark_analytics_build_risk_data(student_data, dept)
    if subject_name:
        risk_data = [r for r in risk_data if r['subject_name'] == subject_name]
    if not risk_data:
        messages.error(request, 'No at-risk data for this selection.')
        return redirect('core:faculty_mark_analytics')
    from django.http import HttpResponse
    wb = Workbook()
    ws = wb.active
    ws.title = subject_name or 'At Risk'
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    header_fill = PatternFill(start_color='DC2626', end_color='DC2626', fill_type='solid')
    header_font = Font(bold=True, color='FFFFFF')
    red_fill = PatternFill(start_color='FECACA', end_color='FECACA', fill_type='solid')
    for c, h in enumerate(['Roll No', 'Mentor', 'Name', 'Batch', 'Enrollment', 'Phase', 'Marks'], 1):
        cell = ws.cell(1, c, h)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
    row = 2
    for subj_data in risk_data:
        for entry in subj_data['at_risk']:
            s = entry['student']
            vals = [s.roll_no, s.mentor.short_name if s.mentor else '', s.name, s.batch.name if s.batch else '', s.enrollment_no or '', entry['phase_name'], entry['marks']]
            fail_below = float(mark_fail_below_threshold(dept, entry['phase_name']))
            for c, val in enumerate(vals, 1):
                cell = ws.cell(row, c, str(val) if val is not None else '')
                cell.border = thin_border
                mv = normalize_student_mark(val) if c == 7 else None
                if mv is not None and mv < fail_below:
                    cell.fill = red_fill
            row += 1
    resp = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename="at_risk_{(subject_name or "all").replace(" ", "_")}.xlsx"'
    wb.save(resp)
    return resp


@login_required
def faculty_mark_analytics_risk_all_excel(request):
    """Faculty: Download all mentorship students at risk. Phase selector. Two-row header: Phase (merged), subject names only. Red for < 9."""
    if not user_can_faculty(request):
        return redirect('core:faculty_mark_analytics')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_mark_analytics_risk_all_excel')
    if blocked:
        return blocked
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context.')
        return redirect('core:faculty_dashboard')
    m_ids = list(faculty_ids_equivalent_for_portal(faculty))
    phase_param = request.GET.get('phase', 'all')
    students = list(Student.objects.filter(mentor_id__in=m_ids, department=dept).select_related('batch', 'mentor'))
    students.sort(key=lambda s: (s.batch.name if s.batch else '', _roll_sort_key(s)))
    student_data = _mark_analytics_build_data_from_students(students, dept)
    risk_data = _mark_analytics_build_risk_data(student_data, dept)
    exam_phases = sort_exam_phases(ExamPhase.objects.filter(department=dept))
    phase_subjects = {ep.name: [eps.subject.name for eps in ExamPhaseSubject.objects.filter(exam_phase=ep).select_related('subject').order_by('subject__name')] for ep in exam_phases}
    selected_phases = [p for p in exam_phases if p.name == phase_param] if phase_param and phase_param != 'all' else exam_phases
    marks_by_student_phase_subj = defaultdict(lambda: defaultdict(dict))
    for item in student_data:
        for ph in item['phase_wise']:
            for s in ph['subjects']:
                mv = normalize_student_mark(s.get('marks'))
                if mv is not None:
                    marks_by_student_phase_subj[item['student'].id][ph['phase_name']][s['name']] = mv
    at_risk_ids = set()
    for r in risk_data:
        for entry in r['at_risk']:
            at_risk_ids.add(entry['student'].id)
    from django.http import HttpResponse
    wb = Workbook()
    ws = wb.active
    ws.title = 'All At Risk'
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    header_fill = PatternFill(start_color='DC2626', end_color='DC2626', fill_type='solid')
    phase_fill = PatternFill(start_color='B91C1C', end_color='B91C1C', fill_type='solid')
    header_font = Font(bold=True, color='FFFFFF')
    red_fill = PatternFill(start_color='FECACA', end_color='FECACA', fill_type='solid')
    col = 1
    for h in ['Mentor', 'Roll No', 'Enrollment', 'Name', 'Batch']:
        cell = ws.cell(1, col, h)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')
        ws.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)
        col += 1
    for ep in selected_phases:
        subs = phase_subjects.get(ep.name, [])
        if not subs:
            continue
        start_col = col
        for sub in subs:
            cell = ws.cell(2, col, sub)
            cell.font = header_font
            cell.fill = phase_fill
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            col += 1
        cell = ws.cell(1, start_col, ep.name)
        cell.font = header_font
        cell.fill = phase_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')
        ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=col - 1)
    thresh_by_col = {}
    cci = 6
    for ep in selected_phases:
        t = float(mark_fail_below_threshold(dept, ep.name))
        for subj in phase_subjects.get(ep.name, []):
            thresh_by_col[cci] = t
            cci += 1
    row = 3
    for item in student_data:
        if item['student'].id not in at_risk_ids:
            continue
        s = item['student']
        cols = [s.mentor.short_name if s.mentor else '', s.roll_no, s.enrollment_no or '', s.name, s.batch.name if s.batch else '']
        for ep in selected_phases:
            fail_below = float(mark_fail_below_threshold(dept, ep.name))
            for subj in phase_subjects.get(ep.name, []):
                m = marks_by_student_phase_subj[s.id].get(ep.name, {}).get(subj)
                if m is not None and m < fail_below:
                    cols.append(str(m))
                else:
                    cols.append('-')
        for c, val in enumerate(cols, 1):
            cell = ws.cell(row, c, val)
            cell.border = thin_border
            if c >= 6 and val != '-' and val:
                cv = normalize_student_mark(val)
                thr = thresh_by_col.get(c, float(mark_fail_below_threshold(dept, '')))
                if cv is not None and cv < thr:
                    cell.fill = red_fill
        row += 1
    resp = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename="all_mentorship_at_risk_{phase_param or "all"}.xlsx"'
    wb.save(resp)
    return resp


def _mark_analytics_report_excel_impl(request, is_admin):
    """Generate marks report Excel. Phase headers with subjects underneath, red for marks < 9."""
    if is_admin:
        if not user_can_admin(request):
            return redirect('core:admin_dashboard')
        dept = get_admin_department(request)
        if not dept:
            return redirect('core:admin_dashboard')
        students = Student.objects.filter(department=dept).select_related('batch', 'mentor')
    else:
        if not user_can_faculty(request):
            return redirect('core:faculty_mark_analytics')
        blocked = _faculty_portal_guard_redirect(request, 'faculty_mark_analytics_report_excel')
        if blocked:
            return blocked
        faculty = get_faculty_user(request)
        if not faculty:
            return redirect('accounts:logout')
        dept = get_faculty_working_department(request)
        if not dept:
            messages.error(request, 'No department context.')
            return redirect('core:faculty_marks_report')
        m_ids = list(faculty_ids_equivalent_for_portal(faculty))
        students = Student.objects.filter(mentor_id__in=m_ids, department=dept).select_related('batch', 'mentor')
    batch_id = request.GET.get('batch_id', 'all')
    if batch_id and batch_id != 'all':
        students = students.filter(batch_id=batch_id)
    phase_combo = request.GET.get('phase_combo', '')
    subject_ids = request.GET.getlist('subject_ids')
    if not phase_combo:
        messages.error(request, 'Select a phase.')
        return redirect('core:admin_marks_report' if is_admin else 'core:faculty_marks_report')
    students = list(students)
    students.sort(key=lambda s: (s.batch.name if s.batch else '', _roll_sort_key(s)))
    exam_phases = sort_exam_phases(ExamPhase.objects.filter(department=dept))
    phase_names = [ep.name for ep in exam_phases]
    if phase_combo == 'all':
        selected_phases = phase_names
    elif phase_combo.startswith('combo_'):
        n = int(phase_combo.replace('combo_', '')) if phase_combo[6:].isdigit() else 2
        selected_phases = phase_names[:min(n, len(phase_names))]
    else:
        selected_phases = [phase_combo] if phase_combo in phase_names else [p for p in phase_names if p == phase_combo]
    if not selected_phases:
        selected_phases = [phase_combo]
    phase_subjects = {}
    for ep in sort_exam_phases(ExamPhase.objects.filter(department=dept, name__in=selected_phases)):
        subs = list(ExamPhaseSubject.objects.filter(exam_phase=ep).select_related('subject').order_by('subject__name'))
        if subject_ids:
            try:
                sid_set = {int(x) for x in subject_ids if str(x).strip().isdigit()}
                if sid_set:
                    subs = [s for s in subs if s.subject_id in sid_set]
            except (ValueError, TypeError):
                pass
        phase_subjects[ep.name] = [eps.subject.name for eps in subs]
    student_data = _mark_analytics_build_data_from_students(students, dept)
    marks_map = defaultdict(lambda: defaultdict(dict))
    for item in student_data:
        for ph in item['phase_wise']:
            for s in ph['subjects']:
                if s.get('marks') is not None:
                    marks_map[item['student'].id][ph['phase_name']][s['name']] = s['marks']
    from django.http import HttpResponse
    wb = Workbook()
    ws = wb.active
    ws.title = 'Marks Report'
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    header_fill = PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid')
    header_font = Font(bold=True, color='FFFFFF')
    phase_fill = PatternFill(start_color='2E7D32', end_color='2E7D32', fill_type='solid')
    red_fill = PatternFill(start_color='FECACA', end_color='FECACA', fill_type='solid')
    col = 1
    for h in ['Roll No', 'Name', 'Batch', 'Enrollment', 'Mentor']:
        cell = ws.cell(1, col, h)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)
        col += 1
    for phase_name in selected_phases:
        subs = phase_subjects.get(phase_name, [])
        if not subs:
            continue
        start_col = col
        for sub in subs:
            cell = ws.cell(2, col, sub)
            cell.font = header_font
            cell.fill = phase_fill
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            col += 1
        cell = ws.cell(1, start_col, phase_name)
        cell.font = header_font
        cell.fill = phase_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')
        ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=col - 1)
    data_row = 3
    for item in student_data:
        s = item['student']
        col = 1
        for val in [s.roll_no, s.name, s.batch.name if s.batch else '', s.enrollment_no or '', s.mentor.short_name if s.mentor else '']:
            cell = ws.cell(data_row, col, str(val) if val is not None else '')
            cell.border = thin_border
            col += 1
        for phase_name in selected_phases:
            fail_below = float(mark_fail_below_threshold(dept, phase_name))
            for sub in phase_subjects.get(phase_name, []):
                m = marks_map[s.id].get(phase_name, {}).get(sub)
                val = str(m) if m is not None else ''
                cell = ws.cell(data_row, col, val)
                cell.border = thin_border
                if m is not None and m < fail_below:
                    cell.fill = red_fill
                col += 1
        data_row += 1
    resp = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename="marks_report_{phase_combo}.xlsx"'
    wb.save(resp)
    return resp


@login_required
def mark_analytics_report_excel(request):
    """Admin: Download marks report - phase/subject/batch selection."""
    return _mark_analytics_report_excel_impl(request, is_admin=True)


@login_required
def faculty_mark_analytics_report_excel(request):
    """Faculty: Download marks report (mentorship students only)."""
    return _mark_analytics_report_excel_impl(request, is_admin=False)


@login_required
def admin_marks_compile_per_department_excel(request):
    """HOD / super admin: batch-wise compiled marksheet for the active department (same builder as Exam Analytics Hub)."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    if not _user_can_compiled_marksheet_excel(request):
        messages.error(request, 'Only HOD or super admin can download compiled marksheets.')
        return redirect('core:admin_performance_students')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    bio = exam_admin_analytics.excel_compiled_per_department([dept])
    safe = re.sub(r'[^\w\-.]+', '_', (dept.name or 'dept'))[:50].strip('_') or 'dept'
    return _exam_admin_excel_response(bio, f'marks_compiled_{safe}.xlsx')


@login_required
def admin_marks_compile_subject_wise_excel(request):
    """HOD / super admin: subject-wise marks Excel for the active department."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    if not _user_can_compiled_marksheet_excel(request):
        messages.error(request, 'Only HOD or super admin can download compiled marksheets.')
        return redirect('core:admin_performance_students')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    bio = exam_admin_analytics.excel_subject_wise_per_department([dept])
    safe = re.sub(r'[^\w\-.]+', '_', (dept.name or 'dept'))[:50].strip('_') or 'dept'
    return _exam_admin_excel_response(bio, f'marks_subject_wise_{safe}.xlsx')


@login_required
def admin_marks_compile_phase_wise_excel(request):
    """HOD / super admin: phase-wise compile workbook for the active department."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    if not _user_can_compiled_marksheet_excel(request):
        messages.error(request, 'Only HOD or super admin can download compiled marksheets.')
        return redirect('core:admin_performance_students')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    bio = exam_admin_analytics.excel_phase_compile([dept])
    safe = re.sub(r'[^\w\-.]+', '_', (dept.name or 'dept'))[:50].strip('_') or 'dept'
    return _exam_admin_excel_response(bio, f'marks_phase_compile_{safe}.xlsx')


@login_required
def admin_marks_compile_all_departments_excel(request):
    """Institute super admin: compiled marksheet across all departments in the active institute semester."""
    if not is_super_admin(request):
        return redirect('core:admin_dashboard')
    from core.semester_scope import departments_for_institute_semester, get_active_institute_semester

    sem = get_active_institute_semester(request)
    depts = list(departments_for_institute_semester(sem).order_by('name')) if sem else []
    if not depts:
        messages.error(request, 'No departments in the selected institute semester.')
        return redirect('core:admin_mark_analytics')
    bio = exam_admin_analytics.excel_compiled_all_departments(depts)
    return _exam_admin_excel_response(bio, 'marks_compiled_all_departments.xlsx')


@login_required
def admin_marks_compile_subject_all_departments_excel(request):
    """Institute super admin: subject-wise marks for all departments in the active institute semester."""
    if not is_super_admin(request):
        return redirect('core:admin_dashboard')
    from core.semester_scope import departments_for_institute_semester, get_active_institute_semester

    sem = get_active_institute_semester(request)
    depts = list(departments_for_institute_semester(sem).order_by('name')) if sem else []
    if not depts:
        messages.error(request, 'No departments in the selected institute semester.')
        return redirect('core:admin_mark_analytics')
    bio = exam_admin_analytics.excel_subject_wise_all_departments(depts)
    return _exam_admin_excel_response(bio, 'marks_subject_wise_all_departments.xlsx')


def _is_practical_subject_name(name: str) -> bool:
    t = (name or '').strip().upper()
    return any(k in t for k in ('PRACT', 'LAB', 'VIVA'))


def _marksheet_phase_slot_name(name: str) -> str:
    t = (name or '').strip().upper()
    if t == 'SEE':
        return 'T4'
    return t


def _build_marksheet_batch_attendance_percent_map(dept, batch, students_in_batch, upto_phase='T4'):
    """
    Fast cumulative attendance map for marksheet report.
    Returns: {roll_no_str: {NORM_SUBJECT: 'xx.xx', ...}, ...}
    """
    if not batch or not students_in_batch:
        return {}
    _, _, phase_dates = _student_phase_weeks_and_dates(dept, batch)
    phase_chain = ['T1', 'T2', 'T3', 'T4']
    upto = (upto_phase or 'T4').strip().upper()
    if upto not in phase_chain:
        upto = 'T4'
    upto_idx = phase_chain.index(upto)
    cum_dates = set()
    for i in range(upto_idx + 1):
        cum_dates.update(phase_dates.get(phase_chain[i], []))
    if not cum_dates:
        return {}

    cancelled_set = get_cancelled_lectures_set(dept)
    batch_scheduled = set()
    _add_batch_schedule_pairs_for_attendance(
        dept, batch, cum_dates, batch_scheduled, cancelled_set
    )
    slot_subj_cache = _build_slot_subject_cache(batch, cum_dates, batch_scheduled)

    held_by_subj = defaultdict(int)
    for d0, slot in batch_scheduled:
        subj = (slot_subj_cache.get((d0, slot), '') or '').strip()
        nsub = re.sub(r'\s+', ' ', subj).strip().upper()
        if nsub:
            held_by_subj[nsub] += 1
    if not held_by_subj:
        return {}

    roll_set = {str(s.roll_no) for s in students_in_batch}
    absent_counts = defaultdict(lambda: defaultdict(int))
    for att in FacultyAttendance.objects.filter(
        batch=batch, date__in=cum_dates
    ).only('date', 'lecture_slot', 'absent_roll_numbers'):
        key = (att.date, att.lecture_slot)
        subj = (slot_subj_cache.get(key, '') or '').strip()
        nsub = re.sub(r'\s+', ' ', subj).strip().upper()
        if not nsub:
            continue
        for roll in (x.strip() for x in (att.absent_roll_numbers or '').split(',') if x.strip()):
            if roll in roll_set:
                absent_counts[roll][nsub] += 1

    out = {}
    for s in students_in_batch:
        roll = str(s.roll_no)
        per_subj = {}
        abs_map = absent_counts.get(roll, {})
        for nsub, held in held_by_subj.items():
            held_i = int(held or 0)
            abs_i = int(abs_map.get(nsub) or 0)
            attd_i = max(0, held_i - abs_i)
            pct = round((attd_i / held_i) * 100, 2) if held_i else 0.0
            per_subj[nsub] = f'{pct:.2f}'
        out[roll] = per_subj
    return out


def _read_marksheet_upload_blocks(ws):
    def _txt(v):
        return re.sub(r'\s+', ' ', str(v or '')).strip()

    max_col = int(ws.max_column or 0)
    fixed_labels = {
        'NAME', 'ENROLLMENT', 'MENTOR NAME', 'BATCH',
        'SPI', 'CPI', 'BONUS DIFF', 'EXTRA BONUS',
        'ATTENDANCE BONUS (THEORY)', 'ATTENDANCE BONUS (PRACTICAL)',
    }
    def _norm_hdr(s: str) -> str:
        s = (s or '').strip().upper()
        s = s.replace('ATTDANCE', 'ATTENDANCE')
        s = re.sub(r'\s+', ' ', s)
        return s
    fixed_col_by_name = {}
    blocks = []
    c = 1
    while c <= max_col:
        h1 = _txt(ws.cell(1, c).value)
        h2 = _txt(ws.cell(2, c).value)
        h1u = _norm_hdr(h1)
        h2u = _norm_hdr(h2)
        if h1u in fixed_labels or h2u in fixed_labels:
            fixed_col_by_name[h1u if h1u in fixed_labels else h2u] = c
            c += 1
            continue
        if h1 and h2u in {'T1', 'T2', 'T3', 'T4', 'T-1 CCE', 'T-2 CCE', 'T-3 CCE', 'T-4 SEE'}:
            blocks.append({'subject': h1, 'kind': 'theory', 'start_col': c})
            c += 7
            continue
        if h1 and ('-PRACTICAL' in h1u or 'PRACTICAL' in h1u) and ('TOTAL CCE' in h2u or 'TOTAL PRACTICAL' in h2u):
            subj = re.sub(r'\s*-\s*PRACTICAL\s*$', '', h1, flags=re.IGNORECASE).strip()
            blocks.append({'subject': subj, 'kind': 'practical', 'start_col': c})
            c += 2
            continue
        c += 1
    return fixed_col_by_name, blocks


def _parse_marksheet_upload_worksheet(ws):
    fixed_col_by_name, blocks = _read_marksheet_upload_blocks(ws)
    by_enroll = OrderedDict()

    def _cell(r, c):
        return ws.cell(r, c).value if c else None

    for r in range(3, int(ws.max_row or 0) + 1):
        enrollment = normalize_enrollment(_cell(r, fixed_col_by_name.get('ENROLLMENT')))
        name = str(_cell(r, fixed_col_by_name.get('NAME')) or '').strip()
        if not enrollment and not name:
            continue
        if not enrollment:
            continue
        row_obj = {
            'spi': _cell(r, fixed_col_by_name.get('SPI')),
            'cpi': _cell(r, fixed_col_by_name.get('CPI')),
            'bonus_diff': _cell(r, fixed_col_by_name.get('BONUS DIFF')),
            'extra_bonus': _cell(r, fixed_col_by_name.get('EXTRA BONUS')),
            'att_bonus_theory': _cell(r, fixed_col_by_name.get('ATTENDANCE BONUS (THEORY)')),
            'att_bonus_practical': _cell(r, fixed_col_by_name.get('ATTENDANCE BONUS (PRACTICAL)')),
            'subjects': OrderedDict(),
        }
        for b in blocks:
            subj_norm = re.sub(r'\s+', ' ', (b['subject'] or '')).strip().upper()
            if not subj_norm:
                continue
            start = int(b['start_col'])
            if b['kind'] == 'theory':
                row_obj['subjects'].setdefault(subj_norm, {})['theory'] = {
                    'label': b['subject'],
                    't1': _cell(r, start),
                    't2': _cell(r, start + 1),
                    't3': _cell(r, start + 2),
                    't4': _cell(r, start + 3),
                    'total': _cell(r, start + 4),
                    'final_total': _cell(r, start + 5),
                    'attendance': _cell(r, start + 6),
                }
            else:
                row_obj['subjects'].setdefault(subj_norm, {})['practical'] = {
                    'label': b['subject'],
                    'total': _cell(r, start),
                    'final_total': _cell(r, start + 1),
                }
        by_enroll[enrollment] = row_obj
    return by_enroll


def _sif_sem_marksheet_row_numbers(section_meta: dict):
    editable = set(section_meta.get('editable_keys') or [])
    rows = sorted(
        {
            int(m.group(1))
            for k in editable
            for m in [re.match(r'^R(\d+)C1$', k)]
            if m and int(m.group(1)) >= 6
        }
    )
    row_cells = {}
    for row in section_meta.get('rows') or []:
        rnum = int(row.get('r') or 0)
        if not rnum:
            continue
        row_cells[rnum] = {
            c.get('key'): (c.get('text') or '')
            for c in (row.get('cells') or [])
            if not c.get('skip')
        }
    theory_rows = []
    practical_rows = []
    for r in rows:
        c1_txt = str((row_cells.get(r, {}).get(f'R{r}C1') or '')).lower()
        c3_txt = str((row_cells.get(r, {}).get(f'R{r}C3') or '')).strip()
        is_pr = ('- pr' in c1_txt) or ('-pr' in c1_txt) or (c3_txt in {'-', '–', '—', '―'})
        (practical_rows if is_pr else theory_rows).append(r)
    return theory_rows, practical_rows


def _sif_apply_uploaded_semester_marksheet_row(student, section_meta, section_key, parsed_row):
    editable = set(section_meta.get('editable_keys') or [])
    rec = StudentSifRecord.objects.filter(student=student, section_key=section_key).first()
    out = dict(rec.payload) if rec and isinstance(rec.payload, dict) else {}

    def _fmt(v):
        if v is None:
            return ''
        try:
            dv = Decimal(str(v))
            if dv == dv.to_integral():
                return str(int(dv))
            return format(dv.normalize(), 'f')
        except Exception:
            return str(v).strip()

    def _set(k, v, allow_noneditable=False):
        if k in editable or allow_noneditable:
            out[k] = _fmt(v)

    theory_rows, practical_rows = _sif_sem_marksheet_row_numbers(section_meta)
    subject_items = list((parsed_row.get('subjects') or {}).items())
    for i, (_nsub, sd) in enumerate(subject_items):
        th = (sd or {}).get('theory') or {}
        pr = (sd or {}).get('practical') or {}
        label = (th.get('label') or pr.get('label') or _nsub).strip()
        if i < len(theory_rows):
            r = theory_rows[i]
            _set(f'R{r}C1', label)
            _set(f'R{r}C3', th.get('t1'))
            _set(f'R{r}C4', th.get('t2'))
            _set(f'R{r}C5', th.get('t3'))
            _set(f'R{r}C6', th.get('t4'))
            _set(f'R{r}C7', th.get('total'))
            _set(f'R{r}C8', th.get('final_total'))
            _set(f'R{r}C9', th.get('attendance'))
        if i < len(practical_rows):
            r = practical_rows[i]
            _set(f'R{r}C1', f'{label} - Pr')
            _set(f'R{r}C3', '-')
            _set(f'R{r}C4', '-')
            _set(f'R{r}C5', '-')
            _set(f'R{r}C6', '-')
            _set(f'R{r}C7', pr.get('total'))
            _set(f'R{r}C8', pr.get('final_total'))

    _set('R22C19', parsed_row.get('spi'))
    _set('R23C19', parsed_row.get('cpi'))
    th_bonus = _fmt(parsed_row.get('att_bonus_theory'))
    pr_bonus = _fmt(parsed_row.get('att_bonus_practical'))
    ex_bonus = _fmt(parsed_row.get('extra_bonus'))
    bonus_diff = _fmt(parsed_row.get('bonus_diff'))
    _set(
        'R22C3',
        'Total Theory Marks ( CCE + SEE ) + Attendance Bonus ( '
        f'{th_bonus} Marks ) + HoD Bonus ( 0 / 1 / 2 Marks ) for students fail in one subject only + '
        f'Extra {ex_bonus} Marks for students passing in all subjects - Bonus Deduction ({bonus_diff} Marks ) for shortfall in attendance',
        allow_noneditable=True,
    )
    _set(
        'R23C3',
        'Total Practical Marks ( SEE ) + Attendance Bonus ( '
        f'{pr_bonus} Marks ) + HoD Bonus ( 0 / 1 / 2 Marks ) for students fail in one subject only',
        allow_noneditable=True,
    )
    return out


@login_required
def admin_marksheet_report_excel(request):
    """HOD / super admin: wide marksheet report (subject blocks + phase columns) for the active department."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    if not _user_can_compiled_marksheet_excel(request):
        messages.error(request, 'Only HOD or super admin can download compiled marksheets.')
        return redirect('core:admin_performance_students')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')

    students = list(
        Student.objects.filter(department=dept)
        .select_related('batch', 'mentor')
    )
    students.sort(key=lambda s: (s.batch.name if s.batch else '', _roll_sort_key(s)))
    students_by_batch = defaultdict(list)
    for s in students:
        if s.batch_id:
            students_by_batch[s.batch_id].append(s)

    phase_names = {p.name for p in sort_exam_phases(ExamPhase.objects.filter(department=dept))}
    allowed_phase_names = [p for p in phase_names if _marksheet_phase_slot_name(p) in ('T1', 'T2', 'T3', 'T4')]
    marks_qs = StudentMark.objects.filter(
        student__in=students,
        exam_phase__department=dept,
        exam_phase__name__in=allowed_phase_names,
    ).select_related('student', 'subject', 'exam_phase')

    marks_map = defaultdict(lambda: defaultdict(dict))
    subject_display_by_norm = {}
    for mk in marks_qs:
        phase_slot = _marksheet_phase_slot_name(mk.exam_phase.name)
        if phase_slot not in ('T1', 'T2', 'T3', 'T4'):
            continue
        subj_label = (mk.subject.name or '').strip()
        nsub = re.sub(r'\s+', ' ', subj_label).strip().upper()
        if not nsub:
            continue
        subject_display_by_norm[nsub] = subj_label
        marks_map[mk.student_id][nsub][phase_slot] = normalize_student_mark(mk.marks_obtained)

    # Keep configured subject order first, then any extra that appeared only in marks.
    ordered_norm_subjects = []
    for eps in ExamPhaseSubject.objects.filter(exam_phase__department=dept).select_related('subject').order_by('subject__name'):
        nsub = re.sub(r'\s+', ' ', (eps.subject.name or '')).strip().upper()
        if nsub and nsub not in ordered_norm_subjects:
            ordered_norm_subjects.append(nsub)
            subject_display_by_norm.setdefault(nsub, eps.subject.name)
    for nsub in sorted(subject_display_by_norm.keys()):
        if nsub not in ordered_norm_subjects:
            ordered_norm_subjects.append(nsub)

    wb = Workbook()
    ws = wb.active
    ws.title = 'Marksheet Report'

    thin = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    low_fill = PatternFill(start_color='FECACA', end_color='FECACA', fill_type='solid')
    fixed_fill = PatternFill(start_color='0F172A', end_color='0F172A', fill_type='solid')
    hdr_font = Font(bold=True, color='FFFFFF')
    hdr_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    subject_color_palette = [
        '4F46E5', '0EA5A4', '2563EB', '9333EA', 'DC2626', '0F766E', 'B45309', 'BE185D', '1D4ED8', '7C3AED'
    ]

    fixed_headers = [
        'Name', 'Enrollment', 'Branch', 'MENTOR NAME', 'Batch',
        'SPI', 'CPI', 'Bonus Diff', 'Extra Bonus', 'Attendance Bonus (Theory)', 'Attendance Bonus (Practical)',
    ]

    attendance_pct_by_roll = {}
    for batch_id, batch_students in students_by_batch.items():
        b = batch_students[0].batch if batch_students else None
        attendance_pct_by_roll.update(
            _build_marksheet_batch_attendance_percent_map(
                dept,
                b,
                batch_students,
                upto_phase='T4',
            )
        )

    def _safe_sheet_title(name: str) -> str:
        cleaned = re.sub(r'[\[\]\*\:/\\\?]', '_', (name or '').strip()) or 'Branch'
        return cleaned[:31]

    def _write_marksheet_sheet(target_ws, sheet_students):
        col = 1
        for h in fixed_headers:
            target_ws.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)
            c = target_ws.cell(1, col, h)
            c.fill = fixed_fill
            c.font = hdr_font
            c.alignment = hdr_align
            c.border = thin
            target_ws.cell(2, col).border = thin
            col += 1

        subject_col_meta = []
        for subj_idx, nsub in enumerate(ordered_norm_subjects):
            label = subject_display_by_norm.get(nsub) or nsub
            subj_fill = PatternFill(
                start_color=subject_color_palette[subj_idx % len(subject_color_palette)],
                end_color=subject_color_palette[subj_idx % len(subject_color_palette)],
                fill_type='solid',
            )

            start_col = col
            end_col = col + 6
            target_ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
            c = target_ws.cell(1, start_col, label.upper())
            c.fill = subj_fill
            c.font = hdr_font
            c.alignment = hdr_align
            c.border = thin
            headers = ['T1', 'T2', 'T3', 'T4', 'Total CCE (75) + [ SEE (50) / 2 ]', 'Final Total', 'Attendance']
            for i, h in enumerate(headers):
                hcell = target_ws.cell(2, start_col + i, h)
                hcell.fill = subj_fill
                hcell.font = hdr_font
                hcell.alignment = hdr_align
                hcell.border = thin
            subject_col_meta.append({'nsub': nsub, 'kind': 'theory', 'start_col': start_col, 'end_col': end_col})
            col = end_col + 1

            p_start_col = col
            p_end_col = col + 1
            target_ws.merge_cells(start_row=1, start_column=p_start_col, end_row=1, end_column=p_end_col)
            pc = target_ws.cell(1, p_start_col, f'{label.upper()}-PRACTICAL')
            pc.fill = subj_fill
            pc.font = hdr_font
            pc.alignment = hdr_align
            pc.border = thin
            p_headers = ['Total CCE (75) + [ SEE (50) / 2 ]', 'Final Total']
            for i, h in enumerate(p_headers):
                hcell = target_ws.cell(2, p_start_col + i, h)
                hcell.fill = subj_fill
                hcell.font = hdr_font
                hcell.alignment = hdr_align
                hcell.border = thin
            subject_col_meta.append({'nsub': nsub, 'kind': 'practical_companion', 'start_col': p_start_col, 'end_col': p_end_col})
            col = p_end_col + 1

        data_row = 3
        for stu in sheet_students:
            target_ws.cell(data_row, 1, (stu.name or '').upper())
            target_ws.cell(data_row, 2, (stu.enrollment_no or '').upper())
            target_ws.cell(data_row, 3, (stu.branch or '').upper())
            target_ws.cell(data_row, 4, (stu.mentor.short_name if stu.mentor else '') or '')
            target_ws.cell(data_row, 5, (stu.batch.name if stu.batch else '') or '')
            att_map = attendance_pct_by_roll.get(str(stu.roll_no), {})
            for cidx in range(1, len(fixed_headers) + 1):
                target_ws.cell(data_row, cidx, target_ws.cell(data_row, cidx).value or '')
                target_ws.cell(data_row, cidx).border = thin

            for meta in subject_col_meta:
                start_col = meta['start_col']
                end_col = meta['end_col']
                nsub = meta['nsub']
                if meta['kind'] == 'practical_companion':
                    for cidx in range(start_col, end_col + 1):
                        target_ws.cell(data_row, cidx, '')
                        target_ws.cell(data_row, cidx).border = thin
                    continue

                t1 = marks_map[stu.id][nsub].get('T1')
                t2 = marks_map[stu.id][nsub].get('T2')
                t3 = marks_map[stu.id][nsub].get('T3')
                t4 = marks_map[stu.id][nsub].get('T4')
                vals = [t1, t2, t3, t4]
                for i, v in enumerate(vals):
                    cobj = target_ws.cell(data_row, start_col + i, '' if v is None else float(v))
                    cobj.border = thin
                    if v is not None:
                        try:
                            fv = float(v)
                            if i in (0, 1, 2) and fv < 9:
                                cobj.fill = low_fill
                            if i == 3 and fv < 18:
                                cobj.fill = low_fill
                        except Exception:
                            pass
                a_col = get_column_letter(start_col)
                d_col = get_column_letter(start_col + 3)
                total_cell = target_ws.cell(data_row, start_col + 4)
                total_cell.value = f'=IF(COUNTA({a_col}{data_row}:{d_col}{data_row})=0,"",ROUND(SUM({a_col}{data_row}:{d_col}{data_row})/2,2))'
                total_cell.border = thin
                fcell = target_ws.cell(data_row, start_col + 5, '')
                fcell.border = thin
                acell = target_ws.cell(data_row, start_col + 6, att_map.get(nsub, ''))
                acell.border = thin
                try:
                    av = float(att_map.get(nsub, '') or 0)
                    if av < 80:
                        acell.fill = low_fill
                except Exception:
                    pass
            data_row += 1

        target_ws.freeze_panes = None
        target_ws.column_dimensions['A'].width = 26
        target_ws.column_dimensions['B'].width = 16
        target_ws.column_dimensions['C'].width = 14
        target_ws.column_dimensions['D'].width = 16
        target_ws.column_dimensions['E'].width = 10
        target_ws.column_dimensions['F'].width = 10
        target_ws.column_dimensions['G'].width = 10
        target_ws.column_dimensions['H'].width = 12
        target_ws.column_dimensions['I'].width = 12
        target_ws.column_dimensions['J'].width = 19
        target_ws.column_dimensions['K'].width = 21
        for c in range(12, col + 1):
            target_ws.column_dimensions[get_column_letter(c)].width = 11
        target_ws.row_dimensions[1].height = 24
        target_ws.row_dimensions[2].height = 32

    _write_marksheet_sheet(ws, students)

    students_by_branch = defaultdict(list)
    for stu in students:
        bname = re.sub(r'\s+', ' ', (stu.branch or '').strip()).upper() or 'UNSPECIFIED'
        students_by_branch[bname].append(stu)
    for bname in sorted(students_by_branch.keys()):
        bws = wb.create_sheet(title=_safe_sheet_title(f'BRANCH-{bname}'))
        _write_marksheet_sheet(bws, students_by_branch[bname])

    resp = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    safe = re.sub(r'[^\w\-.]+', '_', (dept.name or 'dept'))[:50].strip('_') or 'dept'
    resp['Content-Disposition'] = f'attachment; filename="marksheet_report_{safe}.xlsx"'
    wb.save(resp)
    return resp


@login_required
def admin_marksheet_report_all_departments_excel(request):
    """Super admin / semester super admin: one combined marksheet report across all accessible departments."""
    if not is_super_admin(request):
        return redirect('core:admin_dashboard')
    from core.semester_scope import departments_for_admin_request

    depts = list(departments_for_admin_request(request).order_by('name'))
    if not depts:
        messages.error(request, 'No departments available in your current semester scope.')
        return redirect('core:admin_performance_students')

    students = list(
        Student.objects.filter(department__in=depts)
        .select_related('batch', 'mentor', 'department')
    )
    students.sort(
        key=lambda s: (
            (s.department.name if s.department else ''),
            (s.batch.name if s.batch else ''),
            _roll_sort_key(s),
        )
    )
    students_by_batch = defaultdict(list)
    for s in students:
        if s.batch_id:
            students_by_batch[s.batch_id].append(s)

    phase_names = {
        p.name for p in sort_exam_phases(ExamPhase.objects.filter(department__in=depts))
    }
    allowed_phase_names = [p for p in phase_names if _marksheet_phase_slot_name(p) in ('T1', 'T2', 'T3', 'T4')]
    marks_qs = StudentMark.objects.filter(
        student__in=students,
        exam_phase__department__in=depts,
        exam_phase__name__in=allowed_phase_names,
    ).select_related('student', 'subject', 'exam_phase')

    marks_map = defaultdict(lambda: defaultdict(dict))
    subject_display_by_norm = {}
    for mk in marks_qs:
        phase_slot = _marksheet_phase_slot_name(mk.exam_phase.name)
        if phase_slot not in ('T1', 'T2', 'T3', 'T4'):
            continue
        subj_label = (mk.subject.name or '').strip()
        nsub = re.sub(r'\s+', ' ', subj_label).strip().upper()
        if not nsub:
            continue
        subject_display_by_norm[nsub] = subj_label
        marks_map[mk.student_id][nsub][phase_slot] = normalize_student_mark(mk.marks_obtained)

    ordered_norm_subjects = []
    for eps in (
        ExamPhaseSubject.objects.filter(exam_phase__department__in=depts)
        .select_related('subject')
        .order_by('subject__name')
    ):
        nsub = re.sub(r'\s+', ' ', (eps.subject.name or '')).strip().upper()
        if nsub and nsub not in ordered_norm_subjects:
            ordered_norm_subjects.append(nsub)
            subject_display_by_norm.setdefault(nsub, eps.subject.name)
    for nsub in sorted(subject_display_by_norm.keys()):
        if nsub not in ordered_norm_subjects:
            ordered_norm_subjects.append(nsub)

    wb = Workbook()
    ws = wb.active
    ws.title = 'Marksheet Report - All'

    thin = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    low_fill = PatternFill(start_color='FECACA', end_color='FECACA', fill_type='solid')
    fixed_fill = PatternFill(start_color='0F172A', end_color='0F172A', fill_type='solid')
    hdr_font = Font(bold=True, color='FFFFFF')
    hdr_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    subject_color_palette = [
        '4F46E5', '0EA5A4', '2563EB', '9333EA', 'DC2626', '0F766E', 'B45309', 'BE185D', '1D4ED8', '7C3AED'
    ]

    fixed_headers = [
        'Department', 'Name', 'Enrollment', 'Branch', 'MENTOR NAME', 'Batch',
        'SPI', 'CPI', 'Bonus Diff', 'Extra Bonus', 'Attendance Bonus (Theory)', 'Attendance Bonus (Practical)',
    ]
    col = 1
    for h in fixed_headers:
        ws.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)
        c = ws.cell(1, col, h)
        c.fill = fixed_fill
        c.font = hdr_font
        c.alignment = hdr_align
        c.border = thin
        ws.cell(2, col).border = thin
        col += 1

    subject_col_meta = []
    for subj_idx, nsub in enumerate(ordered_norm_subjects):
        label = subject_display_by_norm.get(nsub) or nsub
        subj_fill = PatternFill(
            start_color=subject_color_palette[subj_idx % len(subject_color_palette)],
            end_color=subject_color_palette[subj_idx % len(subject_color_palette)],
            fill_type='solid',
        )

        start_col = col
        end_col = col + 6
        ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
        c = ws.cell(1, start_col, label.upper())
        c.fill = subj_fill
        c.font = hdr_font
        c.alignment = hdr_align
        c.border = thin
        headers = ['T1', 'T2', 'T3', 'T4', 'Total CCE (75) + [ SEE (50) / 2 ]', 'Final Total', 'Attendance']
        for i, h in enumerate(headers):
            hcell = ws.cell(2, start_col + i, h)
            hcell.fill = subj_fill
            hcell.font = hdr_font
            hcell.alignment = hdr_align
            hcell.border = thin
        subject_col_meta.append({'nsub': nsub, 'kind': 'theory', 'start_col': start_col, 'end_col': end_col})
        col = end_col + 1

        p_start_col = col
        p_end_col = col + 1
        ws.merge_cells(start_row=1, start_column=p_start_col, end_row=1, end_column=p_end_col)
        pc = ws.cell(1, p_start_col, f'{label.upper()}-PRACTICAL')
        pc.fill = subj_fill
        pc.font = hdr_font
        pc.alignment = hdr_align
        pc.border = thin
        p_headers = ['Total CCE (75) + [ SEE (50) / 2 ]', 'Final Total']
        for i, h in enumerate(p_headers):
            hcell = ws.cell(2, p_start_col + i, h)
            hcell.fill = subj_fill
            hcell.font = hdr_font
            hcell.alignment = hdr_align
            hcell.border = thin
        subject_col_meta.append({'nsub': nsub, 'kind': 'practical_companion', 'start_col': p_start_col, 'end_col': p_end_col})
        col = p_end_col + 1

    attendance_pct_by_roll = {}
    for batch_id, batch_students in students_by_batch.items():
        b = batch_students[0].batch if batch_students else None
        dept = batch_students[0].department if batch_students else None
        attendance_pct_by_roll.update(
            _build_marksheet_batch_attendance_percent_map(
                dept,
                b,
                batch_students,
                upto_phase='T4',
            )
        )

    data_row = 3
    for stu in students:
        ws.cell(data_row, 1, (stu.department.name if stu.department else '').upper())
        ws.cell(data_row, 2, (stu.name or '').upper())
        ws.cell(data_row, 3, (stu.enrollment_no or '').upper())
        ws.cell(data_row, 4, (stu.branch or '').upper())
        ws.cell(data_row, 5, (stu.mentor.short_name if stu.mentor else '') or '')
        ws.cell(data_row, 6, (stu.batch.name if stu.batch else '') or '')
        att_map = attendance_pct_by_roll.get(str(stu.roll_no), {})
        for cidx in range(1, len(fixed_headers) + 1):
            ws.cell(data_row, cidx, ws.cell(data_row, cidx).value or '')
            ws.cell(data_row, cidx).border = thin

        for meta in subject_col_meta:
            start_col = meta['start_col']
            end_col = meta['end_col']
            nsub = meta['nsub']
            if meta['kind'] == 'practical_companion':
                for cidx in range(start_col, end_col + 1):
                    ws.cell(data_row, cidx, '')
                    ws.cell(data_row, cidx).border = thin
                continue

            t1 = marks_map[stu.id][nsub].get('T1')
            t2 = marks_map[stu.id][nsub].get('T2')
            t3 = marks_map[stu.id][nsub].get('T3')
            t4 = marks_map[stu.id][nsub].get('T4')
            vals = [t1, t2, t3, t4]
            for i, v in enumerate(vals):
                cobj = ws.cell(data_row, start_col + i, '' if v is None else float(v))
                cobj.border = thin
                if v is not None:
                    try:
                        fv = float(v)
                        if i in (0, 1, 2) and fv < 9:
                            cobj.fill = low_fill
                        if i == 3 and fv < 18:
                            cobj.fill = low_fill
                    except Exception:
                        pass
            a_col = get_column_letter(start_col)
            d_col = get_column_letter(start_col + 3)
            total_cell = ws.cell(data_row, start_col + 4)
            total_cell.value = f'=IF(COUNTA({a_col}{data_row}:{d_col}{data_row})=0,"",ROUND(SUM({a_col}{data_row}:{d_col}{data_row})/2,2))'
            total_cell.border = thin
            fcell = ws.cell(data_row, start_col + 5, '')
            fcell.border = thin
            acell = ws.cell(data_row, start_col + 6, att_map.get(nsub, ''))
            acell.border = thin
            try:
                av = float(att_map.get(nsub, '') or 0)
                if av < 80:
                    acell.fill = low_fill
            except Exception:
                pass
        data_row += 1

    ws.freeze_panes = None
    ws.column_dimensions['A'].width = 18
    ws.column_dimensions['B'].width = 26
    ws.column_dimensions['C'].width = 16
    ws.column_dimensions['D'].width = 14
    ws.column_dimensions['E'].width = 16
    ws.column_dimensions['F'].width = 10
    ws.column_dimensions['G'].width = 10
    ws.column_dimensions['H'].width = 10
    ws.column_dimensions['I'].width = 12
    ws.column_dimensions['J'].width = 12
    ws.column_dimensions['K'].width = 19
    ws.column_dimensions['L'].width = 21
    for c in range(13, col + 1):
        ws.column_dimensions[get_column_letter(c)].width = 11
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 32

    def _safe_sheet_title(name: str) -> str:
        cleaned = re.sub(r'[\[\]\*\:/\\\?]', '_', (name or '').strip()) or 'Branch'
        return cleaned[:31]

    def _write_all_dept_sheet(target_ws, sheet_students):
        tcol = 1
        for h in fixed_headers:
            target_ws.merge_cells(start_row=1, start_column=tcol, end_row=2, end_column=tcol)
            c = target_ws.cell(1, tcol, h)
            c.fill = fixed_fill
            c.font = hdr_font
            c.alignment = hdr_align
            c.border = thin
            target_ws.cell(2, tcol).border = thin
            tcol += 1

        t_subject_col_meta = []
        for subj_idx, nsub in enumerate(ordered_norm_subjects):
            label = subject_display_by_norm.get(nsub) or nsub
            subj_fill = PatternFill(
                start_color=subject_color_palette[subj_idx % len(subject_color_palette)],
                end_color=subject_color_palette[subj_idx % len(subject_color_palette)],
                fill_type='solid',
            )

            start_col = tcol
            end_col = tcol + 6
            target_ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
            c = target_ws.cell(1, start_col, label.upper())
            c.fill = subj_fill
            c.font = hdr_font
            c.alignment = hdr_align
            c.border = thin
            headers = ['T1', 'T2', 'T3', 'T4', 'Total CCE (75) + [ SEE (50) / 2 ]', 'Final Total', 'Attendance']
            for i, h in enumerate(headers):
                hcell = target_ws.cell(2, start_col + i, h)
                hcell.fill = subj_fill
                hcell.font = hdr_font
                hcell.alignment = hdr_align
                hcell.border = thin
            t_subject_col_meta.append({'nsub': nsub, 'kind': 'theory', 'start_col': start_col, 'end_col': end_col})
            tcol = end_col + 1

            p_start_col = tcol
            p_end_col = tcol + 1
            target_ws.merge_cells(start_row=1, start_column=p_start_col, end_row=1, end_column=p_end_col)
            pc = target_ws.cell(1, p_start_col, f'{label.upper()}-PRACTICAL')
            pc.fill = subj_fill
            pc.font = hdr_font
            pc.alignment = hdr_align
            pc.border = thin
            p_headers = ['Total CCE (75) + [ SEE (50) / 2 ]', 'Final Total']
            for i, h in enumerate(p_headers):
                hcell = target_ws.cell(2, p_start_col + i, h)
                hcell.fill = subj_fill
                hcell.font = hdr_font
                hcell.alignment = hdr_align
                hcell.border = thin
            t_subject_col_meta.append({'nsub': nsub, 'kind': 'practical_companion', 'start_col': p_start_col, 'end_col': p_end_col})
            tcol = p_end_col + 1

        trow = 3
        for stu in sheet_students:
            target_ws.cell(trow, 1, (stu.department.name if stu.department else '').upper())
            target_ws.cell(trow, 2, (stu.name or '').upper())
            target_ws.cell(trow, 3, (stu.enrollment_no or '').upper())
            target_ws.cell(trow, 4, (stu.branch or '').upper())
            target_ws.cell(trow, 5, (stu.mentor.short_name if stu.mentor else '') or '')
            target_ws.cell(trow, 6, (stu.batch.name if stu.batch else '') or '')
            att_map = attendance_pct_by_roll.get(str(stu.roll_no), {})
            for cidx in range(1, len(fixed_headers) + 1):
                target_ws.cell(trow, cidx, target_ws.cell(trow, cidx).value or '')
                target_ws.cell(trow, cidx).border = thin

            for meta in t_subject_col_meta:
                start_col = meta['start_col']
                end_col = meta['end_col']
                nsub = meta['nsub']
                if meta['kind'] == 'practical_companion':
                    for cidx in range(start_col, end_col + 1):
                        target_ws.cell(trow, cidx, '')
                        target_ws.cell(trow, cidx).border = thin
                    continue

                t1 = marks_map[stu.id][nsub].get('T1')
                t2 = marks_map[stu.id][nsub].get('T2')
                t3 = marks_map[stu.id][nsub].get('T3')
                t4 = marks_map[stu.id][nsub].get('T4')
                vals = [t1, t2, t3, t4]
                for i, v in enumerate(vals):
                    cobj = target_ws.cell(trow, start_col + i, '' if v is None else float(v))
                    cobj.border = thin
                    if v is not None:
                        try:
                            fv = float(v)
                            if i in (0, 1, 2) and fv < 9:
                                cobj.fill = low_fill
                            if i == 3 and fv < 18:
                                cobj.fill = low_fill
                        except Exception:
                            pass
                a_col = get_column_letter(start_col)
                d_col = get_column_letter(start_col + 3)
                total_cell = target_ws.cell(trow, start_col + 4)
                total_cell.value = f'=IF(COUNTA({a_col}{trow}:{d_col}{trow})=0,"",ROUND(SUM({a_col}{trow}:{d_col}{trow})/2,2))'
                total_cell.border = thin
                fcell = target_ws.cell(trow, start_col + 5, '')
                fcell.border = thin
                acell = target_ws.cell(trow, start_col + 6, att_map.get(nsub, ''))
                acell.border = thin
                try:
                    av = float(att_map.get(nsub, '') or 0)
                    if av < 80:
                        acell.fill = low_fill
                except Exception:
                    pass
            trow += 1

        target_ws.freeze_panes = None
        target_ws.column_dimensions['A'].width = 18
        target_ws.column_dimensions['B'].width = 26
        target_ws.column_dimensions['C'].width = 16
        target_ws.column_dimensions['D'].width = 14
        target_ws.column_dimensions['E'].width = 16
        target_ws.column_dimensions['F'].width = 10
        target_ws.column_dimensions['G'].width = 10
        target_ws.column_dimensions['H'].width = 10
        target_ws.column_dimensions['I'].width = 12
        target_ws.column_dimensions['J'].width = 12
        target_ws.column_dimensions['K'].width = 19
        target_ws.column_dimensions['L'].width = 21
        for c in range(13, tcol + 1):
            target_ws.column_dimensions[get_column_letter(c)].width = 11
        target_ws.row_dimensions[1].height = 24
        target_ws.row_dimensions[2].height = 32

    students_by_branch = defaultdict(list)
    for stu in students:
        bname = re.sub(r'\s+', ' ', (stu.branch or '').strip()).upper() or 'UNSPECIFIED'
        students_by_branch[bname].append(stu)

    used_titles = {ws.title}
    for bname in sorted(students_by_branch.keys()):
        base = _safe_sheet_title(f'BRANCH-{bname}')
        title = base
        idx = 2
        while title in used_titles:
            suffix = f'-{idx}'
            title = (base[: max(1, 31 - len(suffix))] + suffix)
            idx += 1
        used_titles.add(title)
        bws = wb.create_sheet(title=title)
        _write_all_dept_sheet(bws, students_by_branch[bname])

    resp = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = 'attachment; filename="marksheet_report_all_departments.xlsx"'
    wb.save(resp)
    return resp


@login_required
def compile_attendance_excel(request):
    """Download compile attendance: one sheet, all students, columns = Roll No, Name, Batch, W1 Held/Attended/%, W2 Cum Held/Attended/%, ..., Total Held, Total Attended, Total %."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    phase = request.GET.get('phase')
    week_str = request.GET.get('week')
    if not dept or not phase:
        return redirect('core:compile_attendance')
    try:
        week_idx = int(week_str) if week_str is not None else 0
    except Exception:
        week_idx = 0
    weeks = _compile_phase_weeks_date_objects(dept, phase)
    if week_idx < 0 or week_idx >= len(weeks):
        return redirect('core:compile_attendance')
    phases_order = ['T1', 'T2', 'T3', 'T4']
    week_map = {p: _compile_phase_weeks_date_objects(dept, p) for p in phases_order}
    phase_week_offsets = _get_phase_week_offsets(week_map)
    offset = phase_week_offsets.get(phase, 0)
    global_week_num = offset + week_idx + 1
    # Date sets: week 1 only = weeks[0], week 2 cum = weeks[0]+weeks[1], ...
    cumulative_dates = []
    for i in range(week_idx + 1):
        cumulative_dates.append(set(weeks[i]) if i == 0 else cumulative_dates[-1] | set(weeks[i]))
    # All students, all batches, sorted by batch then roll_no (numeric ascending)
    students = list(Student.objects.filter(department=dept).select_related('batch', 'mentor').order_by('batch__name'))
    students.sort(key=lambda s: (s.batch.name, _roll_sort_key(s)))
    if not students:
        messages.error(request, 'No students in this department.')
        return redirect('core:compile_attendance')
    att_min = float(attendance_risk_min_percent(dept))
    # Scheduled slots per batch: (date, time_slot) from timetable (ScheduleSlot) for all dates in selected range
    all_dates_in_range = cumulative_dates[week_idx]  # set of dates through selected week
    cancelled_set = get_cancelled_lectures_set(dept)
    batch_scheduled = defaultdict(set)
    for batch_id in {s.batch_id for s in students}:
        batch = next(b for b in students if b.batch_id == batch_id).batch
        _add_batch_schedule_pairs_for_attendance(dept, batch, all_dates_in_range, batch_scheduled[batch_id], cancelled_set)
    # Attendance: for each batch, (date, lecture_slot) -> set of absent roll numbers
    batch_att_map = defaultdict(lambda: defaultdict(set))
    for batch_id in {s.batch_id for s in students}:
        batch = next(b for b in students if b.batch_id == batch_id).batch
        for att in FacultyAttendance.objects.filter(batch=batch):
            key = (att.date, att.lecture_slot)
            batch_att_map[batch_id][key] = set(x.strip() for x in (att.absent_roll_numbers or '').split(',') if x.strip())
    # Per student, per week range: held = scheduled (date, slot) in date_set; attended = those where attendance was taken and student not in absent list
    def held_attended_for_dates(batch_id, str_roll, date_set):
        scheduled = batch_scheduled[batch_id]
        count_held = sum(1 for (d, slot) in scheduled if d in date_set)
        count_attended = 0
        for (d, slot) in scheduled:
            if d not in date_set:
                continue
            if (d, slot) not in batch_att_map[batch_id]:
                continue  # no attendance taken for this slot
            if str_roll not in batch_att_map[batch_id][(d, slot)]:
                count_attended += 1
        return count_held, count_attended
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    header_font = Font(bold=True)
    header_fill = PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid')
    header_font_white = Font(bold=True, color='FFFFFF')
    wb = Workbook()
    ws = wb.active
    ws.title = 'Compile Attendance'
    col = 1
    ws.cell(1, col, 'Roll No').font = header_font_white
    ws.cell(1, col).fill = header_fill
    ws.cell(1, col).border = thin_border
    col += 1
    ws.cell(1, col, 'Student Name').font = header_font_white
    ws.cell(1, col).fill = header_fill
    ws.cell(1, col).border = thin_border
    col += 1
    ws.cell(1, col, 'Batch').font = header_font_white
    ws.cell(1, col).fill = header_fill
    ws.cell(1, col).border = thin_border
    col += 1
    ws.cell(1, col, 'Mentor Name').font = header_font_white
    ws.cell(1, col).fill = header_fill
    ws.cell(1, col).border = thin_border
    col += 1
    for i in range(week_idx + 1):
        gw = offset + i + 1
        if i == 0:
            label = f'Week {gw}'
        else:
            label = f'Week {gw} (Cum)'
        for suffix in ('Held', 'Attended', '%'):
            ws.cell(1, col, f'{label} {suffix}').font = header_font_white
            ws.cell(1, col).fill = header_fill
            ws.cell(1, col).border = thin_border
            col += 1
    total_col = col  # first of the three Total columns (Held, Attended, %)
    ws.cell(1, col, 'Total Held').font = header_font_white
    ws.cell(1, col).fill = header_fill
    ws.cell(1, col).border = thin_border
    col += 1
    ws.cell(1, col, 'Total Attended').font = header_font_white
    ws.cell(1, col).fill = header_fill
    ws.cell(1, col).border = thin_border
    col += 1
    ws.cell(1, col, 'Total %').font = header_font_white
    ws.cell(1, col).fill = header_fill
    ws.cell(1, col).border = thin_border
    col += 1
    for row_idx, s in enumerate(students, start=2):
        str_roll = str(s.roll_no)
        ws.cell(row_idx, 1, s.roll_no).border = thin_border
        ws.cell(row_idx, 2, s.name).border = thin_border
        ws.cell(row_idx, 3, s.batch.name).border = thin_border
        ws.cell(row_idx, 4, s.mentor.short_name if s.mentor else '').border = thin_border
        c = 5
        total_held = total_attended = 0
        for i in range(week_idx + 1):
            date_set = cumulative_dates[i]
            h, a = held_attended_for_dates(s.batch_id, str_roll, date_set)
            pct = round(a / h * 100, 2) if h else 0
            ws.cell(row_idx, c, h).border = thin_border
            c += 1
            ws.cell(row_idx, c, a).border = thin_border
            c += 1
            pct_cell = ws.cell(row_idx, c, f'{pct:.2f}%')
            pct_cell.border = thin_border
            if h and pct < att_min:
                pct_cell.font = Font(bold=True, color='FFFFFF')
                pct_cell.fill = PatternFill(start_color='DC3545', end_color='DC3545', fill_type='solid')
            c += 1
            if i == week_idx:
                total_held, total_attended = h, a
        ws.cell(row_idx, total_col, total_held).border = thin_border
        ws.cell(row_idx, total_col + 1, total_attended).border = thin_border
        tpct = round(total_attended / total_held * 100, 2) if total_held else 0
        tpct_cell = ws.cell(row_idx, total_col + 2, f'{tpct:.2f}%')
        tpct_cell.border = thin_border
        if total_held and tpct < att_min:
            tpct_cell.font = Font(bold=True, color='FFFFFF')
            tpct_cell.fill = PatternFill(start_color='DC3545', end_color='DC3545', fill_type='solid')
    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 28
    ws.column_dimensions['C'].width = 10
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    fname = f'Compile_Attendance_{phase}_through_week{global_week_num}.xlsx'
    resp = HttpResponse(bio.getvalue(), content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename={fname}'
    return resp


@login_required
def admin_risk_students_export(request):
    """Dept admin / HOD: form to download cumulative risk workbook (weekly <75% + phase mark failures)."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    blocked = _admin_risk_student_features_guard_redirect(request)
    if blocked:
        return blocked
    phases = ['T1', 'T2', 'T3', 'T4']
    batch = Batch.objects.filter(department=dept).order_by('name').first()
    if batch:
        wm_obj, _, _ = _student_phase_weeks_and_dates(dept, batch)
        week_map = {p: [[d.isoformat() for d in w] for w in wm_obj.get(p, [])] for p in phases}
    else:
        week_map = {p: [] for p in phases}
    phase_week_offsets = _get_phase_week_offsets(week_map)
    ctx = {
        'department': dept,
        'phases': phases,
        'week_map_json': json.dumps(week_map),
        'phase_week_offsets_json': json.dumps(phase_week_offsets),
        'att_risk_min_pct': float(attendance_risk_min_percent(dept)),
    }
    return render(request, 'core/admin/risk_students_export.html', ctx)


@login_required
def admin_risk_students_excel(request):
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    blocked = _admin_risk_student_features_guard_redirect(request)
    if blocked:
        return blocked
    dept = get_admin_department(request)
    phase = (request.GET.get('phase') or '').upper()
    week_str = request.GET.get('week')
    if not dept or phase not in ('T1', 'T2', 'T3', 'T4'):
        return redirect('core:admin_risk_students_export')
    try:
        week_idx = int(week_str) if week_str is not None else 0
    except (TypeError, ValueError):
        week_idx = 0
    batch = Batch.objects.filter(department=dept).order_by('name').first()
    if batch:
        week_map_obj, _, _ = _student_phase_weeks_and_dates(dept, batch)
    else:
        week_map_obj = {p: _compile_phase_weeks_date_objects(dept, p) for p in ['T1', 'T2', 'T3', 'T4']}
    sel_weeks = week_map_obj.get(phase, [])
    if sel_weeks:
        week_idx = max(0, min(week_idx, len(sel_weeks) - 1))
    else:
        week_idx = 0
    from core.risk_students_excel import build_risk_students_workbook, workbook_to_bytes

    wb = build_risk_students_workbook(dept, phase, week_idx)
    data = workbook_to_bytes(wb)
    safe_dept = re.sub(r'[^\w\-]+', '_', dept.name)[:40]
    fname = f'Risk_Students_{safe_dept}_{phase}_through_W{week_idx + 1}.xlsx'
    resp = HttpResponse(data, content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename="{fname}"'
    return resp


@login_required
def overall_attendance(request):
    """Overall Attendance: download compiled sheet in format (DIV-A1)_WEEK-1_SY-1_SEM-IV_ COMPILED_ATTENDANCE SHEET."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    tp = TermPhase.objects.filter(department=dept).first()
    phases = ['T1', 'T2', 'T3', 'T4']
    week_map = {}
    for p in phases:
        start = getattr(tp, f'{p.lower()}_start', None) if tp else None
        end = getattr(tp, f'{p.lower()}_end', None) if tp else None
        if not start or not end:
            week_map[p] = []
            continue
        from core.schedule_utils import get_all_schedule_days
        days_set = get_all_schedule_days(dept) or _effective_day_set_for_dept(dept, datetime.now().date())
        days_set = {d.lower() for d in days_set if d}
        holidays = get_phase_holidays(dept, p)
        dates = []
        cur = start
        while cur <= end:
            if cur not in holidays and cur.strftime('%A').lower() in days_set:
                dates.append(cur)
            cur += timedelta(days=1)
        weeks = []
        week = []
        last_w = None
        for d in sorted(dates):
            w = d.isocalendar()[1]
            if last_w is not None and w != last_w and week:
                weeks.append(week)
                week = []
            week.append(d)
            last_w = w
        if week:
            weeks.append(week)
        week_map[p] = [[d.isoformat() for d in w] for w in weeks]
    batches = list(Batch.objects.filter(department=dept).order_by('name'))
    phase_week_offsets = _get_phase_week_offsets(week_map)
    ctx = {
        'department': dept,
        'phases': phases,
        'week_map': week_map,
        'week_map_json': json.dumps(week_map),
        'phase_week_offsets_json': json.dumps(phase_week_offsets),
        'batches': batches,
    }
    return render(request, 'core/admin/overall_attendance.html', ctx)


@login_required
def overall_attendance_excel(request):
    """Download Overall Attendance Excel: format (DIV-A1)_WEEK-1_SY-1_SEM-IV_ COMPILED_ATTENDANCE SHEET_2026.xlsx."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    batch_id = request.GET.get('batch')
    phase = request.GET.get('phase')
    week_str = request.GET.get('week')
    fmt = request.GET.get('format', 'sheetwise')  # sheetwise or combined
    if not dept or not phase:
        return redirect('core:overall_attendance')
    try:
        week_idx = int(week_str) if week_str is not None else 0
    except Exception:
        return redirect('core:overall_attendance')
    weeks = _compile_phase_weeks_date_objects(dept, phase)
    if not weeks or week_idx < 0 or week_idx >= len(weeks):
        return redirect('core:overall_attendance')
    week_map = {p: _compile_phase_weeks_date_objects(dept, p) for p in ['T1', 'T2', 'T3', 'T4']}
    phase_week_offsets = _get_phase_week_offsets(week_map)
    global_week_num = phase_week_offsets.get(phase, 0) + week_idx + 1

    all_batches = batch_id == 'all'
    if all_batches:
        batches = list(Batch.objects.filter(department=dept).order_by('name'))
    else:
        batch = Batch.objects.filter(pk=batch_id, department=dept).first()
        if not batch:
            return redirect('core:overall_attendance')
        batches = [batch]

    if not batches:
        messages.error(request, 'No batches in this department.')
        return redirect('core:overall_attendance')

    def _build_subjectwise_from_student_analytics(batch):
        """Use same data as student analytics: _student_analytics_build_data returns subject_wise (held, attended, pct) per student.
        total_held/attended = cumulative. week_only_held/attended = selected week only (for Compiled Attendance of WEEK-N block)."""
        student_data, _ = _student_analytics_build_data(dept, phase, week_idx, batch.id)
        subjects_ordered = []
        rows = []
        for rec in student_data:
            s = rec['student']
            subject_wise = {sw['name']: {'held': sw['held'], 'attended': sw['attended']} for sw in rec['subject_wise']}
            if not subjects_ordered:
                subjects_ordered = [sw['name'] for sw in rec['subject_wise']]
            week_only = {'held': 0, 'attended': 0}
            week_wise = rec.get('week_wise', [])
            sel = next((w for w in week_wise if w.get('week') == global_week_num), None)
            if sel:
                week_only = {'held': sel['held'], 'attended': sel['attended']}
            rows.append({
                'student': s,
                'subject_wise': subject_wise,
                'total_held': rec['held'],
                'total_attended': rec['attended'],
                'week_only_held': week_only['held'],
                'week_only_attended': week_only['attended'],
                'mentor': s.mentor.short_name if s.mentor else '',
            })
        return subjects_ordered, rows

    year = datetime.now().year
    dept_label = (dept.name or 'SY-1').replace(' ', '-')[:20]
    if len(batches) == 1:
        batch_label = f'DIV-{batches[0].name}'
    else:
        names = [b.name for b in batches]
        batch_label = f'DIV-{names[0]} TO {names[-1]}' if names else 'DIV-ALL'
    fname_base = f'({batch_label})_WEEK-{global_week_num}_{dept_label}_SEM-IV_ COMPILED_ATTENDANCE SHEET_{year}.xlsx'

    att_min = float(attendance_risk_min_percent(dept))

    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    header_fill = PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid')
    header_font = Font(bold=True, color='FFFFFF')
    pct_red_fill = PatternFill(start_color='DC3545', end_color='DC3545', fill_type='solid')
    title_sy_fill = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
    title_subwise_fill = PatternFill(start_color='2E7D32', end_color='2E7D32', fill_type='solid')

    def _write_subjectwise_sheet(ws, batch, subjects_ordered, rows, combined=False):
        """Write subject-wise compiled format: Roll no, Div, Branch, Enrollment No, Name, [Compiled Attendance of WEEK-N: Total Attended, Total Lecture, Overall % - WEEK ONLY], [per subject: cumulative], OVERALL (cumulative), MENTOR NAME.
        The Compiled Attendance of WEEK-N block shows only that week's data (not cumulative). Subject-wise and OVERALL remain cumulative."""
        week_label = f'WEEK-{global_week_num}'
        title = f'SY ({dept.name}) Sem-IV {year} Compiled Attendance'
        subwise_title = f'Subjectwise Compiled Attendance upto Week-{global_week_num}'
        num_attendance_cols = 3 + 3 * len(subjects_ordered) + 3 + 1
        last_col = 4 + num_attendance_cols
        ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=4)
        cell = ws.cell(1, 1, title)
        cell.font = Font(bold=True, size=12, color='FFFFFF')
        cell.fill = title_sy_fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = thin_border
        ws.merge_cells(start_row=1, start_column=5, end_row=2, end_column=last_col)
        cell = ws.cell(1, 5, subwise_title)
        cell.font = Font(bold=True, size=12, color='FFFFFF')
        cell.fill = title_subwise_fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = thin_border
        student_headers = ('Roll no.', 'Div', 'Enrollment No', 'Name')
        for c, label in enumerate(student_headers, start=1):
            cell = ws.cell(4, c, label)
            cell.font = header_font
            cell.fill = header_fill
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            ws.merge_cells(start_row=4, start_column=c, end_row=8, end_column=c)
        col = 5
        cell = ws.cell(4, col, f'Compiled Attendance of {week_label}')
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.merge_cells(start_row=4, start_column=col, end_row=7, end_column=col + 2)
        col += 3
        for subj in subjects_ordered:
            cell = ws.cell(4, col, subj)
            cell.font = header_font
            cell.fill = header_fill
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            ws.merge_cells(start_row=4, start_column=col, end_row=7, end_column=col + 2)
            col += 3
        cell = ws.cell(4, col, 'OVERALL')
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.merge_cells(start_row=4, start_column=col, end_row=7, end_column=col + 2)
        col += 3
        cell = ws.cell(4, col, 'MENTOR NAME')
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.merge_cells(start_row=4, start_column=col, end_row=8, end_column=col)
        col = 5
        for _ in range(1 + len(subjects_ordered) + 1):
            for h in ('Total\nAttended', 'Total\nLecture', 'Overall\n%'):
                cell = ws.cell(8, col, h)
                cell.font = header_font
                cell.fill = header_fill
                cell.border = thin_border
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                col += 1
        for row_idx, r in enumerate(rows, start=9):
            s = r['student']
            ws.cell(row_idx, 1, s.roll_no).border = thin_border
            div_val = s.batch.name if combined else batch.name
            ws.cell(row_idx, 2, div_val).border = thin_border
            ws.cell(row_idx, 3, s.enrollment_no or '').border = thin_border
            ws.cell(row_idx, 4, s.name).border = thin_border
            c = 5
            wo_held, wo_attended = r.get('week_only_held', 0), r.get('week_only_attended', 0)
            ws.cell(row_idx, c, wo_attended).border = thin_border
            c += 1
            ws.cell(row_idx, c, wo_held).border = thin_border
            c += 1
            wo_pct = round(wo_attended / wo_held * 100, 2) if wo_held else 0
            wo_pct_cell = ws.cell(row_idx, c, f'{wo_pct:.2f}%' if wo_held else '')
            wo_pct_cell.border = thin_border
            if wo_held and wo_pct < att_min:
                wo_pct_cell.font = Font(bold=True, color='FFFFFF')
                wo_pct_cell.fill = pct_red_fill
            c += 1
            for subj in subjects_ordered:
                sw = r['subject_wise'].get(subj, {'held': 0, 'attended': 0})
                held, attended = sw['held'], sw['attended']
                pct = round(attended / held * 100, 2) if held else 0
                ws.cell(row_idx, c, attended).border = thin_border
                c += 1
                ws.cell(row_idx, c, held).border = thin_border
                c += 1
                pct_cell = ws.cell(row_idx, c, f'{pct:.2f}%' if held else '')
                pct_cell.border = thin_border
                if held and pct < att_min:
                    pct_cell.font = Font(bold=True, color='FFFFFF')
                    pct_cell.fill = pct_red_fill
                c += 1
            ws.cell(row_idx, c, r['total_attended']).border = thin_border
            c += 1
            ws.cell(row_idx, c, r['total_held']).border = thin_border
            c += 1
            tpct = round(r['total_attended'] / r['total_held'] * 100, 2) if r['total_held'] else 0
            tpct_cell = ws.cell(row_idx, c, f'{tpct:.2f}%' if r['total_held'] else '')
            tpct_cell.border = thin_border
            if r['total_held'] and tpct < att_min:
                tpct_cell.font = Font(bold=True, color='FFFFFF')
                tpct_cell.fill = pct_red_fill
            c += 1
            ws.cell(row_idx, c, r['mentor']).border = thin_border
        ws.column_dimensions['A'].width = 10
        ws.column_dimensions['B'].width = 8
        ws.column_dimensions['C'].width = 16
        ws.column_dimensions['D'].width = 28
        ws.freeze_panes = 'E9'

    wb = Workbook()
    if fmt == 'combined' and len(batches) > 1:
        all_subjects = set()
        all_rows = []
        for batch in batches:
            subs, rows = _build_subjectwise_from_student_analytics(batch)
            all_subjects.update(subs)
            all_rows.extend(rows)
        subjects_ordered = sorted(all_subjects)
        ws = wb.active
        ws.title = 'Combined'[:31]
        _write_subjectwise_sheet(ws, batches[0], subjects_ordered, all_rows, combined=True)
    else:
        first = True
        for batch in batches:
            if first:
                ws = wb.active
                first = False
            else:
                ws = wb.create_sheet(title=(batch.name[:31] if batch.name else 'Sheet'))
            subjects_ordered, rows = _build_subjectwise_from_student_analytics(batch)
            _write_subjectwise_sheet(ws, batch, subjects_ordered, rows)

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    resp = HttpResponse(bio.getvalue(), content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename="{fname_base}"'
    return resp


# ---------- Faculty: Attendance Entry ----------

@login_required
def faculty_attendance_entry(request):
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(
            request,
            'No department is available for your account (period may be closed or access turned off). Contact your HOD or super admin.',
        )
        return redirect('core:faculty_dashboard')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_attendance_entry')
    if blocked:
        return blocked
    tp = TermPhase.objects.filter(department=dept).first()
    portal_faculty_ids = list(faculty_ids_equivalent_for_portal(faculty))

    def dates_for_faculty():
        if not tp:
            return []
        holidays = get_all_holiday_dates(dept)
        entries = _effective_slots_for_faculty_on_date(faculty, dept, datetime.now().date())
        day_set = {e.day.lower() for e in entries if e.day}
        out = []
        for i in range(1, 5):
            start = getattr(tp, f't{i}_start', None)
            end = getattr(tp, f't{i}_end', None)
            if not start or not end:
                continue
            cur = start
            while cur <= end:
                if cur not in holidays and cur.strftime('%A').lower() in day_set:
                    out.append(cur)
                cur += timedelta(days=1)
        # Include dates where this faculty is substitute (LectureAdjustment.new_faculty), but not holidays
        adj_dates = LectureAdjustment.objects.filter(
            new_faculty_id__in=portal_faculty_ids
        ).values_list('date', flat=True).distinct()
        for d in adj_dates:
            if d in holidays:
                continue
            for i in range(1, 5):
                start = getattr(tp, f't{i}_start', None)
                end = getattr(tp, f't{i}_end', None)
                if start and end and start <= d <= end:
                    out.append(d)
                    break
        # Include dates where this faculty has extra lectures
        extra_dates = ExtraLecture.objects.filter(
            faculty_id__in=portal_faculty_ids
        ).values_list('date', flat=True).distinct()
        for d in extra_dates:
            if d in holidays:
                continue
            if tp:
                for i in range(1, 5):
                    start = getattr(tp, f't{i}_start', None)
                    end = getattr(tp, f't{i}_end', None)
                    if start and end and start <= d <= end:
                        out.append(d)
                        break
            else:
                out.append(d)
        for lm in LectureMerge.objects.filter(guest_batch__department=dept).select_related('host_batch'):
            hf, _ = get_faculty_subject_for_slot(lm.date, lm.host_batch, lm.host_time_slot)
            if not hf:
                continue
            if not set(portal_faculty_ids) & set(faculty_ids_equivalent_for_portal(hf)):
                continue
            d = lm.date
            if d in holidays:
                continue
            if tp:
                for i in range(1, 5):
                    start = getattr(tp, f't{i}_start', None)
                    end = getattr(tp, f't{i}_end', None)
                    if start and end and start <= d <= end:
                        out.append(d)
                        break
            else:
                out.append(d)
        return sorted(set(out))

    available_dates = dates_for_faculty()
    date_str = request.GET.get('date')
    selected_date = None
    if date_str:
        try:
            selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
            if selected_date not in available_dates:
                selected_date = available_dates[0] if available_dates else None
        except Exception:
            selected_date = available_dates[0] if available_dates else None
    else:
        # When no date in URL: auto-select today if available, else first available
        today = datetime.now().date()
        if available_dates and today in available_dates:
            selected_date = today
        else:
            selected_date = available_dates[0] if available_dates else None

    slots_by_batch = defaultdict(list)
    if selected_date:
        cancelled_set = get_cancelled_lectures_set(dept)
        weekday = selected_date.strftime('%A')
        # Exclude slots where this faculty was original but lecture was adjusted to another faculty
        excluded_by_adj = set(
            LectureAdjustment.objects.filter(
                date=selected_date, original_faculty_id__in=portal_faculty_ids
            ).values_list('batch_id', 'time_slot')
        )
        excluded_by_merge = {
            (bid, (ts or '').strip())
            for bid, ts in LectureMerge.objects.filter(
                date=selected_date, guest_original_faculty_id__in=portal_faculty_ids
            ).values_list('guest_batch_id', 'guest_time_slot')
        }
        faculty_slots = [s for s in _effective_slots_for_faculty_on_date(faculty, dept, selected_date) if s.day == weekday]
        for s in sorted(faculty_slots, key=lambda x: x.time_slot or ''):
            if (s.batch_id, s.time_slot) in excluded_by_adj:
                continue
            if (s.batch_id, (s.time_slot or '').strip()) in excluded_by_merge:
                continue
            if (selected_date, s.batch_id, s.time_slot) in cancelled_set:
                continue
            slots_by_batch[s.batch].append(s)
        # Add slots where this faculty is substitute (LectureAdjustment) for this date
        existing_pairs = {(b, (sl.time_slot or '').strip()) for b, slots in slots_by_batch.items() for sl in slots}
        for adj in LectureAdjustment.objects.filter(
            date=selected_date, new_faculty_id__in=portal_faculty_ids
        ).select_related('batch', 'new_subject', 'new_faculty'):
            adjp = (adj.batch, (adj.time_slot or '').strip())
            if adjp in existing_pairs:
                continue
            if (selected_date, adj.batch_id, adj.time_slot) in cancelled_set:
                continue
            existing_pairs.add(adjp)
            virtual = type('Slot', (), {
                'batch': adj.batch, 'time_slot': adj.time_slot,
                'subject': adj.new_subject, 'faculty': adj.new_faculty,
            })()
            slots_by_batch[adj.batch].append(virtual)
        # Add slots where this faculty has extra lectures (multi-batch grouped on one card)
        _append_extra_lecture_virtual_slots_for_faculty(
            dept, selected_date, portal_faculty_ids, cancelled_set, existing_pairs, slots_by_batch
        )
        for lm in LectureMerge.objects.filter(
            date=selected_date, guest_batch__department=dept
        ).select_related('guest_batch', 'guest_original_subject', 'host_batch'):
            hf, _ = get_faculty_subject_for_slot(selected_date, lm.host_batch, lm.host_time_slot)
            if not hf:
                continue
            if not set(portal_faculty_ids) & set(faculty_ids_equivalent_for_portal(hf)):
                continue
            gts = (lm.guest_time_slot or '').strip()
            if (selected_date, lm.guest_batch_id, gts) in cancelled_set:
                continue
            gpair = (lm.guest_batch, gts)
            if gpair in existing_pairs:
                continue
            existing_pairs.add(gpair)
            virtual = type('Slot', (), {
                'batch': lm.guest_batch, 'time_slot': gts,
                'subject': lm.guest_original_subject, 'faculty': hf,
            })()
            slots_by_batch[lm.guest_batch].append(virtual)
        # Keep slots ordered by time_slot per batch
        for b in slots_by_batch:
            slots_by_batch[b].sort(key=lambda s: s.time_slot or '')
        for batch, slots in slots_by_batch.items():
            for slot in slots:
                slot.is_extra_lecture = _is_extra_lecture_slot(
                    dept, selected_date, batch, (slot.time_slot or '').strip()
                )

    attendance_prefill = defaultdict(lambda: defaultdict(list))
    attendance_reasons = defaultdict(lambda: defaultdict(dict))  # batch_id -> lecture_slot -> {roll_no: reason}
    attendance_updated_at = {}  # (batch_id, lecture_slot) -> updated_at
    if selected_date:
        for a in FacultyAttendance.objects.filter(
            faculty_id__in=portal_faculty_ids, date=selected_date
        ):
            attendance_prefill[a.batch.id][a.lecture_slot] = [x.strip() for x in (a.absent_roll_numbers or '').split(',') if x.strip()]
            attendance_updated_at[(a.batch.id, a.lecture_slot)] = a.updated_at
            try:
                reasons = json.loads(a.absent_reasons or '{}')
                attendance_reasons[a.batch.id][a.lecture_slot] = {k: v for k, v in reasons.items() if v}
            except Exception:
                pass

    batch_students_sorted = _hydrate_attendance_slots_students(
        dept,
        selected_date,
        slots_by_batch,
        attendance_prefill,
        attendance_reasons,
        attendance_updated_at,
        admin_flat_reasons=False,
    )

    attendance_locked = selected_date and _is_attendance_locked_for_date(selected_date, dept)
    lock_time_warning = None
    if selected_date and not attendance_locked:
        try:
            lock = AttendanceLockSetting.objects.filter(department=dept).first()
            if lock and lock.enabled:
                lock_time_warning = f'{lock.lock_hour:02d}:{lock.lock_minute:02d} IST'
        except OperationalError:
            pass
    attendance_summary_rows = []
    if selected_date:
        for batch, slots in slots_by_batch.items():
            for slot in slots:
                attendance_summary_rows.append(
                    {
                        'batch_name': (getattr(slot, 'extra_batches_summary', '') or getattr(batch, 'name', '')),
                        'time_slot': (getattr(slot, 'time_slot', '') or '').strip(),
                        'subject_name': getattr(slot, 'display_subject_name', None) or (slot.subject.name if getattr(slot, 'subject', None) else 'N/A'),
                        'present': getattr(slot, 'present_count', None),
                        'total': getattr(slot, 'total_students', None),
                        'absent': getattr(slot, 'absent_count', None),
                        'is_extra': bool(getattr(slot, 'is_extra_lecture', False)),
                    }
                )
        attendance_summary_rows.sort(key=lambda r: (r.get('batch_name') or '', r.get('time_slot') or ''))
    ctx = {
        'faculty': faculty,
        'available_dates': available_dates,
        'selected_date': selected_date,
        'slots_by_batch': dict(slots_by_batch),
        'batch_students_sorted': batch_students_sorted,
        'attendance_locked': attendance_locked,
        'lock_time_warning': lock_time_warning,
        'attendance_summary_rows': attendance_summary_rows,
    }
    return render(request, 'core/faculty/attendance_entry.html', ctx)


@login_required
def faculty_attendance_save(request):
    if not request.method == 'POST' or not user_can_faculty(request):
        return redirect('core:faculty_attendance_entry')
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    date_str = request.POST.get('date')
    if not date_str:
        messages.error(request, 'Missing data.')
        return redirect('core:faculty_attendance_entry')
    try:
        selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
    except Exception:
        messages.error(request, 'Invalid date.')
        return redirect('core:faculty_attendance_entry')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No active department context.')
        return redirect('core:faculty_dashboard')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_attendance_save')
    if blocked:
        return blocked
    if _is_attendance_locked_for_date(selected_date, dept):
        messages.error(request, 'Attendance is locked for this date. Contact admin to update via Manual Attendance.')
        url = reverse('core:faculty_attendance_entry') + f'?date={date_str}'
        return redirect(url)
    batch_id = request.POST.get('batch_id')
    lecture_slot = request.POST.get('lecture_slot', '').strip()
    absent_list = request.POST.getlist('absent_roll_numbers')
    if not batch_id:
        messages.error(request, 'Missing data.')
        return redirect('core:faculty_attendance_entry')
    batch = Batch.objects.filter(pk=batch_id, department=dept).first()
    if not batch:
        messages.error(request, 'Invalid batch.')
        return redirect('core:faculty_attendance_entry')

    def _norm_reason(val):
        reason = (val or 'general').strip() or 'general'
        if reason not in ('general', 'washroom', 'playing game', 'others'):
            reason = 'general'
        return reason

    multi_ids_raw = (request.POST.get('extra_linked_batch_ids') or '').strip()
    is_multi = request.POST.get('is_multi_batch_extra_save') == '1' and bool(multi_ids_raw)
    if is_multi:
        parsed = sorted({int(p) for p in multi_ids_raw.split(',') if p.strip().isdigit()})
        exp = _linked_extra_group_batch_ids(dept, selected_date, batch, lecture_slot)
        if not exp or exp != parsed:
            messages.error(request, 'Invalid multi-batch extra save. Reload the page and try again.')
            return redirect(reverse('core:faculty_attendance_entry') + f'?date={date_str}')
        by_batch_rolls = defaultdict(list)
        by_batch_reasons = defaultdict(dict)
        for tok in absent_list:
            tok = str(tok).strip()
            if not tok:
                continue
            if not tok.startswith('sid:'):
                messages.error(request, 'Invalid form data for combined extra lecture. Reload and try again.')
                return redirect(reverse('core:faculty_attendance_entry') + f'?date={date_str}')
            try:
                pk = int(tok[4:])
            except ValueError:
                continue
            st = Student.objects.filter(pk=pk, batch__department=dept).first()
            if not st or st.batch_id not in parsed:
                continue
            roll = str(st.roll_no).strip()
            by_batch_rolls[st.batch_id].append(roll)
            rk = f'absent_reason_sid_{pk}'
            by_batch_reasons[st.batch_id][roll] = _norm_reason(request.POST.get(rk, 'general'))
        try:
            def _save_block():
                with transaction.atomic():
                    for bid in parsed:
                        bobj = Batch.objects.filter(pk=bid, department=dept).first()
                        if not bobj:
                            continue
                        rolls = sorted(set(by_batch_rolls.get(bid, [])))
                        absent_roll_numbers = ','.join(rolls)
                        ar = dict(by_batch_reasons.get(bid, {}))
                        _persist_faculty_attendance_one(
                            faculty, selected_date, bobj, lecture_slot, absent_roll_numbers, ar
                        )
                    sync_faculty_combine_cache_for_attendance(
                        dept, faculty, selected_date, Batch.objects.get(pk=min(parsed)), lecture_slot
                    )

            _retry_on_sqlite_lock(_save_block, attempts=4, base_sleep_s=0.2)
        except OperationalError:
            messages.error(
                request,
                'Database is busy right now. Please try Save again in a few seconds.',
            )
            return redirect(reverse('core:faculty_attendance_entry') + f'?date={date_str}')
    else:
        absent_roll_numbers = ','.join(x.strip() for x in absent_list if x.strip())
        absent_reasons = {}
        for r in absent_list:
            r = str(r).strip()
            if not r:
                continue
            absent_reasons[r] = _norm_reason(request.POST.get(f'absent_reason_{r}', 'general'))
        try:
            def _save_block():
                with transaction.atomic():
                    _persist_faculty_attendance_one(
                        faculty, selected_date, batch, lecture_slot, absent_roll_numbers, absent_reasons
                    )
                    sync_faculty_combine_cache_for_attendance(
                        dept, faculty, selected_date, batch, lecture_slot
                    )

            _retry_on_sqlite_lock(_save_block, attempts=4, base_sleep_s=0.2)
        except OperationalError:
            messages.error(
                request,
                'Database is busy right now. Please try Save again in a few seconds.',
            )
            return redirect(reverse('core:faculty_attendance_entry') + f'?date={date_str}')
    messages.success(request, 'Attendance saved.')
    url = reverse('core:faculty_attendance_entry') + f'?date={date_str}'
    return redirect(url)


def _doubt_date_phase_week(dept, d):
    """Return (phase_str, week_index_within_phase) or (None, None) if date outside term weeks."""
    if not dept or not d:
        return None, None
    for phase in ('T1', 'T2', 'T3', 'T4'):
        weeks = _compile_phase_weeks_date_objects(dept, phase)
        for wi, week_dates in enumerate(weeks):
            if d in week_dates:
                return phase, wi
    return None, None


def _doubt_global_week_for_date(dept, d):
    return _build_date_to_week_map(dept).get(d)


def _faculty_doubt_effective_breakdown(dept, faculty):
    """Phase × week summary for accepted DS (effective h, session count, lecture date span)."""
    accepted = list(
        FacultyDoubtRequest.objects.filter(
            faculty=faculty,
            department=dept,
            status=FacultyDoubtRequest.STATUS_ACCEPTED,
        )
    )
    hours_by_pw = defaultdict(float)
    counts_by_pw = defaultdict(int)
    for dr in accepted:
        phase, wi = _doubt_date_phase_week(dept, dr.date)
        if phase is None or wi is None:
            continue
        key = (phase, wi)
        hours_by_pw[key] += dr.nominal_ds_hours()
        counts_by_pw[key] += 1

    breakdown = []
    scheduled_total = 0.0
    for phase in ('T1', 'T2', 'T3', 'T4'):
        weeks = _compile_phase_weeks_date_objects(dept, phase)
        if not weeks:
            continue
        week_rows = []
        phase_total = 0.0
        for wi, week_dates in enumerate(weeks):
            if not week_dates:
                continue
            dmin, dmax = min(week_dates), max(week_dates)
            key = (phase, wi)
            eff = hours_by_pw.get(key, 0.0)
            scount = counts_by_pw.get(key, 0)
            week_rows.append({
                'week_num': wi + 1,
                'date_min': dmin,
                'date_max': dmax,
                'lecture_days': len(week_dates),
                'session_count': scount,
                'effective_hours': round(eff, 2),
            })
            phase_total += eff
        breakdown.append({
            'phase': phase,
            'weeks': week_rows,
            'phase_total': round(phase_total, 2),
        })
        scheduled_total += phase_total

    outside_h = 0.0
    outside_n = 0
    for dr in accepted:
        phase, wi = _doubt_date_phase_week(dept, dr.date)
        if phase is None:
            outside_h += dr.nominal_ds_hours()
            outside_n += 1

    return {
        'phases': breakdown,
        'scheduled_total': round(scheduled_total, 2),
        'outside_phase_hours': round(outside_h, 2),
        'outside_session_count': outside_n,
    }


def _time_slot_duration_hours(ts):
    """Clock hours from timetable string 'HH:MM-HH:MM'; default 1.0 if unparseable."""
    ts = (ts or '').strip().replace('–', '-').replace('—', '-')
    if not ts:
        return 1.0
    m = re.match(r'^(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})$', ts.replace(' ', ''))
    if m:
        h1, mi1, h2, mi2 = map(int, m.groups())
        t1 = h1 * 60 + mi1
        t2 = h2 * 60 + mi2
        delta = t2 - t1
        if delta <= 0:
            delta += 24 * 60
        return delta / 60.0
    return 1.0


def _faculty_teaching_on_date(dept, faculty, d):
    """Scheduled teaching (incl. adjustments & extra) for this faculty on date; returns (hours, row dicts)."""
    total = 0.0
    rows = []
    fac_ids = faculty_ids_equivalent_for_portal(faculty)
    for batch in Batch.objects.filter(department=dept).order_by('name'):
        for slot_obj in _dr_slots_for_batch_on_date(dept, batch, d):
            ts = (slot_obj.time_slot or '').strip()
            if not ts:
                continue
            if LectureMerge.objects.filter(date=d, guest_batch=batch, guest_time_slot=ts).exists():
                continue
            fac, subj = get_faculty_subject_for_slot(d, batch, ts)
            if not fac or fac.id not in fac_ids:
                continue
            h = _time_slot_duration_hours(ts)
            total += h
            rows.append({
                'batch': batch.name,
                'time_slot': ts,
                'subject': (subj.name if subj else '—'),
                'hours': round(h, 2),
            })
    return round(total, 4), rows


def _user_can_faculty_load_report(request):
    """Who may open DR weekly load report + Summary / Detailed Excel downloads."""
    from core.semester_scope import can_access_dr_weekly_load_report

    if not request.user.is_authenticated:
        return False
    if request.user.is_superuser or request.user.is_staff:
        return True
    if not user_can_admin(request):
        return False
    return can_access_dr_weekly_load_report(request)


def _dr_faculties_for_department(dept):
    if not dept:
        return []
    slot_faculty_pks = ScheduleSlot.objects.filter(department=dept).values_list('faculty_id', flat=True)
    return list(
        Faculty.objects.filter(Q(department=dept) | Q(pk__in=slot_faculty_pks))
        .distinct()
        .order_by('full_name')
    )


def _dr_all_faculties_union(departments: list):
    seen: set[int] = set()
    out: list[Faculty] = []
    for d in sorted((x for x in departments if x), key=lambda x: x.name):
        for f in _dr_faculties_for_department(d):
            if f.id in seen:
                continue
            seen.add(f.id)
            out.append(f)
    return out


def _dr_resolve_report_department(faculty: Faculty, scope_departments: list) -> Department | None:
    """Pick department context for combine report when multiple departments are in scope."""
    ids = {d.pk for d in scope_departments if d}
    if faculty.department_id and faculty.department_id in ids:
        for d in scope_departments:
            if d and d.pk == faculty.department_id:
                return d
    for d in sorted((x for x in scope_departments if x), key=lambda x: x.name):
        if ScheduleSlot.objects.filter(department=d, faculty_id=faculty.pk).exists():
            return d
    for d in scope_departments:
        if d:
            return d
    return faculty.department


def _dr_faculty_short_merge_key(faculty: Faculty | None) -> str:
    if not faculty:
        return ''
    sn = (faculty.short_name or '').strip().upper()
    if sn:
        return sn
    return f'#{faculty.pk}'


def _dr_faculty_pks_merged_in_scope(faculty: Faculty, scope_department_ids: set[int]) -> list[int]:
    """Portal-equivalent IDs plus same short_name in any scoped department (cross-dept teaching)."""
    from core.models import Faculty

    base = set(faculty_ids_equivalent_for_portal(faculty))
    sn = (faculty.short_name or '').strip()
    if sn and scope_department_ids:
        base |= set(
            Faculty.objects.filter(
                department_id__in=scope_department_ids,
                short_name__iexact=sn,
            ).values_list('pk', flat=True)
        )
    if not base:
        base = {faculty.pk}
    return sorted(base)


def _dr_dedupe_faculties_by_short_name(faculties: list[Faculty]) -> list[Faculty]:
    """One picker row per short name; keeps first by (short, name, pk)."""
    by_key: dict[str, Faculty] = {}
    for f in sorted(faculties, key=lambda x: ((x.short_name or '').upper(), x.full_name or '', x.pk)):
        k = _dr_faculty_short_merge_key(f)
        if k not in by_key:
            by_key[k] = f
    return sorted(by_key.values(), key=lambda x: (x.full_name or '', x.short_name or '', x.pk))


def _dr_teaching_load_scope(request):
    """
    Who may pick institute semester / department on DR weekly load:
    - HOD / departmental admin: fixed role department.
    - Full institute super admin: all semesters + all departments in scope.
    - Semester super admin: managed semester only; departments in that semester (+ optional all).
    """
    from core.semester_scope import (
        departments_for_institute_semester,
        get_active_institute_semester,
        get_managed_institute_semester,
        is_full_institute_super_admin,
    )

    getp = request.GET
    try:
        rp = request.user.role_profile
        role_dept_id = rp.department_id if rp.role in ('admin', 'hod') else None
    except Exception:
        role_dept_id = None

    if role_dept_id:
        dept = (
            Department.objects.filter(pk=role_dept_id).select_related('institute_semester').first()
        )
        if not dept:
            return {
                'kind': 'department_fixed',
                'departments': [],
                'semester_choices': [],
                'managed_semester': None,
                'selected_semester_id': '',
                'selected_department_id': '',
                'effective_department': None,
                'all_departments': False,
                'show_semester_dropdown': False,
                'show_department_dropdown': False,
                'show_all_semesters_option': False,
                'show_all_departments_option': False,
            }
        return {
            'kind': 'department_fixed',
            'departments': [dept],
            'semester_choices': [],
            'managed_semester': getattr(dept, 'institute_semester', None),
            'selected_semester_id': str(dept.institute_semester_id or ''),
            'selected_department_id': str(dept.pk),
            'effective_department': dept,
            'all_departments': False,
            'show_semester_dropdown': False,
            'show_department_dropdown': False,
            'show_all_semesters_option': False,
            'show_all_departments_option': False,
        }

    managed = get_managed_institute_semester(request)
    full_super = is_full_institute_super_admin(request)
    semester_options: list[InstituteSemester] = []

    if full_super:
        semester_options = list(InstituteSemester.objects.order_by('-sort_order', '-pk'))
        sem_raw = (getp.get('institute_semester_id') or '').strip()
        if sem_raw == 'all':
            departments = list(
                Department.objects.select_related('institute_semester').order_by(
                    '-institute_semester__sort_order', 'institute_semester_id', 'name'
                )
            )
            selected_semester_id = 'all'
        else:
            sel_sem = None
            if sem_raw.isdigit():
                sel_sem = InstituteSemester.objects.filter(pk=int(sem_raw)).first()
            if not sel_sem:
                sel_sem = get_active_institute_semester(request)
            selected_semester_id = str(sel_sem.pk) if sel_sem else ''
            departments = list(departments_for_institute_semester(sel_sem)) if sel_sem else []
    elif managed:
        semester_options = [managed]
        selected_semester_id = str(managed.pk)
        departments = list(departments_for_institute_semester(managed))
    else:
        sel_sem = get_active_institute_semester(request)
        semester_options = list(InstituteSemester.objects.order_by('-sort_order', '-pk'))
        selected_semester_id = str(sel_sem.pk) if sel_sem else ''
        departments = list(departments_for_institute_semester(sel_sem)) if sel_sem else []

    dept_ids_scope = {d.pk for d in departments}
    dept_raw = (getp.get('department_id') or '').strip()
    all_depts = dept_raw == 'all' and (full_super or managed is not None) and len(departments) > 0

    effective = None
    selected_department_id = ''
    if all_depts:
        effective = sorted(departments, key=lambda x: x.name)[0]
        selected_department_id = 'all'
    elif dept_raw.isdigit():
        did = int(dept_raw)
        if did in dept_ids_scope:
            effective = next((d for d in departments if d.pk == did), None)
            selected_department_id = str(did)
    if not effective and departments:
        sid_sess = request.session.get('admin_department_id')
        effective = next((d for d in departments if str(d.pk) == str(sid_sess)), None)
    if not effective and departments:
        effective = departments[0]
    if effective and selected_department_id != 'all':
        selected_department_id = str(effective.pk)

    return {
        'kind': 'selectable',
        'departments': departments,
        'semester_choices': semester_options,
        'managed_semester': managed,
        'selected_semester_id': selected_semester_id,
        'selected_department_id': selected_department_id,
        'effective_department': effective,
        'all_departments': all_depts,
        'show_semester_dropdown': full_super,
        'show_department_dropdown': len(departments) > 1 or all_depts,
        'show_all_semesters_option': full_super,
        'show_all_departments_option': bool(full_super or managed) and len(departments) > 1,
    }


def _dr_lecture_count_for_faculty_on_date(dept, faculty, d):
    """Number of real (non-blank) Daily Report lecture rows for this faculty on date."""
    rows = _dr_collect_rows_for_date(dept, d)
    fac_ids = faculty_ids_equivalent_for_portal(faculty)
    return sum(1 for r in rows if r['faculty'].id in fac_ids and not r.get('is_blank'))


def _dates_cumulative_upto_phase_week(dept, end_phase, end_week_1based):
    """All lecture-calendar dates from T1 week 1 through end of given phase/week (inclusive)."""
    week_map = _dr_phase_weeks_map_with_after_phases(dept)
    phases = list(week_map.keys())
    if not phases:
        return []
    if end_phase not in phases:
        end_phase = phases[0]
    try:
        end_week_1based = int(end_week_1based)
    except (TypeError, ValueError):
        end_week_1based = 1
    end_week_1based = max(1, end_week_1based)
    end_idx = phases.index(end_phase)
    out = []
    for pi, phase in enumerate(phases):
        if pi > end_idx:
            break
        weeks = week_map.get(phase, [])
        if not weeks:
            continue
        if pi < end_idx:
            iter_weeks = range(len(weeks))
        else:
            iter_weeks = range(min(end_week_1based, len(weeks)))
        for wi in iter_weeks:
            out.extend(weeks[wi])
    return sorted(set(out))


def _build_faculty_combine_dr_cache_instance(dept, att, cancelled):
    """Unsaved FacultyCombineDrCache for this attendance row, or None if the slot should be skipped."""
    slot = (att.lecture_slot or '').strip()
    if not slot:
        return None
    if (att.date, att.batch_id, slot) in cancelled:
        return None
    rf, rs = get_faculty_subject_for_slot(att.date, att.batch, slot)
    fac_ids = faculty_ids_equivalent_for_portal(att.faculty)
    if not rf or not rs or rf.id not in fac_ids:
        return None
    g = _linked_extra_group_batch_ids(dept, att.date, att.batch, slot)
    if g and att.batch_id != min(g):
        return None
    if g:
        tot = 0
        present = 0
        for bid in g:
            att_row_b = (
                FacultyAttendance.objects.filter(
                    date=att.date, batch_id=bid, lecture_slot=slot, faculty_id__in=fac_ids
                ).first()
                or FacultyAttendance.objects.filter(date=att.date, batch_id=bid, lecture_slot=slot).first()
            )
            if not att_row_b:
                return None
            tb = Student.objects.filter(batch_id=bid).count()
            an = len([x for x in (att_row_b.absent_roll_numbers or '').split(',') if x.strip()])
            tot += tb
            present += tb - an
        is_extra = True
        lec_type = DrEffectiveLoadRule.LECTURE_ETL
        inst_sem = att.batch.department.institute_semester
        if LectureMerge.objects.filter(date=att.date, guest_batch=att.batch, guest_time_slot=slot).exists():
            eff = _dr_effective_load_merged(True, present)
        else:
            eff, _ = _dr_effective_load_and_lecture_type_display(
                inst_sem, lec_type, tot, True, is_extra, present
            )
        now = timezone.now()
        return FacultyCombineDrCache(
            faculty_id=att.faculty_id,
            date=att.date,
            batch_id=min(g),
            lecture_slot=slot,
            department_id=dept.pk,
            subject_id=rs.pk,
            effective_load=eff,
            updated_at=now,
        )
    att_row = (
        FacultyAttendance.objects.filter(
            date=att.date, batch=att.batch, lecture_slot=slot, faculty_id__in=fac_ids
        ).first()
        or FacultyAttendance.objects.filter(
            date=att.date, batch=att.batch, lecture_slot=slot
        ).first()
    )
    if not att_row:
        return None
    tot = Student.objects.filter(batch_id=att.batch_id).count()
    absent_n = len([x for x in (att_row.absent_roll_numbers or '').split(',') if x.strip()])
    present = tot - absent_n
    is_extra = _is_extra_lecture_slot(dept, att.date, att.batch, slot)
    lec_type = _dr_lecture_type_for_slot(dept, att.date, att.batch, slot, is_extra=is_extra)
    inst_sem = att.batch.department.institute_semester
    if LectureMerge.objects.filter(date=att.date, guest_batch=att.batch, guest_time_slot=slot).exists():
        eff = _dr_effective_load_merged(True, present)
    else:
        eff, _ = _dr_effective_load_and_lecture_type_display(
            inst_sem, lec_type, tot, True, is_extra, present
        )
    now = timezone.now()
    return FacultyCombineDrCache(
        faculty_id=att.faculty_id,
        date=att.date,
        batch_id=att.batch_id,
        lecture_slot=slot,
        department_id=dept.pk,
        subject_id=rs.pk,
        effective_load=eff,
        updated_at=now,
    )


def sync_faculty_combine_cache_for_attendance(dept, faculty, day, batch, lecture_slot):
    """Align FacultyCombineDrCache with saved attendance (DR weekly combine rules)."""
    slot = (lecture_slot or '').strip()
    g = _linked_extra_group_batch_ids(dept, day, batch, slot)
    if g:
        FacultyCombineDrCache.objects.filter(
            faculty=faculty, date=day, batch_id__in=g, lecture_slot=slot
        ).delete()
    else:
        FacultyCombineDrCache.objects.filter(
            faculty=faculty, date=day, batch=batch, lecture_slot=slot,
        ).delete()
    cancelled = get_cancelled_lectures_set(dept)
    if g:
        if any((day, bid, slot) in cancelled for bid in g):
            return
    elif (day, batch.id, slot) in cancelled:
        return
    canon_batch = Batch.objects.filter(pk=min(g), department=dept).first() if g else batch
    if not canon_batch:
        return
    rf, rs = get_faculty_subject_for_slot(day, canon_batch, slot)
    fac_ids = faculty_ids_equivalent_for_portal(faculty)
    if not rf or not rs or rf.id not in fac_ids:
        return
    att = (
        FacultyAttendance.objects.filter(
            date=day, batch=canon_batch, lecture_slot=slot, faculty_id__in=fac_ids
        ).first()
        or FacultyAttendance.objects.filter(date=day, batch=canon_batch, lecture_slot=slot).first()
    )
    if not att:
        return
    inst = _build_faculty_combine_dr_cache_instance(dept, att, cancelled)
    if not inst:
        return
    FacultyCombineDrCache.objects.bulk_create([inst])


def rebuild_faculty_combine_cache_dept(dept):
    """Rebuild cache from all attendance rows. Run after deploy or if timetable changes.

    Uses bulk insert instead of per-row update_or_create to avoid SQLite \"database is locked\"
    when many rows exist (e.g. after DR effective-load rule changes).
    """
    with transaction.atomic():
        FacultyCombineDrCache.objects.filter(department=dept).delete()
        cancelled = get_cancelled_lectures_set(dept)
        by_key = {}
        qs = (
            FacultyAttendance.objects.filter(batch__department=dept)
            .select_related('faculty', 'batch', 'batch__department')
            .order_by('pk')
        )
        for att in qs.iterator(chunk_size=500):
            inst = _build_faculty_combine_dr_cache_instance(dept, att, cancelled)
            if inst:
                key = (inst.faculty_id, inst.date, inst.batch_id, inst.lecture_slot)
                by_key[key] = inst
        if by_key:
            FacultyCombineDrCache.objects.bulk_create(list(by_key.values()), batch_size=500)


def _invalidate_dr_combine_cache_for_institute_semester(sem):
    """Fast clear of weekly combine cache after DR rule changes (avoid slow rebuild on save)."""
    if not sem:
        return
    FacultyCombineDrCache.objects.filter(department__institute_semester=sem).delete()


def _ensure_combine_dr_cache_populated(dept):
    """Backfill FacultyCombineDrCache when the department has no cache rows yet.

    We only rebuild when ``cache_count == 0`` and there is attendance data. Comparing
    raw attendance row count to cache row count is misleading (many attendance rows
    never produce a cache row by design), and used to trigger a **full-department**
    rebuild on almost every DR weekly load page hit — very slow.

    To refresh a partially stale cache, run: ``python manage.py rebuild_combine_dr_cache``
    (or trigger a full rebuild from admin if you add a button later).
    """
    att_qs = FacultyAttendance.objects.filter(batch__department=dept)
    if not att_qs.exists():
        return
    cache_count = FacultyCombineDrCache.objects.filter(department=dept).count()
    if cache_count == 0:
        rebuild_faculty_combine_cache_dept(dept)


def _faculty_upto_week_choices(dept):
    choices = []
    week_map = _dr_phase_weeks_map_with_after_phases(dept)
    for phase in week_map.keys():
        weeks = week_map.get(phase, [])
        for wi, week_dates in enumerate(weeks):
            if not week_dates:
                continue
            d0, d1 = min(week_dates), max(week_dates)
            choices.append({
                'phase': phase,
                'week_num': wi + 1,
                'value': f'{phase}|{wi + 1}',
                'label': f'{_dr_phase_label(phase)} — Week {wi + 1}: {d0.strftime("%d %b")} – {d1.strftime("%d %b %Y")}',
            })
    return choices


def _build_faculty_dr_weekly_combine_upto(
    dept,
    faculty,
    end_phase,
    end_week_1based,
    *,
    cache_department_ids=None,
    faculty_pks_for_cache=None,
    ensure_cache=True,
    term_dates_by_dept=None,
):
    """Week rows from FacultyCombineDrCache; optional multi-department scope + merged faculty PKs."""
    dr_week_map = _dr_phase_weeks_map_with_after_phases(dept)
    cum_dates_set = set(_dates_cumulative_upto_phase_week(dept, end_phase, end_week_1based))
    phases = tuple(dr_week_map.keys())
    end_idx = phases.index(end_phase) if end_phase in phases else 0
    try:
        end_week_1based = max(1, int(end_week_1based))
    except (TypeError, ValueError):
        end_week_1based = 1

    week_specs = []
    for pi, phase in enumerate(phases):
        if pi > end_idx:
            break
        weeks = dr_week_map.get(phase, [])
        if not weeks:
            continue
        if pi < end_idx:
            wi_range = range(len(weeks))
        else:
            wi_range = range(min(end_week_1based, len(weeks)))
        for wi in wi_range:
            week_specs.append((phase, wi, weeks[wi]))
        if pi == end_idx:
            break

    date_to_week = {}
    selected_week_iso_to_key = {}
    for phase, wi, week_dates in week_specs:
        for d0 in week_dates:
            date_to_week[d0] = (phase, wi)
            kiso = d0.isocalendar()
            selected_week_iso_to_key[(kiso.year, kiso.week)] = (phase, wi)

    all_phase_week_iso_keys = set()
    for _phase0, _weeks0 in dr_week_map.items():
        for _wd in _weeks0:
            for _d0 in _wd:
                _iso0 = _d0.isocalendar()
                all_phase_week_iso_keys.add((_iso0.year, _iso0.week))

    dept_ids_filter = list(cache_department_ids) if cache_department_ids is not None else [dept.pk]
    multi_dept = len(dept_ids_filter) > 1
    dept_obj_map = Department.objects.in_bulk(dept_ids_filter)
    if ensure_cache:
        for d_obj in dept_obj_map.values():
            if d_obj:
                _ensure_combine_dr_cache_populated(d_obj)
    if term_dates_by_dept is None:
        term_dates_by_dept = {}
        for did in dept_ids_filter:
            d_obj = dept_obj_map.get(did)
            if d_obj:
                term_dates_by_dept[did] = _dr_term_phase_dates_set(d_obj)

    if faculty_pks_for_cache is not None:
        fac_ids = list(faculty_pks_for_cache)
    else:
        fac_ids = list(faculty_ids_equivalent_for_portal(faculty))
    if not fac_ids:
        fac_ids = [faculty.pk]

    cache_qs = (
        FacultyCombineDrCache.objects.filter(
            faculty_id__in=fac_ids,
            batch__department_id__in=dept_ids_filter,
            date__in=cum_dates_set,
        )
        .select_related('batch', 'batch__department', 'subject')
        .order_by('pk')
    )
    slot_rows = {}
    for row in cache_qs:
        key = (row.date, row.batch_id, row.lecture_slot)
        if key in slot_rows:
            continue
        slot_rows[key] = row

    active_department_names = set()
    for row in slot_rows.values():
        if row.batch and row.batch.department:
            active_department_names.add(row.batch.department.name)

    range_min = min(cum_dates_set) if cum_dates_set else None
    range_max = max(cum_dates_set) if cum_dates_set else None
    doubt_rows_qs = FacultyDoubtRequest.objects.filter(
        department_id__in=dept_ids_filter,
        status=FacultyDoubtRequest.STATUS_ACCEPTED,
        faculty_id__in=fac_ids,
    )
    project_rows_qs = FacultyProjectRequest.objects.filter(
        department_id__in=dept_ids_filter,
        status=FacultyProjectRequest.STATUS_ACCEPTED,
        faculty_id__in=fac_ids,
    )
    if range_min and range_max:
        d_lo = range_min - timedelta(days=6)
        d_hi = range_max + timedelta(days=6)
        doubt_rows_qs = doubt_rows_qs.filter(date__gte=d_lo, date__lte=d_hi)
        project_rows_qs = project_rows_qs.filter(date__gte=d_lo, date__lte=d_hi)

    # One DB round-trip each; reuse for "inside week" and "outside phase" totals (old code scanned doubts/projects twice).
    doubt_list = list(doubt_rows_qs.select_related('department'))
    project_list = list(project_rows_qs.select_related('department'))

    doubt_hours_by_date = defaultdict(float)
    doubt_hours_by_week = defaultdict(float)
    for dr in doubt_list:
        iso = dr.date.isocalendar()
        iso_key = (iso.year, iso.week)
        wk_key = selected_week_iso_to_key.get(iso_key)
        if wk_key is not None:
            h = float(dr.nominal_ds_hours())
            doubt_hours_by_date[dr.date] += h
            doubt_hours_by_week[wk_key] += h
        if dr.department:
            active_department_names.add(dr.department.name)
    project_hours_by_date = defaultdict(float)
    project_hours_by_week = defaultdict(float)
    for pr in project_list:
        iso = pr.date.isocalendar()
        iso_key = (iso.year, iso.week)
        wk_key = selected_week_iso_to_key.get(iso_key)
        if wk_key is not None:
            h = float(pr.nominal_project_hours())
            project_hours_by_date[pr.date] += h
            project_hours_by_week[wk_key] += h
        if pr.department:
            active_department_names.add(pr.department.name)

    # "Outside phase" hours: same in-memory rows as above (no second full-table query).
    # When a date range is applied, only doubts/projects in that window are considered (sufficient for DR report dates).
    outside_doubt = 0.0
    for dr in doubt_list:
        iso = dr.date.isocalendar()
        if (iso.year, iso.week) in all_phase_week_iso_keys:
            continue
        outside_doubt += float(dr.nominal_ds_hours())
        if dr.department:
            active_department_names.add(dr.department.name)
    outside_project = 0.0
    for pr in project_list:
        iso = pr.date.isocalendar()
        if (iso.year, iso.week) in all_phase_week_iso_keys:
            continue
        outside_project += float(pr.nominal_project_hours())
        if pr.department:
            active_department_names.add(pr.department.name)

    week_trip_counts = defaultdict(lambda: defaultdict(int))
    week_trip_eff = defaultdict(lambda: defaultdict(float))
    week_eff_sum = defaultdict(float)
    date_batch_counts = defaultdict(Counter)
    date_totals = defaultdict(int)

    for row in slot_rows.values():
        did = getattr(getattr(row, 'batch', None), 'department_id', None)
        if did and row.date not in term_dates_by_dept.get(did, set()):
            continue
        wk = date_to_week.get(row.date)
        if wk is None:
            continue
        trip = (row.batch_id, row.subject_id)
        week_trip_counts[wk][trip] += 1
        eff = float(row.effective_load)
        week_trip_eff[wk][trip] += eff
        week_eff_sum[wk] += eff
        bname = row.batch.name if row.batch else ''
        if multi_dept and getattr(row.batch, 'department', None):
            bname = f'{row.batch.department.name}/{bname}'
        date_batch_counts[row.date][bname] += 1
        date_totals[row.date] += 1

    all_batch_ids = set()
    all_subj_ids = set()
    for counts in week_trip_counts.values():
        for bid, sid in counts.keys():
            all_batch_ids.add(bid)
            all_subj_ids.add(sid)
    global_batch_map = {
        b.id: b
        for b in Batch.objects.filter(pk__in=all_batch_ids).select_related('department')
    }
    global_subj_map = {s.id: s for s in Subject.objects.filter(pk__in=all_subj_ids)}

    week_rows = []
    sr = 0
    cum_lec = 0
    cum_eff_raw = 0.0
    cum_lecture_eff_raw = 0.0  # teaching-only DS (matches slice inside cumulative_effective)
    for phase, wi, week_dates in week_specs:
        wk = (phase, wi)
        counts = week_trip_counts[wk]
        n_lec = sum(counts.values())
        lec_eff = week_eff_sum[wk]
        ds_week = round(float(doubt_hours_by_week.get(wk, 0.0)), 2)
        ps_week = round(float(project_hours_by_week.get(wk, 0.0)), 2)
        eff_raw = lec_eff + ds_week + ps_week
        cum_lec += n_lec
        cum_eff_raw += eff_raw
        cum_lecture_eff_raw += lec_eff
        sr += 1
        date_details = []
        for d0 in sorted(week_dates):
            bc = date_batch_counts[d0]
            batch_list = [{'batch': name, 'count': n} for name, n in sorted(bc.items())]
            ds_d = round(doubt_hours_by_date.get(d0, 0.0), 2)
            ps_d = round(project_hours_by_date.get(d0, 0.0), 2)
            date_details.append({
                'date': d0,
                'total': date_totals[d0],
                'doubt_effective': ds_d,
                'project_effective': ps_d,
                'batches': batch_list,
            })
        batch_ids = {bid for bid, _ in counts.keys()}
        subj_ids = {sid for _, sid in counts.keys()}
        batch_map = {bid: global_batch_map[bid] for bid in batch_ids if bid in global_batch_map}
        subj_map = {sid: global_subj_map[sid] for sid in subj_ids if sid in global_subj_map}
        trip_keys = sorted(
            counts.keys(),
            key=lambda t: (
                ((batch_map.get(t[0]).department.name or '') if batch_map.get(t[0]) else '').lower(),
                (batch_map.get(t[0]).name or '').lower() if batch_map.get(t[0]) else '',
                (subj_map.get(t[1]).name or '').lower() if subj_map.get(t[1]) else '',
            ),
        )
        line_items = []
        for trip in trip_keys:
            bid, sid = trip
            nlec = counts[trip]
            eff_line = round(week_trip_eff[wk][trip], 2)
            b = batch_map.get(bid)
            s = subj_map.get(sid)
            line_items.append({
                'department': (b.department.name if b and b.department else ''),
                'batch': b.name if b else '',
                'subject': s.name if s else '',
                'lectures': nlec,
                'effective': eff_line,
            })
        week_rows.append({
            'sr_no': sr,
            'phase': phase,
            'week_num': wi + 1,
            'week_label': f'{_dr_phase_label(phase)} — Week {wi + 1}',
            'date_min': min(week_dates),
            'date_max': max(week_dates),
            'lecture_days': len(week_dates),
            'total_lectures': n_lec,
            'doubt_effective': ds_week,
            'project_effective': ps_week,
            'lecture_effective': round(lec_eff, 2),
            'total_effective': round(eff_raw, 2),
            'date_details': date_details,
            'line_items': line_items,
        })
    outside_total = round(outside_doubt + outside_project, 2)
    if outside_total > 0:
        sr += 1
        cum_eff_raw += outside_total
        week_rows.append({
            'sr_no': sr,
            'phase': '',
            'week_num': 0,
            'week_label': 'Outside phase (calendar gaps)',
            'date_min': None,
            'date_max': None,
            'lecture_days': 0,
            'total_lectures': 0,
            'doubt_effective': round(outside_doubt, 2),
            'project_effective': round(outside_project, 2),
            'lecture_effective': 0.0,
            'total_effective': outside_total,
            'date_details': [],
            'line_items': [],
            'is_outside_phase': True,
        })

    cum_doubt = round(sum(doubt_hours_by_week.values()) + outside_doubt, 2)
    cum_project = round(sum(project_hours_by_week.values()) + outside_project, 2)
    cumulative_lecture_effective_cache = round(cum_lecture_eff_raw, 2)
    return {
        'week_rows': week_rows,
        'cumulative_lectures': cum_lec,
        'cumulative_effective': round(cum_eff_raw, 2),
        'cumulative_lecture_effective_cache': cumulative_lecture_effective_cache,
        'cumulative_doubt_effective': cum_doubt,
        'cumulative_project_effective': cum_project,
        'outside_phase_doubt_effective': round(outside_doubt, 2),
        'outside_phase_project_effective': round(outside_project, 2),
        'outside_phase_effective': outside_total,
        'cumulative_calendar_days': len(cum_dates_set),
        'merged_across_departments': multi_dept,
        'active_department_names': sorted(active_department_names),
    }


def _parse_doubt_time(s):
    s = (s or '').strip()
    if not s:
        return None
    for fmt in ('%H:%M:%S', '%H:%M'):
        try:
            return datetime.strptime(s, fmt).time()
        except ValueError:
            continue
    return None


@login_required
def faculty_doubt_students_data(request):
    """JSON: students in batch (roll, name, phone) for doubt-solving form."""
    if not user_can_faculty(request):
        return JsonResponse({'error': 'Forbidden'}, status=403)
    faculty = get_faculty_user(request)
    if not faculty:
        return JsonResponse({'error': 'Forbidden'}, status=403)
    if not faculty_portal_feature_allowed(request, 'faculty_doubt_students_data'):
        return JsonResponse({'error': 'Forbidden'}, status=403)
    dept = get_faculty_working_department(request)
    if not dept:
        return JsonResponse({'students': [], 'valid_batch_ids': []})
    batch_ids = [x for x in request.GET.getlist('batch_id') if str(x).strip().isdigit()]
    if not batch_ids:
        return JsonResponse({'students': []})
    batch_qs = Batch.objects.filter(pk__in=batch_ids, department=dept).order_by('name')
    found_ids = set(batch_qs.values_list('pk', flat=True))
    data = []
    for batch in batch_qs:
        studs = (
            Student.objects.filter(batch=batch, department=dept)
            .annotate(roll_no_int=Cast('roll_no', IntegerField()))
            .order_by('roll_no_int', 'roll_no')
        )
        for s in studs:
            data.append({
                'id': s.id,
                'batch_id': batch.id,
                'batch_name': batch.name,
                'roll_no': s.roll_no,
                'name': s.name,
                'phone': (s.student_phone_number or '').strip(),
            })
    return JsonResponse({'students': data, 'valid_batch_ids': sorted(found_ids)})


@login_required
def faculty_project_students_data(request):
    """JSON: students in batch (roll, name, phone) for project-solving form."""
    if not user_can_faculty(request):
        return JsonResponse({'error': 'Forbidden'}, status=403)
    faculty = get_faculty_user(request)
    if not faculty:
        return JsonResponse({'error': 'Forbidden'}, status=403)
    if not faculty_portal_feature_allowed(request, 'faculty_project_students_data'):
        return JsonResponse({'error': 'Forbidden'}, status=403)
    dept = get_faculty_working_department(request)
    if not dept:
        return JsonResponse({'students': [], 'valid_batch_ids': []})
    batch_ids = [x for x in request.GET.getlist('batch_id') if str(x).strip().isdigit()]
    if not batch_ids:
        return JsonResponse({'students': []})
    batch_qs = Batch.objects.filter(pk__in=batch_ids, department=dept).order_by('name')
    found_ids = set(batch_qs.values_list('pk', flat=True))
    data = []
    for batch in batch_qs:
        studs = (
            Student.objects.filter(batch=batch, department=dept)
            .annotate(roll_no_int=Cast('roll_no', IntegerField()))
            .order_by('roll_no_int', 'roll_no')
        )
        for s in studs:
            data.append({
                'id': s.id,
                'batch_id': batch.id,
                'batch_name': batch.name,
                'roll_no': s.roll_no,
                'name': s.name,
                'phone': (s.student_phone_number or '').strip(),
            })
    return JsonResponse({'students': data, 'valid_batch_ids': sorted(found_ids)})


@login_required
def faculty_doubt_solving(request):
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_doubt_solving')
    if blocked:
        return blocked
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')
    batches = list(Batch.objects.filter(department=dept).order_by('name'))

    if request.method == 'POST':
        date_str = request.POST.get('date', '').strip()
        batch_ids = [x for x in request.POST.getlist('batch_ids') if str(x).strip().isdigit()]
        student_ids = request.POST.getlist('student_ids')
        start_s = request.POST.get('start_time', '').strip()
        end_s = request.POST.get('end_time', '').strip()
        location_s = (request.POST.get('location') or '').strip()[:255]
        if not all([date_str, batch_ids, start_s, end_s]):
            messages.error(request, 'Please select at least one batch, and fill date and times.')
            return redirect('core:faculty_doubt_solving')
        if not student_ids:
            messages.error(request, 'Select at least one student.')
            return redirect('core:faculty_doubt_solving')
        try:
            sess_date = datetime.strptime(date_str, '%Y-%m-%d').date()
        except ValueError:
            messages.error(request, 'Invalid date.')
            return redirect('core:faculty_doubt_solving')
        batch_list = list(Batch.objects.filter(pk__in=batch_ids, department=dept).order_by('name'))
        if len(batch_list) != len(set(batch_ids)):
            messages.error(request, 'Invalid batch selection.')
            return redirect('core:faculty_doubt_solving')
        allowed_batch_ids = {b.id for b in batch_list}
        t_start = _parse_doubt_time(start_s)
        t_end = _parse_doubt_time(end_s)
        if not t_start or not t_end:
            messages.error(request, 'Invalid start or end time.')
            return redirect('core:faculty_doubt_solving')
        req = FacultyDoubtRequest.objects.create(
            faculty=faculty,
            department=dept,
            batch=None,
            date=sess_date,
            start_time=t_start,
            end_time=t_end,
            location=location_s or '',
            status=FacultyDoubtRequest.STATUS_PENDING,
        )
        req.batches.set(batch_list)
        added = 0
        for sid in student_ids:
            st = Student.objects.filter(pk=sid, department=dept, batch_id__in=allowed_batch_ids).first()
            if st:
                FacultyDoubtRequestStudent.objects.get_or_create(request=req, student=st)
                added += 1
        if not added:
            req.delete()
            messages.error(request, 'No valid students selected.')
            return redirect('core:faculty_doubt_solving')
        messages.success(request, f'Request submitted to HOD with {added} student(s). Status: Pending.')
        q = '&'.join(f'batch_id={b.id}' for b in batch_list)
        return redirect(f"{reverse('core:faculty_doubt_solving')}?{q}")

    batch_ids_get = [x for x in request.GET.getlist('batch_id') if str(x).strip().isdigit()]
    selected_batches = list(Batch.objects.filter(pk__in=batch_ids_get, department=dept).order_by('name'))

    pf_ids = list(faculty_ids_equivalent_for_portal(faculty))
    requests_qs = (
        FacultyDoubtRequest.objects.filter(faculty_id__in=pf_ids)
        .select_related('batch')
        .prefetch_related('batches', 'student_lines__student')
        .order_by('-date', '-start_time', '-pk')
    )
    accepted_qs = requests_qs.filter(status=FacultyDoubtRequest.STATUS_ACCEPTED)
    total_hours = round(sum(r.nominal_ds_hours() for r in accepted_qs), 2)
    history = list(requests_qs[:200])

    ctx = {
        'faculty': faculty,
        'batches': batches,
        'selected_batches': selected_batches,
        'selected_batch_ids': [b.id for b in selected_batches],
        'history': history,
        'total_hours': total_hours,
        'students_json_url': reverse('core:faculty_doubt_students_data'),
    }
    return render(request, 'core/faculty/doubt_solving.html', ctx)


@login_required
def faculty_project_solving(request):
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_project_solving')
    if blocked:
        return blocked
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')
    batches = list(Batch.objects.filter(department=dept).order_by('name'))

    if request.method == 'POST':
        date_str = request.POST.get('date', '').strip()
        batch_ids = [x for x in request.POST.getlist('batch_ids') if str(x).strip().isdigit()]
        student_ids = request.POST.getlist('student_ids')
        start_s = request.POST.get('start_time', '').strip()
        end_s = request.POST.get('end_time', '').strip()
        location_s = (request.POST.get('location') or '').strip()[:255]
        question_s = (request.POST.get('question_asked_by_students') or '').strip()[:2000]
        if not all([date_str, batch_ids, start_s, end_s]):
            messages.error(request, 'Please select at least one batch, and fill date and times.')
            return redirect('core:faculty_project_solving')
        if not question_s:
            messages.error(request, 'Question asked by students is required.')
            return redirect('core:faculty_project_solving')
        if not student_ids:
            messages.error(request, 'Select at least one student.')
            return redirect('core:faculty_project_solving')
        try:
            sess_date = datetime.strptime(date_str, '%Y-%m-%d').date()
        except ValueError:
            messages.error(request, 'Invalid date.')
            return redirect('core:faculty_project_solving')
        batch_list = list(Batch.objects.filter(pk__in=batch_ids, department=dept).order_by('name'))
        if len(batch_list) != len(set(batch_ids)):
            messages.error(request, 'Invalid batch selection.')
            return redirect('core:faculty_project_solving')
        allowed_batch_ids = {b.id for b in batch_list}
        t_start = _parse_doubt_time(start_s)
        t_end = _parse_doubt_time(end_s)
        if not t_start or not t_end:
            messages.error(request, 'Invalid start or end time.')
            return redirect('core:faculty_project_solving')
        req = FacultyProjectRequest.objects.create(
            faculty=faculty,
            department=dept,
            batch=None,
            date=sess_date,
            start_time=t_start,
            end_time=t_end,
            location=location_s or '',
            question_asked_by_students=question_s,
            status=FacultyProjectRequest.STATUS_PENDING,
        )
        req.batches.set(batch_list)
        added = 0
        for sid in student_ids:
            st = Student.objects.filter(pk=sid, department=dept, batch_id__in=allowed_batch_ids).first()
            if st:
                FacultyProjectRequestStudent.objects.get_or_create(request=req, student=st)
                added += 1
        if not added:
            req.delete()
            messages.error(request, 'No valid students selected.')
            return redirect('core:faculty_project_solving')
        messages.success(request, f'Project request submitted to HOD with {added} student(s). Status: Pending.')
        q = '&'.join(f'batch_id={b.id}' for b in batch_list)
        return redirect(f"{reverse('core:faculty_project_solving')}?{q}")

    batch_ids_get = [x for x in request.GET.getlist('batch_id') if str(x).strip().isdigit()]
    selected_batches = list(Batch.objects.filter(pk__in=batch_ids_get, department=dept).order_by('name'))

    pf_ids = list(faculty_ids_equivalent_for_portal(faculty))
    requests_qs = (
        FacultyProjectRequest.objects.filter(faculty_id__in=pf_ids)
        .select_related('batch')
        .prefetch_related('batches', 'student_lines__student')
        .order_by('-date', '-start_time', '-pk')
    )
    accepted_qs = requests_qs.filter(status=FacultyProjectRequest.STATUS_ACCEPTED)
    total_hours = round(sum(r.nominal_project_hours() for r in accepted_qs), 2)
    history = list(requests_qs[:200])

    ctx = {
        'faculty': faculty,
        'batches': batches,
        'selected_batches': selected_batches,
        'selected_batch_ids': [b.id for b in selected_batches],
        'history': history,
        'total_hours': total_hours,
        'students_json_url': reverse('core:faculty_project_students_data'),
    }
    return render(request, 'core/faculty/project_solving.html', ctx)


@login_required
def faculty_extra_lecture_requests(request):
    """Faculty submits extra-lecture proposals; HOD approves before they appear as ExtraLecture (attendance, DR, etc.)."""
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_extra_lecture_requests')
    if blocked:
        return blocked
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')

    batches = list(Batch.objects.filter(department=dept).order_by('name'))
    subjects = list(Subject.objects.filter(department=dept).order_by('name'))
    time_slots = _time_slots_for_department(dept)
    if not time_slots:
        time_slots = ['Lec 1', 'Lec 2', 'Lec 3', 'Lec 4', 'Lec 5', 'Lec 6', 'Lec 7', 'Lec 8']

    pf_ids = list(faculty_ids_equivalent_for_portal(faculty))

    if request.method == 'POST':
        date_str = request.POST.get('date', '').strip()
        batch_id_list = [x.strip() for x in request.POST.getlist('batch_ids') if str(x).strip().isdigit()]
        if not batch_id_list:
            legacy = request.POST.get('batch_id', '').strip()
            if legacy.isdigit():
                batch_id_list = [legacy]
        time_slot = request.POST.get('time_slot', '').strip()
        subject_id = request.POST.get('subject_id', '').strip()
        room_number = (request.POST.get('room_number') or '').strip()[:50]
        if not all([date_str, batch_id_list, time_slot, subject_id]):
            messages.error(request, 'Please fill date, at least one batch, time slot, and subject.')
            return redirect('core:faculty_extra_lecture_requests')
        try:
            sess_date = datetime.strptime(date_str, '%Y-%m-%d').date()
        except ValueError:
            messages.error(request, 'Invalid date.')
            return redirect('core:faculty_extra_lecture_requests')
        ids = sorted({int(x) for x in batch_id_list})
        batch_objs = list(Batch.objects.filter(pk__in=ids, department=dept).order_by('pk'))
        if len(batch_objs) != len(ids):
            messages.error(request, 'Invalid batch selection.')
            return redirect('core:faculty_extra_lecture_requests')
        primary = min(batch_objs, key=lambda b: b.pk)
        others = sorted(b.pk for b in batch_objs if b.pk != primary.pk)
        subject = Subject.objects.filter(pk=subject_id, department=dept).first()
        if not subject:
            messages.error(request, 'Invalid subject.')
            return redirect('core:faculty_extra_lecture_requests')
        if primary.department_id != dept.id:
            messages.error(request, 'Batch does not belong to your selected department.')
            return redirect('core:faculty_extra_lecture_requests')
        if not faculty_has_department_access(faculty, dept):
            messages.error(request, 'You do not have access to this department.')
            return redirect('core:faculty_extra_lecture_requests')
        for b in batch_objs:
            if ExtraLecture.objects.filter(date=sess_date, batch=b, time_slot=time_slot).exists():
                messages.error(
                    request,
                    f'Batch {b.name} already has an extra lecture on this date and slot. Contact admin or HOD if it should change.',
                )
                return redirect('core:faculty_extra_lecture_requests')
            if ExtraLectureRequest.objects.filter(
                date=sess_date,
                batch=b,
                time_slot=time_slot,
                status=ExtraLectureRequest.STATUS_PENDING,
            ).exists():
                messages.error(
                    request,
                    f'A pending request already exists for batch {b.name} on this date and time slot.',
                )
                return redirect('core:faculty_extra_lecture_requests')
        ExtraLectureRequest.objects.create(
            department=primary.department,
            requested_by=faculty,
            faculty=faculty,
            batch=primary,
            additional_batch_ids=others,
            subject=subject,
            date=sess_date,
            time_slot=time_slot,
            room_number=room_number,
            status=ExtraLectureRequest.STATUS_PENDING,
        )
        names = ' + '.join(b.name for b in sorted(batch_objs, key=lambda x: x.name))
        messages.success(
            request,
            f'Request for batch(es) {names} sent to the HOD of {primary.department.name} only. After approval it will appear like an admin-added extra lecture (Mark Attendance, DR, compile).',
        )
        return redirect('core:faculty_extra_lecture_requests')

    history = list(
        ExtraLectureRequest.objects.filter(requested_by_id__in=pf_ids, department=dept)
        .select_related('batch', 'subject', 'faculty')
        .order_by('-created_at')[:200]
    )
    include_note = getattr(dept, 'include_extra_lectures_in_attendance', False)
    ctx = {
        'faculty': faculty,
        'department': dept,
        'batches': batches,
        'subjects': subjects,
        'time_slots': time_slots,
        'history': history,
        'dept_includes_extras_in_percent': include_note,
    }
    return render(request, 'core/faculty/extra_lecture_requests.html', ctx)


@login_required
def faculty_dr_load(request):
    """Faculty DR weekly combine (0.75×); same cache-backed builder as HOD Faculty load."""
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_dr_load')
    if blocked:
        return blocked
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')
    choices = _faculty_upto_week_choices(dept)
    sel_phase, sel_w = 'T1', 1
    upto = (request.GET.get('upto') or '').strip()
    if '|' in upto:
        p, w = upto.split('|', 1)
        if p and w.strip().isdigit():
            sel_phase, sel_w = p, int(w.strip())
    if choices:
        if f'{sel_phase}|{sel_w}' not in {c['value'] for c in choices}:
            last = choices[-1]
            sel_phase, sel_w = last['phase'], last['week_num']
    selected_value = f'{sel_phase}|{sel_w}'
    selected_label = next((c['label'] for c in choices if c['value'] == selected_value), '')
    detail = (
        _build_faculty_dr_weekly_combine_upto(dept, faculty, sel_phase, sel_w)
        if choices
        else None
    )
    ctx = {
        'faculty': faculty,
        'department': dept,
        'upto_choices': choices,
        'selected_upto': selected_value,
        'selected_label': selected_label,
        'detail': detail,
    }
    return render(request, 'core/faculty/dr_load.html', ctx)


@login_required
def hod_doubt_requests(request):
    if not user_can_admin(request) or not is_hod(request):
        messages.error(request, 'Only HOD can access doubt requests.')
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:admin_dashboard')
    pending = list(
        FacultyDoubtRequest.objects.filter(department=dept, status=FacultyDoubtRequest.STATUS_PENDING)
        .select_related('faculty', 'batch')
        .prefetch_related('batches', 'student_lines__student')
        .order_by('date', 'start_time', 'pk')
    )
    recent = list(
        FacultyDoubtRequest.objects.filter(department=dept)
        .exclude(status=FacultyDoubtRequest.STATUS_PENDING)
        .select_related('faculty', 'batch', 'reviewed_by')
        .prefetch_related('batches', 'student_lines__student')
        .order_by('-reviewed_at', '-pk')[:80]
    )
    ctx = {
        'department': dept,
        'pending': pending,
        'recent': recent,
    }
    return render(request, 'core/admin/hod_doubt_requests.html', ctx)


@login_required
def hod_project_requests(request):
    if not user_can_admin(request) or not is_hod(request):
        messages.error(request, 'Only HOD can access project requests.')
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:admin_dashboard')
    pending = list(
        FacultyProjectRequest.objects.filter(department=dept, status=FacultyProjectRequest.STATUS_PENDING)
        .select_related('faculty', 'batch')
        .prefetch_related('batches', 'student_lines__student')
        .order_by('date', 'start_time', 'pk')
    )
    recent = list(
        FacultyProjectRequest.objects.filter(department=dept)
        .exclude(status=FacultyProjectRequest.STATUS_PENDING)
        .select_related('faculty', 'batch', 'reviewed_by')
        .prefetch_related('batches', 'student_lines__student')
        .order_by('-reviewed_at', '-pk')[:80]
    )
    ctx = {
        'department': dept,
        'pending': pending,
        'recent': recent,
    }
    return render(request, 'core/admin/hod_project_requests.html', ctx)


def _admin_dr_teaching_load_resolve(request):
    """
    Shared picker state for DR weekly load page + exports.
    Returns (redirect_response, None) on failure, else (None, bundle dict).
    """
    if not _user_can_faculty_load_report(request):
        messages.error(request, 'You do not have access to faculty teaching load reports.')
        return redirect('core:admin_dashboard'), None

    scope = _dr_teaching_load_scope(request)

    if scope['kind'] == 'department_fixed':
        effective = scope['effective_department']
        if not effective:
            messages.error(request, 'No department context.')
            return redirect('core:admin_dashboard'), None
        departments_scope = scope['departments']
        week_dept = effective
        faculties = _dr_faculties_for_department(effective)
    else:
        if not scope['departments']:
            messages.error(
                request,
                'No departments in this selection. Pick an academic semester with departments, or widen filters.',
            )
            return redirect('core:admin_dashboard'), None
        departments_scope = scope['departments']
        week_dept = (
            scope['effective_department']
            if not scope['all_departments']
            else sorted(departments_scope, key=lambda x: x.name)[0]
        )
        raw_fac = (
            _dr_all_faculties_union(departments_scope)
            if scope['all_departments']
            else _dr_faculties_for_department(scope['effective_department'])
        )
        faculties = raw_fac

    scope_dept_ids = {d.pk for d in departments_scope}
    sem_ids = {d.institute_semester_id for d in departments_scope if d.institute_semester_id}
    merge_scope = len(scope_dept_ids) > 1 and len(sem_ids) <= 1
    if scope['kind'] != 'department_fixed' and merge_scope:
        faculties = _dr_dedupe_faculties_by_short_name(faculties)

    selected = None
    raw_fid = request.GET.get('faculty_id')
    if raw_fid and str(raw_fid).isdigit():
        fid_int = int(raw_fid)
        selected = next((f for f in faculties if f.id == fid_int), None)
        if not selected:
            cand = Faculty.objects.filter(pk=fid_int).first()
            if cand:
                mk = _dr_faculty_short_merge_key(cand)
                selected = next((f for f in faculties if _dr_faculty_short_merge_key(f) == mk), None)
    if not selected and faculties:
        myf = get_faculty_user(request)
        if myf and myf.id in {f.id for f in faculties}:
            selected = next((f for f in faculties if f.id == myf.id), None)
        if not selected:
            selected = faculties[0]

    choices = _faculty_upto_week_choices(week_dept) if week_dept else []
    sel_phase, sel_w = 'T1', 1
    upto = (request.GET.get('upto') or '').strip()
    if '|' in upto:
        p, w = upto.split('|', 1)
        if p and w.strip().isdigit():
            sel_phase, sel_w = p, int(w.strip())
    if choices:
        if f'{sel_phase}|{sel_w}' not in {c['value'] for c in choices}:
            last = choices[-1]
            sel_phase, sel_w = last['phase'], last['week_num']
    selected_value = f'{sel_phase}|{sel_w}'
    selected_label = next((c['label'] for c in choices if c['value'] == selected_value), '')

    return None, {
        'scope': scope,
        'departments_scope': departments_scope,
        'week_dept': week_dept,
        'faculties': faculties,
        'selected': selected,
        'choices': choices,
        'sel_phase': sel_phase,
        'sel_w': sel_w,
        'selected_value': selected_value,
        'selected_label': selected_label,
        'merge_scope': merge_scope,
        'scope_dept_ids': scope_dept_ids,
    }


def _admin_dr_teaching_load_build_detail_from_bundle(b):
    """Build weekly-combine detail dict for the selected faculty in bundle; or (None, None)."""
    selected = b['selected']
    choices = b['choices']
    week_dept = b['week_dept']
    scope = b['scope']
    departments_scope = b['departments_scope']
    merge_scope = b['merge_scope']
    scope_dept_ids = b['scope_dept_ids']
    sel_phase, sel_w = b['sel_phase'], b['sel_w']

    if not selected or not choices:
        return None, None
    if scope['kind'] == 'department_fixed':
        report_dept = scope['effective_department']
    elif scope.get('all_departments'):
        report_dept = _dr_resolve_report_department(selected, departments_scope)
    else:
        report_dept = scope['effective_department']
    cache_dept_ids = list(scope_dept_ids) if merge_scope else None
    merged_pks = (
        _dr_faculty_pks_merged_in_scope(selected, scope_dept_ids) if merge_scope else None
    )
    detail = _build_faculty_dr_weekly_combine_upto(
        week_dept,
        selected,
        sel_phase,
        sel_w,
        cache_department_ids=cache_dept_ids,
        faculty_pks_for_cache=merged_pks,
    )
    return report_dept, detail


@login_required
def admin_faculty_teaching_ds_load(request):
    """HOD/super admin: DR weekly combine report with optional semester/department scope + Excel export."""
    red, b = _admin_dr_teaching_load_resolve(request)
    if red:
        return red
    report_dept, detail = _admin_dr_teaching_load_build_detail_from_bundle(b)

    ctx = {
        'scope': b['scope'],
        'department': report_dept or b['week_dept'] or (b['departments_scope'][0] if b['departments_scope'] else None),
        'dr_merge_scope': b['merge_scope'],
        'faculties': b['faculties'],
        'selected_faculty': b['selected'],
        'upto_choices': b['choices'],
        'selected_upto': b['selected_value'],
        'selected_label': b['selected_label'],
        'detail': detail,
    }
    return render(request, 'core/admin/faculty_teaching_ds_load.html', ctx)


def _build_admin_risky_dr_rows(dept, end_phase, end_week_1based, *, include_department=False):
    """Return low-attendance lecture rows (present < 5) grouped by phase/date."""
    dates = _dates_cumulative_upto_phase_week(dept, end_phase, end_week_1based)
    if not dates:
        return []

    date_to_phase_week = {}
    for phase, weeks in _dr_phase_weeks_map_with_after_phases(dept).items():
        for wi, week_dates in enumerate(weeks):
            for d0 in week_dates:
                date_to_phase_week[d0] = (phase, wi + 1)

    cache_rows = list(
        FacultyCombineDrCache.objects.filter(department=dept, date__in=dates)
        .select_related('faculty', 'batch', 'subject')
        .order_by('date', 'lecture_slot', 'batch__name', 'faculty__short_name')
    )
    if not cache_rows:
        return []

    attendance_map = {}
    att_qs = (
        FacultyAttendance.objects.filter(
            batch__department=dept,
            date__in=dates,
        )
        .select_related('faculty')
        .order_by('-updated_at', '-pk')
    )
    for att in att_qs:
        key = (att.faculty_id, att.date, att.batch_id, (att.lecture_slot or '').strip())
        if key not in attendance_map:
            attendance_map[key] = att

    students_by_batch = defaultdict(list)
    for st in Student.objects.filter(department=dept).select_related('batch').order_by('batch_id', 'roll_no'):
        students_by_batch[st.batch_id].append(st)

    grouped = defaultdict(list)
    for r in cache_rows:
        slot = (r.lecture_slot or '').strip()
        att = attendance_map.get((r.faculty_id, r.date, r.batch_id, slot))
        if not att:
            continue
        absent_rolls = {x.strip() for x in (att.absent_roll_numbers or '').split(',') if x.strip()}
        present_students = []
        for st in students_by_batch.get(r.batch_id, []):
            roll = (st.roll_no or '').strip()
            if not roll or roll in absent_rolls:
                continue
            present_students.append({
                'roll_no': roll,
                'enrollment_no': (st.enrollment_no or '').strip(),
                'name': (st.name or '').strip(),
                'phone': (st.student_phone_number or '').strip(),
            })
        present_students.sort(
            key=lambda s: (
                int(s['roll_no']) if (s.get('roll_no') or '').isdigit() else 999999,
                s.get('roll_no') or '',
            )
        )
        if len(present_students) >= 5:
            continue
        phase_week = date_to_phase_week.get(r.date)
        if not phase_week:
            continue
        phase, week_num = phase_week
        grouped[(phase, week_num, r.date)].append({
            'department': (dept.name if include_department and dept else ''),
            'faculty': (r.faculty.short_name if r.faculty else ''),
            'faculty_name': (r.faculty.full_name if r.faculty else ''),
            'batch': (r.batch.name if r.batch else ''),
            'subject': (r.subject.name if r.subject else ''),
            'lecture_slot': slot,
            'present_count': len(present_students),
            'students': present_students,
        })

    out = []
    for key in sorted(grouped.keys(), key=lambda x: (x[2], x[0], x[1])):
        phase, week_num, d0 = key
        items = sorted(
            grouped[key],
            key=lambda x: (
                (x.get('lecture_slot') or '').lower(),
                (x.get('batch') or '').lower(),
                (x.get('faculty') or '').lower(),
            ),
        )
        out.append({
            'phase': phase,
            'week_num': week_num,
            'date': d0,
            'items': items,
        })
    return out


@login_required
def admin_risky_dr_report(request):
    """HOD/admin: standalone risky DR report (only lectures with present < 5)."""
    if not _user_can_faculty_load_report(request):
        messages.error(request, 'You do not have access to Risky DR report.')
        return redirect('core:admin_dashboard')

    scope = _dr_teaching_load_scope(request)
    if scope['kind'] == 'department_fixed':
        depts_loop = [d for d in scope['departments'] if d]
        week_dept = scope['effective_department']
    elif scope.get('selected_department_id') == 'all':
        depts_loop = [d for d in scope['departments'] if d]
        week_dept = sorted(depts_loop, key=lambda x: x.name)[0] if depts_loop else None
    else:
        depts_loop = [scope['effective_department']] if scope['effective_department'] else []
        week_dept = scope['effective_department']

    if not depts_loop or not week_dept:
        messages.error(request, 'No department selected.')
        return redirect('core:admin_dashboard')

    choices = _faculty_upto_week_choices(week_dept)
    sel_phase, sel_w = 'T1', 1
    upto = (request.GET.get('upto') or '').strip()
    if '|' in upto:
        p, w = upto.split('|', 1)
        if p and w.strip().isdigit():
            sel_phase, sel_w = p, int(w.strip())
    if choices and f'{sel_phase}|{sel_w}' not in {c['value'] for c in choices}:
        last = choices[-1]
        sel_phase, sel_w = last['phase'], last['week_num']

    selected_upto = f'{sel_phase}|{sel_w}'
    selected_label = next((c['label'] for c in choices if c['value'] == selected_upto), '')
    risky_rows = []
    if choices:
        include_dept = len(depts_loop) > 1
        for d in depts_loop:
            risky_rows.extend(_build_admin_risky_dr_rows(d, sel_phase, sel_w, include_department=include_dept))
        risky_rows.sort(key=lambda x: ((x.get('date') or date.min), x.get('phase') or '', x.get('week_num') or 0))

    return render(
        request,
        'core/admin/risky_dr_report.html',
        {
            'scope': scope,
            'department': scope.get('effective_department') or week_dept,
            'show_department_column': len(depts_loop) > 1,
            'upto_choices': choices,
            'selected_upto': selected_upto,
            'selected_label': selected_label,
            'risky_rows': risky_rows,
        },
    )


def _dr_excel_fill_for_department_pk(dept_pk: int, dept_pks_in_order: list[int]):
    """Pastel row fill per department; stable mapping from sorted department ids."""
    palette = (
        'DBEAFE',
        'D1FAE5',
        'FEF3C7',
        'E9D5FF',
        'FCE7F3',
        'CFFAFE',
        'FED7AA',
        'E0E7FF',
        'FFE4E6',
        'DCFCE7',
        'F3E8FF',
        'FEE2E2',
        'E0F2FE',
        'D9F99D',
        'FDE68A',
    )
    idx = dept_pks_in_order.index(dept_pk) if dept_pk in dept_pks_in_order else 0
    h = palette[idx % len(palette)]
    return PatternFill(start_color=h, end_color=h, fill_type='solid')


@login_required
def admin_faculty_teaching_ds_load_excel(request):
    """Excel: one row per faculty in scope (per department loop), cumulative load up to selected week."""
    if not _user_can_faculty_load_report(request):
        messages.error(request, 'You do not have access to export faculty teaching load.')
        return redirect('core:admin_dashboard')

    scope = _dr_teaching_load_scope(request)
    if scope['kind'] == 'department_fixed':
        depts_loop = [d for d in scope['departments'] if d]
    elif scope['selected_department_id'] == 'all':
        depts_loop = [d for d in scope['departments'] if d]
    else:
        depts_loop = [scope['effective_department']] if scope['effective_department'] else []

    if not depts_loop:
        messages.error(request, 'Nothing to export for this selection.')
        return redirect('core:admin_faculty_teaching_ds_load')

    week_dept = (
        sorted(depts_loop, key=lambda x: x.name)[0]
        if len(depts_loop) > 1
        else depts_loop[0]
    )
    choices = _faculty_upto_week_choices(week_dept) if week_dept else []
    sel_phase, sel_w = 'T1', 1
    upto = (request.GET.get('upto') or '').strip()
    if '|' in upto:
        p, w = upto.split('|', 1)
        if p and w.strip().isdigit():
            sel_phase, sel_w = p, int(w.strip())
    if choices:
        if f'{sel_phase}|{sel_w}' not in {c['value'] for c in choices}:
            last = choices[-1]
            sel_phase, sel_w = last['phase'], last['week_num']
    selected_label = next(
        (c['label'] for c in choices if c['value'] == f'{sel_phase}|{sel_w}'), ''
    )

    wb = Workbook()
    ws = wb.active
    ws.title = 'DR load'
    thin = Side(style='thin', color='FF94A3B8')
    grid_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_font = Font(bold=True, color='FFFFFF', size=11, name='Calibri')
    hdr_fill = PatternFill(start_color='1D4ED8', end_color='1D4ED8', fill_type='solid')
    hdr_fill_last = PatternFill(start_color='C2410C', end_color='C2410C', fill_type='solid')
    hdr_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    num_align = Alignment(horizontal='right', vertical='center')
    text_align = Alignment(horizontal='left', vertical='center', wrap_text=True)
    data_font = Font(name='Calibri', size=11)
    fill_pos = PatternFill(start_color='DCFCE7', end_color='DCFCE7', fill_type='solid')
    fill_neg = PatternFill(start_color='FEE2E2', end_color='FEE2E2', fill_type='solid')

    dept_pks_in_order = sorted({d.pk for d in depts_loop})
    dept_name_to_pk = {d.name: d.pk for d in depts_loop}
    scope_ids_set = set(dept_pks_in_order)
    multi_export = len(depts_loop) > 1
    sem_ids_exp = {d.institute_semester_id for d in depts_loop if d.institute_semester_id}
    merge_rows = multi_export and len(sem_ids_exp) <= 1
    sem_labels = {d.institute_semester.label for d in depts_loop if d.institute_semester}
    sem_lbl_flat = next(iter(sem_labels)) if len(sem_labels) == 1 else 'Multiple semesters'
    cumulative_dates = _dates_cumulative_upto_phase_week(week_dept, sel_phase, sel_w)
    assigned_taken_metrics = _dr_assigned_taken_metrics_by_faculty(depts_loop, cumulative_dates)
    # Performance: do expensive DR cache population once per export, not once per faculty.
    if merge_rows:
        pre_cache_dept_ids = list(scope_ids_set)
    else:
        pre_cache_dept_ids = [d.pk for d in depts_loop if d]
    pre_cache_dept_map = Department.objects.in_bulk(pre_cache_dept_ids)
    for d_obj in pre_cache_dept_map.values():
        if d_obj:
            _ensure_combine_dr_cache_populated(d_obj)
    pre_term_dates_by_dept = {
        did: _dr_term_phase_dates_set(d_obj)
        for did, d_obj in pre_cache_dept_map.items()
        if d_obj
    }

    def _metric_sum(faculty_ids, key):
        return sum(float(assigned_taken_metrics.get(fid, {}).get(key, 0.0) or 0.0) for fid in faculty_ids)

    ncols = 21
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    tcell = ws.cell(1, 1, value='DR weekly load — Summary')
    tcell.font = Font(bold=True, size=14, color='FFFFFF', name='Calibri')
    tcell.fill = PatternFill(start_color='312E81', end_color='312E81', fill_type='solid')
    tcell.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30

    headers = [
        'Institute semester',
        'Department (active load)',
        'Faculty code',
        'Faculty name',
        'Cutoff (week)',
        'Scheduled TT (gross)',
        'Cancelled TT lectures',
        'Taken lectures',
        'Lecture diff (Taken − Net TT)',
        'Taken original',
        'Taken adjusted',
        'Taken extra (approved)',
        'Taken merged',
        'Mass bunk lectures',
        'Assigned effective load',
        'Taken effective load',
        'Doubt (h)',
        'Project (h)',
        'Outside phase (h)',
        'Total effective load',
        'Extra vs 100 load',
    ]
    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=c_idx, value=h)
        cell.font = hdr_font
        cell.fill = hdr_fill_last if c_idx == ncols else hdr_fill
        cell.alignment = hdr_align
        cell.border = grid_border
    ws.row_dimensions[2].height = 32
    ws.freeze_panes = 'A3'

    row_dept_pks: list[int] = []
    if merge_rows:
        all_f: list[Faculty] = []
        for d in depts_loop:
            all_f.extend(_dr_faculties_for_department(d))
        for fac in _dr_dedupe_faculties_by_short_name(all_f):
            pks = _dr_faculty_pks_merged_in_scope(fac, scope_ids_set)
            ass_net = int(round(_metric_sum(pks, 'assigned_original_lectures')))
            cancelled_tt = int(round(_metric_sum(pks, 'cancelled_tt_lectures')))
            ass_gross = ass_net + cancelled_tt
            taken_lec = int(round(_metric_sum(pks, 'taken_lectures')))
            taken_org = int(round(_metric_sum(pks, 'taken_original_lectures')))
            taken_adj = int(round(_metric_sum(pks, 'taken_adjusted_lectures')))
            taken_extra = int(round(_metric_sum(pks, 'taken_extra_lectures')))
            taken_merged = int(round(_metric_sum(pks, 'taken_merged_lectures')))
            mass_bunk = int(round(_metric_sum(pks, 'mass_bunk_lectures')))
            ass_eff = round(_metric_sum(pks, 'assigned_effective'), 2)
            det = _build_faculty_dr_weekly_combine_upto(
                week_dept,
                fac,
                sel_phase,
                sel_w,
                cache_department_ids=list(scope_ids_set),
                faculty_pks_for_cache=pks,
                ensure_cache=False,
                term_dates_by_dept=pre_term_dates_by_dept,
            )
            if not det:
                continue
            taken_eff = round(float(det.get('cumulative_lecture_effective_cache') or 0), 2)
            active_names = det.get('active_department_names') or []
            depts_cell = ', '.join(active_names) if active_names else '—'
            active_pks = [dept_name_to_pk[n] for n in active_names if n in dept_name_to_pk]
            row_dept_pks.append(
                active_pks[0] if active_pks else (dept_pks_in_order[0] if dept_pks_in_order else 0)
            )
            tot_eff = float(det['cumulative_effective'] or 0)
            ws.append(
                [
                    sem_lbl_flat,
                    depts_cell,
                    (fac.short_name or '').strip(),
                    (fac.full_name or '').strip(),
                    selected_label,
                    ass_gross,
                    cancelled_tt,
                    taken_lec,
                    taken_lec - ass_net,
                    taken_org,
                    taken_adj,
                    taken_extra,
                    taken_merged,
                    mass_bunk,
                    ass_eff,
                    taken_eff,
                    float(det['cumulative_doubt_effective'] or 0),
                    float(det.get('cumulative_project_effective') or 0),
                    float(det.get('outside_phase_effective') or 0),
                    tot_eff,
                    round(tot_eff - 100, 2),
                ]
            )
    else:
        for dept in depts_loop:
            sem_lbl_one = dept.institute_semester.label if dept.institute_semester else ''
            for fac in _dr_faculties_for_department(dept):
                eq_ids = set(faculty_ids_equivalent_for_portal(fac) or {fac.pk})
                eq_ids.add(fac.pk)
                ass_net = int(round(_metric_sum(eq_ids, 'assigned_original_lectures')))
                cancelled_tt = int(round(_metric_sum(eq_ids, 'cancelled_tt_lectures')))
                ass_gross = ass_net + cancelled_tt
                taken_lec = int(round(_metric_sum(eq_ids, 'taken_lectures')))
                taken_org = int(round(_metric_sum(eq_ids, 'taken_original_lectures')))
                taken_adj = int(round(_metric_sum(eq_ids, 'taken_adjusted_lectures')))
                taken_extra = int(round(_metric_sum(eq_ids, 'taken_extra_lectures')))
                taken_merged = int(round(_metric_sum(eq_ids, 'taken_merged_lectures')))
                mass_bunk = int(round(_metric_sum(eq_ids, 'mass_bunk_lectures')))
                ass_eff = round(_metric_sum(eq_ids, 'assigned_effective'), 2)
                det = _build_faculty_dr_weekly_combine_upto(
                    dept,
                    fac,
                    sel_phase,
                    sel_w,
                    ensure_cache=False,
                    term_dates_by_dept=pre_term_dates_by_dept,
                )
                if not det:
                    continue
                taken_eff = round(float(det.get('cumulative_lecture_effective_cache') or 0), 2)
                active_names = det.get('active_department_names') or []
                depts_cell = ', '.join(active_names) if active_names else dept.name
                row_dept_pks.append(dept.pk)
                tot_eff = float(det['cumulative_effective'] or 0)
                ws.append(
                    [
                        sem_lbl_one,
                        depts_cell,
                        (fac.short_name or '').strip(),
                        (fac.full_name or '').strip(),
                        selected_label,
                        ass_gross,
                        cancelled_tt,
                        taken_lec,
                        taken_lec - ass_net,
                        taken_org,
                        taken_adj,
                        taken_extra,
                        taken_merged,
                        mass_bunk,
                        ass_eff,
                        taken_eff,
                        float(det['cumulative_doubt_effective'] or 0),
                        float(det.get('cumulative_project_effective') or 0),
                        float(det.get('outside_phase_effective') or 0),
                        tot_eff,
                        round(tot_eff - 100, 2),
                    ]
                )

    max_row = ws.max_row
    max_col = ncols
    for r_i, r in enumerate(range(3, max_row + 1)):
        dept_pk = row_dept_pks[r_i]
        base_fill = _dr_excel_fill_for_department_pk(dept_pk, dept_pks_in_order)
        for c in range(1, ncols + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = grid_border
            cell.fill = base_fill
            cell.font = data_font
            if c <= 5:
                cell.alignment = text_align
            else:
                cell.alignment = num_align
                if c in (6, 7, 8, 9, 10, 11, 12, 13, 14):
                    cell.number_format = '0'
                else:
                    cell.number_format = '0.00'
        # Lecture difference (Taken − Net TT), Net = Gross scheduled − Cancelled: +green / -red
        cell_diff = ws.cell(row=r, column=9)
        try:
            vdiff = float(cell_diff.value if cell_diff.value is not None else 0)
        except (TypeError, ValueError):
            vdiff = 0.0
        cell_diff.number_format = '+0;-0;0'
        if vdiff > 0:
            cell_diff.fill = PatternFill(start_color='DCFCE7', end_color='DCFCE7', fill_type='solid')
            cell_diff.font = Font(name='Calibri', size=11, bold=True, color='15803D')
        elif vdiff < 0:
            cell_diff.fill = PatternFill(start_color='FEE2E2', end_color='FEE2E2', fill_type='solid')
            cell_diff.font = Font(name='Calibri', size=11, bold=True, color='B91C1C')

        cell11 = ws.cell(row=r, column=21)
        cell11.border = grid_border
        cell11.alignment = num_align
        cell11.number_format = '0.00'
        try:
            v11 = float(cell11.value if cell11.value is not None else 0)
        except (TypeError, ValueError):
            v11 = 0.0
        if v11 > 0:
            cell11.fill = fill_pos
            cell11.font = Font(name='Calibri', size=11, bold=True, color='15803D')
        elif v11 < 0:
            cell11.fill = fill_neg
            cell11.font = Font(name='Calibri', size=11, bold=True, color='B91C1C')
        else:
            cell11.fill = base_fill
            cell11.font = data_font

    total_row = max_row + 1
    sum_assigned_lect = sum(float(ws.cell(r, 6).value or 0) for r in range(3, max_row + 1))
    sum_cancelled_tt = sum(float(ws.cell(r, 7).value or 0) for r in range(3, max_row + 1))
    sum_taken_lect = sum(float(ws.cell(r, 8).value or 0) for r in range(3, max_row + 1))
    sum_diff_lect = sum(float(ws.cell(r, 9).value or 0) for r in range(3, max_row + 1))
    sum_taken_org = sum(float(ws.cell(r, 10).value or 0) for r in range(3, max_row + 1))
    sum_taken_adj = sum(float(ws.cell(r, 11).value or 0) for r in range(3, max_row + 1))
    sum_taken_extra = sum(float(ws.cell(r, 12).value or 0) for r in range(3, max_row + 1))
    sum_taken_merged = sum(float(ws.cell(r, 13).value or 0) for r in range(3, max_row + 1))
    sum_mass_bunk = sum(float(ws.cell(r, 14).value or 0) for r in range(3, max_row + 1))
    sum_assigned_eff = sum(float(ws.cell(r, 15).value or 0) for r in range(3, max_row + 1))
    sum_taken_eff = sum(float(ws.cell(r, 16).value or 0) for r in range(3, max_row + 1))
    sum_doubt = sum(float(ws.cell(r, 17).value or 0) for r in range(3, max_row + 1))
    sum_project = sum(float(ws.cell(r, 18).value or 0) for r in range(3, max_row + 1))
    sum_outside = sum(float(ws.cell(r, 19).value or 0) for r in range(3, max_row + 1))
    sum_effective = sum(float(ws.cell(r, 20).value or 0) for r in range(3, max_row + 1))
    sum_extra = sum(float(ws.cell(r, 21).value or 0) for r in range(3, max_row + 1))

    ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=5)
    total_label_fill = PatternFill(start_color='0F172A', end_color='0F172A', fill_type='solid')
    total_label = ws.cell(total_row, 1, value='GRAND TOTAL')
    total_label.fill = total_label_fill
    total_label.font = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    total_label.alignment = Alignment(horizontal='center', vertical='center')
    for c in range(1, 6):
        tc = ws.cell(total_row, c)
        tc.border = grid_border
        if c != 1:
            tc.fill = total_label_fill

    total_vals = {
        6: sum_assigned_lect,
        7: sum_cancelled_tt,
        8: sum_taken_lect,
        9: sum_diff_lect,
        10: sum_taken_org,
        11: sum_taken_adj,
        12: sum_taken_extra,
        13: sum_taken_merged,
        14: sum_mass_bunk,
        15: sum_assigned_eff,
        16: sum_taken_eff,
        17: sum_doubt,
        18: sum_project,
        19: sum_outside,
        20: sum_effective,
        21: sum_extra,
    }
    total_fill = PatternFill(start_color='FDE68A', end_color='FDE68A', fill_type='solid')
    for c, val in total_vals.items():
        tc = ws.cell(total_row, c, value=round(val, 2))
        tc.border = grid_border
        tc.fill = total_fill
        tc.font = Font(name='Calibri', size=11, bold=True, color='7C2D12')
        tc.alignment = num_align
        if c == 9:
            tc.number_format = '+0;-0;0'
        else:
            tc.number_format = '0' if c in (6, 7, 8, 10, 11, 12, 13, 14) else '0.00'
    ws.row_dimensions[total_row].height = 24
    note_row = total_row + 1
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=ncols)
    ncell = ws.cell(note_row, 1)
    ncell.value = (
        'Note: Scheduled TT (gross) = live timetable slots + cancelled TT (same rules; not extras). '
        'So Gross − Cancelled = Net TT still on the timetable. Taken lectures ≤ Net when all marked. '
        'Lecture diff = Taken lectures − Net TT. '
        'Taken effective load uses the same DR combine cache teaching total as Total (so Total ≈ Taken effective + Doubt + Project + Outside phase). '
        'Grand Total sums each column.'
    )
    ncell.font = Font(name='Calibri', size=10, italic=True, color='334155')
    ncell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    ws.row_dimensions[note_row].height = 38
    max_row = note_row

    for col_idx in range(1, max_col + 1):
        letter = get_column_letter(col_idx)
        max_len = 10
        for row in ws.iter_rows(min_row=1, max_row=max_row, min_col=col_idx, max_col=col_idx):
            for cell in row:
                v = cell.value
                if v is None:
                    continue
                max_len = max(max_len, len(str(v)))
        ws.column_dimensions[letter].width = min(max_len + 2.5, 52)

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    fn = f'DR_weekly_load_{timezone.now().strftime("%Y%m%d_%H%M")}.xlsx'
    response = HttpResponse(
        buf.getvalue(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    response['Content-Disposition'] = f'attachment; filename="{fn}"'
    return response


@login_required
def admin_faculty_teaching_ds_load_excel_detail(request):
    """Daily Report style WEEKLY COMBINE: Week-1 … through cutoff; all departments in current scope."""
    if not _user_can_faculty_load_report(request):
        messages.error(request, 'You do not have access to export faculty teaching load.')
        return redirect('core:admin_dashboard')

    scope = _dr_teaching_load_scope(request)
    if scope['kind'] == 'department_fixed':
        depts_loop = [d for d in scope['departments'] if d]
    elif scope['selected_department_id'] == 'all':
        depts_loop = [d for d in scope['departments'] if d]
    else:
        depts_loop = [scope['effective_department']] if scope['effective_department'] else []

    if not depts_loop:
        messages.error(request, 'Nothing to export for this selection.')
        return redirect('core:admin_faculty_teaching_ds_load')

    week_dept = (
        sorted(depts_loop, key=lambda x: x.name)[0]
        if len(depts_loop) > 1
        else depts_loop[0]
    )
    choices = _faculty_upto_week_choices(week_dept) if week_dept else []
    sel_phase, sel_w = 'T1', 1
    upto = (request.GET.get('upto') or '').strip()
    if '|' in upto:
        p, w = upto.split('|', 1)
        if p and w.strip().isdigit():
            sel_phase, sel_w = p, int(w.strip())
    if choices:
        if f'{sel_phase}|{sel_w}' not in {c['value'] for c in choices}:
            last = choices[-1]
            sel_phase, sel_w = last['phase'], last['week_num']

    college_name = getattr(settings, 'COLLEGE_DISPLAY_NAME', 'L.J. INSTITUTE OF ENGINEERING AND TECHNOLOGY')
    wb = Workbook()
    wb.remove(wb.active)
    specs = list(_iter_dr_global_week_specs_upto(week_dept, sel_phase, sel_w))
    if not specs:
        ws = wb.create_sheet(title='Info')
        ws.cell(1, 1, value='No lecture weeks in this range — check Term phases for the calendar department.')
    else:
        all_range_dates = []
        for _phase, _wi, week_dates, _gwn in specs:
            all_range_dates.extend(week_dates)
        all_range_dates = sorted(set(all_range_dates))
        dept_pks_export = [d.pk for d in depts_loop]
        daily_cache = _dr_build_daily_teaching_agg_cache(depts_loop, all_range_dates)
        doubt_all = list(
            FacultyDoubtRequest.objects.filter(
                department_id__in=dept_pks_export,
                date__in=all_range_dates,
                status=FacultyDoubtRequest.STATUS_ACCEPTED,
            ).order_by('pk')
        )
        project_all = list(
            FacultyProjectRequest.objects.filter(
                department_id__in=dept_pks_export,
                date__in=all_range_dates,
                status=FacultyProjectRequest.STATUS_ACCEPTED,
            ).order_by('pk')
        )
        doubt_by_date = defaultdict(list)
        for dr in doubt_all:
            doubt_by_date[dr.date].append(dr)
        project_by_date = defaultdict(list)
        for pr in project_all:
            project_by_date[pr.date].append(pr)

        for phase, wi, week_dates, gwn in specs:
            ws = wb.create_sheet(title=_dr_week_sheet_title(phase, wi))
            counts_w = _dr_aggregate_week_departments_from_daily_cache(depts_loop, week_dates, daily_cache)
            drs_w = []
            prs_w = []
            for d in week_dates:
                drs_w.extend(doubt_by_date.get(d, ()))
                prs_w.extend(project_by_date.get(d, ()))
            _dr_write_combine_sheet_departments(
                ws,
                depts_loop,
                week_dates,
                phase,
                gwn,
                college_name,
                calendar_dept=week_dept,
                title_line1='WEEKLY COMBINE',
                counts_override=counts_w,
                doubt_requests_prefetch=drs_w,
                project_requests_prefetch=prs_w,
            )
        counts_range = _dr_aggregate_week_departments_from_daily_cache(depts_loop, all_range_dates, daily_cache)
        sem_calendar = _dr_semester_for_department(week_dept) if week_dept else ''
        last_gwn = specs[-1][3]
        ws_combined = wb.create_sheet(title='Combined'[:31])
        _dr_write_combine_sheet_departments(
            ws_combined,
            depts_loop,
            all_range_dates,
            sel_phase,
            0,
            college_name,
            calendar_dept=week_dept,
            counts_override=counts_range,
            title_line1='WEEKLY COMBINE — COMBINED',
            subtitle_line3=(
                f'Week-1 through Week-{last_gwn} — Sem {sem_calendar} — '
                f'{_dr_week_dates_range_label(all_range_dates)}, {len(specs)} week(s)'
            ),
            hdr_lectures='Total lectures (range)',
            hdr_overall='Cumulative overall effective',
            doubt_requests_prefetch=doubt_all,
            project_requests_prefetch=project_all,
        )

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    fn = f'DR_weekly_combine_{timezone.now().strftime("%Y%m%d_%H%M")}.xlsx'
    response = HttpResponse(
        buf.getvalue(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    response['Content-Disposition'] = f'attachment; filename="{fn}"'
    return response


@login_required
def hod_doubt_request_review(request, pk):
    if request.method != 'POST' or not user_can_admin(request) or not is_hod(request):
        return redirect('core:hod_doubt_requests')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:hod_doubt_requests')
    dr = FacultyDoubtRequest.objects.filter(pk=pk, department=dept).first()
    if not dr or dr.status != FacultyDoubtRequest.STATUS_PENDING:
        messages.error(request, 'Request not found or already reviewed.')
        return redirect('core:hod_doubt_requests')
    action = request.POST.get('action')
    notes = (request.POST.get('notes') or '').strip()[:500]
    if action == 'accept':
        dr.status = FacultyDoubtRequest.STATUS_ACCEPTED
        dr.reviewed_at = timezone.now()
        dr.reviewed_by = request.user
        upd = ['status', 'reviewed_at', 'reviewed_by']
        if notes:
            dr.review_notes = notes
            upd.append('review_notes')
        dr.save(update_fields=upd)
        messages.success(request, 'Request accepted. It now counts as doubt solving.')
    elif action == 'reject':
        dr.status = FacultyDoubtRequest.STATUS_REJECTED
        dr.reviewed_at = timezone.now()
        dr.reviewed_by = request.user
        dr.review_notes = notes
        dr.save(update_fields=['status', 'reviewed_at', 'reviewed_by', 'review_notes'])
        messages.success(request, 'Request rejected.')
    else:
        messages.error(request, 'Invalid action.')
    return redirect('core:hod_doubt_requests')


@login_required
def hod_doubt_request_delete(request, pk):
    if request.method != 'POST' or not user_can_admin(request) or not is_hod(request):
        return redirect('core:hod_doubt_requests')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:hod_doubt_requests')
    dr = FacultyDoubtRequest.objects.filter(pk=pk, department=dept).first()
    if not dr:
        messages.error(request, 'Request not found.')
        return redirect('core:hod_doubt_requests')
    if dr.status == FacultyDoubtRequest.STATUS_PENDING:
        messages.error(
            request, 'Pending requests cannot be deleted here—use Accept or Reject.',
        )
        return redirect('core:hod_doubt_requests')
    dr.delete()
    messages.success(
        request,
        'Record removed permanently. It no longer appears in totals or Excel exports.',
    )
    return redirect('core:hod_doubt_requests')


@login_required
def hod_project_request_review(request, pk):
    if request.method != 'POST' or not user_can_admin(request) or not is_hod(request):
        return redirect('core:hod_project_requests')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:hod_project_requests')
    pr = FacultyProjectRequest.objects.filter(pk=pk, department=dept).first()
    if not pr or pr.status != FacultyProjectRequest.STATUS_PENDING:
        messages.error(request, 'Request not found or already reviewed.')
        return redirect('core:hod_project_requests')
    action = request.POST.get('action')
    notes = (request.POST.get('notes') or '').strip()[:500]
    if action == 'accept':
        pr.status = FacultyProjectRequest.STATUS_ACCEPTED
        pr.reviewed_at = timezone.now()
        pr.reviewed_by = request.user
        upd = ['status', 'reviewed_at', 'reviewed_by']
        if notes:
            pr.review_notes = notes
            upd.append('review_notes')
        pr.save(update_fields=upd)
        messages.success(request, 'Request accepted. Actual time now counts as effective project time.')
    elif action == 'reject':
        pr.status = FacultyProjectRequest.STATUS_REJECTED
        pr.reviewed_at = timezone.now()
        pr.reviewed_by = request.user
        pr.review_notes = notes
        pr.save(update_fields=['status', 'reviewed_at', 'reviewed_by', 'review_notes'])
        messages.success(request, 'Request rejected.')
    else:
        messages.error(request, 'Invalid action.')
    return redirect('core:hod_project_requests')


@login_required
def hod_project_request_delete(request, pk):
    if request.method != 'POST' or not user_can_admin(request) or not is_hod(request):
        return redirect('core:hod_project_requests')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:hod_project_requests')
    pr = FacultyProjectRequest.objects.filter(pk=pk, department=dept).first()
    if not pr:
        messages.error(request, 'Request not found.')
        return redirect('core:hod_project_requests')
    if pr.status == FacultyProjectRequest.STATUS_PENDING:
        messages.error(
            request, 'Pending requests cannot be deleted here—use Accept or Reject.',
        )
        return redirect('core:hod_project_requests')
    pr.delete()
    messages.success(
        request,
        'Record removed permanently. It no longer appears in totals or Excel exports.',
    )
    return redirect('core:hod_project_requests')


@login_required
def hod_extra_lecture_requests(request):
    """List pending/recent requests for this HOD’s department only (role_profile.department)."""
    if not user_can_admin(request) or not is_hod(request):
        messages.error(request, 'Only HOD can access extra lecture requests.')
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:admin_dashboard')
    if not getattr(dept, 'faculty_show_extra_lecture_requests', True):
        messages.error(
            request,
            'Extra lecture requests are turned off for this department. Enable them under Management → Faculty portal.',
        )
        return redirect('core:admin_dashboard')
    pending = list(
        ExtraLectureRequest.objects.filter(department=dept, status=ExtraLectureRequest.STATUS_PENDING)
        .select_related('requested_by', 'faculty', 'batch', 'subject')
        .order_by('date', 'time_slot', 'pk')
    )
    recent = list(
        ExtraLectureRequest.objects.filter(department=dept)
        .exclude(status=ExtraLectureRequest.STATUS_PENDING)
        .select_related('requested_by', 'faculty', 'batch', 'subject', 'reviewed_by')
        .order_by('-reviewed_at', '-pk')[:80]
    )
    ctx = {
        'department': dept,
        'pending': pending,
        'recent': recent,
    }
    return render(request, 'core/admin/hod_extra_lecture_requests.html', ctx)


@login_required
def hod_extra_lecture_request_review(request, pk):
    if request.method != 'POST' or not user_can_admin(request) or not is_hod(request):
        return redirect('core:hod_extra_lecture_requests')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:hod_extra_lecture_requests')
    if not getattr(dept, 'faculty_show_extra_lecture_requests', True):
        messages.error(
            request,
            'Extra lecture requests are turned off for this department. Enable them under Management → Faculty portal.',
        )
        return redirect('core:admin_dashboard')
    r = ExtraLectureRequest.objects.filter(pk=pk, department=dept).select_related('batch', 'subject', 'faculty').first()
    if not r or r.status != ExtraLectureRequest.STATUS_PENDING:
        messages.error(request, 'Request not found or already reviewed.')
        return redirect('core:hod_extra_lecture_requests')
    action = request.POST.get('action')
    notes = (request.POST.get('notes') or '').strip()[:500]
    if action == 'approve':
        batch_ids = r.all_batch_ids_ordered()
        for bid in batch_ids:
            existing = ExtraLecture.objects.filter(date=r.date, batch_id=bid, time_slot=r.time_slot).first()
            if existing and (existing.faculty_id != r.faculty_id or existing.subject_id != r.subject_id):
                messages.error(
                    request,
                    'This slot already has an extra lecture with different faculty/subject for one of the batches. Resolve in Add Extra Lecture first.',
                )
                return redirect('core:hod_extra_lecture_requests')
        uid = uuid4()
        primary_el = None
        for bid in batch_ids:
            b = Batch.objects.filter(pk=bid, department=dept).first()
            if not b:
                messages.error(request, 'Invalid batch on this request.')
                return redirect('core:hod_extra_lecture_requests')
            el, _ = ExtraLecture.objects.update_or_create(
                date=r.date,
                batch=b,
                time_slot=r.time_slot,
                defaults={
                    'subject': r.subject,
                    'faculty': r.faculty,
                    'room_number': r.room_number or '',
                    'linked_group_id': uid,
                },
            )
            if bid == r.batch_id:
                primary_el = el
        r.extra_lecture = primary_el
        r.linked_group_id = uid
        r.status = ExtraLectureRequest.STATUS_APPROVED
        r.reviewed_at = timezone.now()
        r.reviewed_by = request.user
        if notes:
            r.review_notes = notes
        r.save(
            update_fields=[
                'extra_lecture',
                'linked_group_id',
                'status',
                'reviewed_at',
                'reviewed_by',
                'review_notes',
            ]
        )
        messages.success(request, 'Approved. Extra lecture is active (attendance, Daily Report, DR load, compile).')
    elif action == 'reject':
        r.status = ExtraLectureRequest.STATUS_REJECTED
        r.reviewed_at = timezone.now()
        r.reviewed_by = request.user
        r.review_notes = notes
        r.save(update_fields=['status', 'reviewed_at', 'reviewed_by', 'review_notes'])
        messages.success(request, 'Request rejected.')
    else:
        messages.error(request, 'Invalid action.')
    return redirect('core:hod_extra_lecture_requests')


@login_required
def hod_doubt_reports_excel(request):
    if not user_can_admin(request) or not is_hod(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:admin_dashboard')
    report = (request.GET.get('report') or 'full').lower()
    thin = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin'),
    )
    hdr_font = Font(bold=True)

    def _detail_sheet(ws):
        ws.append([
            'Request ID', 'Status', 'Faculty', 'Date', 'Batches', 'Phase', 'Week in phase', 'Global week',
            'Start', 'End', 'Location', 'Effective hours (DS)', '# Students', 'Enrollment numbers', 'Names', 'Phones',
            'Reviewed at', 'Notes',
        ])
        for c in ws[1]:
            c.font = hdr_font
            c.border = thin
        qs = (
            FacultyDoubtRequest.objects.filter(department=dept)
            .select_related('faculty', 'batch')
            .prefetch_related('batches', 'student_lines__student')
            .order_by('-date', '-pk')
        )
        for dr in qs:
            phase, wi = _doubt_date_phase_week(dept, dr.date)
            gw = _doubt_global_week_for_date(dept, dr.date)
            lines = list(dr.student_lines.all())
            enroll_ids = ', '.join(
                ((x.student.enrollment_no or '').strip() or str(x.student.roll_no or '').strip() or '—')
                for x in lines
            )
            names = ', '.join(x.student.name for x in lines)
            phones = ', '.join((x.student.student_phone_number or '').strip() or '—' for x in lines)
            ws.append([
                dr.pk,
                dr.get_status_display(),
                dr.faculty.short_name,
                dr.date.isoformat(),
                dr.batches_label(),
                phase or '—',
                (wi + 1) if wi is not None else '—',
                gw if gw is not None else '—',
                dr.start_time.strftime('%H:%M'),
                dr.end_time.strftime('%H:%M'),
                (dr.location or '').strip() or '—',
                round(dr.nominal_ds_hours(), 2),
                len(lines),
                enroll_ids,
                names,
                phones,
                dr.reviewed_at.strftime('%Y-%m-%d %H:%M') if dr.reviewed_at else '',
                dr.review_notes or '',
            ])
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for c in row:
                c.border = thin
        for col in range(1, 19):
            ws.column_dimensions[get_column_letter(col)].width = 14
        ws.column_dimensions['O'].width = 28

    def _doubt_accepted_qs():
        return list(
            FacultyDoubtRequest.objects.filter(
                department=dept, status=FacultyDoubtRequest.STATUS_ACCEPTED
            ).select_related('faculty').prefetch_related('batches', 'student_lines__student')
        )

    def _write_doubt_detail_block(ws, r, title_text, week_dates, accepted_all, thin_local, hdr_fill_blue, hdr_w, title_f, sub_f):
        """Write one week’s detail table; return (next_row, week_effective_sum)."""
        detail_ncol = 12
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=detail_ncol)
        c0 = ws.cell(r, 1, value=title_text)
        c0.font = title_f
        c0.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        r += 1
        headers = [
            'Faculty', 'Date', 'Batches', 'Start', 'End', 'Location', 'Clock (min)', 'Effective hours',
            'Enrollment numbers', 'Student names', 'Phone numbers', '# Students',
        ]
        for col, h in enumerate(headers, 1):
            c = ws.cell(r, col, value=h)
            c.font = hdr_w
            c.fill = hdr_fill_blue
            c.border = thin_local
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        r += 1
        week_set = set(week_dates)
        week_reqs = [dr for dr in accepted_all if dr.date in week_set]
        week_reqs.sort(key=lambda x: (x.faculty.short_name.lower(), x.date, x.pk))
        week_sum = 0.0
        for dr in week_reqs:
            lines = list(dr.student_lines.all())
            enroll_ids = ', '.join(
                ((x.student.enrollment_no or '').strip() or str(x.student.roll_no or '').strip() or '—')
                for x in lines
            )
            names = ', '.join(x.student.name for x in lines)
            phones = ', '.join((x.student.student_phone_number or '').strip() or '—' for x in lines)
            nh = dr.nominal_ds_hours()
            week_sum += nh
            cm = round(dr.duration_minutes(), 1)
            vals = [
                dr.faculty.short_name,
                dr.date.isoformat(),
                dr.batches_label(),
                dr.start_time.strftime('%H:%M'),
                dr.end_time.strftime('%H:%M'),
                (dr.location or '').strip() or '—',
                cm,
                round(nh, 2),
                enroll_ids,
                names,
                phones,
                len(lines),
            ]
            for col, val in enumerate(vals, 1):
                c = ws.cell(r, col, value=val)
                c.border = thin_local
                if col in (7, 8, 12):
                    c.alignment = Alignment(horizontal='right', vertical='center')
            r += 1
        if not week_reqs:
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=detail_ncol)
            c = ws.cell(r, 1, value='No accepted doubt sessions in this week.')
            c.font = Font(italic=True, color='666666')
            r += 1
        for col in range(1, detail_ncol + 1):
            ws.cell(r, col).border = thin_local
        ws.cell(r, 1, value='Week subtotal — effective hours (DS):').font = sub_f
        ws.cell(r, 8, value=round(week_sum, 2)).font = sub_f
        r += 2
        return r, week_sum

    def _phase_sheet(ws, phase):
        weeks = _compile_phase_weeks_date_objects(dept, phase)
        if not weeks:
            ws.cell(1, 1, f'No lecture weeks in {phase} — set term phase dates for this department.')
            return
        accepted = _doubt_accepted_qs()
        hdr_fill_blue = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
        hdr_w = Font(bold=True, color='FFFFFF', size=10)
        title_f = Font(bold=True, size=11)
        sub_f = Font(bold=True)
        r = 1
        for wi, week_dates in enumerate(weeks):
            if not week_dates:
                continue
            wn = wi + 1
            dmin, dmax = min(week_dates), max(week_dates)
            title = (
                f'Week {wn} — lecture days: {dmin.strftime("%d-%b-%Y")} → {dmax.strftime("%d-%b-%Y")} '
                f'({len(week_dates)} day(s)) — detail (60 min clock = 0.5 effective h)'
            )
            r, _ = _write_doubt_detail_block(ws, r, title, week_dates, accepted, thin, hdr_fill_blue, hdr_w, title_f, sub_f)
        date_to_wi = {}
        for wi, dates in enumerate(weeks):
            for d0 in dates:
                date_to_wi[d0] = wi
        nweeks = len(weeks)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max(nweeks + 2, 3))
        ws.cell(r, 1, value=f'Summary — {phase}: faculty × week (effective hours)').font = title_f
        r += 1
        header = ['Faculty'] + [f'Week {i + 1}' for i in range(nweeks)] + [f'Total ({phase})']
        for col, h in enumerate(header, 1):
            c = ws.cell(r, col, value=h)
            c.font = hdr_font
            c.border = thin
        r += 1
        facs = list(Faculty.objects.filter(department=dept).order_by('full_name'))
        by_fac = defaultdict(list)
        for dr in accepted:
            by_fac[dr.faculty_id].append(dr)
        col_totals = [0.0] * nweeks
        for fac in facs:
            wsum = [0.0] * nweeks
            for dr in by_fac.get(fac.id, []):
                wi = date_to_wi.get(dr.date)
                if wi is not None and 0 <= wi < nweeks:
                    h = dr.nominal_ds_hours()
                    wsum[wi] += h
            for i in range(nweeks):
                col_totals[i] += wsum[i]
            ftot = round(sum(wsum), 2)
            fac_row = [fac.short_name] + [round(x, 2) if x else '' for x in wsum] + [ftot]
            for col, val in enumerate(fac_row, 1):
                ws.cell(r, col, value=val).border = thin
            r += 1
        for col in range(1, nweeks + 3):
            ws.cell(r, col).border = thin
        ws.cell(r, 1, value='ALL FACULTIES — week totals (effective h)').font = sub_f
        for i in range(nweeks):
            ws.cell(r, i + 2, value=round(col_totals[i], 2)).font = sub_f
        ws.cell(r, nweeks + 2, value=round(sum(col_totals), 2)).font = sub_f
        r += 1
        ws.column_dimensions['A'].width = 12
        ws.column_dimensions['B'].width = 12
        ws.column_dimensions['C'].width = 14
        ws.column_dimensions['G'].width = 12
        ws.column_dimensions['H'].width = 22
        ws.column_dimensions['I'].width = 28
        ws.column_dimensions['J'].width = 22

    def _semester_sheet(ws):
        dmap = _build_date_to_week_map(dept)
        if not dmap:
            ws.cell(1, 1, 'Set term phases to generate semester summary.')
            return
        max_gw = max(dmap.values())
        gw_to_dates = defaultdict(list)
        for d0, gw in dmap.items():
            gw_to_dates[gw].append(d0)
        for gw in gw_to_dates:
            gw_to_dates[gw] = sorted(gw_to_dates[gw])
        accepted = _doubt_accepted_qs()
        hdr_fill_blue = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
        hdr_w = Font(bold=True, color='FFFFFF', size=10)
        title_f = Font(bold=True, size=11)
        sub_f = Font(bold=True)
        r = 1
        for gw in range(1, max_gw + 1):
            dates = gw_to_dates.get(gw, [])
            if not dates:
                continue
            dmin, dmax = dates[0], dates[-1]
            title = (
                f'Global week W{gw} — {dmin.strftime("%d-%b-%Y")} → {dmax.strftime("%d-%b-%Y")} '
                f'({len(dates)} lecture day(s)) — detail (60 min clock = 0.5 effective h)'
            )
            r, _ = _write_doubt_detail_block(ws, r, title, dates, accepted, thin, hdr_fill_blue, hdr_w, title_f, sub_f)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max(max_gw + 2, 3))
        ws.cell(r, 1, value='Summary — full semester: faculty × global week (effective hours)').font = title_f
        r += 1
        header = ['Faculty'] + [f'W{i}' for i in range(1, max_gw + 1)] + ['Total DS effective']
        for col, h in enumerate(header, 1):
            c = ws.cell(r, col, value=h)
            c.font = hdr_font
            c.border = thin
        r += 1
        facs = list(Faculty.objects.filter(department=dept).order_by('full_name'))
        by_fac = defaultdict(list)
        for dr in accepted:
            by_fac[dr.faculty_id].append(dr)
        col_totals = [0.0] * max_gw
        for fac in facs:
            parts = [0.0] * max_gw
            for dr in by_fac.get(fac.id, []):
                gw = dmap.get(dr.date)
                if gw and 1 <= gw <= max_gw:
                    h = dr.nominal_ds_hours()
                    parts[gw - 1] += h
            for i in range(max_gw):
                col_totals[i] += parts[i]
            tot = round(sum(parts), 2)
            fac_row = [fac.short_name] + [round(x, 2) if x else '' for x in parts] + [tot]
            for col, val in enumerate(fac_row, 1):
                ws.cell(r, col, value=val).border = thin
            r += 1
        for col in range(1, max_gw + 3):
            ws.cell(r, col).border = thin
        ws.cell(r, 1, value='ALL FACULTIES — week totals (effective h)').font = sub_f
        for i in range(max_gw):
            ws.cell(r, i + 2, value=round(col_totals[i], 2)).font = sub_f
        ws.cell(r, max_gw + 2, value=round(sum(col_totals), 2)).font = sub_f
        r += 1
        for col_letter, w in zip(
            'ABCDEFGHIJKL',
            (12, 12, 14, 8, 8, 18, 10, 12, 22, 28, 22, 10),
        ):
            ws.column_dimensions[col_letter].width = w

    wb = Workbook()
    if report == 'semester':
        wb.remove(wb.active)
        ws = wb.create_sheet('Semester_DS')
        _semester_sheet(ws)
    elif report == 'phase':
        ph = (request.GET.get('phase') or 'T1').upper()
        if ph not in ('T1', 'T2', 'T3', 'T4'):
            ph = 'T1'
        wb.remove(wb.active)
        ws = wb.create_sheet(f'DS_{ph}'[:31])
        _phase_sheet(ws, ph)
    else:
        ws0 = wb.active
        ws0.title = 'Detail'
        _detail_sheet(ws0)
        for ph in ('T1', 'T2', 'T3', 'T4'):
            wsp = wb.create_sheet(f'DS_{ph}'[:31])
            _phase_sheet(wsp, ph)
        wss = wb.create_sheet('Semester_DS')
        _semester_sheet(wss)

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    safe_dept = re.sub(r'[^\w\-.]+', '_', (dept.name or 'dept'))[:60]
    fname = f'Doubt_Solving_{safe_dept}_{report}_{timezone.localdate().isoformat()}.xlsx'
    resp = HttpResponse(
        bio.getvalue(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    resp['Content-Disposition'] = f'attachment; filename="{fname}"'
    return resp


@login_required
def faculty_report_excel(request):
    """Export attendance sheet for one date + batch in same format as old project (Roll No, Name, date row, Lect row, P/A with red A, borders)."""
    if not user_can_faculty(request):
        return redirect('core:faculty_dashboard')
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        return redirect('core:faculty_dashboard')
    date_str = request.GET.get('date')
    batch_id = request.GET.get('batch_id')
    if not date_str or not batch_id:
        messages.error(request, 'Select date and batch.')
        return redirect('core:faculty_attendance_entry')
    try:
        selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
    except Exception:
        return redirect('core:faculty_attendance_entry')
    batch = Batch.objects.filter(pk=batch_id, department=dept).first()
    if not batch:
        return redirect('core:faculty_attendance_entry')
    weekday = selected_date.strftime('%A')
    cancelled_set = get_cancelled_lectures_set(dept)
    all_slots = [s for s in _effective_slots_for_faculty_on_date(faculty, dept, selected_date) if s.batch_id == batch.id and s.day == weekday]
    all_slots = sorted(all_slots, key=lambda s: s.time_slot or '')
    slots = [s for s in all_slots if (selected_date, batch.id, s.time_slot) not in cancelled_set]
    pf_ids = faculty_ids_equivalent_for_portal(faculty)
    atts = FacultyAttendance.objects.filter(
        faculty_id__in=pf_ids, date=selected_date, batch=batch
    ).order_by('lecture_slot')
    att_map = {a.lecture_slot: set(x.strip() for x in (a.absent_roll_numbers or '').split(',') if x.strip()) for a in atts}
    students = list(Student.objects.filter(department=dept, batch=batch).annotate(roll_no_int=Cast('roll_no', IntegerField())).order_by('roll_no_int', 'roll_no'))

    wb = Workbook()
    ws = wb.active
    ws.title = (f'{batch.name} {date_str}')[:31]

    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    red_font = Font(color='FF0000')
    # Use explicit style instances (not cell.fill/cell.font) to avoid openpyxl StyleProxy unhashable error
    date_fill = PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid')
    date_font = Font(bold=True, color='FFFFFF')
    date_align = Alignment(horizontal='center', vertical='center')
    header_font = Font(bold=True)

    # Row 1: Roll No, Student Name, then date (merged) over all lecture columns
    ws.cell(row=1, column=1, value='Roll No').font = header_font
    ws.cell(row=1, column=2, value='Student Name').font = header_font
    n_lec = max(len(slots), 1)
    if n_lec > 1:
        ws.merge_cells(start_row=1, start_column=3, end_row=1, end_column=2 + n_lec)
    for c in range(1, 3):
        ws.cell(1, c).border = thin_border
    for c in range(3, 3 + n_lec):
        cell = ws.cell(row=1, column=c, value=selected_date.strftime('%d-%b') if c == 3 else None)
        cell.border = thin_border
        cell.fill = date_fill
        cell.font = date_font
        cell.alignment = date_align

    # Row 2: blank A,B; actual time_slot label + subject per column
    lect_fill = PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid')
    lect_font = Font(bold=True, color='FFFFFF')
    lect_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    for c in range(1, 3):
        ws.cell(row=2, column=c, value='').border = thin_border
    for i, slot in enumerate(slots, start=1):
        fac, subj = get_faculty_subject_for_slot(selected_date, batch, slot.time_slot)
        subj_name = subj.name if subj else (slot.subject.name if slot.subject else 'N/A')
        lect_label = _lecture_label_for_slot(dept, batch, selected_date, slot.time_slot, i)
        cell = ws.cell(row=2, column=2 + i, value=f'{lect_label}\n{subj_name}')
        cell.alignment = lect_align
        cell.fill = lect_fill
        cell.font = lect_font
        cell.border = thin_border
    if not slots:
        ws.cell(row=2, column=3, value='').border = thin_border

    # Data rows: roll_no, name, then P/A per lecture
    for idx, s in enumerate(students, start=3):
        ws.cell(row=idx, column=1, value=s.roll_no).border = thin_border
        ws.cell(row=idx, column=2, value=s.name).border = thin_border
        str_roll = str(s.roll_no)
        for i, slot in enumerate(slots, start=1):
            is_absent = str_roll in att_map.get(slot.time_slot, set())
            cell = ws.cell(row=idx, column=2 + i, value='A' if is_absent else 'P')
            cell.border = thin_border
            if is_absent:
                cell.font = red_font

    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 20
    for c in range(3, 3 + n_lec):
        ws.column_dimensions[get_column_letter(c)].width = 12
    ws.freeze_panes = 'C3'

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    resp = HttpResponse(bio.getvalue(), content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename=Attendance_{batch.name}_{date_str}.xlsx'
    return resp


@login_required
def faculty_batchwise_attendance_excel(request):
    """Export batchwise attendance for faculty: all dates up to today, lecture-wise, faculty's lectures only."""
    if not user_can_faculty(request):
        return redirect('core:faculty_dashboard')
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        return redirect('core:faculty_dashboard')
    batch_id = request.GET.get('batch')
    if not batch_id:
        messages.error(request, 'Select a batch.')
        return redirect('core:faculty_dashboard')
    batch = Batch.objects.filter(pk=batch_id, department=dept).first()
    if not batch:
        messages.error(request, 'Invalid batch.')
        return redirect('core:faculty_dashboard')
    pf_ids = list(faculty_ids_equivalent_for_portal(faculty))
    # Verify faculty teaches this batch
    if not ScheduleSlot.objects.filter(faculty_id__in=pf_ids, batch=batch).exists():
        messages.error(request, 'You do not teach this batch.')
        return redirect('core:faculty_dashboard')
    from datetime import date as date_type
    today = date_type.today()
    atts = FacultyAttendance.objects.filter(
        faculty_id__in=pf_ids, batch=batch, date__lte=today
    ).order_by('date', 'lecture_slot')
    if not atts.exists():
        messages.error(request, f'No attendance marked yet for batch {batch.name}.')
        return redirect('core:faculty_dashboard')
    # Build date -> [(lecture_slot, subject_name), ...] ordered by slot
    date_slots = defaultdict(list)
    seen = set()
    for a in atts:
        key = (a.date, a.lecture_slot)
        if key in seen:
            continue
        seen.add(key)
        fac, subj = get_faculty_subject_for_slot(a.date, batch, a.lecture_slot)
        subj_name = subj.name if subj else 'N/A'
        date_slots[a.date].append((a.lecture_slot, subj_name))
    for d in date_slots:
        date_slots[d].sort(key=lambda x: x[0] or '')
    dates_sorted = sorted(date_slots.keys())
    att_map = {}
    for a in atts:
        key = (a.date, a.lecture_slot)
        att_map[key] = set(x.strip() for x in (a.absent_roll_numbers or '').split(',') if x.strip())
    students = list(
        Student.objects.filter(department=dept, batch=batch)
        .select_related('mentor')
        .annotate(roll_no_int=Cast('roll_no', IntegerField()))
        .order_by('roll_no_int', 'roll_no')
    )
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    red_font = Font(color='FF0000', bold=True)
    absent_fill = PatternFill(start_color='FFCCCB', end_color='FFCCCB', fill_type='solid')  # light red
    date_align = Alignment(horizontal='center', vertical='center')
    header_font = Font(bold=True)
    corner_label_fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    corner_label_font = Font(bold=True, color='404040')
    date_to_week = _build_date_to_week_map(dept)
    wb = Workbook()
    ws = wb.active
    ws.title = (f'{batch.name} Attendance')[:31]
    col = 5
    col_ranges = []
    for d in dates_sorted:
        slots = date_slots[d]
        n = len(slots)
        if n == 0:
            continue
        start_col = col
        end_col = col + n - 1
        col_ranges.append((d, slots, start_col, end_col))
        col = end_col + 1
    for r, label in ((1, 'Week No.'), (2, 'Sq.No.'), (3, 'Date'), (4, 'Lec.')):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        cell = ws.cell(row=r, column=1, value=label)
        cell.font = corner_label_font
        cell.fill = corner_label_fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = thin_border
        for c in range(2, 5):
            ws.cell(row=r, column=c).border = thin_border
    week_spans = []
    curr_week, curr_start, curr_end = None, None, None
    for d, slots, start_col, end_col in col_ranges:
        w = date_to_week.get(d) or 0
        if curr_week == w and curr_end is not None:
            curr_end = end_col
        else:
            if curr_week is not None:
                week_spans.append((curr_week, curr_start, curr_end))
            curr_week, curr_start, curr_end = w, start_col, end_col
    if curr_week is not None:
        week_spans.append((curr_week, curr_start, curr_end))
    week_to_palette_idx = {}
    for w, sc, ec in week_spans:
        if w not in week_to_palette_idx:
            week_to_palette_idx[w] = len(week_to_palette_idx)
    for w, sc, ec in week_spans:
        st = _batchwise_week_style(week_to_palette_idx[w])
        if sc < ec:
            ws.merge_cells(start_row=1, start_column=sc, end_row=1, end_column=ec)
        cell = ws.cell(row=1, column=sc, value=f'Week {w}' if w else '')
        cell.border = thin_border
        cell.fill = st['head_fill']
        cell.font = st['head_font']
        cell.alignment = date_align
        for c in range(sc, ec + 1):
            ws.cell(1, c).border = thin_border
    g = 0
    for d, slots, start_col, end_col in col_ranges:
        wk = date_to_week.get(d) or 0
        st = _batchwise_week_style(week_to_palette_idx.get(wk, 0))
        for i, (slot, _subj_name) in enumerate(slots):
            g += 1
            c = start_col + i
            cell = ws.cell(row=2, column=c, value=g)
            cell.border = thin_border
            cell.fill = st['sq_fill']
            cell.font = st['sq_font']
            cell.alignment = date_align
    for d, slots, start_col, end_col in col_ranges:
        wk = date_to_week.get(d) or 0
        st = _batchwise_week_style(week_to_palette_idx.get(wk, 0))
        for i, (slot, _subj_name) in enumerate(slots):
            c = start_col + i
            cell = ws.cell(row=3, column=c, value=d.strftime('%d-%b'))
            cell.border = thin_border
            cell.fill = st['date_fill']
            cell.font = st['date_font']
            cell.alignment = date_align
    for d, slots, start_col, end_col in col_ranges:
        wk = date_to_week.get(d) or 0
        st = _batchwise_week_style(week_to_palette_idx.get(wk, 0))
        for i, (slot, _subj_name) in enumerate(slots):
            c = start_col + i
            lect_num = _lecture_display_number(dept, batch, d, slot, i + 1)
            cell = ws.cell(row=4, column=c, value=lect_num)
            cell.border = thin_border
            cell.fill = st['lec_fill']
            cell.font = st['lec_font']
            cell.alignment = date_align
    header_row = 5
    ws.cell(row=header_row, column=1, value='Roll No').font = header_font
    ws.cell(row=header_row, column=2, value='Student Name').font = header_font
    ws.cell(row=header_row, column=3, value='Enrollment').font = header_font
    ws.cell(row=header_row, column=4, value='Mentor Name').font = header_font
    for c in range(1, 5):
        ws.cell(header_row, c).border = thin_border
    data_start = 6
    for idx, s in enumerate(students, start=data_start):
        ws.cell(row=idx, column=1, value=s.roll_no).border = thin_border
        ws.cell(row=idx, column=2, value=s.name).border = thin_border
        ws.cell(row=idx, column=3, value=s.enrollment_no or '').border = thin_border
        ws.cell(row=idx, column=4, value=(s.mentor.short_name if s.mentor else '') or '').border = thin_border
        str_roll = str(s.roll_no)
        for d, slots, start_col, end_col in col_ranges:
            for i, (slot, _) in enumerate(slots):
                c = start_col + i
                is_absent = str_roll in att_map.get((d, slot), set())
                cell = ws.cell(row=idx, column=c, value='' if is_absent else s.roll_no)
                cell.border = thin_border
                if is_absent:
                    cell.font = red_font
                    cell.fill = absent_fill
    total_row = data_start + len(students)
    total_font = Font(bold=True)
    total_fill = PatternFill(start_color='E8F4EA', end_color='E8F4EA', fill_type='solid')  # light green
    ws.cell(row=total_row, column=1, value='Total Present').font = total_font
    for c in range(2, 5):
        ws.cell(total_row, c, value='').font = total_font
    for c in range(1, 5):
        ws.cell(total_row, c).border = thin_border
        ws.cell(total_row, c).fill = total_fill
    for d, slots, start_col, end_col in col_ranges:
        for i, (slot, _) in enumerate(slots):
            c = start_col + i
            present_count = sum(
                1 for s in students
                if str(s.roll_no) not in att_map.get((d, slot), set())
            )
            cell = ws.cell(row=total_row, column=c, value=present_count)
            cell.border = thin_border
            cell.fill = total_fill
            cell.font = total_font
    ws.column_dimensions['A'].width = 10
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 16
    ws.column_dimensions['D'].width = 14
    for d, slots, start_col, end_col in col_ranges:
        for c in range(start_col, end_col + 1):
            ws.column_dimensions[get_column_letter(c)].width = 10
    ws.freeze_panes = 'E6'
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    fname = f'Batchwise_Attendance_{batch.name}_{today:%Y-%m-%d}.xlsx'
    resp = HttpResponse(bio.getvalue(), content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename={fname}'
    return resp


def _write_batchwise_subject_sheet(ws, batch, subject_name, date_slots_list, students, att_map, styles, date_to_week=None):
    """One sheet per subject: layered headers (Week no., Sq.No. 1..N, dates per column, lecture numbers), then Roll No row — same as faculty batchwise."""
    thin_border = styles['thin_border']
    red_font = styles['red_font']
    absent_fill = styles['absent_fill']
    date_fill = styles['date_fill']
    date_font = styles['date_font']
    date_align = styles['date_align']
    header_font = styles['header_font']
    total_font = styles['total_font']
    total_fill = styles['total_fill']
    lect_align = styles['lect_align']
    lect_fill = styles['lect_fill']
    lect_font = styles['lect_font']
    dept_for_batch = batch.department
    corner_label_fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    corner_label_font = Font(bold=True, color='404040')
    col = 5
    col_ranges = []
    for d, slots in date_slots_list:
        n = len(slots)
        if n == 0:
            continue
        start_col, end_col = col, col + n - 1
        col_ranges.append((d, slots, start_col, end_col))
        col = end_col + 1
    if not date_to_week:
        base_row = 1
        ws.cell(row=base_row, column=1, value='Roll No').font = header_font
        ws.cell(row=base_row, column=2, value='Student Name').font = header_font
        ws.cell(row=base_row, column=3, value='Enrollment').font = header_font
        ws.cell(row=base_row, column=4, value='Mentor Name').font = header_font
        for c in range(1, 5):
            ws.cell(base_row, c).border = thin_border
        col = 5
        col_ranges.clear()
        for d, slots in date_slots_list:
            n = len(slots)
            if n == 0:
                continue
            start_col, end_col = col, col + n - 1
            col_ranges.append((d, slots, start_col, end_col))
            if n > 1:
                ws.merge_cells(start_row=base_row, start_column=start_col, end_row=base_row, end_column=end_col)
            cell = ws.cell(row=base_row, column=start_col, value=d.strftime('%d-%b'))
            cell.border, cell.fill, cell.font, cell.alignment = thin_border, date_fill, date_font, date_align
            for i in range(1, n):
                ws.cell(base_row, start_col + i).border = thin_border
            col = end_col + 1
        for c in range(1, 5):
            ws.cell(row=base_row + 1, column=c, value='').border = thin_border
        for d, slots, start_col, end_col in col_ranges:
            for i, (slot, _) in enumerate(slots):
                c = start_col + i
                lect_label = _lecture_label_for_slot(dept_for_batch, batch, d, slot, i + 1)
                cell = ws.cell(row=base_row + 1, column=c, value=f'{lect_label}\n{subject_name}')
                cell.alignment, cell.fill, cell.font, cell.border = lect_align, lect_fill, lect_font, thin_border
        data_start = base_row + 2
    else:
        for r, label in ((1, 'Week No.'), (2, 'Sq.No.'), (3, 'Date'), (4, 'Lec.')):
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
            cell = ws.cell(row=r, column=1, value=label)
            cell.font = corner_label_font
            cell.fill = corner_label_fill
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = thin_border
            for c in range(2, 5):
                ws.cell(row=r, column=c).border = thin_border
        week_spans = []
        curr_week, curr_start, curr_end = None, None, None
        for d, slots, start_col, end_col in col_ranges:
            w = date_to_week.get(d)
            if w is None:
                w = 0
            if curr_week == w and curr_end is not None:
                curr_end = end_col
            else:
                if curr_week is not None:
                    week_spans.append((curr_week, curr_start, curr_end))
                curr_week, curr_start, curr_end = w, start_col, end_col
        if curr_week is not None:
            week_spans.append((curr_week, curr_start, curr_end))
        week_to_palette_idx = {}
        for w, sc, ec in week_spans:
            if w not in week_to_palette_idx:
                week_to_palette_idx[w] = len(week_to_palette_idx)
        for w, sc, ec in week_spans:
            st = _batchwise_week_style(week_to_palette_idx[w])
            if sc < ec:
                ws.merge_cells(start_row=1, start_column=sc, end_row=1, end_column=ec)
            cell = ws.cell(row=1, column=sc, value=f'Week {w}' if w else '')
            cell.border = thin_border
            cell.fill = st['head_fill']
            cell.font = st['head_font']
            cell.alignment = date_align
            for c in range(sc, ec + 1):
                ws.cell(1, c).border = thin_border
        g = 0
        for d, slots, start_col, end_col in col_ranges:
            wk = date_to_week.get(d)
            if wk is None:
                wk = 0
            st = _batchwise_week_style(week_to_palette_idx.get(wk, 0))
            for i, (slot, _sn) in enumerate(slots):
                g += 1
                c = start_col + i
                cell = ws.cell(row=2, column=c, value=g)
                cell.border = thin_border
                cell.fill = st['sq_fill']
                cell.font = st['sq_font']
                cell.alignment = date_align
        for d, slots, start_col, end_col in col_ranges:
            wk = date_to_week.get(d)
            if wk is None:
                wk = 0
            st = _batchwise_week_style(week_to_palette_idx.get(wk, 0))
            for i, (slot, _sn) in enumerate(slots):
                c = start_col + i
                cell = ws.cell(row=3, column=c, value=d.strftime('%d-%b'))
                cell.border = thin_border
                cell.fill = st['date_fill']
                cell.font = st['date_font']
                cell.alignment = date_align
        for d, slots, start_col, end_col in col_ranges:
            wk = date_to_week.get(d)
            if wk is None:
                wk = 0
            st = _batchwise_week_style(week_to_palette_idx.get(wk, 0))
            for i, (slot, _sn) in enumerate(slots):
                c = start_col + i
                lect_num = _lecture_display_number(dept_for_batch, batch, d, slot, i + 1)
                cell = ws.cell(row=4, column=c, value=lect_num)
                cell.border = thin_border
                cell.fill = st['lec_fill']
                cell.font = st['lec_font']
                cell.alignment = date_align
        header_row = 5
        ws.cell(row=header_row, column=1, value='Roll No').font = header_font
        ws.cell(row=header_row, column=2, value='Student Name').font = header_font
        ws.cell(row=header_row, column=3, value='Enrollment').font = header_font
        ws.cell(row=header_row, column=4, value='Mentor Name').font = header_font
        for c in range(1, 5):
            ws.cell(header_row, c).border = thin_border
        data_start = 6
    for idx, s in enumerate(students, start=data_start):
        ws.cell(row=idx, column=1, value=s.roll_no).border = thin_border
        ws.cell(row=idx, column=2, value=s.name).border = thin_border
        ws.cell(row=idx, column=3, value=s.enrollment_no or '').border = thin_border
        ws.cell(row=idx, column=4, value=(s.mentor.short_name if s.mentor else '') or '').border = thin_border
        str_roll = str(s.roll_no)
        for d, slots, start_col, end_col in col_ranges:
            for ii, (slot, _) in enumerate(slots):
                cc = start_col + ii
                is_absent = str_roll in att_map.get((d, slot), set())
                cell = ws.cell(row=idx, column=cc, value='' if is_absent else s.roll_no)
                cell.border = thin_border
                if is_absent:
                    cell.font = red_font
                    cell.fill = absent_fill
    total_row = data_start + len(students)
    ws.cell(row=total_row, column=1, value='Total Present').font = total_font
    for c in range(2, 5):
        ws.cell(total_row, c, value='').font = total_font
    for c in range(1, 5):
        ws.cell(total_row, c).border = thin_border
        ws.cell(total_row, c).fill = total_fill
    for d, slots, start_col, end_col in col_ranges:
        for ii, (slot, _) in enumerate(slots):
            cc = start_col + ii
            present_count = sum(1 for st in students if str(st.roll_no) not in att_map.get((d, slot), set()))
            cell = ws.cell(row=total_row, column=cc, value=present_count)
            cell.border = thin_border
            cell.fill = total_fill
            cell.font = total_font
    ws.column_dimensions['A'].width = 10
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 16
    ws.column_dimensions['D'].width = 14
    for _, _, start_col, end_col in col_ranges:
        for c in range(start_col, end_col + 1):
            ws.column_dimensions[get_column_letter(c)].width = 10
    ws.freeze_panes = f'E{data_start}'


@login_required
def admin_batchwise_attendance_manager(request):
    """Admin: Batchwise Attendance - select batch, download Excel with one sheet per subject."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    batches = list(Batch.objects.filter(department=dept).order_by('name'))
    ctx = {'batches': batches}
    return render(request, 'core/admin/batchwise_attendance.html', ctx)


@login_required
def admin_batchwise_attendance_excel(request):
    """Admin: Download batchwise Excel - one sheet per subject, same format as faculty batchwise."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')
    batch_id = request.GET.get('batch')
    if not batch_id:
        messages.error(request, 'Select a batch.')
        return redirect('core:admin_batchwise_attendance_manager')
    batch = Batch.objects.filter(pk=batch_id, department=dept).first()
    if not batch:
        messages.error(request, 'Invalid batch.')
        return redirect('core:admin_batchwise_attendance_manager')
    from datetime import date as date_type
    today = date_type.today()
    atts = FacultyAttendance.objects.filter(batch=batch, date__lte=today).order_by('date', 'lecture_slot')
    if not atts.exists():
        messages.error(request, f'No attendance marked yet for batch {batch.name}.')
        return redirect('core:admin_batchwise_attendance_manager')
    subject_to_dateslots = defaultdict(list)
    seen = set()
    for a in atts:
        key = (a.date, a.lecture_slot)
        if key in seen:
            continue
        seen.add(key)
        fac, subj = get_faculty_subject_for_slot(a.date, batch, a.lecture_slot)
        subj_name = subj.name if subj else 'Other'
        subject_to_dateslots[subj_name].append((a.date, a.lecture_slot))
    for subj_name in subject_to_dateslots:
        subject_to_dateslots[subj_name].sort(key=lambda x: (x[0], x[1] or ''))
    att_map = {}
    for a in atts:
        key = (a.date, a.lecture_slot)
        att_map[key] = set(x.strip() for x in (a.absent_roll_numbers or '').split(',') if x.strip())
    students = list(
        Student.objects.filter(department=dept, batch=batch)
        .select_related('mentor')
        .annotate(roll_no_int=Cast('roll_no', IntegerField()))
        .order_by('roll_no_int', 'roll_no')
    )
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    styles = {
        'thin_border': thin_border,
        'red_font': Font(color='FF0000', bold=True),
        'absent_fill': PatternFill(start_color='FFCCCB', end_color='FFCCCB', fill_type='solid'),
        'date_fill': PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid'),
        'date_font': Font(bold=True, color='FFFFFF'),
        'date_align': Alignment(horizontal='center', vertical='center'),
        'header_font': Font(bold=True),
        'lect_fill': PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid'),
        'lect_font': Font(bold=True, color='FFFFFF'),
        'lect_align': Alignment(horizontal='center', vertical='center', wrap_text=True),
        'total_font': Font(bold=True),
        'total_fill': PatternFill(start_color='E8F4EA', end_color='E8F4EA', fill_type='solid'),
    }
    def _safe_sheet_name(name):
        s = str(name)[:31]
        for c in '\\/:*?[]':
            s = s.replace(c, '_')
        return s or 'Sheet'
    date_to_week = _build_date_to_week_map(dept)
    wb = Workbook()
    first = True
    for subj_name in sorted(subject_to_dateslots.keys()):
        pairs = subject_to_dateslots[subj_name]
        dates_sorted = sorted(set(p[0] for p in pairs))
        date_slots_list = []
        for d in dates_sorted:
            slots = [(slot, subj_name) for pd, slot in pairs if pd == d]
            slots.sort(key=lambda x: x[0] or '')
            date_slots_list.append((d, slots))
        if not date_slots_list:
            continue
        safe_name = _safe_sheet_name(subj_name)
        ws = wb.active if first else wb.create_sheet(title=safe_name)
        if first:
            ws.title = safe_name
            first = False
        _write_batchwise_subject_sheet(ws, batch, subj_name, date_slots_list, students, att_map, styles, date_to_week=date_to_week)
    if first:
        ws = wb.active
        ws.title = 'No data'
        ws.cell(1, 1, value='No attendance data for this batch.')
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    fname = f'Batchwise_Attendance_{batch.name}_{today:%Y-%m-%d}.xlsx'
    resp = HttpResponse(bio.getvalue(), content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename={fname}'
    return resp


# ---------- Admin: Manual Attendance (mark on behalf of faculty) ----------

def _dates_for_department(dept):
    """Return sorted list of dates that have lectures in this department (from term phases, excluding holidays)."""
    tp = TermPhase.objects.filter(department=dept).first()
    if not tp:
        return []
    holidays = get_all_holiday_dates(dept)
    day_set = _effective_day_set_for_dept(dept, datetime.now().date())
    day_set = {d.lower() for d in day_set if d}
    out = []
    for i in range(1, 5):
        start = getattr(tp, f't{i}_start', None)
        end = getattr(tp, f't{i}_end', None)
        if not start or not end:
            continue
        cur = start
        while cur <= end:
            if cur not in holidays and cur.strftime('%A').lower() in day_set:
                out.append(cur)
            cur += timedelta(days=1)
    adj_dates = LectureAdjustment.objects.filter(batch__department=dept).values_list('date', flat=True).distinct()
    for d in adj_dates:
        if d in holidays:
            continue
        for i in range(1, 5):
            start = getattr(tp, f't{i}_start', None)
            end = getattr(tp, f't{i}_end', None)
            if start and end and start <= d <= end:
                out.append(d)
                break
    extra_dates = ExtraLecture.objects.filter(batch__department=dept).values_list('date', flat=True).distinct()
    for d in extra_dates:
        if d in holidays:
            continue
        for i in range(1, 5):
            start = getattr(tp, f't{i}_start', None)
            end = getattr(tp, f't{i}_end', None)
            if start and end and start <= d <= end:
                out.append(d)
                break
    return sorted(set(out))


def _faculties_for_date(dept, selected_date):
    """Return faculties who have lectures on this date in this department."""
    effective_slots = _effective_slots_for_date(dept, selected_date)
    faculty_ids = {s.faculty_id for s in effective_slots if s.faculty_id}
    for adj in LectureAdjustment.objects.filter(date=selected_date, batch__department=dept).select_related('new_faculty', 'original_faculty'):
        if adj.new_faculty_id:
            faculty_ids.add(adj.new_faculty_id)
        if adj.original_faculty_id:
            faculty_ids.add(adj.original_faculty_id)
    for ex in ExtraLecture.objects.filter(date=selected_date, batch__department=dept).values_list('faculty_id', flat=True):
        if ex:
            faculty_ids.add(ex)
    return Faculty.objects.filter(pk__in=faculty_ids).order_by('short_name')


@login_required
def admin_manual_attendance(request):
    """Admin marks attendance on behalf of faculty. Step 1: select date. Step 2: select faculty. Then show same attendance page."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first from Dashboard.')
        return redirect('core:admin_dashboard')

    available_dates = _dates_for_department(dept)
    date_str = request.GET.get('date')
    faculty_id = request.GET.get('faculty_id')
    selected_date = None
    selected_faculty = None
    faculties_for_date = []

    if date_str:
        try:
            parsed = datetime.strptime(date_str, '%Y-%m-%d').date()
            selected_date = parsed
            if selected_date not in available_dates:
                available_dates = sorted(set(available_dates) | {selected_date})
        except Exception:
            pass
        if selected_date:
            faculties_for_date = _faculties_for_date(dept, selected_date)
            if faculty_id:
                selected_faculty = faculties_for_date.filter(pk=faculty_id).first()
                if not selected_faculty:
                    selected_faculty = faculties_for_date.first() if faculties_for_date else None

    faculty = selected_faculty
    portal_faculty_ids = list(faculty_ids_equivalent_for_portal(faculty)) if faculty else []
    slots_by_batch = defaultdict(list)
    if selected_date and faculty:
        cancelled_set = get_cancelled_lectures_set(dept)
        weekday = selected_date.strftime('%A')
        excluded_by_adj = set(
            LectureAdjustment.objects.filter(
                date=selected_date, original_faculty_id__in=portal_faculty_ids
            ).values_list('batch_id', 'time_slot')
        )
        excluded_by_merge = {
            (bid, (ts or '').strip())
            for bid, ts in LectureMerge.objects.filter(
                date=selected_date, guest_original_faculty_id__in=portal_faculty_ids
            ).values_list('guest_batch_id', 'guest_time_slot')
        }
        faculty_slots = [s for s in _effective_slots_for_faculty_on_date(faculty, dept, selected_date) if s.day == weekday]
        for s in sorted(faculty_slots, key=lambda x: x.time_slot or ''):
            if (s.batch_id, s.time_slot) in excluded_by_adj:
                continue
            if (s.batch_id, (s.time_slot or '').strip()) in excluded_by_merge:
                continue
            if (selected_date, s.batch_id, s.time_slot) in cancelled_set:
                continue
            slots_by_batch[s.batch].append(s)
        existing_pairs = {(b, (sl.time_slot or '').strip()) for b, slots in slots_by_batch.items() for sl in slots}
        for adj in LectureAdjustment.objects.filter(
            date=selected_date, new_faculty_id__in=portal_faculty_ids
        ).select_related('batch', 'new_subject', 'new_faculty'):
            adjp = (adj.batch, (adj.time_slot or '').strip())
            if adjp in existing_pairs:
                continue
            if (selected_date, adj.batch_id, adj.time_slot) in cancelled_set:
                continue
            existing_pairs.add(adjp)
            virtual = type('Slot', (), {
                'batch': adj.batch, 'time_slot': adj.time_slot,
                'subject': adj.new_subject, 'faculty': adj.new_faculty,
            })()
            slots_by_batch[adj.batch].append(virtual)
        _append_extra_lecture_virtual_slots_for_faculty(
            dept, selected_date, portal_faculty_ids, cancelled_set, existing_pairs, slots_by_batch
        )
        existing_pairs = {(b, (sl.time_slot or '').strip()) for b, slots in slots_by_batch.items() for sl in slots}
        for lm in LectureMerge.objects.filter(
            date=selected_date, guest_batch__department=dept
        ).select_related('guest_batch', 'guest_original_subject', 'host_batch'):
            hf, _ = get_faculty_subject_for_slot(selected_date, lm.host_batch, lm.host_time_slot)
            if not hf:
                continue
            if not set(portal_faculty_ids) & set(faculty_ids_equivalent_for_portal(hf)):
                continue
            gts = (lm.guest_time_slot or '').strip()
            if (selected_date, lm.guest_batch_id, gts) in cancelled_set:
                continue
            gpair = (lm.guest_batch, gts)
            if gpair in existing_pairs:
                continue
            virtual = type('Slot', (), {
                'batch': lm.guest_batch, 'time_slot': gts,
                'subject': lm.guest_original_subject, 'faculty': hf,
            })()
            slots_by_batch[lm.guest_batch].append(virtual)
        for b in slots_by_batch:
            slots_by_batch[b].sort(key=lambda s: s.time_slot or '')
        for batch, slots in slots_by_batch.items():
            for slot in slots:
                slot.is_extra_lecture = _is_extra_lecture_slot(
                    dept, selected_date, batch, (slot.time_slot or '').strip()
                )

    attendance_prefill = defaultdict(lambda: defaultdict(list))
    attendance_reasons = {}  # (batch_id, lecture_slot) -> {roll_no: reason}
    attendance_updated_at = {}
    if selected_date and faculty:
        for a in FacultyAttendance.objects.filter(
            faculty_id__in=portal_faculty_ids, date=selected_date
        ):
            attendance_prefill[a.batch.id][a.lecture_slot] = [x.strip() for x in (a.absent_roll_numbers or '').split(',') if x.strip()]
            attendance_updated_at[(a.batch.id, a.lecture_slot)] = a.updated_at
            try:
                reasons = json.loads(a.absent_reasons or '{}')
                attendance_reasons[(a.batch.id, a.lecture_slot)] = {k: v for k, v in reasons.items() if v}
            except Exception:
                attendance_reasons[(a.batch.id, a.lecture_slot)] = {}

    batch_students_sorted = {}
    if faculty:
        batch_students_sorted = _hydrate_attendance_slots_students(
            dept,
            selected_date,
            slots_by_batch,
            attendance_prefill,
            attendance_reasons,
            attendance_updated_at,
            admin_flat_reasons=True,
        )

    attendance_summary_rows = []
    if selected_date and faculty:
        for batch, slots in slots_by_batch.items():
            for slot in slots:
                attendance_summary_rows.append(
                    {
                        'batch_name': (getattr(slot, 'extra_batches_summary', '') or getattr(batch, 'name', '')),
                        'time_slot': (getattr(slot, 'time_slot', '') or '').strip(),
                        'subject_name': getattr(slot, 'display_subject_name', None)
                        or (slot.subject.name if getattr(slot, 'subject', None) else 'N/A'),
                        'present': getattr(slot, 'present_count', None),
                        'total': getattr(slot, 'total_students', None),
                        'absent': getattr(slot, 'absent_count', None),
                        'is_extra': bool(getattr(slot, 'is_extra_lecture', False)),
                    }
                )
        attendance_summary_rows.sort(key=lambda r: (r.get('batch_name') or '', r.get('time_slot') or ''))

    admin_manual_locked = bool(
        selected_date
        and user_can_admin(request)
        and not is_hod(request)
        and not is_super_admin(request)
        and _is_admin_manual_locked_by_hod(dept, selected_date)
    )
    ctx = {
        'available_dates': available_dates,
        'selected_date': selected_date,
        'faculties_for_date': faculties_for_date,
        'selected_faculty': selected_faculty,
        'faculty': faculty,
        'slots_by_batch': dict(slots_by_batch),
        'batch_students_sorted': batch_students_sorted,
        'is_admin_manual': True,
        'admin_manual_locked': admin_manual_locked,
        'attendance_summary_rows': attendance_summary_rows,
    }
    return render(request, 'core/admin/manual_attendance.html', ctx)


@login_required
def admin_manual_attendance_save(request):
    """Save attendance on behalf of faculty. Departmental admin blocked if that week is locked for the dept; HOD and super admin may still save."""
    if not request.method == 'POST' or not user_can_admin(request):
        return redirect('core:admin_manual_attendance')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:admin_dashboard')
    date_str = request.POST.get('date')
    if date_str:
        try:
            selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
            if (
                not is_hod(request)
                and not is_super_admin(request)
                and _is_admin_manual_locked_by_hod(dept, selected_date)
            ):
                messages.error(
                    request,
                    'This week is locked for your department. Only HOD or super admin can change manual attendance for these dates.',
                )
                return redirect('core:admin_manual_attendance')
        except Exception:
            pass
    faculty_id = request.POST.get('faculty_id')
    batch_id = request.POST.get('batch_id')
    lecture_slot = request.POST.get('lecture_slot', '').strip()
    date_str = request.POST.get('date')
    absent_list = request.POST.getlist('absent_roll_numbers')
    if not faculty_id or not batch_id or not date_str:
        messages.error(request, 'Missing data.')
        return redirect('core:admin_manual_attendance')
    faculty = Faculty.objects.filter(pk=faculty_id).first()
    if not faculty or not faculty_has_department_access(faculty, dept):
        messages.error(request, 'Invalid faculty.')
        return redirect('core:admin_manual_attendance')
    try:
        selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
    except Exception:
        messages.error(request, 'Invalid date.')
        return redirect('core:admin_manual_attendance')
    batch = Batch.objects.filter(pk=batch_id, department=dept).first()
    if not batch:
        messages.error(request, 'Invalid batch.')
        return redirect('core:admin_manual_attendance')

    def _norm_reason(val):
        reason = (val or 'general').strip() or 'general'
        if reason not in ('general', 'washroom', 'playing game', 'others'):
            reason = 'general'
        return reason

    def _redir():
        return redirect(reverse('core:admin_manual_attendance') + f'?date={date_str}&faculty_id={faculty_id}')

    multi_ids_raw = (request.POST.get('extra_linked_batch_ids') or '').strip()
    is_multi = request.POST.get('is_multi_batch_extra_save') == '1' and bool(multi_ids_raw)
    if is_multi:
        parsed = sorted({int(p) for p in multi_ids_raw.split(',') if p.strip().isdigit()})
        exp = _linked_extra_group_batch_ids(dept, selected_date, batch, lecture_slot)
        if not exp or exp != parsed:
            messages.error(request, 'Invalid multi-batch extra save. Reload the page and try again.')
            return _redir()
        by_batch_rolls = defaultdict(list)
        by_batch_reasons = defaultdict(dict)
        for tok in absent_list:
            tok = str(tok).strip()
            if not tok:
                continue
            if not tok.startswith('sid:'):
                messages.error(request, 'Invalid form data for combined extra lecture. Reload and try again.')
                return _redir()
            try:
                pk = int(tok[4:])
            except ValueError:
                continue
            st = Student.objects.filter(pk=pk, batch__department=dept).first()
            if not st or st.batch_id not in parsed:
                continue
            roll = str(st.roll_no).strip()
            by_batch_rolls[st.batch_id].append(roll)
            rk = f'absent_reason_sid_{pk}'
            by_batch_reasons[st.batch_id][roll] = _norm_reason(request.POST.get(rk, 'general'))
        with transaction.atomic():
            for bid in parsed:
                bobj = Batch.objects.filter(pk=bid, department=dept).first()
                if not bobj:
                    continue
                rolls = sorted(set(by_batch_rolls.get(bid, [])))
                absent_roll_numbers = ','.join(rolls)
                ar = dict(by_batch_reasons.get(bid, {}))
                _persist_faculty_attendance_one(
                    faculty, selected_date, bobj, lecture_slot, absent_roll_numbers, ar
                )
            sync_faculty_combine_cache_for_attendance(
                dept, faculty, selected_date, Batch.objects.get(pk=min(parsed)), lecture_slot
            )
    else:
        absent_roll_numbers = ','.join(x.strip() for x in absent_list if x.strip())
        absent_reasons = {}
        for r in absent_list:
            r = str(r).strip()
            if not r:
                continue
            absent_reasons[r] = _norm_reason(request.POST.get(f'absent_reason_{r}', 'general'))
        with transaction.atomic():
            _persist_faculty_attendance_one(
                faculty, selected_date, batch, lecture_slot, absent_roll_numbers, absent_reasons
            )
            sync_faculty_combine_cache_for_attendance(dept, faculty, selected_date, batch, lecture_slot)
    messages.success(request, f'Attendance saved for {faculty.short_name}.')
    return _redir()


@login_required
def admin_manual_attendance_excel(request):
    """Export attendance Excel for admin manual attendance (on behalf of faculty)."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        return redirect('core:admin_dashboard')
    date_str = request.GET.get('date')
    batch_id = request.GET.get('batch_id')
    faculty_id = request.GET.get('faculty_id')
    if not date_str or not batch_id or not faculty_id:
        messages.error(request, 'Select date, faculty and batch.')
        return redirect('core:admin_manual_attendance')
    faculty = Faculty.objects.filter(pk=faculty_id).first()
    if not faculty or not faculty_has_department_access(faculty, dept):
        return redirect('core:admin_manual_attendance')
    try:
        selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
    except Exception:
        return redirect('core:admin_manual_attendance')
    batch = Batch.objects.filter(pk=batch_id, department=dept).first()
    if not batch:
        return redirect('core:admin_manual_attendance')
    if (
        not is_hod(request)
        and not is_super_admin(request)
        and _is_admin_manual_locked_by_hod(dept, selected_date)
    ):
        messages.error(request, 'This week is locked. Manual attendance export is disabled for departmental admins.')
        return redirect('core:admin_manual_attendance')
    weekday = selected_date.strftime('%A')
    cancelled_set = get_cancelled_lectures_set(dept)
    all_slots = [s for s in _effective_slots_for_faculty_on_date(faculty, dept, selected_date) if s.batch_id == batch.id and s.day == weekday]
    seen_slots = {s.time_slot for s in all_slots if s.time_slot}
    adm_pf = list(faculty_ids_equivalent_for_portal(faculty))
    for ex in ExtraLecture.objects.filter(
        date=selected_date, faculty_id__in=adm_pf, batch=batch
    ).select_related('subject', 'faculty'):
        if (selected_date, batch.id, ex.time_slot) in cancelled_set or ex.time_slot in seen_slots:
            continue
        seen_slots.add(ex.time_slot)
        virtual = type('Slot', (), {'time_slot': ex.time_slot, 'subject': ex.subject, 'faculty': ex.faculty})()
        all_slots.append(virtual)
    all_slots = sorted(all_slots, key=lambda s: s.time_slot or '')
    slots = [s for s in all_slots if (selected_date, batch.id, s.time_slot) not in cancelled_set]
    atts = FacultyAttendance.objects.filter(
        faculty_id__in=adm_pf, date=selected_date, batch=batch
    ).order_by('lecture_slot')
    att_map = {a.lecture_slot: set(x.strip() for x in (a.absent_roll_numbers or '').split(',') if x.strip()) for a in atts}
    students = list(Student.objects.filter(department=dept, batch=batch).annotate(roll_no_int=Cast('roll_no', IntegerField())).order_by('roll_no_int', 'roll_no'))

    wb = Workbook()
    ws = wb.active
    ws.title = (f'{batch.name} {date_str}')[:31]
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    red_font = Font(color='FF0000')
    date_fill = PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid')
    date_font = Font(bold=True, color='FFFFFF')
    date_align = Alignment(horizontal='center', vertical='center')
    header_font = Font(bold=True)
    lect_fill = PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid')
    lect_font = Font(bold=True, color='FFFFFF')
    lect_align = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws.cell(row=1, column=1, value='Roll No').font = header_font
    ws.cell(row=1, column=2, value='Student Name').font = header_font
    n_lec = max(len(slots), 1)
    if n_lec > 1:
        ws.merge_cells(start_row=1, start_column=3, end_row=1, end_column=2 + n_lec)
    for c in range(1, 3):
        ws.cell(1, c).border = thin_border
    for c in range(3, 3 + n_lec):
        cell = ws.cell(row=1, column=c, value=selected_date.strftime('%d-%b') if c == 3 else None)
        cell.border = thin_border
        cell.fill = date_fill
        cell.font = date_font
        cell.alignment = date_align
    for c in range(1, 3):
        ws.cell(row=2, column=c, value='').border = thin_border
    for i, slot in enumerate(slots, start=1):
        fac, subj = get_faculty_subject_for_slot(selected_date, batch, slot.time_slot)
        subj_name = subj.name if subj else (slot.subject.name if slot.subject else 'N/A')
        lect_label = _lecture_label_for_slot(dept, batch, selected_date, slot.time_slot, i)
        cell = ws.cell(row=2, column=2 + i, value=f'{lect_label}\n{subj_name}')
        cell.alignment = lect_align
        cell.fill = lect_fill
        cell.font = lect_font
        cell.border = thin_border
    if not slots:
        ws.cell(row=2, column=3, value='').border = thin_border
    for idx, s in enumerate(students, start=3):
        ws.cell(row=idx, column=1, value=s.roll_no).border = thin_border
        ws.cell(row=idx, column=2, value=s.name).border = thin_border
        str_roll = str(s.roll_no)
        for i, slot in enumerate(slots, start=1):
            is_absent = str_roll in att_map.get(slot.time_slot, set())
            cell = ws.cell(row=idx, column=2 + i, value='A' if is_absent else 'P')
            cell.border = thin_border
            if is_absent:
                cell.font = red_font
    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 20
    for c in range(3, 3 + n_lec):
        ws.column_dimensions[get_column_letter(c)].width = 12
    ws.freeze_panes = 'C3'
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    resp = HttpResponse(bio.getvalue(), content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename=Attendance_{batch.name}_{date_str}.xlsx'
    return resp


@login_required
def faculty_mentorship(request):
    """Faculty view: mentorship students with week-wise attendance and at-risk list."""
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_mentorship')
    if blocked:
        return blocked
    att_min = float(attendance_risk_min_percent(dept))
    m_ids = list(faculty_ids_equivalent_for_portal(faculty))
    mentorship_students = list(
        Student.objects.filter(mentor_id__in=m_ids, department=dept)
        .select_related('batch')
        .annotate(roll_no_int=Cast('roll_no', IntegerField()))
        .order_by('batch__name', 'roll_no_int', 'roll_no')
    )
    if not mentorship_students:
        ctx = {'faculty': faculty, 'mentorship_students': [], 'student_stats': [], 'at_risk': [], 'phase': 'T1', 'phases': ['T1', 'T2', 'T3', 'T4'], 'week_options': [], 'selected_week': 'all', 'selected_week_global_num': None}
        return render(request, 'core/faculty/mentorship.html', ctx)
    tp = TermPhase.objects.filter(department=dept).first()
    phase = request.GET.get('phase', 'T1')
    week_param = request.GET.get('week', 'all')
    phases = ['T1', 'T2', 'T3', 'T4']
    week_map, _, phase_dates = _student_phase_weeks_and_dates(dept, mentorship_students[0].batch)
    phase_week_offsets = _get_phase_week_offsets(week_map)
    weeks = week_map.get(phase, [])
    week_idx = None
    if week_param and week_param != 'all':
        try:
            week_idx = int(week_param)
            if week_idx < 0 or week_idx >= len(weeks):
                week_idx = None
        except ValueError:
            week_idx = None
    # Cumulative phase dates: T2 = T1+T2, T3 = T1+T2+T3, T4 = T1+T2+T3+T4
    phase_order_idx = phases.index(phase) if phase in phases else 0
    phase_dates_set = set()
    for i in range(phase_order_idx + 1):
        phase_dates_set.update(phase_dates.get(phases[i], []))
    if week_idx is not None and weeks:
        # Limit to previous phases + weeks 0..week_idx of current phase
        cum_dates = set()
        for i in range(phase_order_idx):
            cum_dates.update(phase_dates.get(phases[i], []))
        for i in range(week_idx + 1):
            cum_dates.update(weeks[i])
        phase_dates_set = cum_dates
    prev_dates_list = [set(phase_dates.get(phases[i], [])) for i in range(phase_order_idx)]
    batch_cache = {}
    student_stats = []
    at_risk = []
    for s in mentorship_students:
        bid = s.batch_id
        if bid not in batch_cache:
            cancelled_set = get_cancelled_lectures_set(dept)
            batch_scheduled = set()
            _add_batch_schedule_pairs_for_attendance(dept, s.batch, phase_dates_set, batch_scheduled, cancelled_set)
            batch_att_map = {}
            for att in FacultyAttendance.objects.filter(batch=s.batch, date__in=phase_dates_set).only('date', 'lecture_slot', 'absent_roll_numbers'):
                batch_att_map[(att.date, att.lecture_slot)] = set(x.strip() for x in (att.absent_roll_numbers or '').split(',') if x.strip())
            slot_subj = _build_slot_subject_cache(s.batch, phase_dates_set, batch_scheduled)
            batch_cache[bid] = (batch_scheduled, batch_att_map, slot_subj)
        batch_scheduled, batch_att_map, slot_subj = batch_cache[bid]
        held = len(batch_scheduled)
        str_roll = str(s.roll_no)
        attended = sum(1 for (d, slot) in batch_scheduled if (d, slot) in batch_att_map and str_roll not in batch_att_map[(d, slot)])
        pct = round(attended / held * 100, 2) if held else 0
        week_wise = []
        cum_held = cum_attended = 0
        for prev_idx in range(phase_order_idx):
            prev_dates = prev_dates_list[prev_idx]
            prev_held = sum(1 for (d, slot) in batch_scheduled if d in prev_dates)
            prev_attended = sum(1 for (d, slot) in batch_scheduled if d in prev_dates and (d, slot) in batch_att_map and str_roll not in batch_att_map[(d, slot)])
            prev_pct = round(prev_attended / prev_held * 100, 2) if prev_held else 0
            cum_held += prev_held
            cum_attended += prev_attended
            cum_pct = round(cum_attended / cum_held * 100, 2) if cum_held else 0
            week_wise.append({'label': f'{phases[prev_idx]} Overall', 'held': prev_held, 'attended': prev_attended, 'pct': prev_pct, 'cum_held': cum_held, 'cum_attended': cum_attended, 'cum_pct': cum_pct})
        weeks_to_show = range(len(weeks)) if week_idx is None else range(min(week_idx + 1, len(weeks)))
        offset = phase_week_offsets.get(phase, 0)
        for i in weeks_to_show:
            week_set = set(weeks[i])
            w_held = sum(1 for (d, slot) in batch_scheduled if d in week_set)
            w_attended = sum(1 for (d, slot) in batch_scheduled if d in week_set and (d, slot) in batch_att_map and str_roll not in batch_att_map[(d, slot)])
            w_pct = round(w_attended / w_held * 100, 2) if w_held else 0
            cum_held += w_held
            cum_attended += w_attended
            cum_pct = round(cum_attended / cum_held * 100, 2) if cum_held else 0
            gw = offset + i + 1
            week_wise.append({'label': f'Week {gw}', 'week': gw, 'held': w_held, 'attended': w_attended, 'pct': w_pct, 'cum_held': cum_held, 'cum_attended': cum_attended, 'cum_pct': cum_pct})
        subject_wise = defaultdict(lambda: {'held': 0, 'attended': 0})
        for (d, slot) in batch_scheduled:
            subj_name = slot_subj.get((d, slot), 'N/A')
            subject_wise[subj_name]['held'] += 1
            if (d, slot) in batch_att_map and str_roll not in batch_att_map[(d, slot)]:
                subject_wise[subj_name]['attended'] += 1
        subj_list = [{'name': n, 'held': t['held'], 'attended': t['attended'], 'pct': round(t['attended'] / t['held'] * 100, 2) if t['held'] else 0} for n, t in sorted(subject_wise.items())]
        student_stats.append({
            'student': s, 'held': held, 'attended': attended, 'pct': pct,
            'week_wise': week_wise, 'subject_wise': subj_list,
        })
        if held and pct < att_min:
            at_risk.append({'student': s, 'held': held, 'attended': attended, 'pct': pct, 'week_wise': week_wise, 'subject_wise': subj_list})
    week_options = [(i, phase_week_offsets.get(phase, 0) + i + 1) for i in range(len(weeks))]
    selected_week_global_num = (phase_week_offsets.get(phase, 0) + week_idx + 1) if week_idx is not None and weeks else None
    ctx = {
        'faculty': faculty,
        'mentorship_students': mentorship_students,
        'student_stats': student_stats,
        'at_risk': sorted(at_risk, key=lambda x: x['pct']),
        'phase': phase,
        'phases': phases,
        'week_options': week_options,
        'selected_week': week_param,
        'selected_week_global_num': selected_week_global_num,
        'att_risk_min_pct': att_min,
    }
    return render(request, 'core/faculty/mentorship.html', ctx)


def _faculty_mentorship_students_for_dept(faculty, dept):
    m_ids = list(faculty_ids_equivalent_for_portal(faculty))
    return list(
        Student.objects.filter(mentor_id__in=m_ids, department=dept)
        .select_related('batch')
        .annotate(roll_no_int=Cast('roll_no', IntegerField()))
        .order_by('batch__name', 'roll_no_int', 'roll_no')
    )


SIF_D2D_IMPORT_PREVIEW_SESSION_KEY = 'sif_d2d_import_preview_v1'
SIF_MOOC_IMPORT_PREVIEW_SESSION_KEY = 'sif_mooc_import_preview_v1'
SIF_PROJECT_TITLE_IMPORT_PREVIEW_SESSION_KEY = 'sif_project_title_import_preview_v1'
SIF_MISC_SEM_IMPORT_PREVIEW_SESSION_KEY = 'sif_misc_sem_import_preview_v1'
SIF_LESS_ATTD_IMPORT_PREVIEW_SESSION_KEY = 'sif_less_attd_import_preview_v1'
SIF_POOR_RESULT_IMPORT_PREVIEW_SESSION_KEY = 'sif_poor_result_import_preview_v1'


def _enrollment_map_from_students(students_iter):
    by_enrollment = {}
    for stu in students_iter:
        key = normalize_enrollment(stu.enrollment_no)
        if key:
            by_enrollment[key] = stu
    return by_enrollment


def _admin_sif_import_students_queryset(request):
    """Students in admin/HOD/super-admin scope with SIF enabled on their department."""
    from core.semester_scope import departments_for_admin_request

    depts = departments_for_admin_request(request)
    if not depts.exists():
        return Student.objects.none()
    enabled_ids = [d.id for d in depts if faculty_sif_enabled_for_department(d)]
    if not enabled_ids:
        return Student.objects.none()
    return Student.objects.filter(department_id__in=enabled_ids).select_related('batch', 'department')


def _admin_sif_bulk_allowed_academic_semesters(request):
    """Academic semesters the current admin can use on SIF bulk import."""
    from core.models import InstituteSemester
    from core.semester_scope import departments_for_admin_request, is_full_institute_super_admin

    if is_full_institute_super_admin(request):
        return list(InstituteSemester.objects.order_by('-sort_order', '-pk'))
    sem_ids = (
        departments_for_admin_request(request)
        .exclude(institute_semester_id__isnull=True)
        .values_list('institute_semester_id', flat=True)
        .distinct()
    )
    return list(InstituteSemester.objects.filter(pk__in=sem_ids).order_by('-sort_order', '-pk'))


def _sif_apply_mooc_import(grouped, by_enrollment, section_key, section_meta, updated_by_faculty=None):
    """
    grouped: OrderedDict enrollment_key -> list of course dicts from Excel.
    Writes merged payload for SIF MOOC page (up to 8 rows per student).
    Returns (matched_students, skipped_not_in_scope, truncated_students, records_written).
    """
    label = section_meta.get('label') or section_key
    srno_row_map = section_meta.get('srno_row_map') or {}
    matched = 0
    skipped_ns = 0
    truncated = 0
    records_written = 0
    for en_key, courses in grouped.items():
        student = by_enrollment.get(en_key)
        if not student:
            skipped_ns += 1
            continue
        if len(courses) > 8:
            truncated += 1
        cells = sif_mooc_excel_import.build_mooc_section_payload(courses[:8], srno_row_map)
        rec = StudentSifRecord.objects.filter(student=student, section_key=section_key).first()
        old = dict(rec.payload) if rec and isinstance(rec.payload, dict) else {}
        merged = sif_mooc_excel_import.merge_mooc_payload(old, cells)
        student_sif_record_update_or_create_retry(
            student=student,
            section_key=section_key,
            defaults={
                'department': student.department,
                'section_label': label,
                'payload': merged,
                'updated_by': updated_by_faculty,
            },
        )
        matched += 1
        records_written += 1
    return matched, skipped_ns, truncated, records_written


def _sif_build_mooc_import_preview(grouped, by_enrollment, not_in_scope_label):
    out = []
    for en_key, courses in grouped.items():
        stu = by_enrollment.get(en_key)
        warnings = []
        if len(courses) > 8:
            warnings.append(f'Only first 8 of {len(courses)} courses will be saved')
        if not stu:
            warnings.append(f'Enrollment not in {not_in_scope_label}')
        out.append(
            {
                'enrollment': en_key,
                'student_name': stu.name if stu else '',
                'in_scope': stu is not None,
                'course_count': len(courses),
                'warnings': warnings,
            }
        )
    return out


def _sif_apply_project_title_import(
    grouped, by_enrollment, section_key, section_meta, sem_choice, updated_by_faculty=None
):
    """
    grouped: OrderedDict enrollment_key -> list of entry dicts from Excel.
    Writes merged payload for one Project & Seminar SIF page (up to 10 subject rows).
    """
    sem_col = sif_project_title_excel_import.SIF_PROJECT_SEMESTER_TO_SEM_COLUMN.get(sem_choice, '')
    label = section_meta.get('label') or section_key
    matched = 0
    skipped_ns = 0
    truncated = 0
    records_written = 0
    max_e = sif_project_title_excel_import.SIF_PROJECT_MAX_ENTRIES
    for en_key, raw_entries in grouped.items():
        student = by_enrollment.get(en_key)
        if not student:
            skipped_ns += 1
            continue
        entries = sif_project_title_excel_import.dedupe_project_entries_per_student(list(raw_entries))
        if len(entries) > max_e:
            truncated += 1
            entries = entries[:max_e]
        cells = sif_project_title_excel_import.build_project_seminar_section_payload(entries, sem_col)
        rec = StudentSifRecord.objects.filter(student=student, section_key=section_key).first()
        old = dict(rec.payload) if rec and isinstance(rec.payload, dict) else {}
        merged = sif_project_title_excel_import.merge_full_project_grid_payload(old, cells)
        student_sif_record_update_or_create_retry(
            student=student,
            section_key=section_key,
            defaults={
                'department': student.department,
                'section_label': label,
                'payload': merged,
                'updated_by': updated_by_faculty,
            },
        )
        matched += 1
        records_written += 1
    return matched, skipped_ns, truncated, records_written


def _sif_build_project_title_import_preview(grouped, by_enrollment, not_in_scope_label):
    out = []
    max_e = sif_project_title_excel_import.SIF_PROJECT_MAX_ENTRIES
    for en_key, entries in grouped.items():
        stu = by_enrollment.get(en_key)
        warnings = []
        deduped = sif_project_title_excel_import.dedupe_project_entries_per_student(list(entries))
        n = len(deduped)
        if n > max_e:
            warnings.append(f'Only first {max_e} of {n} subject row(s) will be saved')
        if not stu:
            warnings.append(f'Enrollment not in {not_in_scope_label}')
        empty_titles = sum(1 for e in deduped if not (e.get('title') or '').strip())
        if empty_titles:
            warnings.append(f'{empty_titles} row(s) have no project title after group fill')
        out.append(
            {
                'enrollment': en_key,
                'student_name': stu.name if stu else '',
                'in_scope': stu is not None,
                'entry_count': n,
                'warnings': warnings,
            }
        )
    return out


def _sif_project_title_section_meta(sections, sem_choice: str):
    sk = sif_project_title_excel_import.resolve_project_section_key(sem_choice)
    if not sk:
        return None, None
    sec_by_key = {s['key']: s for s in sections}
    meta = sec_by_key.get(sk)
    return sk, meta


def _sif_apply_misc_semester_import(
    grouped,
    by_enrollment,
    section_key,
    section_meta,
    page_kind,
    sem_num,
    updated_by_faculty=None,
):
    label = section_meta.get('label') or section_key
    matched = 0
    skipped_ns = 0
    records_written = 0
    for en_key, rec in grouped.items():
        student = by_enrollment.get(en_key)
        if not student:
            skipped_ns += 1
            continue
        patch = sif_misc_semester_excel_import.build_misc_patch_for_page(page_kind, sem_num, rec)
        rec_obj = StudentSifRecord.objects.filter(student=student, section_key=section_key).first()
        old = dict(rec_obj.payload) if rec_obj and isinstance(rec_obj.payload, dict) else {}
        merged = sif_misc_semester_excel_import.merge_payload_patch(old, patch)
        student_sif_record_update_or_create_retry(
            student=student,
            section_key=section_key,
            defaults={
                'department': student.department,
                'section_label': label,
                'payload': merged,
                'updated_by': updated_by_faculty,
            },
        )
        matched += 1
        records_written += 1
    return matched, skipped_ns, records_written


def _sif_build_misc_import_preview(grouped, by_enrollment, not_in_scope_label, page_kind, sem_num):
    out = []
    for en_key, rec in grouped.items():
        stu = by_enrollment.get(en_key)
        patch = sif_misc_semester_excel_import.build_misc_patch_for_page(page_kind, sem_num, rec)
        nonempty = sum(1 for v in patch.values() if (v or '').strip())
        warnings = []
        if not stu:
            warnings.append(f'Enrollment not in {not_in_scope_label}')
        if nonempty == 0:
            warnings.append('No values in Excel columns for this import type')
        out.append(
            {
                'enrollment': en_key,
                'student_name': stu.name if stu else '',
                'in_scope': stu is not None,
                'field_count': nonempty,
                'warnings': warnings,
            }
        )
    return out


def _sif_apply_misc_semester_import_all(grouped, by_enrollment, sec_by_key, sem_num, updated_by_faculty=None):
    """One Excel row → hostel (34), co-curricular (35), scholarship (36 or 37), friends (40) for the same semester."""
    sk_sch = sif_misc_semester_excel_import.scholarship_section_key_for_semester(sem_num)
    if not sk_sch:
        return 0, len(grouped), 0
    triples = [
        (sif_misc_semester_excel_import.HOSTEL_SECTION_KEY, 'hostel'),
        (sif_misc_semester_excel_import.CO_CURRICULAR_SECTION_KEY, 'co_curricular'),
        (sk_sch, 'scholarship'),
    ]
    mk = sif_misc_semester_excel_import.MANISHBHAI_SECTION_KEY
    matched = 0
    skipped_ns = 0
    records_written = 0
    for en_key, rec in grouped.items():
        student = by_enrollment.get(en_key)
        if not student:
            skipped_ns += 1
            continue
        matched += 1
        for section_key, pk in triples:
            section_meta = sec_by_key.get(section_key)
            if not section_meta:
                continue
            patch = sif_misc_semester_excel_import.build_misc_patch_for_page(pk, sem_num, rec)
            rec_obj = StudentSifRecord.objects.filter(student=student, section_key=section_key).first()
            old = dict(rec_obj.payload) if rec_obj and isinstance(rec_obj.payload, dict) else {}
            merged = sif_misc_semester_excel_import.merge_payload_patch(old, patch)
            student_sif_record_update_or_create_retry(
                student=student,
                section_key=section_key,
                defaults={
                    'department': student.department,
                    'section_label': section_meta.get('label') or section_key,
                    'payload': merged,
                    'updated_by': updated_by_faculty,
                },
            )
            records_written += 1
        manish_meta = sec_by_key.get(mk)
        if manish_meta:
            patch_m = sif_misc_semester_excel_import.build_manishbhai_friends_semester_patch(
                sem_num, rec.get('friends') or {}
            )
            rec_obj = StudentSifRecord.objects.filter(student=student, section_key=mk).first()
            old_m = dict(rec_obj.payload) if rec_obj and isinstance(rec_obj.payload, dict) else {}
            merged_m = sif_misc_semester_excel_import.merge_payload_patch(old_m, patch_m)
            student_sif_record_update_or_create_retry(
                student=student,
                section_key=mk,
                defaults={
                    'department': student.department,
                    'section_label': manish_meta.get('label') or mk,
                    'payload': merged_m,
                    'updated_by': updated_by_faculty,
                },
            )
            records_written += 1
    return matched, skipped_ns, records_written


def _sif_build_misc_import_preview_all(grouped, by_enrollment, not_in_scope_label, sem_num):
    pks = ('hostel', 'co_curricular', 'scholarship')
    out = []
    for en_key, rec in grouped.items():
        stu = by_enrollment.get(en_key)
        patches = [
            sif_misc_semester_excel_import.build_misc_patch_for_page(pk, sem_num, rec) for pk in pks
        ]
        patches.append(
            sif_misc_semester_excel_import.build_manishbhai_friends_semester_patch(
                sem_num, rec.get('friends') or {}
            )
        )
        nonempty = sum(sum(1 for v in p.values() if (v or '').strip()) for p in patches)
        warnings = []
        if not stu:
            warnings.append(f'Enrollment not in {not_in_scope_label}')
        if nonempty == 0:
            warnings.append(
                'No values in Excel for hostel / co-curricular / scholarship / friends columns'
            )
        out.append(
            {
                'enrollment': en_key,
                'student_name': stu.name if stu else '',
                'in_scope': stu is not None,
                'field_count': nonempty,
                'warnings': warnings,
            }
        )
    return out


def _sif_less_attendance_sections_map(sections):
    sec_by_key = {s['key']: s for s in sections}
    out = OrderedDict()
    for sk in sif_less_attendance_excel_import.LESS_ATTENDANCE_SECTION_KEYS:
        meta = sec_by_key.get(sk)
        if meta:
            out[sk] = meta
    return out


def _sif_less_attendance_slots(less_sec_map):
    """
    Stable slot order for pages 18–25.
    Returns list[(section_key, row_num, srno)] sorted by workbook Sr.No.
    """
    rows = []
    seen_sr = set()
    for section_key, meta in less_sec_map.items():
        sr_map = meta.get('srno_row_map') or {}
        for srno, row_num in sorted(sr_map.items(), key=lambda x: int(x[0])):
            sri = int(srno)
            if sri in seen_sr:
                continue
            seen_sr.add(sri)
            rows.append((section_key, int(row_num), sri))
    rows.sort(key=lambda x: x[2])
    return rows


def _sif_less_row_has_data(payload: dict, row_num: int) -> bool:
    for c in range(2, 11):
        v = payload.get(f'R{row_num}C{c}')
        if str(v or '').strip():
            return True
    return False


def _sif_build_less_attendance_section_patches(
    entries,
    less_sec_map,
    sem_roman,
    existing_payload_by_section: dict[str, dict] | None = None,
):
    """
    Build per-section payload patches for phone-call-less pages.

    Append-only mode:
    - keeps existing filled rows untouched
    - starts writing from the first free row *after* the current last filled row
    - writes semester in Roman (C2) and mapped fields in C3..C10
    """
    slots = _sif_less_attendance_slots(less_sec_map)
    patch_by_section = {k: {} for k in less_sec_map.keys()}
    if not slots:
        return patch_by_section, 0, 0

    existing_payload_by_section = existing_payload_by_section or {}
    occupied_idx: set[int] = set()
    for idx, (section_key, row_num, _sr) in enumerate(slots):
        existing = existing_payload_by_section.get(section_key) or {}
        if _sif_less_row_has_data(existing, row_num):
            occupied_idx.add(idx)

    last_filled_idx = max(occupied_idx) if occupied_idx else -1
    free_idx_after_last = [i for i in range(last_filled_idx + 1, len(slots)) if i not in occupied_idx]

    written = 0
    truncated = 0
    for e in entries:
        if not free_idx_after_last:
            truncated += 1
            continue
        slot_idx = free_idx_after_last.pop(0)
        section_key, row_num, _sr = slots[slot_idx]
        p = patch_by_section[section_key]
        p[f'R{row_num}C2'] = sem_roman
        p[f'R{row_num}C3'] = e.get('call_date') or ''
        p[f'R{row_num}C4'] = e.get('call_time') or ''
        p[f'R{row_num}C5'] = e.get('relation') or ''
        p[f'R{row_num}C6'] = '' if e.get('week_no') is None else str(e.get('week_no'))
        p[f'R{row_num}C7'] = e.get('overall_percent') or ''
        p[f'R{row_num}C8'] = e.get('parents_remarks') or ''
        p[f'R{row_num}C9'] = ''
        p[f'R{row_num}C10'] = e.get('mentor_name') or ''
        written += 1
    return patch_by_section, written, truncated


def _sif_apply_less_attendance_import(
    grouped, by_enrollment, less_sec_map, sem_roman, updated_by_faculty=None
):
    matched = 0
    skipped_ns = 0
    records_written = 0
    truncated_students = 0
    for en_key, raw_entries in grouped.items():
        student = by_enrollment.get(en_key)
        if not student:
            skipped_ns += 1
            continue
        entries = sif_less_attendance_excel_import.dedupe_less_attendance_entries(list(raw_entries))
        existing_by_section: dict[str, dict] = {}
        rec_objs = {
            r.section_key: r
            for r in StudentSifRecord.objects.filter(
                student=student, section_key__in=list(less_sec_map.keys())
            )
        }
        for sk in less_sec_map.keys():
            rec_obj = rec_objs.get(sk)
            existing_by_section[sk] = (
                dict(rec_obj.payload) if rec_obj and isinstance(rec_obj.payload, dict) else {}
            )
        patch_by_section, _written, truncated = _sif_build_less_attendance_section_patches(
            entries, less_sec_map, sem_roman, existing_payload_by_section=existing_by_section
        )
        if truncated:
            truncated_students += 1
        for section_key, section_meta in less_sec_map.items():
            old = dict(existing_by_section.get(section_key) or {})
            old.update(patch_by_section.get(section_key) or {})
            student_sif_record_update_or_create_retry(
                student=student,
                section_key=section_key,
                defaults={
                    'department': student.department,
                    'section_label': section_meta.get('label') or section_key,
                    'payload': old,
                    'updated_by': updated_by_faculty,
                },
            )
            records_written += 1
        matched += 1
    return matched, skipped_ns, records_written, truncated_students


def _sif_build_less_attendance_preview(grouped, by_enrollment, less_sec_map, sem_roman, not_in_scope_label):
    capacity = len(_sif_less_attendance_slots(less_sec_map))
    in_scope_students = [stu for stu in by_enrollment.values() if stu is not None]
    rec_map: dict[tuple[int, str], dict] = {}
    if in_scope_students:
        for rec in StudentSifRecord.objects.filter(
            student__in=in_scope_students,
            section_key__in=list(less_sec_map.keys()),
        ).only('student_id', 'section_key', 'payload'):
            rec_map[(rec.student_id, rec.section_key)] = (
                dict(rec.payload) if isinstance(rec.payload, dict) else {}
            )
    out = []
    for en_key, raw_entries in grouped.items():
        stu = by_enrollment.get(en_key)
        entries = sif_less_attendance_excel_import.dedupe_less_attendance_entries(list(raw_entries))
        existing_by_section = {}
        if stu:
            for sk in less_sec_map.keys():
                existing_by_section[sk] = rec_map.get((stu.id, sk), {})
        _patch, written, truncated = _sif_build_less_attendance_section_patches(
            entries, less_sec_map, sem_roman, existing_payload_by_section=existing_by_section
        )
        warnings = []
        if not stu:
            warnings.append(f'Enrollment not in {not_in_scope_label}')
        if truncated:
            warnings.append(
                f'{truncated} row(s) exceed SIF capacity ({capacity} slots); only first {written} kept'
            )
        out.append(
            {
                'enrollment': en_key,
                'student_name': stu.name if stu else '',
                'in_scope': stu is not None,
                'entry_count': len(entries),
                'written_count': written,
                'warnings': warnings,
            }
        )
    return out


def _sif_poor_result_sections_map(sections):
    sec_by_key = {s['key']: s for s in sections}
    out = OrderedDict()
    for sk in sif_poor_result_excel_import.POOR_RESULT_SECTION_KEYS:
        meta = sec_by_key.get(sk)
        if meta:
            out[sk] = meta
    return out


def _sif_poor_result_slots(poor_sec_map):
    """
    Stable slot order for poor-result phone-call pages.
    Returns list[(section_key, row_num, srno)] sorted by workbook Sr.No.
    """
    rows = []
    seen_sr = set()
    for section_key, meta in poor_sec_map.items():
        sr_map = meta.get('srno_row_map') or {}
        for srno, row_num in sorted(sr_map.items(), key=lambda x: int(x[0])):
            sri = int(srno)
            if sri in seen_sr:
                continue
            seen_sr.add(sri)
            rows.append((section_key, int(row_num), sri))
    rows.sort(key=lambda x: x[2])
    return rows


def _sif_poor_row_has_data(payload: dict, row_num: int) -> bool:
    for c in range(2, 11):
        v = payload.get(f'R{row_num}C{c}')
        if str(v or '').strip():
            return True
    return False


def _sif_build_poor_result_section_patches(
    entries,
    poor_sec_map,
    sem_roman,
    existing_payload_by_section: dict[str, dict] | None = None,
):
    """
    Build per-section payload patches for poor-result phone-call pages.
    """
    slots = _sif_poor_result_slots(poor_sec_map)
    patch_by_section = {k: {} for k in poor_sec_map.keys()}
    if not slots:
        return patch_by_section, 0, 0

    existing_payload_by_section = existing_payload_by_section or {}
    occupied_idx: set[int] = set()
    for idx, (section_key, row_num, _sr) in enumerate(slots):
        existing = existing_payload_by_section.get(section_key) or {}
        if _sif_poor_row_has_data(existing, row_num):
            occupied_idx.add(idx)

    last_filled_idx = max(occupied_idx) if occupied_idx else -1
    free_idx_after_last = [i for i in range(last_filled_idx + 1, len(slots)) if i not in occupied_idx]

    written = 0
    truncated = 0
    for e in entries:
        if not free_idx_after_last:
            truncated += 1
            continue
        slot_idx = free_idx_after_last.pop(0)
        section_key, row_num, _sr = slots[slot_idx]
        p = patch_by_section[section_key]
        p[f'R{row_num}C2'] = sem_roman
        p[f'R{row_num}C3'] = e.get('call_date') or ''
        p[f'R{row_num}C4'] = e.get('call_time') or ''
        p[f'R{row_num}C5'] = e.get('relation') or ''
        p[f'R{row_num}C6'] = e.get('exam_with_marks') or ''
        p[f'R{row_num}C7'] = e.get('failed_subject') or ''
        p[f'R{row_num}C8'] = e.get('parents_remarks') or ''
        p[f'R{row_num}C9'] = e.get('mentor_name') or ''
        written += 1
    return patch_by_section, written, truncated


def _sif_apply_poor_result_import(
    grouped, by_enrollment, poor_sec_map, sem_roman, updated_by_faculty=None
):
    matched = 0
    skipped_ns = 0
    records_written = 0
    truncated_students = 0
    for en_key, raw_entries in grouped.items():
        student = by_enrollment.get(en_key)
        if not student:
            skipped_ns += 1
            continue
        entries = sif_poor_result_excel_import.dedupe_poor_result_entries(list(raw_entries))
        existing_by_section: dict[str, dict] = {}
        rec_objs = {
            r.section_key: r
            for r in StudentSifRecord.objects.filter(
                student=student, section_key__in=list(poor_sec_map.keys())
            )
        }
        for sk in poor_sec_map.keys():
            rec_obj = rec_objs.get(sk)
            existing_by_section[sk] = (
                dict(rec_obj.payload) if rec_obj and isinstance(rec_obj.payload, dict) else {}
            )
        patch_by_section, _written, truncated = _sif_build_poor_result_section_patches(
            entries, poor_sec_map, sem_roman, existing_payload_by_section=existing_by_section
        )
        if truncated:
            truncated_students += 1
        for section_key, section_meta in poor_sec_map.items():
            old = dict(existing_by_section.get(section_key) or {})
            old.update(patch_by_section.get(section_key) or {})
            student_sif_record_update_or_create_retry(
                student=student,
                section_key=section_key,
                defaults={
                    'department': student.department,
                    'section_label': section_meta.get('label') or section_key,
                    'payload': old,
                    'updated_by': updated_by_faculty,
                },
            )
            records_written += 1
        matched += 1
    return matched, skipped_ns, records_written, truncated_students


def _sif_build_poor_result_preview(grouped, by_enrollment, poor_sec_map, sem_roman, not_in_scope_label):
    capacity = len(_sif_poor_result_slots(poor_sec_map))
    in_scope_students = [stu for stu in by_enrollment.values() if stu is not None]
    rec_map: dict[tuple[int, str], dict] = {}
    if in_scope_students:
        for rec in StudentSifRecord.objects.filter(
            student__in=in_scope_students,
            section_key__in=list(poor_sec_map.keys()),
        ).only('student_id', 'section_key', 'payload'):
            rec_map[(rec.student_id, rec.section_key)] = (
                dict(rec.payload) if isinstance(rec.payload, dict) else {}
            )
    out = []
    for en_key, raw_entries in grouped.items():
        stu = by_enrollment.get(en_key)
        entries = sif_poor_result_excel_import.dedupe_poor_result_entries(list(raw_entries))
        existing_by_section = {}
        if stu:
            for sk in poor_sec_map.keys():
                existing_by_section[sk] = rec_map.get((stu.id, sk), {})
        _patch, written, truncated = _sif_build_poor_result_section_patches(
            entries, poor_sec_map, sem_roman, existing_payload_by_section=existing_by_section
        )
        warnings = []
        if not stu:
            warnings.append(f'Enrollment not in {not_in_scope_label}')
        if truncated:
            warnings.append(
                f'{truncated} row(s) exceed SIF capacity ({capacity} slots); only first {written} kept'
            )
        out.append(
            {
                'enrollment': en_key,
                'student_name': stu.name if stu else '',
                'in_scope': stu is not None,
                'entry_count': len(entries),
                'written_count': written,
                'warnings': warnings,
            }
        )
    return out


def _faculty_sif_students_queryset(faculty, dept, get_params):
    """
    Mentorship students with SIF aggregates; supports q, batch, sort (roll|name|batch|updated).
    """
    m_ids = list(faculty_ids_equivalent_for_portal(faculty))
    qs = (
        Student.objects.filter(mentor_id__in=m_ids, department=dept)
        .select_related('batch')
        .annotate(
            roll_no_int=Cast('roll_no', IntegerField()),
            sif_last=Max('sif_records__updated_at'),
            sif_sections_n=Count('sif_records', distinct=True),
        )
    )
    q = (get_params.get('q') or '').strip()
    if q:
        qs = qs.filter(Q(name__icontains=q) | Q(roll_no__icontains=q) | Q(enrollment_no__icontains=q))
    bid = (get_params.get('batch') or '').strip()
    if bid:
        try:
            qs = qs.filter(batch_id=int(bid))
        except (ValueError, TypeError):
            pass
    sort = (get_params.get('sort') or 'roll').strip().lower()
    if sort == 'name':
        qs = qs.order_by('name', 'roll_no_int', 'roll_no')
    elif sort == 'batch':
        qs = qs.order_by('batch__name', 'roll_no_int', 'roll_no')
    elif sort == 'updated':
        qs = qs.order_by(F('sif_last').desc(nulls_last=True), 'batch__name', 'roll_no_int', 'roll_no')
    else:
        qs = qs.order_by('batch__name', 'roll_no_int', 'roll_no')
    return qs


def _faculty_sif_batch_filter_choices(faculty, dept):
    m_ids = list(faculty_ids_equivalent_for_portal(faculty))
    ids = (
        Student.objects.filter(mentor_id__in=m_ids, department=dept)
        .values_list('batch_id', flat=True)
        .distinct()
    )
    return Batch.objects.filter(id__in=ids).order_by('name')


def _sif_apply_personal_d2d_rows(sections, headers, rows, by_enrollment, updated_by_faculty=None):
    """
    Merge D2D Excel rows into StudentSifRecord for personal sections.
    by_enrollment: normalized enrollment -> Student (mentees or admin scope).
    Returns (matched, skipped_no_student, skipped_no_enrollment, sections_touched).
    """
    sec_by_key = {s['key']: s for s in sections}
    matched = 0
    skipped_no_student = 0
    skipped_no_enrollment = 0
    sections_touched = 0
    for vals in rows:
        payloads, en = merge_payloads_for_row(headers, vals)
        if not en:
            skipped_no_enrollment += 1
            continue
        student = by_enrollment.get(en)
        if not student:
            skipped_no_student += 1
            continue
        matched += 1
        for sk in SIF_PERSONAL_SECTION_KEYS:
            new_p = payloads.get(sk) or {}
            if not new_p:
                continue
            meta = sec_by_key.get(sk)
            if not meta:
                continue
            rec = StudentSifRecord.objects.filter(student=student, section_key=sk).first()
            old = dict(rec.payload) if rec and isinstance(rec.payload, dict) else {}
            merged = {**old, **new_p}
            student_sif_record_update_or_create_retry(
                student=student,
                section_key=sk,
                defaults={
                    'department': student.department,
                    'section_label': meta.get('label') or sk,
                    'payload': merged,
                    'updated_by': updated_by_faculty,
                },
            )
            sections_touched += 1
    return matched, skipped_no_student, skipped_no_enrollment, sections_touched


def _sif_build_personal_import_preview(headers, rows, by_enrollment, not_in_scope_label='your mentorship list'):
    """Rows for the import preview table (no DB writes)."""
    out = []
    for vals in rows:
        payloads, en = merge_payloads_for_row(headers, vals)
        stu = by_enrollment.get(en) if en else None
        fc = sum(len(payloads.get(sk) or {}) for sk in SIF_PERSONAL_SECTION_KEYS)
        nonempty_sec = [sk for sk in SIF_PERSONAL_SECTION_KEYS if payloads.get(sk)]
        warnings = []
        if not en:
            warnings.append('No enrollment found in this row')
        elif len(en) < 5 or not en.isdigit():
            warnings.append('Enrollment must be a numeric LJU id (5+ digits)')
        elif not stu:
            warnings.append(f'Enrollment not in {not_in_scope_label}')
        if fc == 0 and en and stu:
            warnings.append('No spreadsheet columns mapped to SIF personal fields')
        out.append(
            {
                'enrollment': en or '—',
                'student_name': stu.name if stu else '',
                'in_mentorship': stu is not None,
                'field_count': fc,
                'sections_nonempty': len(nonempty_sec),
                'warnings': warnings,
            }
        )
    return out


def faculty_sif_enabled_for_department(dept):
    """True when SIF is allowed for faculty in this department's institute semester."""
    sem = getattr(dept, 'institute_semester', None) if dept else None
    return bool(getattr(sem, 'faculty_sif_enabled', True))


def _faculty_allowed_sif_student(request, student_id):
    faculty = get_faculty_user(request)
    dept = get_faculty_working_department(request)
    if not faculty or not dept:
        return faculty, dept, None
    mentees = _faculty_mentorship_students_for_dept(faculty, dept)
    student = next((s for s in mentees if s.id == student_id), None)
    return faculty, dept, student


def _sif_portal_section_choices():
    secs = sif_template.filter_sif_sections_for_portal(sif_template.load_sif_sections())
    return [{'key': s.get('key') or '', 'label': s.get('label') or (s.get('key') or '')} for s in secs if s.get('key')]


@login_required
def faculty_sif_students(request):
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_mentorship')
    if blocked:
        return blocked
    if not faculty_sif_enabled_for_department(dept):
        messages.error(request, 'SIF is not available for this period.')
        return redirect('core:faculty_dashboard')
    sections = sif_template.filter_sif_sections_for_portal(sif_template.load_sif_sections())
    if request.method == 'POST':
        op = (request.POST.get('op') or '').strip().lower()
        section_key = (request.POST.get('section_key') or '').strip()
        next_qs = (request.POST.get('next_qs') or '').strip()
        allowed_keys = {s.get('key') for s in sections if s.get('key')}
        if section_key not in allowed_keys:
            messages.error(request, 'Choose a valid SIF page for bulk action.')
            return redirect(f'{reverse("core:faculty_sif_students")}?{next_qs}' if next_qs else reverse('core:faculty_sif_students'))
        students_scope = list(_faculty_sif_students_queryset(faculty, dept, request.POST))
        if not students_scope:
            messages.error(request, 'No students match current filters for bulk action.')
            return redirect(f'{reverse("core:faculty_sif_students")}?{next_qs}' if next_qs else reverse('core:faculty_sif_students'))
        section_label = next((s.get('label') for s in sections if s.get('key') == section_key), section_key)
        if op == 'clear_page':
            deleted, _ = student_sif_queryset_delete_retry(
                StudentSifRecord.objects.filter(
                    student__in=students_scope, section_key=section_key
                )
            )
            messages.success(
                request,
                f'Cleared page "{section_label}" for {len(students_scope)} student(s). '
                f'{deleted} record row(s) removed.',
            )
        elif op == 'copy_page':
            try:
                src_id = int(request.POST.get('source_student_id') or '0')
            except (TypeError, ValueError):
                src_id = 0
            src = next((s for s in students_scope if s.id == src_id), None)
            if not src:
                messages.error(request, 'Select a valid source student from current filtered list.')
                return redirect(f'{reverse("core:faculty_sif_students")}?{next_qs}' if next_qs else reverse('core:faculty_sif_students'))
            src_rec = StudentSifRecord.objects.filter(student=src, section_key=section_key).first()
            src_payload = dict(src_rec.payload) if src_rec and isinstance(src_rec.payload, dict) else {}
            if not src_payload:
                messages.error(request, 'Source student has no saved data on that page.')
                return redirect(f'{reverse("core:faculty_sif_students")}?{next_qs}' if next_qs else reverse('core:faculty_sif_students'))
            touched = 0
            for stu in students_scope:
                student_sif_record_update_or_create_retry(
                    student=stu,
                    section_key=section_key,
                    defaults={
                        'department': stu.department,
                        'section_label': section_label,
                        'payload': dict(src_payload),
                        'updated_by': faculty,
                    },
                )
                touched += 1
            messages.success(
                request,
                f'Applied page "{section_label}" from {src.name} to {touched} student(s).',
            )
        else:
            messages.error(request, 'Unknown bulk SIF operation.')
        return redirect(f'{reverse("core:faculty_sif_students")}?{next_qs}' if next_qs else reverse('core:faculty_sif_students'))
    students = list(_faculty_sif_students_queryset(faculty, dept, request.GET))
    batch_choices = _faculty_sif_batch_filter_choices(faculty, dept)
    preview_session = request.session.get(SIF_D2D_IMPORT_PREVIEW_SESSION_KEY)
    import_preview_rows = None
    import_preview_path = None
    if isinstance(preview_session, dict):
        ok_d2d = preview_session.get('owner_kind') == 'faculty' and preview_session.get('owner_id') == faculty.id
        if not ok_d2d and preview_session.get('faculty_id') == faculty.id:
            ok_d2d = preview_session.get('owner_kind') != 'admin'
        if ok_d2d:
            import_preview_rows = preview_session.get('rows')
            import_preview_path = preview_session.get('path')
    mooc_sess = request.session.get(SIF_MOOC_IMPORT_PREVIEW_SESSION_KEY)
    mooc_preview_rows = None
    mooc_preview_path = None
    if isinstance(mooc_sess, dict) and mooc_sess.get('owner_kind') == 'faculty' and mooc_sess.get('owner_id') == faculty.id:
        mooc_preview_rows = mooc_sess.get('rows')
        mooc_preview_path = mooc_sess.get('path')
    proj_sess = request.session.get(SIF_PROJECT_TITLE_IMPORT_PREVIEW_SESSION_KEY)
    project_title_preview_rows = None
    project_title_preview_path = None
    project_title_preview_sem = None
    if isinstance(proj_sess, dict) and proj_sess.get('owner_kind') == 'faculty' and proj_sess.get('owner_id') == faculty.id:
        project_title_preview_rows = proj_sess.get('rows')
        project_title_preview_path = proj_sess.get('path')
        project_title_preview_sem = proj_sess.get('project_semester')
    misc_sess = request.session.get(SIF_MISC_SEM_IMPORT_PREVIEW_SESSION_KEY)
    misc_preview_rows = None
    misc_preview_path = None
    misc_preview_page = None
    misc_preview_sem = None
    if isinstance(misc_sess, dict) and misc_sess.get('owner_kind') == 'faculty' and misc_sess.get('owner_id') == faculty.id:
        misc_preview_rows = misc_sess.get('rows')
        misc_preview_path = misc_sess.get('path')
        misc_preview_page = misc_sess.get('misc_page_kind')
        misc_preview_sem = misc_sess.get('misc_semester')
    less_sess = request.session.get(SIF_LESS_ATTD_IMPORT_PREVIEW_SESSION_KEY)
    less_preview_rows = None
    less_preview_path = None
    less_preview_sem = None
    less_preview_detected = None
    if isinstance(less_sess, dict) and less_sess.get('owner_kind') == 'faculty' and less_sess.get('owner_id') == faculty.id:
        less_preview_rows = less_sess.get('rows')
        less_preview_path = less_sess.get('path')
        less_preview_sem = less_sess.get('less_semester')
        less_preview_detected = less_sess.get('detected_semesters') or []
    poor_sess = request.session.get(SIF_POOR_RESULT_IMPORT_PREVIEW_SESSION_KEY)
    poor_preview_rows = None
    poor_preview_path = None
    poor_preview_sem = None
    poor_preview_detected = None
    if (
        isinstance(poor_sess, dict)
        and poor_sess.get('owner_kind') == 'faculty'
        and poor_sess.get('owner_id') == faculty.id
    ):
        poor_preview_rows = poor_sess.get('rows')
        poor_preview_path = poor_sess.get('path')
        poor_preview_sem = poor_sess.get('poor_semester')
        poor_preview_detected = poor_sess.get('detected_semesters') or []
    ctx = {
        'faculty': faculty,
        'students': students,
        'sif_section_count': len(sections),
        'batch_choices': batch_choices,
        'filter_q': (request.GET.get('q') or '').strip(),
        'filter_batch': (request.GET.get('batch') or '').strip(),
        'filter_sort': (request.GET.get('sort') or 'roll').strip(),
        'import_preview_rows': import_preview_rows,
        'import_preview_ready': bool(import_preview_path),
        'mooc_preview_rows': mooc_preview_rows,
        'mooc_preview_ready': bool(mooc_preview_path),
        'project_title_preview_rows': project_title_preview_rows,
        'project_title_preview_ready': bool(project_title_preview_path),
        'project_title_preview_sem': project_title_preview_sem,
        'sif_project_semester_choices': sif_project_title_excel_import.project_semester_form_choices(),
        'misc_preview_rows': misc_preview_rows,
        'misc_preview_ready': bool(misc_preview_path),
        'misc_preview_page': misc_preview_page,
        'misc_preview_sem': misc_preview_sem,
        'sif_misc_page_choices': sif_misc_semester_excel_import.MISC_PAGE_CHOICES,
        'sif_misc_semester_choices': sif_misc_semester_excel_import.MISC_SEM_CHOICES,
        'less_preview_rows': less_preview_rows,
        'less_preview_ready': bool(less_preview_path),
        'less_preview_sem': less_preview_sem,
        'less_preview_detected': less_preview_detected,
        'sif_less_semester_choices': sif_less_attendance_excel_import.LESS_ATTENDANCE_SEM_CHOICES,
        'sif_section_choices': _sif_portal_section_choices(),
    }
    return render(request, 'core/faculty/sif_students.html', ctx)


@login_required
def faculty_sif_students_export_csv(request):
    """Export mentee list (respects same filters as the SIF student list)."""
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context.')
        return redirect('core:faculty_dashboard')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_mentorship')
    if blocked:
        return blocked
    if not faculty_sif_enabled_for_department(dept):
        messages.error(request, 'SIF is not available for this period.')
        return redirect('core:faculty_dashboard')
    students = _faculty_sif_students_queryset(faculty, dept, request.GET)
    sio = StringIO()
    w = csv.writer(sio)
    w.writerow(
        [
            'Roll no',
            'Name',
            'Batch',
            'Enrollment no',
            'SIF sections saved',
            'Last SIF activity (UTC)',
        ]
    )
    for s in students:
        last = getattr(s, 'sif_last', None)
        w.writerow(
            [
                s.roll_no,
                s.name,
                s.batch.name if s.batch_id else '',
                (s.enrollment_no or '').strip(),
                getattr(s, 'sif_sections_n', 0) or 0,
                last.strftime('%Y-%m-%d %H:%M') if last else '',
            ]
        )
    resp = HttpResponse('\ufeff' + sio.getvalue(), content_type='text/csv; charset=utf-8')
    resp['Content-Disposition'] = 'attachment; filename="sif_mentorship_students.csv"'
    return resp


@login_required
def faculty_sif_import_personal_excel(request):
    """
    Upload D2D-style Excel (Personal Info pages 1–4). Match mentees by enrollment number only;
    merge into StudentSifRecord for sections 1–4. Optional preview stores a temp file in-session.
    """
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_mentorship')
    if blocked:
        return blocked
    if not faculty_sif_enabled_for_department(dept):
        messages.error(request, 'SIF is not available for this period.')
        return redirect('core:faculty_dashboard')
    if request.method != 'POST':
        return redirect('core:faculty_sif_students')

    action = (request.POST.get('action') or 'apply').strip().lower()

    if action == 'confirm_import':
        sess = request.session.get(SIF_D2D_IMPORT_PREVIEW_SESSION_KEY)
        sess_ok = isinstance(sess, dict) and (
            (sess.get('owner_kind') == 'faculty' and sess.get('owner_id') == faculty.id)
            or (sess.get('faculty_id') == faculty.id and sess.get('owner_kind') != 'admin')
        )
        if not sess_ok:
            messages.error(request, 'Import preview expired or invalid. Upload the file again.')
            return redirect('core:faculty_sif_students')
        path = sess.get('path')
        if not path or not os.path.isfile(path):
            request.session.pop(SIF_D2D_IMPORT_PREVIEW_SESSION_KEY, None)
            messages.error(request, 'Temporary import file was removed. Upload again.')
            return redirect('core:faculty_sif_students')
        sheet_name = (sess.get('sheet_name') or '').strip()
        try:
            from openpyxl import load_workbook

            wb = load_workbook(path, data_only=True)
        except Exception as exc:
            messages.error(request, f'Could not read stored Excel: {exc}')
            return redirect('core:faculty_sif_students')
        if sheet_name and sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb[wb.sheetnames[0]]
        headers, _cols, rows = parse_d2d_sheet(ws)
        wb.close()
        sections = sif_template.load_sif_sections()
        mentees = _faculty_mentorship_students_for_dept(faculty, dept)
        by_enrollment = _enrollment_map_from_students(mentees)
        matched, skipped_no_student, skipped_no_enrollment, sections_touched = _sif_apply_personal_d2d_rows(
            sections, headers, rows, by_enrollment, updated_by_faculty=faculty
        )
        try:
            os.unlink(path)
        except OSError:
            pass
        request.session.pop(SIF_D2D_IMPORT_PREVIEW_SESSION_KEY, None)
        messages.success(
            request,
            f'Import applied: {matched} mentee(s) matched by enrollment · '
            f'{sections_touched} section record(s) updated · '
            f'{skipped_no_student} row(s) skipped (enrollment not in your mentorship list) · '
            f'{skipped_no_enrollment} row(s) skipped (no enrollment in row).',
        )
        return redirect('core:faculty_sif_students')

    if action == 'cancel_import':
        sess = request.session.pop(SIF_D2D_IMPORT_PREVIEW_SESSION_KEY, None)
        if isinstance(sess, dict):
            p = sess.get('path')
            if p and os.path.isfile(p):
                try:
                    os.unlink(p)
                except OSError:
                    pass
        messages.info(request, 'Import preview cancelled.')
        return redirect('core:faculty_sif_students')

    up = request.FILES.get('personal_info_excel')
    if not up:
        messages.error(request, 'Choose an Excel file (.xlsx).')
        return redirect('core:faculty_sif_students')
    if not up.name.lower().endswith('.xlsx'):
        messages.error(request, 'Upload a .xlsx file only.')
        return redirect('core:faculty_sif_students')

    sheet_name = (request.POST.get('sheet_name') or '').strip()
    raw = up.read()
    try:
        from openpyxl import load_workbook

        wb = load_workbook(BytesIO(raw), data_only=True)
    except Exception as exc:
        messages.error(request, f'Could not read Excel: {exc}')
        return redirect('core:faculty_sif_students')

    if sheet_name and sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    else:
        ws = wb[wb.sheetnames[0]]

    headers, _cols, rows = parse_d2d_sheet(ws)
    wb.close()

    if not headers or not rows:
        messages.error(request, 'No data rows found (expected headers on row 4, data from row 5).')
        return redirect('core:faculty_sif_students')

    sections = sif_template.load_sif_sections()
    mentees = _faculty_mentorship_students_for_dept(faculty, dept)
    by_enrollment = _enrollment_map_from_students(mentees)

    if action == 'preview_import':
        old = request.session.get(SIF_D2D_IMPORT_PREVIEW_SESSION_KEY)
        if isinstance(old, dict) and old.get('path') and os.path.isfile(old['path']):
            try:
                os.unlink(old['path'])
            except OSError:
                pass
        preview_rows = _sif_build_personal_import_preview(headers, rows, by_enrollment)
        fd, path = tempfile.mkstemp(suffix='.xlsx')
        os.close(fd)
        with open(path, 'wb') as fh:
            fh.write(raw)
        request.session[SIF_D2D_IMPORT_PREVIEW_SESSION_KEY] = {
            'path': path,
            'owner_kind': 'faculty',
            'owner_id': faculty.id,
            'faculty_id': faculty.id,
            'rows': preview_rows,
            'sheet_name': sheet_name,
        }
        request.session.modified = True
        messages.info(request, 'Review the preview below, then click Apply import to write to SIF.')
        return redirect('core:faculty_sif_students')

    matched, skipped_no_student, skipped_no_enrollment, sections_touched = _sif_apply_personal_d2d_rows(
        sections, headers, rows, by_enrollment, updated_by_faculty=faculty
    )
    messages.success(
        request,
        f'Import finished: {matched} mentee(s) matched by enrollment · '
        f'{sections_touched} section record(s) updated · '
        f'{skipped_no_student} row(s) skipped (enrollment not in your mentorship list) · '
        f'{skipped_no_enrollment} row(s) skipped (no enrollment in row).',
    )
    return redirect('core:faculty_sif_students')


@login_required
def faculty_sif_import_mooc_excel(request):
    """
    Coursera / MOOC gradebook .xlsx → SIF page 31 (MOOC). Match mentees by enrollment.
    Same column layout as the institute gradebook export (headers + data rows).
    """
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_mentorship')
    if blocked:
        return blocked
    if not faculty_sif_enabled_for_department(dept):
        messages.error(request, 'SIF is not available for this period.')
        return redirect('core:faculty_dashboard')
    if request.method != 'POST':
        return redirect('core:faculty_sif_students')

    action = (request.POST.get('action') or 'apply').strip().lower()
    sections = sif_template.load_sif_sections()
    mooc_meta = sif_mooc_excel_import.resolve_mooc_course_section_meta(sections)
    if not mooc_meta:
        messages.error(request, 'MOOC section is missing from the SIF template workbook.')
        return redirect('core:faculty_sif_students')
    section_key = mooc_meta['key']
    mentees = _faculty_mentorship_students_for_dept(faculty, dept)
    by_enrollment = _enrollment_map_from_students(mentees)
    redirect_name = 'core:faculty_sif_students'

    if action == 'confirm_import':
        sess = request.session.get(SIF_MOOC_IMPORT_PREVIEW_SESSION_KEY)
        if not isinstance(sess, dict) or sess.get('owner_kind') != 'faculty' or sess.get('owner_id') != faculty.id:
            messages.error(request, 'MOOC import preview expired or invalid. Upload the file again.')
            return redirect(redirect_name)
        path = sess.get('path')
        if not path or not os.path.isfile(path):
            request.session.pop(SIF_MOOC_IMPORT_PREVIEW_SESSION_KEY, None)
            messages.error(request, 'Temporary file was removed. Upload again.')
            return redirect(redirect_name)
        sheet_name = (sess.get('sheet_name') or '').strip()
        try:
            from openpyxl import load_workbook

            wb = load_workbook(path, data_only=True)
        except Exception as exc:
            messages.error(request, f'Could not read stored Excel: {exc}')
            return redirect(redirect_name)
        if sheet_name and sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb[wb.sheetnames[0]]
        _hr, _cmap, records, err = sif_mooc_excel_import.parse_mooc_gradebook_sheet(ws)
        wb.close()
        if err:
            messages.error(request, err)
            return redirect(redirect_name)
        grouped = sif_mooc_excel_import.group_courses_by_enrollment(records)
        matched, skipped_ns, truncated, _rw = _sif_apply_mooc_import(
            grouped, by_enrollment, section_key, mooc_meta, updated_by_faculty=faculty
        )
        try:
            os.unlink(path)
        except OSError:
            pass
        request.session.pop(SIF_MOOC_IMPORT_PREVIEW_SESSION_KEY, None)
        messages.success(
            request,
            f'MOOC import applied: {matched} student(s) updated · '
            f'{skipped_ns} enrollment(s) in file not in your mentorship list · '
            f'{truncated} student(s) had more than 8 courses (only first 8 saved).',
        )
        return redirect(redirect_name)

    if action == 'cancel_mooc_import':
        sess = request.session.pop(SIF_MOOC_IMPORT_PREVIEW_SESSION_KEY, None)
        if isinstance(sess, dict):
            p = sess.get('path')
            if p and os.path.isfile(p):
                try:
                    os.unlink(p)
                except OSError:
                    pass
        messages.info(request, 'MOOC import preview cancelled.')
        return redirect(redirect_name)

    up = request.FILES.get('mooc_gradebook_excel')
    if not up:
        messages.error(request, 'Choose an Excel file (.xlsx).')
        return redirect(redirect_name)
    if not up.name.lower().endswith('.xlsx'):
        messages.error(request, 'Upload a .xlsx file only.')
        return redirect(redirect_name)

    sheet_name = (request.POST.get('mooc_sheet_name') or '').strip()
    raw = up.read()
    try:
        from openpyxl import load_workbook

        wb = load_workbook(BytesIO(raw), data_only=True)
    except Exception as exc:
        messages.error(request, f'Could not read Excel: {exc}')
        return redirect(redirect_name)

    if sheet_name and sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    else:
        ws = wb[wb.sheetnames[0]]

    _hr, _cmap, records, err = sif_mooc_excel_import.parse_mooc_gradebook_sheet(ws)
    wb.close()

    if err:
        messages.error(request, err)
        return redirect(redirect_name)
    if not records:
        messages.error(request, 'No data rows with enrollment numbers found under the header row.')
        return redirect(redirect_name)

    grouped = sif_mooc_excel_import.group_courses_by_enrollment(records)

    if action == 'preview_mooc_import':
        old = request.session.get(SIF_MOOC_IMPORT_PREVIEW_SESSION_KEY)
        if isinstance(old, dict) and old.get('path') and os.path.isfile(old['path']):
            try:
                os.unlink(old['path'])
            except OSError:
                pass
        preview_rows = _sif_build_mooc_import_preview(grouped, by_enrollment, 'your mentorship list')
        fd, path = tempfile.mkstemp(suffix='.xlsx')
        os.close(fd)
        with open(path, 'wb') as fh:
            fh.write(raw)
        request.session[SIF_MOOC_IMPORT_PREVIEW_SESSION_KEY] = {
            'path': path,
            'owner_kind': 'faculty',
            'owner_id': faculty.id,
            'rows': preview_rows,
            'sheet_name': sheet_name,
        }
        request.session.modified = True
        messages.info(request, 'Review the MOOC preview, then click Apply MOOC import.')
        return redirect(redirect_name)

    matched, skipped_ns, truncated, _rw = _sif_apply_mooc_import(
        grouped, by_enrollment, section_key, mooc_meta, updated_by_faculty=faculty
    )
    messages.success(
        request,
        f'MOOC import finished: {matched} student(s) updated · '
        f'{skipped_ns} enrollment(s) not in your mentorship list · '
        f'{truncated} student(s) had more than 8 courses (only first 8 saved).',
    )
    return redirect(redirect_name)


@login_required
def faculty_sif_import_project_titles_excel(request):
    """
    Batch project-title workbook (one tab per subject, group rows with enrollment) →
    SIF pages 41–47. Match mentees by enrollment; semester target chosen in the form.
    """
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_mentorship')
    if blocked:
        return blocked
    if not faculty_sif_enabled_for_department(dept):
        messages.error(request, 'SIF is not available for this period.')
        return redirect('core:faculty_dashboard')
    if request.method != 'POST':
        return redirect('core:faculty_sif_students')

    action = (request.POST.get('action') or 'apply').strip().lower()
    redirect_name = 'core:faculty_sif_students'
    sections = sif_template.load_sif_sections()
    mentees = _faculty_mentorship_students_for_dept(faculty, dept)
    by_enrollment = _enrollment_map_from_students(mentees)

    if action == 'confirm_import':
        sess = request.session.get(SIF_PROJECT_TITLE_IMPORT_PREVIEW_SESSION_KEY)
        if not isinstance(sess, dict) or sess.get('owner_kind') != 'faculty' or sess.get('owner_id') != faculty.id:
            messages.error(request, 'Import preview expired or invalid. Upload the file again.')
            return redirect(redirect_name)
        sem_choice = (sess.get('project_semester') or '').strip()
        section_key, section_meta = _sif_project_title_section_meta(sections, sem_choice)
        if not section_key or not section_meta:
            messages.error(request, 'Stored preview has an invalid semester. Upload again.')
            return redirect(redirect_name)
        path = sess.get('path')
        if not path or not os.path.isfile(path):
            request.session.pop(SIF_PROJECT_TITLE_IMPORT_PREVIEW_SESSION_KEY, None)
            messages.error(request, 'Temporary file was removed. Upload again.')
            return redirect(redirect_name)
        try:
            from openpyxl import load_workbook

            wb = load_workbook(path, data_only=True)
        except Exception as exc:
            messages.error(request, f'Could not read stored Excel: {exc}')
            return redirect(redirect_name)
        records, sheet_warnings = sif_project_title_excel_import.parse_project_title_batch_workbook(wb)
        wb.close()
        if not records:
            messages.error(request, 'No project rows found (expected tabs with Group ID / Enrollment No headers).')
            return redirect(redirect_name)
        grouped = sif_project_title_excel_import.group_entries_by_enrollment(records)
        matched, skipped_ns, truncated, _rw = _sif_apply_project_title_import(
            grouped, by_enrollment, section_key, section_meta, sem_choice, updated_by_faculty=faculty
        )
        try:
            os.unlink(path)
        except OSError:
            pass
        request.session.pop(SIF_PROJECT_TITLE_IMPORT_PREVIEW_SESSION_KEY, None)
        for w in sheet_warnings[:12]:
            messages.info(request, w)
        messages.success(
            request,
            f'Project titles import applied for {section_meta.get("label") or section_key}: '
            f'{matched} mentee(s) updated · {skipped_ns} enrollment(s) not in your mentorship list · '
            f'{truncated} student(s) had more than 10 subjects (only first 10 saved).',
        )
        return redirect(redirect_name)

    if action == 'cancel_project_title_import':
        sess = request.session.pop(SIF_PROJECT_TITLE_IMPORT_PREVIEW_SESSION_KEY, None)
        if isinstance(sess, dict):
            p = sess.get('path')
            if p and os.path.isfile(p):
                try:
                    os.unlink(p)
                except OSError:
                    pass
        messages.info(request, 'Project title import preview cancelled.')
        return redirect(redirect_name)

    sem_choice = (request.POST.get('project_semester') or '').strip()
    section_key, section_meta = _sif_project_title_section_meta(sections, sem_choice)
    if not section_key or not section_meta:
        messages.error(request, 'Choose which SIF semester page (41–47) to fill.')
        return redirect(redirect_name)

    up = request.FILES.get('project_title_excel')
    if not up:
        messages.error(request, 'Choose an Excel file (.xlsx).')
        return redirect(redirect_name)
    if not up.name.lower().endswith('.xlsx'):
        messages.error(request, 'Upload a .xlsx file only.')
        return redirect(redirect_name)

    raw = up.read()
    try:
        from openpyxl import load_workbook

        wb = load_workbook(BytesIO(raw), data_only=True)
    except Exception as exc:
        messages.error(request, f'Could not read Excel: {exc}')
        return redirect(redirect_name)

    records, sheet_warnings = sif_project_title_excel_import.parse_project_title_batch_workbook(wb)
    wb.close()

    if not records:
        messages.error(
            request,
            'No project rows found. Use the institute batch workbook (one sheet per subject; '
            'row with Group ID, CASE, Enrollment No, Project Title).',
        )
        return redirect(redirect_name)

    grouped = sif_project_title_excel_import.group_entries_by_enrollment(records)

    if action == 'preview_project_title_import':
        old = request.session.get(SIF_PROJECT_TITLE_IMPORT_PREVIEW_SESSION_KEY)
        if isinstance(old, dict) and old.get('path') and os.path.isfile(old['path']):
            try:
                os.unlink(old['path'])
            except OSError:
                pass
        preview_rows = _sif_build_project_title_import_preview(grouped, by_enrollment, 'your mentorship list')
        fd, path = tempfile.mkstemp(suffix='.xlsx')
        os.close(fd)
        with open(path, 'wb') as fh:
            fh.write(raw)
        request.session[SIF_PROJECT_TITLE_IMPORT_PREVIEW_SESSION_KEY] = {
            'path': path,
            'owner_kind': 'faculty',
            'owner_id': faculty.id,
            'rows': preview_rows,
            'project_semester': sem_choice,
        }
        request.session.modified = True
        for w in sheet_warnings[:8]:
            messages.info(request, w)
        messages.info(request, 'Review the preview, then apply to write the selected SIF semester page.')
        return redirect(redirect_name)

    matched, skipped_ns, truncated, _rw = _sif_apply_project_title_import(
        grouped, by_enrollment, section_key, section_meta, sem_choice, updated_by_faculty=faculty
    )
    for w in sheet_warnings[:12]:
        messages.info(request, w)
    messages.success(
        request,
        f'Project titles import finished for {section_meta.get("label") or section_key}: '
        f'{matched} mentee(s) updated · {skipped_ns} enrollment(s) not in your mentorship list · '
        f'{truncated} student(s) had more than 10 subjects (only first 10 saved).',
    )
    return redirect(redirect_name)


@login_required
def faculty_sif_import_misc_semester_excel(request):
    """Hostel (34), Co-curricular (35), Scholarship (36/37) — one semester band per upload."""
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_mentorship')
    if blocked:
        return blocked
    if not faculty_sif_enabled_for_department(dept):
        messages.error(request, 'SIF is not available for this period.')
        return redirect('core:faculty_dashboard')
    if request.method != 'POST':
        return redirect('core:faculty_sif_students')

    action = (request.POST.get('action') or 'apply').strip().lower()
    redirect_name = 'core:faculty_sif_students'
    sections = sif_template.load_sif_sections()
    sec_by_key = {s['key']: s for s in sections}
    mentees = _faculty_mentorship_students_for_dept(faculty, dept)
    by_enrollment = _enrollment_map_from_students(mentees)
    section_key = None
    section_meta = None

    if action == 'confirm_import':
        sess = request.session.get(SIF_MISC_SEM_IMPORT_PREVIEW_SESSION_KEY)
        if not isinstance(sess, dict) or sess.get('owner_kind') != 'faculty' or sess.get('owner_id') != faculty.id:
            messages.error(request, 'Import preview expired or invalid. Upload the file again.')
            return redirect(redirect_name)
        page_kind = (sess.get('misc_page_kind') or '').strip().lower()
        sem_choice = (sess.get('misc_semester') or '').strip()
        sem_num = sif_misc_semester_excel_import.misc_semester_index(sem_choice)
        if sem_num is None:
            messages.error(request, 'Stored preview is invalid. Upload again.')
            return redirect(redirect_name)
        path = sess.get('path')
        if not path or not os.path.isfile(path):
            request.session.pop(SIF_MISC_SEM_IMPORT_PREVIEW_SESSION_KEY, None)
            messages.error(request, 'Temporary file was removed. Upload again.')
            return redirect(redirect_name)
        try:
            from openpyxl import load_workbook

            wb = load_workbook(path, data_only=True)
        except Exception as exc:
            messages.error(request, f'Could not read stored Excel: {exc}')
            return redirect(redirect_name)
        records, sheet_warnings = sif_misc_semester_excel_import.parse_student_misc_workbook(wb)
        wb.close()
        if not records:
            messages.error(request, 'No data rows with enrollment numbers found.')
            return redirect(redirect_name)
        grouped = sif_misc_semester_excel_import.group_misc_by_enrollment(records)
        if page_kind == 'all':
            sk_sch = sif_misc_semester_excel_import.scholarship_section_key_for_semester(sem_num)
            for sk in (
                sif_misc_semester_excel_import.HOSTEL_SECTION_KEY,
                sif_misc_semester_excel_import.CO_CURRICULAR_SECTION_KEY,
                sk_sch,
                sif_misc_semester_excel_import.MANISHBHAI_SECTION_KEY,
            ):
                if not sk or sk not in sec_by_key:
                    messages.error(
                        request,
                        'SIF template is missing a section needed for combined import (34–37 and page 40).',
                    )
                    return redirect(redirect_name)
            matched, skipped_ns, _rw = _sif_apply_misc_semester_import_all(
                grouped, by_enrollment, sec_by_key, sem_num, updated_by_faculty=faculty
            )
            msg_tail = (
                f'All pages 34–37 & 40 friends · Sem-{sem_num}: {matched} mentee(s) updated · '
                f'{skipped_ns} enrollment(s) not in your mentorship list.'
            )
        else:
            section_key, err = sif_misc_semester_excel_import.resolve_misc_import_target(page_kind, sem_choice)
            if err or not section_key:
                messages.error(request, 'Stored preview is invalid. Upload again.')
                return redirect(redirect_name)
            section_meta = sec_by_key.get(section_key)
            if not section_meta:
                messages.error(request, 'SIF template is missing this section.')
                return redirect(redirect_name)
            matched, skipped_ns, _rw = _sif_apply_misc_semester_import(
                grouped, by_enrollment, section_key, section_meta, page_kind, sem_num, updated_by_faculty=faculty
            )
            msg_tail = (
                f'{section_meta.get("label") or section_key} · Sem-{sem_num}: {matched} mentee(s) updated · '
                f'{skipped_ns} enrollment(s) not in your mentorship list.'
            )
        try:
            os.unlink(path)
        except OSError:
            pass
        request.session.pop(SIF_MISC_SEM_IMPORT_PREVIEW_SESSION_KEY, None)
        for sw in sheet_warnings[:10]:
            messages.info(request, sw)
        messages.success(request, msg_tail)
        return redirect(redirect_name)

    if action == 'cancel_misc_sem_import':
        sess = request.session.pop(SIF_MISC_SEM_IMPORT_PREVIEW_SESSION_KEY, None)
        if isinstance(sess, dict):
            p = sess.get('path')
            if p and os.path.isfile(p):
                try:
                    os.unlink(p)
                except OSError:
                    pass
        messages.info(request, 'Hostel / co-curricular / scholarship import preview cancelled.')
        return redirect(redirect_name)

    page_kind = (request.POST.get('misc_page_kind') or '').strip().lower()
    sem_choice = (request.POST.get('misc_semester') or '').strip()
    sem_num = sif_misc_semester_excel_import.misc_semester_index(sem_choice)
    if sem_num is None:
        messages.error(request, 'Choose semester (Sem-1 … Sem-8).')
        return redirect(redirect_name)
    if page_kind == 'all':
        sk_sch = sif_misc_semester_excel_import.scholarship_section_key_for_semester(sem_num)
        for sk in (
            sif_misc_semester_excel_import.HOSTEL_SECTION_KEY,
            sif_misc_semester_excel_import.CO_CURRICULAR_SECTION_KEY,
            sk_sch,
            sif_misc_semester_excel_import.MANISHBHAI_SECTION_KEY,
        ):
            if not sk or sk not in sec_by_key:
                messages.error(
                    request,
                    'SIF template is missing a section needed for combined import (34–37 and page 40).',
                )
                return redirect(redirect_name)
    else:
        section_key, err = sif_misc_semester_excel_import.resolve_misc_import_target(page_kind, sem_choice)
        if err or not section_key:
            messages.error(request, f'{err or "Choose a valid page type."}')
            return redirect(redirect_name)
        section_meta = sec_by_key.get(section_key)
        if not section_meta:
            messages.error(request, 'SIF template is missing this section.')
            return redirect(redirect_name)

    up = request.FILES.get('misc_details_excel')
    if not up:
        messages.error(request, 'Choose an Excel file (.xlsx).')
        return redirect(redirect_name)
    if not up.name.lower().endswith('.xlsx'):
        messages.error(request, 'Upload a .xlsx file only.')
        return redirect(redirect_name)

    raw = up.read()
    try:
        from openpyxl import load_workbook

        wb = load_workbook(BytesIO(raw), data_only=True)
    except Exception as exc:
        messages.error(request, f'Could not read Excel: {exc}')
        return redirect(redirect_name)

    records, sheet_warnings = sif_misc_semester_excel_import.parse_student_misc_workbook(wb)
    wb.close()

    if not records:
        messages.error(
            request,
            'No data rows found. Expected a header row with ENROLLMENT NO and columns for '
            'scholarship, co-curricular, hostel, and friends (see institute student-details format).',
        )
        return redirect(redirect_name)

    grouped = sif_misc_semester_excel_import.group_misc_by_enrollment(records)

    if action == 'preview_misc_import':
        old = request.session.get(SIF_MISC_SEM_IMPORT_PREVIEW_SESSION_KEY)
        if isinstance(old, dict) and old.get('path') and os.path.isfile(old['path']):
            try:
                os.unlink(old['path'])
            except OSError:
                pass
        if page_kind == 'all':
            preview_rows = _sif_build_misc_import_preview_all(
                grouped, by_enrollment, 'your mentorship list', sem_num
            )
        else:
            preview_rows = _sif_build_misc_import_preview(
                grouped, by_enrollment, 'your mentorship list', page_kind, sem_num
            )
        fd, path = tempfile.mkstemp(suffix='.xlsx')
        os.close(fd)
        with open(path, 'wb') as fh:
            fh.write(raw)
        request.session[SIF_MISC_SEM_IMPORT_PREVIEW_SESSION_KEY] = {
            'path': path,
            'owner_kind': 'faculty',
            'owner_id': faculty.id,
            'rows': preview_rows,
            'misc_page_kind': page_kind,
            'misc_semester': sem_choice,
        }
        request.session.modified = True
        for sw in sheet_warnings[:8]:
            messages.info(request, sw)
        messages.info(request, 'Review the preview, then apply to write the selected semester band.')
        return redirect(redirect_name)

    if page_kind == 'all':
        matched, skipped_ns, _rw = _sif_apply_misc_semester_import_all(
            grouped, by_enrollment, sec_by_key, sem_num, updated_by_faculty=faculty
        )
        msg_ok = (
            f'All pages 34–37 & 40 friends · Sem-{sem_num}: {matched} mentee(s) updated · '
            f'{skipped_ns} enrollment(s) not in your mentorship list.'
        )
    else:
        matched, skipped_ns, _rw = _sif_apply_misc_semester_import(
            grouped, by_enrollment, section_key, section_meta, page_kind, sem_num, updated_by_faculty=faculty
        )
        msg_ok = (
            f'{section_meta.get("label") or section_key} · Sem-{sem_num}: {matched} mentee(s) updated · '
            f'{skipped_ns} enrollment(s) not in your mentorship list.'
        )
    for sw in sheet_warnings[:10]:
        messages.info(request, sw)
    messages.success(request, msg_ok)
    return redirect(redirect_name)


@login_required
def faculty_sif_import_less_attendance_excel(request):
    """Week-wise less-attendance calls Excel → SIF pages 18–25 (semester-wise)."""
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_mentorship')
    if blocked:
        return blocked
    if not faculty_sif_enabled_for_department(dept):
        messages.error(request, 'SIF is not available for this period.')
        return redirect('core:faculty_dashboard')
    if request.method != 'POST':
        return redirect('core:faculty_sif_students')

    action = (request.POST.get('action') or 'apply').strip().lower()
    redirect_name = 'core:faculty_sif_students'
    sections = sif_template.load_sif_sections()
    less_sec_map = _sif_less_attendance_sections_map(sections)
    if not less_sec_map:
        messages.error(request, 'SIF template is missing less-attendance call pages (18–25).')
        return redirect(redirect_name)
    mentees = _faculty_mentorship_students_for_dept(faculty, dept)
    by_enrollment = _enrollment_map_from_students(mentees)

    if action == 'confirm_less_import':
        sess = request.session.get(SIF_LESS_ATTD_IMPORT_PREVIEW_SESSION_KEY)
        if not isinstance(sess, dict) or sess.get('owner_kind') != 'faculty' or sess.get('owner_id') != faculty.id:
            messages.error(request, 'Less-attendance import preview expired or invalid. Upload the file again.')
            return redirect(redirect_name)
        sem_choice = (sess.get('less_semester') or '').strip()
        sem_roman = sif_less_attendance_excel_import.less_semester_choice_to_roman(sem_choice)
        if not sem_roman:
            messages.error(request, 'Stored preview semester is invalid. Upload again.')
            return redirect(redirect_name)
        path = sess.get('path')
        if not path or not os.path.isfile(path):
            request.session.pop(SIF_LESS_ATTD_IMPORT_PREVIEW_SESSION_KEY, None)
            messages.error(request, 'Temporary file was removed. Upload again.')
            return redirect(redirect_name)
        try:
            from openpyxl import load_workbook

            wb = load_workbook(path, data_only=True)
        except Exception as exc:
            messages.error(request, f'Could not read stored Excel: {exc}')
            return redirect(redirect_name)
        records, sheet_warnings, detected = sif_less_attendance_excel_import.parse_less_attendance_workbook(wb)
        wb.close()
        if not records:
            messages.error(request, 'No valid rows with enrollment numbers found in the uploaded workbook.')
            return redirect(redirect_name)
        grouped = sif_less_attendance_excel_import.group_less_attendance_by_enrollment(records)
        matched, skipped_ns, _rw, truncated_students = _sif_apply_less_attendance_import(
            grouped, by_enrollment, less_sec_map, sem_roman, updated_by_faculty=faculty
        )
        try:
            os.unlink(path)
        except OSError:
            pass
        request.session.pop(SIF_LESS_ATTD_IMPORT_PREVIEW_SESSION_KEY, None)
        for sw in sheet_warnings[:10]:
            messages.info(request, sw)
        if detected:
            labels = ', '.join(f'Sem-{s}' for s in detected)
            messages.info(request, f'Workbook semester hint(s): {labels}. Applied as Sem-{sem_roman}.')
        messages.success(
            request,
            f'Less-attendance import applied (Sem-{sem_roman}): {matched} mentee(s) updated · '
            f'{skipped_ns} enrollment(s) not in your mentorship list · '
            f'{truncated_students} student(s) exceeded page capacity.',
        )
        return redirect(redirect_name)

    if action == 'cancel_less_import':
        sess = request.session.pop(SIF_LESS_ATTD_IMPORT_PREVIEW_SESSION_KEY, None)
        if isinstance(sess, dict):
            p = sess.get('path')
            if p and os.path.isfile(p):
                try:
                    os.unlink(p)
                except OSError:
                    pass
        messages.info(request, 'Less-attendance import preview cancelled.')
        return redirect(redirect_name)

    sem_choice = (request.POST.get('less_semester') or '').strip()
    sem_roman = sif_less_attendance_excel_import.less_semester_choice_to_roman(sem_choice)
    if not sem_roman:
        messages.error(request, 'Choose semester (Sem-I … Sem-VIII).')
        return redirect(redirect_name)
    up = request.FILES.get('less_attendance_excel')
    if not up:
        messages.error(request, 'Choose an Excel file (.xlsx).')
        return redirect(redirect_name)
    if not up.name.lower().endswith('.xlsx'):
        messages.error(request, 'Upload a .xlsx file only.')
        return redirect(redirect_name)

    raw = up.read()
    try:
        from openpyxl import load_workbook

        wb = load_workbook(BytesIO(raw), data_only=True)
    except Exception as exc:
        messages.error(request, f'Could not read Excel: {exc}')
        return redirect(redirect_name)
    records, sheet_warnings, detected = sif_less_attendance_excel_import.parse_less_attendance_workbook(wb)
    wb.close()
    if not records:
        messages.error(
            request,
            'No valid data rows found. Expected columns: Enrollment No, Overall %, CONTACT PERSON, '
            'DATE OF PHONE CALL, TIME, REMARK(reason for Less attendance), MENTOR NAME, week no.',
        )
        return redirect(redirect_name)
    grouped = sif_less_attendance_excel_import.group_less_attendance_by_enrollment(records)

    if action == 'preview_less_import':
        old = request.session.get(SIF_LESS_ATTD_IMPORT_PREVIEW_SESSION_KEY)
        if isinstance(old, dict) and old.get('path') and os.path.isfile(old['path']):
            try:
                os.unlink(old['path'])
            except OSError:
                pass
        preview_rows = _sif_build_less_attendance_preview(
            grouped, by_enrollment, less_sec_map, sem_roman, 'your mentorship list'
        )
        fd, path = tempfile.mkstemp(suffix='.xlsx')
        os.close(fd)
        with open(path, 'wb') as fh:
            fh.write(raw)
        request.session[SIF_LESS_ATTD_IMPORT_PREVIEW_SESSION_KEY] = {
            'path': path,
            'owner_kind': 'faculty',
            'owner_id': faculty.id,
            'rows': preview_rows,
            'less_semester': sem_choice,
            'detected_semesters': detected,
        }
        request.session.modified = True
        for sw in sheet_warnings[:8]:
            messages.info(request, sw)
        if detected and sif_less_attendance_excel_import.less_semester_index(sem_choice) not in detected:
            labels = ', '.join(f'Sem-{s}' for s in detected)
            messages.warning(request, f'Workbook looks like {labels}, but selected semester is Sem-{sem_roman}.')
        messages.info(request, 'Review the preview, then click Apply import to write pages 18–25.')
        return redirect(redirect_name)

    matched, skipped_ns, _rw, truncated_students = _sif_apply_less_attendance_import(
        grouped, by_enrollment, less_sec_map, sem_roman, updated_by_faculty=faculty
    )
    for sw in sheet_warnings[:10]:
        messages.info(request, sw)
    if detected and sif_less_attendance_excel_import.less_semester_index(sem_choice) not in detected:
        labels = ', '.join(f'Sem-{s}' for s in detected)
        messages.warning(request, f'Workbook looks like {labels}, but selected semester was Sem-{sem_roman}.')
    messages.success(
        request,
        f'Less-attendance import finished (Sem-{sem_roman}): {matched} mentee(s) updated · '
        f'{skipped_ns} enrollment(s) not in your mentorship list · '
        f'{truncated_students} student(s) exceeded page capacity.',
    )
    return redirect(redirect_name)


@login_required
def admin_sif_bulk_import(request):
    """HOD / super admin / semester super admin: bulk SIF imports for all students in scope."""
    if not user_can_admin(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    from core.semester_scope import departments_for_admin_request

    depts = list(departments_for_admin_request(request))
    if not depts:
        messages.error(request, 'No department in your admin scope.')
        return redirect('core:admin_dashboard')
    enabled = [d for d in depts if faculty_sif_enabled_for_department(d)]
    st_count = (
        Student.objects.filter(department_id__in=[d.id for d in enabled]).count() if enabled else 0
    )
    preview_session = request.session.get(SIF_D2D_IMPORT_PREVIEW_SESSION_KEY)
    import_preview_rows = None
    import_preview_path = None
    if (
        isinstance(preview_session, dict)
        and preview_session.get('owner_kind') == 'admin'
        and preview_session.get('owner_id') == request.user.id
    ):
        import_preview_rows = preview_session.get('rows')
        import_preview_path = preview_session.get('path')
    mooc_sess = request.session.get(SIF_MOOC_IMPORT_PREVIEW_SESSION_KEY)
    mooc_preview_rows = None
    mooc_preview_path = None
    if (
        isinstance(mooc_sess, dict)
        and mooc_sess.get('owner_kind') == 'admin'
        and mooc_sess.get('owner_id') == request.user.id
    ):
        mooc_preview_rows = mooc_sess.get('rows')
        mooc_preview_path = mooc_sess.get('path')
    proj_sess = request.session.get(SIF_PROJECT_TITLE_IMPORT_PREVIEW_SESSION_KEY)
    project_title_preview_rows = None
    project_title_preview_path = None
    project_title_preview_sem = None
    if (
        isinstance(proj_sess, dict)
        and proj_sess.get('owner_kind') == 'admin'
        and proj_sess.get('owner_id') == request.user.id
    ):
        project_title_preview_rows = proj_sess.get('rows')
        project_title_preview_path = proj_sess.get('path')
        project_title_preview_sem = proj_sess.get('project_semester')
    misc_sess = request.session.get(SIF_MISC_SEM_IMPORT_PREVIEW_SESSION_KEY)
    misc_preview_rows = None
    misc_preview_path = None
    misc_preview_page = None
    misc_preview_sem = None
    if (
        isinstance(misc_sess, dict)
        and misc_sess.get('owner_kind') == 'admin'
        and misc_sess.get('owner_id') == request.user.id
    ):
        misc_preview_rows = misc_sess.get('rows')
        misc_preview_path = misc_sess.get('path')
        misc_preview_page = misc_sess.get('misc_page_kind')
        misc_preview_sem = misc_sess.get('misc_semester')
    less_sess = request.session.get(SIF_LESS_ATTD_IMPORT_PREVIEW_SESSION_KEY)
    less_preview_rows = None
    less_preview_path = None
    less_preview_sem = None
    less_preview_detected = None
    if (
        isinstance(less_sess, dict)
        and less_sess.get('owner_kind') == 'admin'
        and less_sess.get('owner_id') == request.user.id
    ):
        less_preview_rows = less_sess.get('rows')
        less_preview_path = less_sess.get('path')
        less_preview_sem = less_sess.get('less_semester')
        less_preview_detected = less_sess.get('detected_semesters') or []
    poor_sess = request.session.get(SIF_POOR_RESULT_IMPORT_PREVIEW_SESSION_KEY)
    poor_preview_rows = None
    poor_preview_path = None
    poor_preview_sem = None
    poor_preview_detected = None
    if (
        isinstance(poor_sess, dict)
        and poor_sess.get('owner_kind') == 'admin'
        and poor_sess.get('owner_id') == request.user.id
    ):
        poor_preview_rows = poor_sess.get('rows')
        poor_preview_path = poor_sess.get('path')
        poor_preview_sem = poor_sess.get('poor_semester')
        poor_preview_detected = poor_sess.get('detected_semesters') or []
    sections = sif_template.load_sif_sections()
    sif_marksheet_sem_choices = [
        {'value': sem_no, 'label': f'Sem-{sem_no}'}
        for sem_no in sorted(
            {
                sem_no
                for s in sections
                for sem_no in [_sif_semester_marksheet_number_from_key(s.get('key') or '')]
                if sem_no is not None
            }
        )
    ]
    academic_semesters = _admin_sif_bulk_allowed_academic_semesters(request)
    selected_academic_semester_id = str(
        (request.GET.get('academic_semester') or '').strip()
        or (academic_semesters[0].id if academic_semesters else '')
    )
    ctx = {
        'departments_n': len(depts),
        'sif_enabled_departments_n': len(enabled),
        'student_count': st_count,
        'import_preview_rows': import_preview_rows,
        'import_preview_ready': bool(import_preview_path),
        'mooc_preview_rows': mooc_preview_rows,
        'mooc_preview_ready': bool(mooc_preview_path),
        'project_title_preview_rows': project_title_preview_rows,
        'project_title_preview_ready': bool(project_title_preview_path),
        'project_title_preview_sem': project_title_preview_sem,
        'sif_project_semester_choices': sif_project_title_excel_import.project_semester_form_choices(),
        'misc_preview_rows': misc_preview_rows,
        'misc_preview_ready': bool(misc_preview_path),
        'misc_preview_page': misc_preview_page,
        'misc_preview_sem': misc_preview_sem,
        'sif_misc_page_choices': sif_misc_semester_excel_import.MISC_PAGE_CHOICES,
        'sif_misc_semester_choices': sif_misc_semester_excel_import.MISC_SEM_CHOICES,
        'less_preview_rows': less_preview_rows,
        'less_preview_ready': bool(less_preview_path),
        'less_preview_sem': less_preview_sem,
        'less_preview_detected': less_preview_detected,
        'sif_less_semester_choices': sif_less_attendance_excel_import.LESS_ATTENDANCE_SEM_CHOICES,
        'poor_preview_rows': poor_preview_rows,
        'poor_preview_ready': bool(poor_preview_path),
        'poor_preview_sem': poor_preview_sem,
        'poor_preview_detected': poor_preview_detected,
        'sif_poor_semester_choices': sif_poor_result_excel_import.POOR_RESULT_SEM_CHOICES,
        'sif_marksheet_sem_choices': sif_marksheet_sem_choices,
        'sif_academic_semester_choices': academic_semesters,
        'selected_academic_semester_id': selected_academic_semester_id,
    }
    return render(request, 'core/admin/sif_bulk_import.html', ctx)


@login_required
def admin_sif_bulk_fetch_marksheet(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if request.method != 'POST':
        return redirect('core:admin_sif_bulk_import')

    raw_sem = (request.POST.get('marksheet_semester') or '').strip()
    if not raw_sem.isdigit():
        messages.error(request, 'Select which semester marksheet should be filled.')
        return redirect('core:admin_sif_bulk_import')
    target_sem_no = int(raw_sem)

    allowed_academic_sems = _admin_sif_bulk_allowed_academic_semesters(request)
    allowed_sem_ids = {s.id for s in allowed_academic_sems}
    raw_academic_sem = (request.POST.get('academic_semester') or '').strip()
    if not raw_academic_sem.isdigit() or int(raw_academic_sem) not in allowed_sem_ids:
        messages.error(request, 'Select a valid academic semester from your admin scope.')
        return redirect('core:admin_sif_bulk_import')
    academic_sem_id = int(raw_academic_sem)
    academic_sem = next((s for s in allowed_academic_sems if s.id == academic_sem_id), None)

    sections = sif_template.load_sif_sections()
    sec_by_key = {s['key']: s for s in sections}
    marksheet_key_by_sem = {
        sem_no: s['key']
        for s in sections
        for sem_no in [_sif_semester_marksheet_number_from_key(s.get('key') or '')]
        if sem_no is not None
    }
    target_key = marksheet_key_by_sem.get(target_sem_no)
    target_section = sec_by_key.get(target_key or '')
    if not target_key or not target_section:
        messages.error(request, f'Marksheet template for Sem-{target_sem_no} is not available.')
        return redirect('core:admin_sif_bulk_import')

    students_qs = _admin_sif_import_students_queryset(request).filter(
        department__institute_semester_id=academic_sem_id
    )
    students = list(students_qs.select_related('department'))
    if not students:
        messages.warning(
            request,
            f'No SIF-enabled students found in "{academic_sem}" for your admin scope.',
        )
        return redirect('core:admin_sif_bulk_import')

    updated_students = 0
    skipped_no_marks = 0
    try:
        for stu in students:
            payload, meta = _sif_fetch_semester_marksheet_payload(
                student=stu,
                dept=stu.department,
                selected_section=target_section,
                section_storage_key=target_key,
            )
            if int(meta.get('subjects_filled') or 0) <= 0:
                skipped_no_marks += 1
                continue

            student_sif_record_update_or_create_retry(
                student=stu,
                section_key=target_key,
                defaults={
                    'department': stu.department,
                    'section_label': target_section.get('label') or target_key,
                    'payload': payload,
                    'updated_by': None,
                },
            )
            updated_students += 1
    except OperationalError as exc:
        msg = str(exc).lower()
        if 'database is locked' in msg or 'database table is locked' in msg:
            messages.error(
                request,
                'Database is busy with another write process. '
                'Please retry in a few seconds after current imports/saves finish.',
            )
            return redirect('core:admin_sif_bulk_import')
        raise

    messages.success(
        request,
        f'Applied marksheet fetch for Sem-{target_sem_no} in "{academic_sem}": '
        f'{updated_students} student(s) updated, {skipped_no_marks} had no uploaded marks.',
    )
    return redirect('core:admin_sif_bulk_import')


@login_required
def admin_sif_bulk_upload_marksheet_excel(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if request.method != 'POST':
        return redirect('core:admin_sif_bulk_import')

    raw_sem = (request.POST.get('marksheet_semester') or '').strip()
    if not raw_sem.isdigit():
        messages.error(request, 'Select which semester marksheet should be filled.')
        return redirect('core:admin_sif_bulk_import')
    target_sem_no = int(raw_sem)

    allowed_academic_sems = _admin_sif_bulk_allowed_academic_semesters(request)
    allowed_sem_ids = {s.id for s in allowed_academic_sems}
    raw_academic_sem = (request.POST.get('academic_semester') or '').strip()
    if not raw_academic_sem.isdigit() or int(raw_academic_sem) not in allowed_sem_ids:
        messages.error(request, 'Select a valid academic semester from your admin scope.')
        return redirect('core:admin_sif_bulk_import')
    academic_sem_id = int(raw_academic_sem)

    up = request.FILES.get('marksheet_excel')
    if not up:
        messages.error(request, 'Choose marksheet Excel file (.xlsx).')
        return redirect('core:admin_sif_bulk_import')
    if not up.name.lower().endswith('.xlsx'):
        messages.error(request, 'Upload .xlsx file only.')
        return redirect('core:admin_sif_bulk_import')

    try:
        from openpyxl import load_workbook

        wb = load_workbook(up, data_only=True)
    except Exception as exc:
        messages.error(request, f'Could not read marksheet Excel: {exc}')
        return redirect('core:admin_sif_bulk_import')
    ws = wb[wb.sheetnames[0]]
    parsed_by_enroll = _parse_marksheet_upload_worksheet(ws)
    wb.close()
    if not parsed_by_enroll:
        messages.error(request, 'No valid enrollment rows found in uploaded marksheet.')
        return redirect('core:admin_sif_bulk_import')

    sections = sif_template.load_sif_sections()
    sec_by_key = {s['key']: s for s in sections}
    marksheet_key_by_sem = {
        sem_no: s['key']
        for s in sections
        for sem_no in [_sif_semester_marksheet_number_from_key(s.get('key') or '')]
        if sem_no is not None
    }
    target_key = marksheet_key_by_sem.get(target_sem_no)
    target_section = sec_by_key.get(target_key or '')
    if not target_key or not target_section:
        messages.error(request, f'Marksheet template for Sem-{target_sem_no} is not available.')
        return redirect('core:admin_sif_bulk_import')

    students_qs = _admin_sif_import_students_queryset(request).filter(
        department__institute_semester_id=academic_sem_id
    )
    by_enrollment = _enrollment_map_from_students(students_qs)
    updated = 0
    skipped_scope = 0
    for en, row in parsed_by_enroll.items():
        stu = by_enrollment.get(en)
        if not stu:
            skipped_scope += 1
            continue
        payload = _sif_apply_uploaded_semester_marksheet_row(
            stu, target_section, target_key, row
        )
        student_sif_record_update_or_create_retry(
            student=stu,
            section_key=target_key,
            defaults={
                'department': stu.department,
                'section_label': target_section.get('label') or target_key,
                'payload': payload,
                'updated_by': None,
            },
        )
        updated += 1

    messages.success(
        request,
        f'Uploaded marksheet applied to SIF Sem-{target_sem_no}: '
        f'{updated} student(s) updated · {skipped_scope} enrollment(s) outside selected admin scope.',
    )
    return redirect('core:admin_sif_bulk_import')


@login_required
def admin_sif_import_personal_excel(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if request.method != 'POST':
        return redirect('core:admin_sif_bulk_import')
    action = (request.POST.get('action') or 'apply').strip().lower()
    redirect_name = 'core:admin_sif_bulk_import'
    students_qs = _admin_sif_import_students_queryset(request)
    if not students_qs.exists():
        messages.error(request, 'No students in scope with SIF enabled for their department.')
        return redirect(redirect_name)
    by_enrollment = _enrollment_map_from_students(students_qs)

    if action == 'confirm_import':
        sess = request.session.get(SIF_D2D_IMPORT_PREVIEW_SESSION_KEY)
        if (
            not isinstance(sess, dict)
            or sess.get('owner_kind') != 'admin'
            or sess.get('owner_id') != request.user.id
        ):
            messages.error(request, 'Import preview expired or invalid. Upload the file again.')
            return redirect(redirect_name)
        path = sess.get('path')
        if not path or not os.path.isfile(path):
            request.session.pop(SIF_D2D_IMPORT_PREVIEW_SESSION_KEY, None)
            messages.error(request, 'Temporary import file was removed. Upload again.')
            return redirect(redirect_name)
        sheet_name = (sess.get('sheet_name') or '').strip()
        try:
            from openpyxl import load_workbook

            wb = load_workbook(path, data_only=True)
        except Exception as exc:
            messages.error(request, f'Could not read stored Excel: {exc}')
            return redirect(redirect_name)
        if sheet_name and sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb[wb.sheetnames[0]]
        headers, _cols, rows = parse_d2d_sheet(ws)
        wb.close()
        sections = sif_template.load_sif_sections()
        matched, skipped_no_student, skipped_no_enrollment, sections_touched = _sif_apply_personal_d2d_rows(
            sections, headers, rows, by_enrollment, updated_by_faculty=None
        )
        try:
            os.unlink(path)
        except OSError:
            pass
        request.session.pop(SIF_D2D_IMPORT_PREVIEW_SESSION_KEY, None)
        messages.success(
            request,
            f'Personal import applied: {matched} student(s) matched · '
            f'{sections_touched} section record(s) updated · '
            f'{skipped_no_student} row(s) skipped (enrollment not in your admin scope) · '
            f'{skipped_no_enrollment} row(s) skipped (no enrollment in row).',
        )
        return redirect(redirect_name)

    if action == 'cancel_import':
        sess = request.session.pop(SIF_D2D_IMPORT_PREVIEW_SESSION_KEY, None)
        if isinstance(sess, dict) and sess.get('owner_kind') == 'admin':
            p = sess.get('path')
            if p and os.path.isfile(p):
                try:
                    os.unlink(p)
                except OSError:
                    pass
        messages.info(request, 'Import preview cancelled.')
        return redirect(redirect_name)

    up = request.FILES.get('personal_info_excel')
    if not up:
        messages.error(request, 'Choose an Excel file (.xlsx).')
        return redirect(redirect_name)
    if not up.name.lower().endswith('.xlsx'):
        messages.error(request, 'Upload a .xlsx file only.')
        return redirect(redirect_name)

    sheet_name = (request.POST.get('sheet_name') or '').strip()
    raw = up.read()
    try:
        from openpyxl import load_workbook

        wb = load_workbook(BytesIO(raw), data_only=True)
    except Exception as exc:
        messages.error(request, f'Could not read Excel: {exc}')
        return redirect(redirect_name)

    if sheet_name and sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    else:
        ws = wb[wb.sheetnames[0]]

    headers, _cols, rows = parse_d2d_sheet(ws)
    wb.close()

    if not headers or not rows:
        messages.error(request, 'No data rows found (expected headers on row 4, data from row 5).')
        return redirect(redirect_name)

    sections = sif_template.load_sif_sections()

    if action == 'preview_import':
        old = request.session.get(SIF_D2D_IMPORT_PREVIEW_SESSION_KEY)
        if isinstance(old, dict) and old.get('path') and os.path.isfile(old['path']):
            try:
                os.unlink(old['path'])
            except OSError:
                pass
        preview_rows = _sif_build_personal_import_preview(
            headers, rows, by_enrollment, not_in_scope_label='your admin scope'
        )
        fd, path = tempfile.mkstemp(suffix='.xlsx')
        os.close(fd)
        with open(path, 'wb') as fh:
            fh.write(raw)
        request.session[SIF_D2D_IMPORT_PREVIEW_SESSION_KEY] = {
            'path': path,
            'owner_kind': 'admin',
            'owner_id': request.user.id,
            'rows': preview_rows,
            'sheet_name': sheet_name,
        }
        request.session.modified = True
        messages.info(request, 'Review the preview below, then click Apply import.')
        return redirect(redirect_name)

    matched, skipped_no_student, skipped_no_enrollment, sections_touched = _sif_apply_personal_d2d_rows(
        sections, headers, rows, by_enrollment, updated_by_faculty=None
    )
    messages.success(
        request,
        f'Personal import finished: {matched} student(s) matched · '
        f'{sections_touched} section record(s) updated · '
        f'{skipped_no_student} row(s) skipped (enrollment not in admin scope) · '
        f'{skipped_no_enrollment} row(s) skipped (no enrollment in row).',
    )
    return redirect(redirect_name)


@login_required
def admin_sif_import_mooc_excel(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if request.method != 'POST':
        return redirect('core:admin_sif_bulk_import')
    action = (request.POST.get('action') or 'apply').strip().lower()
    redirect_name = 'core:admin_sif_bulk_import'
    students_qs = _admin_sif_import_students_queryset(request)
    if not students_qs.exists():
        messages.error(request, 'No students in scope with SIF enabled for their department.')
        return redirect(redirect_name)
    by_enrollment = _enrollment_map_from_students(students_qs)

    sections = sif_template.load_sif_sections()
    mooc_meta = sif_mooc_excel_import.resolve_mooc_course_section_meta(sections)
    if not mooc_meta:
        messages.error(request, 'MOOC section is missing from the SIF template workbook.')
        return redirect(redirect_name)
    section_key = mooc_meta['key']

    if action == 'confirm_import':
        sess = request.session.get(SIF_MOOC_IMPORT_PREVIEW_SESSION_KEY)
        if (
            not isinstance(sess, dict)
            or sess.get('owner_kind') != 'admin'
            or sess.get('owner_id') != request.user.id
        ):
            messages.error(request, 'MOOC import preview expired or invalid. Upload the file again.')
            return redirect(redirect_name)
        path = sess.get('path')
        if not path or not os.path.isfile(path):
            request.session.pop(SIF_MOOC_IMPORT_PREVIEW_SESSION_KEY, None)
            messages.error(request, 'Temporary file was removed. Upload again.')
            return redirect(redirect_name)
        sheet_name = (sess.get('sheet_name') or '').strip()
        try:
            from openpyxl import load_workbook

            wb = load_workbook(path, data_only=True)
        except Exception as exc:
            messages.error(request, f'Could not read stored Excel: {exc}')
            return redirect(redirect_name)
        if sheet_name and sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb[wb.sheetnames[0]]
        _hr, _cmap, records, err = sif_mooc_excel_import.parse_mooc_gradebook_sheet(ws)
        wb.close()
        if err:
            messages.error(request, err)
            return redirect(redirect_name)
        grouped = sif_mooc_excel_import.group_courses_by_enrollment(records)
        matched, skipped_ns, truncated, _rw = _sif_apply_mooc_import(
            grouped, by_enrollment, section_key, mooc_meta, updated_by_faculty=None
        )
        try:
            os.unlink(path)
        except OSError:
            pass
        request.session.pop(SIF_MOOC_IMPORT_PREVIEW_SESSION_KEY, None)
        messages.success(
            request,
            f'MOOC import applied: {matched} student(s) updated · '
            f'{skipped_ns} enrollment(s) in file outside your admin scope · '
            f'{truncated} student(s) had more than 8 courses (only first 8 saved).',
        )
        return redirect(redirect_name)

    if action == 'cancel_mooc_import':
        sess = request.session.pop(SIF_MOOC_IMPORT_PREVIEW_SESSION_KEY, None)
        if isinstance(sess, dict) and sess.get('owner_kind') == 'admin':
            p = sess.get('path')
            if p and os.path.isfile(p):
                try:
                    os.unlink(p)
                except OSError:
                    pass
        messages.info(request, 'MOOC import preview cancelled.')
        return redirect(redirect_name)

    up = request.FILES.get('mooc_gradebook_excel')
    if not up:
        messages.error(request, 'Choose an Excel file (.xlsx).')
        return redirect(redirect_name)
    if not up.name.lower().endswith('.xlsx'):
        messages.error(request, 'Upload a .xlsx file only.')
        return redirect(redirect_name)

    sheet_name = (request.POST.get('mooc_sheet_name') or '').strip()
    raw = up.read()
    try:
        from openpyxl import load_workbook

        wb = load_workbook(BytesIO(raw), data_only=True)
    except Exception as exc:
        messages.error(request, f'Could not read Excel: {exc}')
        return redirect(redirect_name)

    if sheet_name and sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    else:
        ws = wb[wb.sheetnames[0]]

    _hr, _cmap, records, err = sif_mooc_excel_import.parse_mooc_gradebook_sheet(ws)
    wb.close()

    if err:
        messages.error(request, err)
        return redirect(redirect_name)
    if not records:
        messages.error(request, 'No data rows with enrollment numbers found under the header row.')
        return redirect(redirect_name)

    grouped = sif_mooc_excel_import.group_courses_by_enrollment(records)

    if action == 'preview_mooc_import':
        old = request.session.get(SIF_MOOC_IMPORT_PREVIEW_SESSION_KEY)
        if isinstance(old, dict) and old.get('path') and os.path.isfile(old['path']):
            try:
                os.unlink(old['path'])
            except OSError:
                pass
        preview_rows = _sif_build_mooc_import_preview(grouped, by_enrollment, 'your admin scope')
        fd, path = tempfile.mkstemp(suffix='.xlsx')
        os.close(fd)
        with open(path, 'wb') as fh:
            fh.write(raw)
        request.session[SIF_MOOC_IMPORT_PREVIEW_SESSION_KEY] = {
            'path': path,
            'owner_kind': 'admin',
            'owner_id': request.user.id,
            'rows': preview_rows,
            'sheet_name': sheet_name,
        }
        request.session.modified = True
        messages.info(request, 'Review the MOOC preview, then click Apply MOOC import.')
        return redirect(redirect_name)

    matched, skipped_ns, truncated, _rw = _sif_apply_mooc_import(
        grouped, by_enrollment, section_key, mooc_meta, updated_by_faculty=None
    )
    messages.success(
        request,
        f'MOOC import finished: {matched} student(s) updated · '
        f'{skipped_ns} enrollment(s) outside admin scope · '
        f'{truncated} student(s) had more than 8 courses (only first 8 saved).',
    )
    return redirect(redirect_name)


@login_required
def admin_sif_import_project_titles_excel(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if request.method != 'POST':
        return redirect('core:admin_sif_bulk_import')
    action = (request.POST.get('action') or 'apply').strip().lower()
    redirect_name = 'core:admin_sif_bulk_import'
    students_qs = _admin_sif_import_students_queryset(request)
    if not students_qs.exists():
        messages.error(request, 'No students in scope with SIF enabled for their department.')
        return redirect(redirect_name)
    by_enrollment = _enrollment_map_from_students(students_qs)
    sections = sif_template.load_sif_sections()

    if action == 'confirm_import':
        sess = request.session.get(SIF_PROJECT_TITLE_IMPORT_PREVIEW_SESSION_KEY)
        if (
            not isinstance(sess, dict)
            or sess.get('owner_kind') != 'admin'
            or sess.get('owner_id') != request.user.id
        ):
            messages.error(request, 'Import preview expired or invalid. Upload the file again.')
            return redirect(redirect_name)
        sem_choice = (sess.get('project_semester') or '').strip()
        section_key, section_meta = _sif_project_title_section_meta(sections, sem_choice)
        if not section_key or not section_meta:
            messages.error(request, 'Stored preview has an invalid semester. Upload again.')
            return redirect(redirect_name)
        path = sess.get('path')
        if not path or not os.path.isfile(path):
            request.session.pop(SIF_PROJECT_TITLE_IMPORT_PREVIEW_SESSION_KEY, None)
            messages.error(request, 'Temporary file was removed. Upload again.')
            return redirect(redirect_name)
        try:
            from openpyxl import load_workbook

            wb = load_workbook(path, data_only=True)
        except Exception as exc:
            messages.error(request, f'Could not read stored Excel: {exc}')
            return redirect(redirect_name)
        records, sheet_warnings = sif_project_title_excel_import.parse_project_title_batch_workbook(wb)
        wb.close()
        if not records:
            messages.error(request, 'No project rows found in stored file.')
            return redirect(redirect_name)
        grouped = sif_project_title_excel_import.group_entries_by_enrollment(records)
        matched, skipped_ns, truncated, _rw = _sif_apply_project_title_import(
            grouped, by_enrollment, section_key, section_meta, sem_choice, updated_by_faculty=None
        )
        try:
            os.unlink(path)
        except OSError:
            pass
        request.session.pop(SIF_PROJECT_TITLE_IMPORT_PREVIEW_SESSION_KEY, None)
        for w in sheet_warnings[:12]:
            messages.info(request, w)
        messages.success(
            request,
            f'Project titles import applied for {section_meta.get("label") or section_key}: '
            f'{matched} student(s) updated · {skipped_ns} enrollment(s) outside admin scope · '
            f'{truncated} student(s) had more than 10 subjects (only first 10 saved).',
        )
        return redirect(redirect_name)

    if action == 'cancel_project_title_import':
        sess = request.session.pop(SIF_PROJECT_TITLE_IMPORT_PREVIEW_SESSION_KEY, None)
        if isinstance(sess, dict) and sess.get('owner_kind') == 'admin':
            p = sess.get('path')
            if p and os.path.isfile(p):
                try:
                    os.unlink(p)
                except OSError:
                    pass
        messages.info(request, 'Project title import preview cancelled.')
        return redirect(redirect_name)

    sem_choice = (request.POST.get('project_semester') or '').strip()
    section_key, section_meta = _sif_project_title_section_meta(sections, sem_choice)
    if not section_key or not section_meta:
        messages.error(request, 'Choose which SIF semester page (41–47) to fill.')
        return redirect(redirect_name)

    up = request.FILES.get('project_title_excel')
    if not up:
        messages.error(request, 'Choose an Excel file (.xlsx).')
        return redirect(redirect_name)
    if not up.name.lower().endswith('.xlsx'):
        messages.error(request, 'Upload a .xlsx file only.')
        return redirect(redirect_name)

    raw = up.read()
    try:
        from openpyxl import load_workbook

        wb = load_workbook(BytesIO(raw), data_only=True)
    except Exception as exc:
        messages.error(request, f'Could not read Excel: {exc}')
        return redirect(redirect_name)

    records, sheet_warnings = sif_project_title_excel_import.parse_project_title_batch_workbook(wb)
    wb.close()

    if not records:
        messages.error(
            request,
            'No project rows found. Use the institute batch workbook (one sheet per subject).',
        )
        return redirect(redirect_name)

    grouped = sif_project_title_excel_import.group_entries_by_enrollment(records)

    if action == 'preview_project_title_import':
        old = request.session.get(SIF_PROJECT_TITLE_IMPORT_PREVIEW_SESSION_KEY)
        if isinstance(old, dict) and old.get('path') and os.path.isfile(old['path']):
            try:
                os.unlink(old['path'])
            except OSError:
                pass
        preview_rows = _sif_build_project_title_import_preview(grouped, by_enrollment, 'your admin scope')
        fd, path = tempfile.mkstemp(suffix='.xlsx')
        os.close(fd)
        with open(path, 'wb') as fh:
            fh.write(raw)
        request.session[SIF_PROJECT_TITLE_IMPORT_PREVIEW_SESSION_KEY] = {
            'path': path,
            'owner_kind': 'admin',
            'owner_id': request.user.id,
            'rows': preview_rows,
            'project_semester': sem_choice,
        }
        request.session.modified = True
        for w in sheet_warnings[:8]:
            messages.info(request, w)
        messages.info(request, 'Review the project title preview, then apply.')
        return redirect(redirect_name)

    matched, skipped_ns, truncated, _rw = _sif_apply_project_title_import(
        grouped, by_enrollment, section_key, section_meta, sem_choice, updated_by_faculty=None
    )
    for w in sheet_warnings[:12]:
        messages.info(request, w)
    messages.success(
        request,
        f'Project titles import finished for {section_meta.get("label") or section_key}: '
        f'{matched} student(s) updated · {skipped_ns} enrollment(s) outside admin scope · '
        f'{truncated} student(s) had more than 10 subjects (only first 10 saved).',
    )
    return redirect(redirect_name)


@login_required
def admin_sif_import_misc_semester_excel(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if request.method != 'POST':
        return redirect('core:admin_sif_bulk_import')
    action = (request.POST.get('action') or 'apply').strip().lower()
    redirect_name = 'core:admin_sif_bulk_import'
    students_qs = _admin_sif_import_students_queryset(request)
    if not students_qs.exists():
        messages.error(request, 'No students in scope with SIF enabled for their department.')
        return redirect(redirect_name)
    by_enrollment = _enrollment_map_from_students(students_qs)
    sections = sif_template.load_sif_sections()
    sec_by_key = {s['key']: s for s in sections}
    section_key = None
    section_meta = None

    if action == 'confirm_import':
        sess = request.session.get(SIF_MISC_SEM_IMPORT_PREVIEW_SESSION_KEY)
        if (
            not isinstance(sess, dict)
            or sess.get('owner_kind') != 'admin'
            or sess.get('owner_id') != request.user.id
        ):
            messages.error(request, 'Import preview expired or invalid. Upload the file again.')
            return redirect(redirect_name)
        page_kind = (sess.get('misc_page_kind') or '').strip().lower()
        sem_choice = (sess.get('misc_semester') or '').strip()
        sem_num = sif_misc_semester_excel_import.misc_semester_index(sem_choice)
        if sem_num is None:
            messages.error(request, 'Stored preview is invalid. Upload again.')
            return redirect(redirect_name)
        path = sess.get('path')
        if not path or not os.path.isfile(path):
            request.session.pop(SIF_MISC_SEM_IMPORT_PREVIEW_SESSION_KEY, None)
            messages.error(request, 'Temporary file was removed. Upload again.')
            return redirect(redirect_name)
        try:
            from openpyxl import load_workbook

            wb = load_workbook(path, data_only=True)
        except Exception as exc:
            messages.error(request, f'Could not read stored Excel: {exc}')
            return redirect(redirect_name)
        records, sheet_warnings = sif_misc_semester_excel_import.parse_student_misc_workbook(wb)
        wb.close()
        if not records:
            messages.error(request, 'No data rows in stored file.')
            return redirect(redirect_name)
        grouped = sif_misc_semester_excel_import.group_misc_by_enrollment(records)
        if page_kind == 'all':
            sk_sch = sif_misc_semester_excel_import.scholarship_section_key_for_semester(sem_num)
            for sk in (
                sif_misc_semester_excel_import.HOSTEL_SECTION_KEY,
                sif_misc_semester_excel_import.CO_CURRICULAR_SECTION_KEY,
                sk_sch,
                sif_misc_semester_excel_import.MANISHBHAI_SECTION_KEY,
            ):
                if not sk or sk not in sec_by_key:
                    messages.error(
                        request,
                        'SIF template is missing a section needed for combined import (34–37 and page 40).',
                    )
                    return redirect(redirect_name)
            matched, skipped_ns, _rw = _sif_apply_misc_semester_import_all(
                grouped, by_enrollment, sec_by_key, sem_num, updated_by_faculty=None
            )
            msg_tail = (
                f'All pages 34–37 & 40 friends · Sem-{sem_num}: {matched} student(s) updated · '
                f'{skipped_ns} enrollment(s) outside admin scope.'
            )
        else:
            section_key, err = sif_misc_semester_excel_import.resolve_misc_import_target(page_kind, sem_choice)
            if err or not section_key:
                messages.error(request, 'Stored preview is invalid. Upload again.')
                return redirect(redirect_name)
            section_meta = sec_by_key.get(section_key)
            if not section_meta:
                messages.error(request, 'SIF template is missing this section.')
                return redirect(redirect_name)
            matched, skipped_ns, _rw = _sif_apply_misc_semester_import(
                grouped, by_enrollment, section_key, section_meta, page_kind, sem_num, updated_by_faculty=None
            )
            msg_tail = (
                f'{section_meta.get("label") or section_key} · Sem-{sem_num}: {matched} student(s) updated · '
                f'{skipped_ns} enrollment(s) outside admin scope.'
            )
        try:
            os.unlink(path)
        except OSError:
            pass
        request.session.pop(SIF_MISC_SEM_IMPORT_PREVIEW_SESSION_KEY, None)
        for sw in sheet_warnings[:10]:
            messages.info(request, sw)
        messages.success(request, msg_tail)
        return redirect(redirect_name)

    if action == 'cancel_misc_sem_import':
        sess = request.session.pop(SIF_MISC_SEM_IMPORT_PREVIEW_SESSION_KEY, None)
        if isinstance(sess, dict) and sess.get('owner_kind') == 'admin':
            p = sess.get('path')
            if p and os.path.isfile(p):
                try:
                    os.unlink(p)
                except OSError:
                    pass
        messages.info(request, 'Hostel / co-curricular / scholarship import preview cancelled.')
        return redirect(redirect_name)

    page_kind = (request.POST.get('misc_page_kind') or '').strip().lower()
    sem_choice = (request.POST.get('misc_semester') or '').strip()
    sem_num = sif_misc_semester_excel_import.misc_semester_index(sem_choice)
    if sem_num is None:
        messages.error(request, 'Choose semester (Sem-1 … Sem-8).')
        return redirect(redirect_name)
    if page_kind == 'all':
        sk_sch = sif_misc_semester_excel_import.scholarship_section_key_for_semester(sem_num)
        for sk in (
            sif_misc_semester_excel_import.HOSTEL_SECTION_KEY,
            sif_misc_semester_excel_import.CO_CURRICULAR_SECTION_KEY,
            sk_sch,
            sif_misc_semester_excel_import.MANISHBHAI_SECTION_KEY,
        ):
            if not sk or sk not in sec_by_key:
                messages.error(
                    request,
                    'SIF template is missing a section needed for combined import (34–37 and page 40).',
                )
                return redirect(redirect_name)
    else:
        section_key, err = sif_misc_semester_excel_import.resolve_misc_import_target(page_kind, sem_choice)
        if err or not section_key:
            messages.error(request, f'{err or "Choose a valid page type."}')
            return redirect(redirect_name)
        section_meta = sec_by_key.get(section_key)
        if not section_meta:
            messages.error(request, 'SIF template is missing this section.')
            return redirect(redirect_name)

    up = request.FILES.get('misc_details_excel')
    if not up:
        messages.error(request, 'Choose an Excel file (.xlsx).')
        return redirect(redirect_name)
    if not up.name.lower().endswith('.xlsx'):
        messages.error(request, 'Upload a .xlsx file only.')
        return redirect(redirect_name)

    raw = up.read()
    try:
        from openpyxl import load_workbook

        wb = load_workbook(BytesIO(raw), data_only=True)
    except Exception as exc:
        messages.error(request, f'Could not read Excel: {exc}')
        return redirect(redirect_name)

    records, sheet_warnings = sif_misc_semester_excel_import.parse_student_misc_workbook(wb)
    wb.close()

    if not records:
        messages.error(request, 'No data rows found in Excel.')
        return redirect(redirect_name)

    grouped = sif_misc_semester_excel_import.group_misc_by_enrollment(records)

    if action == 'preview_misc_import':
        old = request.session.get(SIF_MISC_SEM_IMPORT_PREVIEW_SESSION_KEY)
        if isinstance(old, dict) and old.get('path') and os.path.isfile(old['path']):
            try:
                os.unlink(old['path'])
            except OSError:
                pass
        if page_kind == 'all':
            preview_rows = _sif_build_misc_import_preview_all(
                grouped, by_enrollment, 'your admin scope', sem_num
            )
        else:
            preview_rows = _sif_build_misc_import_preview(
                grouped, by_enrollment, 'your admin scope', page_kind, sem_num
            )
        fd, path = tempfile.mkstemp(suffix='.xlsx')
        os.close(fd)
        with open(path, 'wb') as fh:
            fh.write(raw)
        request.session[SIF_MISC_SEM_IMPORT_PREVIEW_SESSION_KEY] = {
            'path': path,
            'owner_kind': 'admin',
            'owner_id': request.user.id,
            'rows': preview_rows,
            'misc_page_kind': page_kind,
            'misc_semester': sem_choice,
        }
        request.session.modified = True
        for sw in sheet_warnings[:8]:
            messages.info(request, sw)
        messages.info(request, 'Review the preview, then apply.')
        return redirect(redirect_name)

    if page_kind == 'all':
        matched, skipped_ns, _rw = _sif_apply_misc_semester_import_all(
            grouped, by_enrollment, sec_by_key, sem_num, updated_by_faculty=None
        )
        msg_ok = (
            f'All pages 34–37 & 40 friends · Sem-{sem_num}: {matched} student(s) updated · '
            f'{skipped_ns} enrollment(s) outside admin scope.'
        )
    else:
        matched, skipped_ns, _rw = _sif_apply_misc_semester_import(
            grouped, by_enrollment, section_key, section_meta, page_kind, sem_num, updated_by_faculty=None
        )
        msg_ok = (
            f'{section_meta.get("label") or section_key} · Sem-{sem_num}: {matched} student(s) updated · '
            f'{skipped_ns} enrollment(s) outside admin scope.'
        )
    for sw in sheet_warnings[:10]:
        messages.info(request, sw)
    messages.success(request, msg_ok)
    return redirect(redirect_name)


@login_required
def admin_sif_import_less_attendance_excel(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if request.method != 'POST':
        return redirect('core:admin_sif_bulk_import')
    action = (request.POST.get('action') or 'apply').strip().lower()
    redirect_name = 'core:admin_sif_bulk_import'
    students_qs = _admin_sif_import_students_queryset(request)
    if not students_qs.exists():
        messages.error(request, 'No students in scope with SIF enabled for their department.')
        return redirect(redirect_name)
    by_enrollment = _enrollment_map_from_students(students_qs)
    sections = sif_template.load_sif_sections()
    less_sec_map = _sif_less_attendance_sections_map(sections)
    if not less_sec_map:
        messages.error(request, 'SIF template is missing less-attendance call pages (18–25).')
        return redirect(redirect_name)

    if action == 'confirm_less_import':
        sess = request.session.get(SIF_LESS_ATTD_IMPORT_PREVIEW_SESSION_KEY)
        if (
            not isinstance(sess, dict)
            or sess.get('owner_kind') != 'admin'
            or sess.get('owner_id') != request.user.id
        ):
            messages.error(request, 'Less-attendance import preview expired or invalid. Upload the file again.')
            return redirect(redirect_name)
        sem_choice = (sess.get('less_semester') or '').strip()
        sem_roman = sif_less_attendance_excel_import.less_semester_choice_to_roman(sem_choice)
        if not sem_roman:
            messages.error(request, 'Stored preview semester is invalid. Upload again.')
            return redirect(redirect_name)
        path = sess.get('path')
        if not path or not os.path.isfile(path):
            request.session.pop(SIF_LESS_ATTD_IMPORT_PREVIEW_SESSION_KEY, None)
            messages.error(request, 'Temporary file was removed. Upload again.')
            return redirect(redirect_name)
        try:
            from openpyxl import load_workbook

            wb = load_workbook(path, data_only=True)
        except Exception as exc:
            messages.error(request, f'Could not read stored Excel: {exc}')
            return redirect(redirect_name)
        records, sheet_warnings, detected = sif_less_attendance_excel_import.parse_less_attendance_workbook(wb)
        wb.close()
        if not records:
            messages.error(request, 'No valid rows with enrollment numbers found in the uploaded workbook.')
            return redirect(redirect_name)
        grouped = sif_less_attendance_excel_import.group_less_attendance_by_enrollment(records)
        matched, skipped_ns, _rw, truncated_students = _sif_apply_less_attendance_import(
            grouped, by_enrollment, less_sec_map, sem_roman, updated_by_faculty=None
        )
        try:
            os.unlink(path)
        except OSError:
            pass
        request.session.pop(SIF_LESS_ATTD_IMPORT_PREVIEW_SESSION_KEY, None)
        for sw in sheet_warnings[:10]:
            messages.info(request, sw)
        if detected:
            labels = ', '.join(f'Sem-{s}' for s in detected)
            messages.info(request, f'Workbook semester hint(s): {labels}. Applied as Sem-{sem_roman}.')
        messages.success(
            request,
            f'Less-attendance import applied (Sem-{sem_roman}): {matched} student(s) updated · '
            f'{skipped_ns} enrollment(s) outside admin scope · '
            f'{truncated_students} student(s) exceeded page capacity.',
        )
        return redirect(redirect_name)

    if action == 'cancel_less_import':
        sess = request.session.pop(SIF_LESS_ATTD_IMPORT_PREVIEW_SESSION_KEY, None)
        if isinstance(sess, dict) and sess.get('owner_kind') == 'admin':
            p = sess.get('path')
            if p and os.path.isfile(p):
                try:
                    os.unlink(p)
                except OSError:
                    pass
        messages.info(request, 'Less-attendance import preview cancelled.')
        return redirect(redirect_name)

    sem_choice = (request.POST.get('less_semester') or '').strip()
    sem_roman = sif_less_attendance_excel_import.less_semester_choice_to_roman(sem_choice)
    if not sem_roman:
        messages.error(request, 'Choose semester (Sem-I … Sem-VIII).')
        return redirect(redirect_name)
    up = request.FILES.get('less_attendance_excel')
    if not up:
        messages.error(request, 'Choose an Excel file (.xlsx).')
        return redirect(redirect_name)
    if not up.name.lower().endswith('.xlsx'):
        messages.error(request, 'Upload a .xlsx file only.')
        return redirect(redirect_name)

    raw = up.read()
    try:
        from openpyxl import load_workbook

        wb = load_workbook(BytesIO(raw), data_only=True)
    except Exception as exc:
        messages.error(request, f'Could not read Excel: {exc}')
        return redirect(redirect_name)
    records, sheet_warnings, detected = sif_less_attendance_excel_import.parse_less_attendance_workbook(wb)
    wb.close()
    if not records:
        messages.error(
            request,
            'No valid data rows found. Expected columns: Enrollment No, Overall %, CONTACT PERSON, '
            'DATE OF PHONE CALL, TIME, REMARK(reason for Less attendance), MENTOR NAME, week no.',
        )
        return redirect(redirect_name)
    grouped = sif_less_attendance_excel_import.group_less_attendance_by_enrollment(records)

    if action == 'preview_less_import':
        old = request.session.get(SIF_LESS_ATTD_IMPORT_PREVIEW_SESSION_KEY)
        if isinstance(old, dict) and old.get('path') and os.path.isfile(old['path']):
            try:
                os.unlink(old['path'])
            except OSError:
                pass
        preview_rows = _sif_build_less_attendance_preview(
            grouped, by_enrollment, less_sec_map, sem_roman, 'your admin scope'
        )
        fd, path = tempfile.mkstemp(suffix='.xlsx')
        os.close(fd)
        with open(path, 'wb') as fh:
            fh.write(raw)
        request.session[SIF_LESS_ATTD_IMPORT_PREVIEW_SESSION_KEY] = {
            'path': path,
            'owner_kind': 'admin',
            'owner_id': request.user.id,
            'rows': preview_rows,
            'less_semester': sem_choice,
            'detected_semesters': detected,
        }
        request.session.modified = True
        for sw in sheet_warnings[:8]:
            messages.info(request, sw)
        if detected and sif_less_attendance_excel_import.less_semester_index(sem_choice) not in detected:
            labels = ', '.join(f'Sem-{s}' for s in detected)
            messages.warning(request, f'Workbook looks like {labels}, but selected semester is Sem-{sem_roman}.')
        messages.info(request, 'Review the preview, then apply.')
        return redirect(redirect_name)

    matched, skipped_ns, _rw, truncated_students = _sif_apply_less_attendance_import(
        grouped, by_enrollment, less_sec_map, sem_roman, updated_by_faculty=None
    )
    for sw in sheet_warnings[:10]:
        messages.info(request, sw)
    if detected and sif_less_attendance_excel_import.less_semester_index(sem_choice) not in detected:
        labels = ', '.join(f'Sem-{s}' for s in detected)
        messages.warning(request, f'Workbook looks like {labels}, but selected semester was Sem-{sem_roman}.')
    messages.success(
        request,
        f'Less-attendance import finished (Sem-{sem_roman}): {matched} student(s) updated · '
        f'{skipped_ns} enrollment(s) outside admin scope · '
        f'{truncated_students} student(s) exceeded page capacity.',
    )
    return redirect(redirect_name)


@login_required
def admin_sif_import_poor_result_excel(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    if request.method != 'POST':
        return redirect('core:admin_sif_bulk_import')
    action = (request.POST.get('action') or 'apply').strip().lower()
    redirect_name = 'core:admin_sif_bulk_import'
    students_qs = _admin_sif_import_students_queryset(request)
    if not students_qs.exists():
        messages.error(request, 'No students in scope with SIF enabled for their department.')
        return redirect(redirect_name)
    by_enrollment = _enrollment_map_from_students(students_qs)
    sections = sif_template.load_sif_sections()
    poor_sec_map = _sif_poor_result_sections_map(sections)
    if not poor_sec_map:
        messages.error(request, 'SIF template is missing poor-result call pages.')
        return redirect(redirect_name)

    if action == 'confirm_poor_import':
        sess = request.session.get(SIF_POOR_RESULT_IMPORT_PREVIEW_SESSION_KEY)
        if (
            not isinstance(sess, dict)
            or sess.get('owner_kind') != 'admin'
            or sess.get('owner_id') != request.user.id
        ):
            messages.error(request, 'Poor-result import preview expired or invalid. Upload the file again.')
            return redirect(redirect_name)
        sem_choice = (sess.get('poor_semester') or '').strip()
        sem_roman = sif_poor_result_excel_import.poor_semester_choice_to_roman(sem_choice)
        if not sem_roman:
            messages.error(request, 'Stored preview semester is invalid. Upload again.')
            return redirect(redirect_name)
        path = sess.get('path')
        if not path or not os.path.isfile(path):
            request.session.pop(SIF_POOR_RESULT_IMPORT_PREVIEW_SESSION_KEY, None)
            messages.error(request, 'Temporary file was removed. Upload again.')
            return redirect(redirect_name)
        try:
            from openpyxl import load_workbook

            wb = load_workbook(path, data_only=True)
        except Exception as exc:
            messages.error(request, f'Could not read stored Excel: {exc}')
            return redirect(redirect_name)
        records, sheet_warnings, detected = sif_poor_result_excel_import.parse_poor_result_workbook(wb)
        wb.close()
        if not records:
            messages.error(request, 'No valid rows with enrollment numbers found in the uploaded workbook.')
            return redirect(redirect_name)
        grouped = sif_poor_result_excel_import.group_poor_result_by_enrollment(records)
        matched, skipped_ns, _rw, truncated_students = _sif_apply_poor_result_import(
            grouped, by_enrollment, poor_sec_map, sem_roman, updated_by_faculty=None
        )
        try:
            os.unlink(path)
        except OSError:
            pass
        request.session.pop(SIF_POOR_RESULT_IMPORT_PREVIEW_SESSION_KEY, None)
        for sw in sheet_warnings[:10]:
            messages.info(request, sw)
        if detected:
            labels = ', '.join(f'Sem-{s}' for s in detected)
            messages.info(request, f'Workbook semester hint(s): {labels}. Applied as Sem-{sem_roman}.')
        messages.success(
            request,
            f'Poor-result import applied (Sem-{sem_roman}): {matched} student(s) updated · '
            f'{skipped_ns} enrollment(s) outside admin scope · '
            f'{truncated_students} student(s) exceeded page capacity.',
        )
        return redirect(redirect_name)

    if action == 'cancel_poor_import':
        sess = request.session.pop(SIF_POOR_RESULT_IMPORT_PREVIEW_SESSION_KEY, None)
        if isinstance(sess, dict) and sess.get('owner_kind') == 'admin':
            p = sess.get('path')
            if p and os.path.isfile(p):
                try:
                    os.unlink(p)
                except OSError:
                    pass
        messages.info(request, 'Poor-result import preview cancelled.')
        return redirect(redirect_name)

    sem_choice = (request.POST.get('poor_semester') or '').strip()
    sem_roman = sif_poor_result_excel_import.poor_semester_choice_to_roman(sem_choice)
    if not sem_roman:
        messages.error(request, 'Choose semester (Sem-I … Sem-VIII).')
        return redirect(redirect_name)
    up = request.FILES.get('poor_result_excel')
    if not up:
        messages.error(request, 'Choose an Excel file (.xlsx).')
        return redirect(redirect_name)
    if not up.name.lower().endswith('.xlsx'):
        messages.error(request, 'Upload a .xlsx file only.')
        return redirect(redirect_name)

    raw = up.read()
    try:
        from openpyxl import load_workbook

        wb = load_workbook(BytesIO(raw), data_only=True)
    except Exception as exc:
        messages.error(request, f'Could not read Excel: {exc}')
        return redirect(redirect_name)
    records, sheet_warnings, detected = sif_poor_result_excel_import.parse_poor_result_workbook(wb)
    wb.close()
    if not records:
        messages.error(
            request,
            'No valid data rows found. Expected columns: Enrollment No, DATE OF PHONE CALL, TIME, '
            'CONTACT PERSON (FATHER/MOTHER), Name of Exam, MARKS, SUBJECT, '
            'REMARK(reason for fail in exam), MENTOR NAME.',
        )
        return redirect(redirect_name)
    grouped = sif_poor_result_excel_import.group_poor_result_by_enrollment(records)

    if action == 'preview_poor_import':
        old = request.session.get(SIF_POOR_RESULT_IMPORT_PREVIEW_SESSION_KEY)
        if isinstance(old, dict) and old.get('path') and os.path.isfile(old['path']):
            try:
                os.unlink(old['path'])
            except OSError:
                pass
        preview_rows = _sif_build_poor_result_preview(
            grouped, by_enrollment, poor_sec_map, sem_roman, 'your admin scope'
        )
        fd, path = tempfile.mkstemp(suffix='.xlsx')
        os.close(fd)
        with open(path, 'wb') as fh:
            fh.write(raw)
        request.session[SIF_POOR_RESULT_IMPORT_PREVIEW_SESSION_KEY] = {
            'path': path,
            'owner_kind': 'admin',
            'owner_id': request.user.id,
            'rows': preview_rows,
            'poor_semester': sem_choice,
            'detected_semesters': detected,
        }
        request.session.modified = True
        for sw in sheet_warnings[:8]:
            messages.info(request, sw)
        if detected and sif_poor_result_excel_import.poor_semester_index(sem_choice) not in detected:
            labels = ', '.join(f'Sem-{s}' for s in detected)
            messages.warning(request, f'Workbook looks like {labels}, but selected semester is Sem-{sem_roman}.')
        messages.info(request, 'Review the preview, then apply.')
        return redirect(redirect_name)

    matched, skipped_ns, _rw, truncated_students = _sif_apply_poor_result_import(
        grouped, by_enrollment, poor_sec_map, sem_roman, updated_by_faculty=None
    )
    for sw in sheet_warnings[:10]:
        messages.info(request, sw)
    if detected and sif_poor_result_excel_import.poor_semester_index(sem_choice) not in detected:
        labels = ', '.join(f'Sem-{s}' for s in detected)
        messages.warning(request, f'Workbook looks like {labels}, but selected semester was Sem-{sem_roman}.')
    messages.success(
        request,
        f'Poor-result import finished (Sem-{sem_roman}): {matched} student(s) updated · '
        f'{skipped_ns} enrollment(s) outside admin scope · '
        f'{truncated_students} student(s) exceeded page capacity.',
    )
    return redirect(redirect_name)


def _sif_fetch_phone_workbook_payload(
    request,
    *,
    student,
    dept,
    faculty,
    selected_section,
    section_storage_key,
    quiet: bool = False,
):
    """
    Build payload from Risk DB for one phone-call workbook section.
    Returns dict to persist, or None on error (and sets messages).
    """
    srno_row_map = selected_section.get('srno_row_map') or {}
    editable_keys = set(selected_section.get('editable_keys') or [])
    if not srno_row_map:
        messages.error(request, 'Selected SIF section has no Sr No mapping.')
        return None

    record_for_section = StudentSifRecord.objects.filter(
        student=student, section_key=section_storage_key
    ).first()
    base_payload = (
        dict(record_for_section.payload)
        if record_for_section and isinstance(record_for_section.payload, dict)
        else {}
    )
    out = dict(base_payload)

    def set_cell(row: int, col: int, value) -> None:
        key = f'R{row}C{col}'
        if key in editable_keys:
            out[key] = '' if value is None else str(value)

    label = (selected_section.get('label') or '').lower()

    if 'phone call for less attd' in label or 'phone call for less' in label:
        from core.risk_students_excel import _cum_dates_through_phase_week

        week_map, _, _ = _student_phase_weeks_and_dates(dept, student.batch)
        phase_week_offsets = _get_phase_week_offsets(week_map)
        srnos_in_page = sorted(int(x) for x in srno_row_map.keys())
        min_srno = srnos_in_page[0]
        max_srno = srnos_in_page[-1]

        logs = RiskStudentMentorLog.objects.filter(
            student=student,
            department=dept,
            kind=RiskStudentMentorLog.KIND_ATTENDANCE_WEEK,
        ).order_by('-updated_at')

        log_by_global_week = {}
        for lg in logs:
            if lg.phase not in phase_week_offsets or lg.week_index is None:
                continue
            gw = phase_week_offsets[lg.phase] + int(lg.week_index) + 1
            if gw < min_srno or gw > max_srno:
                continue
            if gw not in log_by_global_week:
                log_by_global_week[gw] = lg

        str_roll = str(student.roll_no)
        cancelled_set = get_cancelled_lectures_set(dept)
        mentor_name = ''
        if getattr(student, 'mentor_id', None):
            mentor_name = (student.mentor.short_name or student.mentor.full_name or '').strip()
        if not mentor_name and faculty:
            mentor_name = (faculty.short_name or faculty.full_name or '').strip()

        for gw in srnos_in_page:
            row_num = srno_row_map.get(gw)
            if not row_num:
                continue
            for col in (3, 4, 5, 6, 7, 8, 9, 10):
                set_cell(row_num, col, '')

        filled_any = False
        sorted_logs = sorted(log_by_global_week.items(), key=lambda x: x[0])
        target_rows = [srno_row_map[k] for k in srnos_in_page if k in srno_row_map]
        for row_num, (gw, lg) in zip(target_rows, sorted_logs):
            phase = lg.phase
            week_index = lg.week_index
            if phase not in phase_week_offsets or week_index is None:
                continue
            weeks = week_map.get(phase, []) or []
            if week_index < 0 or week_index >= len(weeks):
                continue

            # Same cumulative date range as Risk student info (through this global week):
            # all prior phases fully + current phase weeks 0..week_index inclusive.
            cum_dates = _cum_dates_through_phase_week(week_map, phase, week_index)
            batch_scheduled = set()
            _add_batch_schedule_pairs_for_attendance(dept, student.batch, cum_dates, batch_scheduled, cancelled_set)
            batch_att_map = {}
            for att in FacultyAttendance.objects.filter(batch=student.batch, date__in=cum_dates).only(
                'date', 'lecture_slot', 'absent_roll_numbers'
            ):
                batch_att_map[(att.date, att.lecture_slot)] = set(
                    x.strip() for x in (att.absent_roll_numbers or '').split(',') if x.strip()
                )
            held = len(batch_scheduled)
            attended = sum(
                1
                for (d, slot) in batch_scheduled
                if (d, slot) in batch_att_map and str_roll not in batch_att_map[(d, slot)]
            )
            pct = round(attended / held * 100, 2) if held else 0

            set_cell(row_num, 3, lg.call_date.strftime('%d-%m-%Y') if lg.call_date else '')
            set_cell(row_num, 4, lg.call_time.strftime('%H:%M') if lg.call_time else '')
            set_cell(row_num, 5, lg.contact_person or '')
            set_cell(row_num, 6, gw)
            set_cell(row_num, 7, f'{pct:.2f}')
            set_cell(row_num, 8, (lg.remarks or '').strip())
            set_cell(row_num, 10, mentor_name)
            filled_any = True

        if not filled_any and not quiet:
            messages.info(
                request,
                'No week-wise attendance call logs found yet in Risk student info for this student.',
            )
        return out

    if 'phone call for poor' in label:
        from core.sif_risk_sync import poor_marks_exam_cell_text

        import re as _re

        m = _re.search(r'rslt\s*(\d+)', label)
        rslt_n = int(m.group(1)) if m else None
        phase = None
        if rslt_n is not None:
            phase = ['T1', 'T2', 'T3', 'T4'][(rslt_n - 1) % 4]

        if not phase:
            latest = RiskStudentMentorLog.objects.filter(
                student=student,
                department=dept,
                kind=RiskStudentMentorLog.KIND_MARKS_SUBJECT,
            ).order_by('-updated_at').first()
            if latest:
                phase = latest.phase

        log_qs = RiskStudentMentorLog.objects.filter(
            student=student,
            department=dept,
            kind=RiskStudentMentorLog.KIND_MARKS_SUBJECT,
        ).order_by('-updated_at')
        if phase:
            log_qs = log_qs.filter(phase=phase)
        log_row = log_qs.select_related().first()

        target_row = srno_row_map.get(min(srno_row_map.keys()))
        if log_row:
            ph = phase or log_row.phase
            exam_txt = poor_marks_exam_cell_text(dept, student, ph, log_row.subject_name or '')
            set_cell(target_row, 2, '')
            set_cell(target_row, 3, log_row.call_date.strftime('%d-%m-%Y') if log_row.call_date else '')
            set_cell(target_row, 4, log_row.call_time.strftime('%H:%M') if log_row.call_time else '')
            set_cell(target_row, 5, log_row.contact_person or '')
            set_cell(target_row, 6, exam_txt)
            set_cell(target_row, 7, log_row.subject_name or '')
            set_cell(target_row, 8, (log_row.remarks or '').strip())
            fn = (faculty.short_name or faculty.full_name or '') if faculty else ''
            set_cell(target_row, 9, fn)
        return out

    messages.error(
        request,
        'Fetch is supported for Phone Call (Less attendance) and Phone Call (Poor result) sheets only for now.',
    )
    return None


def _sif_semester_marksheet_number_from_key(section_key: str) -> int | None:
    m = re.search(r'_sem_(\d+)_marksheet_', (section_key or '').lower())
    if not m:
        return None
    try:
        return int(m.group(1))
    except (TypeError, ValueError):
        return None


def _sif_format_mark_value(v) -> str:
    if v is None:
        return ''
    try:
        dv = Decimal(str(v))
    except Exception:
        return str(v)
    if dv == dv.to_integral():
        return str(int(dv))
    return format(dv.normalize(), 'f')


def _sif_fetch_semester_marksheet_payload(
    *,
    student,
    dept,
    selected_section,
    section_storage_key: str,
) -> tuple[dict, dict]:
    """
    Fill one semester marksheet sheet from StudentMark:
    - Subject names in column A
    - T1/T2/T3/SEE marks in columns C/D/E/F
    - Attendance % in column I, cumulative till latest fetched phase
    """
    editable_keys = set(selected_section.get('editable_keys') or [])
    record_for_section = StudentSifRecord.objects.filter(
        student=student, section_key=section_storage_key
    ).first()
    base_payload = (
        dict(record_for_section.payload)
        if record_for_section and isinstance(record_for_section.payload, dict)
        else {}
    )
    out = dict(base_payload)

    def cell_key(r: int, c: int) -> str:
        return f'R{r}C{c}'

    def set_cell(r: int, c: int, value) -> None:
        key = cell_key(r, c)
        if key in editable_keys:
            out[key] = '' if value is None else str(value)

    subject_rows = sorted(
        {
            int(m.group(1))
            for k in editable_keys
            for m in [re.match(r'^R(\d+)C1$', k)]
            if m and int(m.group(1)) >= 6
        }
    )
    if not subject_rows:
        return out, {'subjects_filled': 0, 'latest_phase': ''}

    # Clear only auto-fill columns (subject + T1/T2/T3/SEE + attendance%).
    for r in subject_rows:
        for c in (1, 3, 4, 5, 6, 9):
            set_cell(r, c, '')

    phase_col = {'T1': 3, 'T2': 4, 'T3': 5, 'SEE': 6}
    marks_qs = (
        StudentMark.objects.filter(
            student=student,
            exam_phase__department=dept,
            exam_phase__name__in=list(phase_col.keys()),
        )
        .select_related('subject', 'exam_phase')
        .order_by('subject__name', 'exam_phase__name')
    )

    # Keep workbook row order stable: existing names first, then new subjects.
    row_to_subject_norm: dict[int, str] = {}
    subject_norm_to_row: dict[str, int] = {}
    for r in subject_rows:
        raw = (base_payload.get(cell_key(r, 1)) or '').strip()
        n = re.sub(r'\s+', ' ', raw).strip().upper()
        if n:
            row_to_subject_norm[r] = n
            subject_norm_to_row.setdefault(n, r)

    used_rows = set(subject_norm_to_row.values())

    marks_by_subject: dict[str, dict] = defaultdict(dict)
    subject_label_by_norm: dict[str, str] = {}
    seen_phases: set[str] = set()
    for mk in marks_qs:
        subj_label = (mk.subject.name or '').strip()
        n = re.sub(r'\s+', ' ', subj_label).strip().upper()
        if not n:
            continue
        subject_label_by_norm[n] = subj_label
        marks_by_subject[n][mk.exam_phase.name] = mk.marks_obtained
        seen_phases.add(mk.exam_phase.name)

    ordered_subject_norms = list(subject_norm_to_row.keys())
    for n in sorted(marks_by_subject.keys()):
        if n not in ordered_subject_norms:
            ordered_subject_norms.append(n)

    filled_subject_rows: list[tuple[int, str]] = []
    for n in ordered_subject_norms:
        row = subject_norm_to_row.get(n)
        if row is None:
            row = next((r for r in subject_rows if r not in used_rows), None)
            if row is None:
                break
            subject_norm_to_row[n] = row
            used_rows.add(row)
        label = subject_label_by_norm.get(n) or n
        set_cell(row, 1, label)
        for ph, col in phase_col.items():
            if ph in marks_by_subject.get(n, {}):
                set_cell(row, col, _sif_format_mark_value(marks_by_subject[n][ph]))
        filled_subject_rows.append((row, n))

    latest_phase = ''
    phase_att_order = {'T1': 1, 'T2': 2, 'T3': 3, 'SEE': 4}
    if seen_phases:
        latest_phase = max(seen_phases, key=lambda p: phase_att_order.get(p, 0))

    # Attendance% cumulative through latest phase (SEE -> T4 term phase).
    if latest_phase:
        att_phase = 'T4' if latest_phase == 'SEE' else latest_phase
        week_map, _, phase_dates = _student_phase_weeks_and_dates(dept, student.batch)
        phase_chain = ['T1', 'T2', 'T3', 'T4']
        cum_dates = set()
        if att_phase in phase_chain:
            upto_idx = phase_chain.index(att_phase)
            for i in range(upto_idx + 1):
                cum_dates.update(phase_dates.get(phase_chain[i], []))

        if cum_dates:
            cancelled_set = get_cancelled_lectures_set(dept)
            batch_scheduled = set()
            _add_batch_schedule_pairs_for_attendance(
                dept, student.batch, cum_dates, batch_scheduled, cancelled_set
            )
            batch_att_map = {}
            for att in FacultyAttendance.objects.filter(
                batch=student.batch, date__in=cum_dates
            ).only('date', 'lecture_slot', 'absent_roll_numbers'):
                batch_att_map[(att.date, att.lecture_slot)] = set(
                    x.strip()
                    for x in (att.absent_roll_numbers or '').split(',')
                    if x.strip()
                )
            slot_subj_cache = _build_slot_subject_cache(student.batch, cum_dates, batch_scheduled)
            str_roll = str(student.roll_no)
            subj_held_att = defaultdict(lambda: {'held': 0, 'attended': 0})
            for d0, slot in batch_scheduled:
                subj = (slot_subj_cache.get((d0, slot), '') or '').strip()
                nsub = re.sub(r'\s+', ' ', subj).strip().upper()
                if not nsub:
                    continue
                subj_held_att[nsub]['held'] += 1
                if (d0, slot) in batch_att_map and str_roll not in batch_att_map[(d0, slot)]:
                    subj_held_att[nsub]['attended'] += 1

            for row, n in filled_subject_rows:
                stats = subj_held_att.get(n, {'held': 0, 'attended': 0})
                held = int(stats['held'] or 0)
                attd = int(stats['attended'] or 0)
                pct = round((attd / held) * 100, 2) if held else 0.0
                set_cell(row, 9, f'{pct:.2f}')

    return out, {'subjects_filled': len(filled_subject_rows), 'latest_phase': latest_phase}


def _sif_unlock_session_key(scope: str, scope_id: int, section_key: str) -> str:
    return f'sif_unlock_{scope}_{int(scope_id)}_{(section_key or "").strip()}'


def _batch_year_guess_for_sif_student(student) -> str:
    """Best-effort batch year for admission-style SIF masthead (matches draft 20__ replacement)."""
    if not student or not getattr(student, 'batch', None):
        return ''
    m = re.search(r'(20\d{2})', str(student.batch.name or ''))
    return m.group(1) if m else ''


def _effective_sif_page_lock_for_department(dept, section_key: str):
    """
    Returns lock context for a SIF page key.
    Precedence: semester-level lock (all departments) > department-level lock.
    """
    if not dept or not getattr(dept, 'institute_semester_id', None):
        return {
            'is_locked': False,
            'unlock_session_key': '',
            'unlock_password_hash': '',
        }
    sk = (section_key or '').strip()
    if not sk:
        return {
            'is_locked': False,
            'unlock_session_key': '',
            'unlock_password_hash': '',
        }
    sem_id = dept.institute_semester_id
    sem_lock = SifPageLock.objects.filter(
        institute_semester_id=sem_id,
        department__isnull=True,
        section_key=sk,
        is_locked=True,
    ).first()
    if sem_lock:
        return {
            'is_locked': True,
            'unlock_session_key': _sif_unlock_session_key('sem', sem_id, sk),
            'unlock_password_hash': sif_unlock_password_hash_for_department(dept),
        }
    dept_lock = SifPageLock.objects.filter(
        institute_semester_id=sem_id,
        department_id=dept.id,
        section_key=sk,
        is_locked=True,
    ).first()
    if dept_lock:
        return {
            'is_locked': True,
            'unlock_session_key': _sif_unlock_session_key('dept', dept.id, sk),
            'unlock_password_hash': sif_unlock_password_hash_for_department(dept),
        }
    return {
        'is_locked': False,
        'unlock_session_key': '',
        'unlock_password_hash': '',
    }


def _merged_sif_page_lock_for_student(dept, student, section_key: str):
    """Semester/dept SifPageLock first; then approved-admission intake locks for merit-matched students."""
    base = _effective_sif_page_lock_for_department(dept, section_key)
    if base.get('is_locked'):
        return base
    adm = admission_views.admission_merit_sif_lock_for_student_portal(dept, student, section_key)
    if adm.get('is_locked'):
        return adm
    return base


def _sif_student_detail_workspace(request, student, dept, save_updated_by, fetch_faculty, routes):
    """Shared SIF editor/reader for faculty and admin; routes maps detail/list/pdf URL names."""
    workbook_sections = sif_template.load_sif_sections()
    if not workbook_sections:
        messages.error(request, 'SIF template workbook is missing or has no fillable sections.')
        return redirect(reverse(routes['list']))

    sec_by_key = {s['key']: s for s in workbook_sections}
    marksheet_key_by_sem = {
        sem_no: s['key']
        for s in workbook_sections
        for sem_no in [_sif_semester_marksheet_number_from_key(s.get('key') or '')]
        if sem_no is not None
    }

    all_records = list(
        StudentSifRecord.objects.filter(student=student).select_related('updated_by')
    )
    record_map = {r.section_key: r for r in all_records}

    def _sif_record_has_data(rec):
        if not rec:
            return False
        p = rec.payload
        return isinstance(p, dict) and len(p) > 0

    sif_nav_sections = []
    nav_n = 0
    seen_phone_merge = set()
    portal_sections = sif_template.filter_sif_sections_for_portal(workbook_sections)
    for sec in portal_sections:
        wk = sec['key']
        mk = sif_template.sif_phone_merge_ui_key_for_workbook_key(wk)
        if mk:
            if mk in seen_phone_merge:
                continue
            seen_phone_merge.add(mk)
            slug, group_keys, merge_label = sif_template.sif_phone_merge_ui_meta(mk)
            has_data = any(_sif_record_has_data(record_map.get(gk)) for gk in group_keys)
            group_recs = [record_map[gk] for gk in group_keys if record_map.get(gk)]
            updated_at = max((r.updated_at for r in group_recs), default=None)
            # The PDF prints a fixed number of pages per phone-call group
            # (5 less / 3 poor / 2 other). Mirror those counts in the on-screen
            # navigator so the page-count badge matches the printed/downloaded
            # SIF and the user can see "Page X of Y" cards. All sub-cards
            # navigate to the SAME merged scrollable grid.
            sub_pages = sif_template.SIF_PHONE_PDF_PAGE_COUNT_BY_SLUG.get(slug, 1)
            entries_per_page = sif_template.SIF_PHONE_PDF_ENTRIES_PER_PAGE
            for sub_idx in range(1, sub_pages + 1):
                nav_n += 1
                if sub_pages > 1:
                    sr_lo = (sub_idx - 1) * entries_per_page + 1
                    sr_hi = sub_idx * entries_per_page
                    label = f'{merge_label} — Page {sub_idx} of {sub_pages} (Sr {sr_lo}-{sr_hi})'
                else:
                    label = merge_label
                sif_nav_sections.append(
                    {
                        'key': mk,
                        'label': label,
                        'index': nav_n,
                        'has_data': has_data,
                        'updated_at': updated_at,
                        'theme_idx': (nav_n - 1) % 8,
                        'phone_sub_page': sub_idx if sub_pages > 1 else None,
                        'phone_sub_total': sub_pages if sub_pages > 1 else None,
                    }
                )
        else:
            rec = record_map.get(wk)
            nav_n += 1
            nav_entry = {
                'key': wk,
                'label': sec['label'],
                'index': nav_n,
                'has_data': _sif_record_has_data(rec),
                'updated_at': rec.updated_at if rec else None,
                'theme_idx': (nav_n - 1) % 8,
            }
            if wk in admission_views.ADMISSION_SIF_SECTION_KEYS:
                adm_idx = admission_views.ADMISSION_SIF_SECTION_KEYS.index(wk) + 1
                dh = admission_views.ADMISSION_SIF_DISPLAY_HEADING.get(wk, sec['label'])
                nav_entry['nav_label_short'] = f'Page {adm_idx}'
                nav_entry['nav_title'] = dh
                nav_entry['jump_label'] = f'Page {adm_idx} — {dh}'
            sif_nav_sections.append(nav_entry)

    nav_key_set = {n['key'] for n in sif_nav_sections}
    reader_nav_keys = [n['key'] for n in sif_nav_sections]
    detail_base_pk = routes['detail']

    if request.method == 'POST':
        action = (request.POST.get('action') or 'save').strip().lower()
        posted_key = (request.POST.get('section_key') or '').strip()
        if posted_key not in nav_key_set:
            messages.error(request, 'Invalid SIF section selected.')
            return redirect(
                f'{reverse(detail_base_pk, args=[student.id])}?section={sif_nav_sections[0]["key"]}'
            )

        lock_ctx = _merged_sif_page_lock_for_student(dept, student, posted_key)
        page_locked = bool(lock_ctx.get('is_locked'))
        unlock_key = lock_ctx.get('unlock_session_key') or ''
        page_unlocked = bool(unlock_key and request.session.get(unlock_key))
        if action == 'unlock_page':
            entered = (request.POST.get('unlock_password') or '').strip()
            pwd_hash = (lock_ctx.get('unlock_password_hash') or '').strip()
            if not page_locked:
                messages.info(request, 'This SIF page is already unlocked.')
            elif not pwd_hash:
                messages.error(request, 'Unlock password is not configured for this page scope.')
            elif entered and check_password(entered, pwd_hash):
                request.session[unlock_key] = True
                request.session.modified = True
                messages.success(request, 'SIF page unlocked for this session.')
            else:
                messages.error(request, 'Invalid unlock password.')
            return redirect(f'{reverse(detail_base_pk, args=[student.id])}?section={posted_key}')

        if page_locked and not page_unlocked and action in {'save', 'delete_section', 'fetch'}:
            messages.error(request, 'This SIF page is locked. Enter unlock password first.')
            return redirect(f'{reverse(detail_base_pk, args=[student.id])}?section={posted_key}')

        merge_meta = sif_template.sif_phone_merge_ui_meta(posted_key)
        if merge_meta:
            slug, group_keys, merge_label = merge_meta
            detail_base = f'{reverse(detail_base_pk, args=[student.id])}?section={posted_key}'
            if action == 'delete_section':
                deleted, _ = student_sif_queryset_delete_retry(
                    StudentSifRecord.objects.filter(
                        student=student, section_key__in=group_keys
                    )
                )
                if deleted:
                    messages.success(
                        request,
                        f'Saved data for "{merge_label}" was removed. You can enter fresh values and save again.',
                    )
                else:
                    messages.info(request, 'There was no saved data to remove for this group.')
                return redirect(detail_base)
            if action == 'fetch':
                if slug == 'other':
                    messages.error(
                        request,
                        'Fetch from DB is not available for “other reasons” phone calls.',
                    )
                    return redirect(detail_base)
                any_ok = False
                for sk in group_keys:
                    sec = sec_by_key[sk]
                    out = _sif_fetch_phone_workbook_payload(
                        request,
                        student=student,
                        dept=dept,
                        faculty=fetch_faculty,
                        selected_section=sec,
                        section_storage_key=sk,
                        quiet=True,
                    )
                    if out is not None:
                        any_ok = True
                        student_sif_record_update_or_create_retry(
                            student=student,
                            section_key=sk,
                            defaults={
                                'department': dept,
                                'section_label': sec['label'],
                                'payload': out,
                                'updated_by': save_updated_by,
                            },
                        )
                if any_ok:
                    messages.success(
                        request,
                        f'Fetched DB details into "{merge_label}" (all underlying sheets in this group).',
                    )
                else:
                    messages.info(
                        request,
                        'Nothing to fetch into this group from Risk student info for the underlying sheets.',
                    )
                return redirect(detail_base)

            for sk in group_keys:
                sec = sec_by_key[sk]
                editable = sec.get('editable_keys') or []
                out = {}
                for ek in editable:
                    raw = (request.POST.get(f'field_{sk}|{ek}') or '').strip()
                    if raw:
                        out[ek] = raw.upper()
                val_errs = sif_template.sif_validate_payload_for_section(sec, out)
                if val_errs:
                    messages.error(
                        request,
                        f'Please fix validation errors in "{sec["label"]}": ' + ' | '.join(val_errs),
                    )
                    return redirect(detail_base)
                student_sif_record_update_or_create_retry(
                    student=student,
                    section_key=sk,
                    defaults={
                        'department': dept,
                        'section_label': sec['label'],
                        'payload': out,
                        'updated_by': save_updated_by,
                    },
                )
            messages.success(request, f'SIF section "{merge_label}" saved.')
            return redirect(detail_base)

        selected_key = posted_key
        selected_section = sec_by_key[selected_key]
        if action == 'delete_section':
            deleted, _ = student_sif_queryset_delete_retry(
                StudentSifRecord.objects.filter(student=student, section_key=selected_key)
            )
            if deleted:
                messages.success(
                    request,
                    f'Saved data for "{selected_section["label"]}" was removed. You can enter fresh values and save again.',
                )
            else:
                messages.info(request, 'There was no saved data to remove for this section.')
            return redirect(
                f'{reverse(detail_base_pk, args=[student.id])}?section={selected_key}'
            )
        if action == 'fetch':
            sem_no_selected = _sif_semester_marksheet_number_from_key(selected_key)
            if sem_no_selected is not None:
                raw_sem = (request.POST.get('fetch_semester') or '').strip()
                sem_no_target = sem_no_selected
                if raw_sem.isdigit():
                    sem_no_target = int(raw_sem)
                target_key = marksheet_key_by_sem.get(sem_no_target, selected_key)
                target_section = sec_by_key.get(target_key, selected_section)
                out, meta = _sif_fetch_semester_marksheet_payload(
                    student=student,
                    dept=dept,
                    selected_section=target_section,
                    section_storage_key=target_key,
                )
                student_sif_record_update_or_create_retry(
                    student=student,
                    section_key=target_key,
                    defaults={
                        'department': dept,
                        'section_label': target_section['label'],
                        'payload': out,
                        'updated_by': save_updated_by,
                    },
                )
                if int(meta.get('subjects_filled') or 0) > 0:
                    latest_phase = meta.get('latest_phase') or 'N/A'
                    messages.success(
                        request,
                        f'Fetched marksheet data into Sem-{sem_no_target}: '
                        f'{meta["subjects_filled"]} subject(s) filled; attendance cumulative till {latest_phase}.',
                    )
                else:
                    messages.info(
                        request,
                        f'No uploaded marks found for Sem-{sem_no_target} (T1/T2/T3/SEE).',
                    )
                return redirect(
                    f'{reverse(detail_base_pk, args=[student.id])}?section={target_key}'
                )
            out = _sif_fetch_phone_workbook_payload(
                request,
                student=student,
                dept=dept,
                faculty=fetch_faculty,
                selected_section=selected_section,
                section_storage_key=selected_key,
                quiet=False,
            )
            if out is None:
                return redirect(
                    f'{reverse(detail_base_pk, args=[student.id])}?section={selected_key}'
                )
            student_sif_record_update_or_create_retry(
                student=student,
                section_key=selected_key,
                defaults={
                    'department': dept,
                    'section_label': selected_section['label'],
                    'payload': out,
                    'updated_by': save_updated_by,
                },
            )
            messages.success(request, f'Fetched DB details into "{selected_section["label"]}".')
            return redirect(
                f'{reverse(detail_base_pk, args=[student.id])}?section={selected_key}'
            )

        out = {}
        for key in selected_section.get('editable_keys', []):
            raw = (request.POST.get(f'field_{key}') or '').strip()
            if raw:
                out[key] = raw.upper()
        val_errs = sif_template.sif_validate_payload_for_section(selected_section, out)
        if val_errs:
            messages.error(request, 'Please fix validation errors: ' + ' | '.join(val_errs))
            return redirect(f'{reverse(detail_base_pk, args=[student.id])}?section={selected_key}')
        student_sif_record_update_or_create_retry(
            student=student,
            section_key=selected_key,
            defaults={
                'department': dept,
                'section_label': selected_section['label'],
                'payload': out,
                'updated_by': save_updated_by,
            },
        )
        messages.success(request, f'SIF section "{selected_section["label"]}" saved.')
        return redirect(f'{reverse(detail_base_pk, args=[student.id])}?section={selected_key}')

    detail_url_base = reverse(detail_base_pk, args=[student.id])
    q_strip = request.GET.copy()
    if (q_strip.get('mode') or '').strip().lower() == 'view':
        q_strip.pop('mode', None)
        return redirect(f'{detail_url_base}?{q_strip.urlencode()}' if len(q_strip) else detail_url_base)

    raw_page = (request.GET.get('page') or '').strip()
    page_int = int(raw_page) if raw_page.isdigit() else None

    selected_key = (request.GET.get('section') or sif_nav_sections[0]['key']).strip()
    merge_redirect = sif_template.sif_phone_merge_ui_key_for_workbook_key(selected_key)
    if merge_redirect:
        q_pairs = [('section', merge_redirect)]
        if page_int is not None:
            q_pairs.append(('page', str(page_int)))
        return redirect(f'{detail_url_base}?{urlencode(q_pairs)}')

    if selected_key not in nav_key_set:
        selected_key = sif_nav_sections[0]['key']

    selected_lock_page_no = None
    is_page_locked = False
    is_page_unlocked = False
    lock_ctx = _merged_sif_page_lock_for_student(dept, student, selected_key)
    is_page_locked = bool(lock_ctx.get('is_locked'))
    unlock_key = lock_ctx.get('unlock_session_key') or ''
    if unlock_key:
        is_page_unlocked = bool(request.session.get(unlock_key))

    payload_by_key = {
        r.section_key: dict(r.payload) for r in all_records if isinstance(r.payload, dict)
    }

    merge_meta = sif_template.sif_phone_merge_ui_meta(selected_key)
    payload = {}
    sif_is_form_fit = False
    selected_phone_sub_page: int | None = None
    if merge_meta:
        slug, group_keys, label = merge_meta
        phone_limit = sif_template.SIF_PHONE_PDF_PAGE_COUNT_BY_SLUG.get(slug, 1)
        pn = page_int if page_int is not None else 1
        selected_phone_sub_page = max(1, min(pn, phone_limit))
        selected_section = {
            'key': selected_key,
            'label': label,
            'is_phone_merge': True,
            'merge_slug': slug,
            'merge_workbook_keys': list(group_keys),
            'editable_keys': [],
        }
        selected_rows, ekeys, _ = sif_template.build_sif_merged_phone_ui_rows(
            slug, sec_by_key, payload_by_key
        )
        selected_section['editable_keys'] = ekeys
        group_recs = [record_map[k] for k in group_keys if record_map.get(k)]
        selected_record = max(group_recs, key=lambda r: r.updated_at) if group_recs else None
        _sif_grid_cap = None
        total_editable_keys = len(ekeys)
        filled_key_count = 0
        for fn in ekeys:
            sk, _, ck = fn.partition('|')
            if (payload_by_key.get(sk) or {}).get(ck, '').strip():
                filled_key_count += 1
        sif_layout_preset = 'phone_wide'
        sif_show_fetch_db = slug != 'other'
        important_field_keys = []
        aadhar_field_keys = []
        mobile10_field_keys = []
    else:
        selected_section = sec_by_key[selected_key]
        record = record_map.get(selected_key)
        payload = dict(record.payload) if record and isinstance(record.payload, dict) else {}
        selected_rows = sif_template.build_sif_view_rows_for_section(selected_section, payload)
        if selected_key in admission_views.ADMISSION_SIF_SECTION_KEYS:
            admission_views._strip_admission_workbook_footer_row(selected_rows, selected_key)
            admission_views._apply_batch_year_in_rows(
                selected_rows, _batch_year_guess_for_sif_student(student)
            )
        important_field_keys = sif_template.sif_section_important_field_keys(selected_section)
        field_rules = sif_template.sif_section_validation_rules(selected_section)
        aadhar_field_keys = [k for k, r in field_rules.items() if int(r.get('count') or 0) == 12]
        mobile10_field_keys = [k for k, r in field_rules.items() if int(r.get('count') or 0) == 10]
        _sif_grid_cap = sif_template.sif_fixed_grid_max_cols(selected_key)
        selected_record = record
        total_editable_keys = len(selected_section.get('editable_keys') or [])
        filled_key_count = (
            len(selected_record.payload)
            if selected_record and isinstance(selected_record.payload, dict)
            else 0
        )
        if _sif_grid_cap is not None:
            vis_keys = {
                c['key']
                for row in selected_rows
                for c in row.get('cells', [])
                if not c.get('skip') and c.get('editable')
            }
            total_editable_keys = len(vis_keys)
            filled_key_count = sum(1 for k in vis_keys if (payload.get(k) or '').strip())
        sif_layout_preset = sif_template.sif_section_field_layout_preset(selected_key)
        sif_show_fetch_db = selected_key != sif_template.SIF_FEES_DATA_SECTION_KEY
        # Sheets 28–46 + 50: Project Seminar / Internship / Placement / MOOC /
        # Apology / Assurance / Hostel / Higher-Edu — print as full-page
        # landscape "handwriting forms" matching the Home Visit / PTM look.
        # Mirror that look on the on-screen view via the form-fit class.
        sif_is_form_fit = sif_template._section_key_uses_pdf_form_fit(selected_key)

    if merge_meta:
        selected_display_heading = selected_section['label']
        selected_display_subheading = ''
        show_admission_photo_placeholder = False
        admission_sif_form_title = None
        admission_style_page_progress = False
        admission_page_index = None
        admission_page_total = None
    else:
        sk = selected_key
        selected_display_heading = admission_views.ADMISSION_SIF_DISPLAY_HEADING.get(
            sk, selected_section['label']
        )
        selected_display_subheading = admission_views.ADMISSION_SIF_DISPLAY_SUBHEADING.get(sk, '')
        show_admission_photo_placeholder = sk == '1_personal_info1_l'
        if sk in admission_views.ADMISSION_SIF_SECTION_KEYS:
            y = _batch_year_guess_for_sif_student(student)
            admission_sif_form_title = (
                f"Student's Information Form ( L J I E T - {y or '20__'} Batch )"
            )
            admission_style_page_progress = True
            admission_page_index = admission_views.ADMISSION_SIF_SECTION_KEYS.index(sk) + 1
            admission_page_total = len(admission_views.ADMISSION_SIF_SECTION_KEYS)
        else:
            admission_sif_form_title = None
            admission_style_page_progress = False
            admission_page_index = None
            admission_page_total = None

    selected_section_sem_no = _sif_semester_marksheet_number_from_key(selected_section.get('key') or '')
    marksheet_semester_options = [
        {'value': sem_no, 'label': f'Sem-{sem_no}'}
        for sem_no in sorted(marksheet_key_by_sem.keys())
    ]

    selected_section_index = next(
        (i for i, k in enumerate(reader_nav_keys) if k == selected_key),
        0,
    )

    list_url = reverse(routes['list'])
    if routes['list'] == 'core:admin_sif_students':
        keep = {k: v for k, v in request.GET.items() if k in ('dept', 'batch', 'mentor', 'q') and v}
        if keep:
            list_url = f'{list_url}?{urlencode(keep)}'
    elif routes['list'] == 'core:faculty_sif_students':
        keep = {k: v for k, v in request.GET.items() if k in ('batch', 'q', 'sort') and v}
        if keep:
            list_url = f'{list_url}?{urlencode(keep)}'

    pdf_url = reverse(routes['pdf'], args=[student.id])
    pdf_print_url = f'{pdf_url}?inline=1'
    sif_view_url = reverse(routes['view'], args=[student.id])

    sif_admission_ditto_ui = bool(
        not merge_meta and selected_key in admission_views.ADMISSION_SIF_SECTION_KEYS
    )

    return render(
        request,
        'core/faculty/sif_student_detail.html',
        {
            'faculty': save_updated_by or fetch_faculty,
            'student': student,
            'sections': portal_sections,
            'sif_nav_section_count': len(sif_nav_sections),
            'selected_section': selected_section,
            'selected_rows': selected_rows,
            'selected_record': selected_record,
            'filled_sections_count': len(all_records),
            'sections_with_data_count': sum(1 for n in sif_nav_sections if n['has_data']),
            'sif_nav_sections': sif_nav_sections,
            'selected_section_index': selected_section_index,
            'selected_theme_idx': selected_section_index % 8,
            'total_editable_keys': total_editable_keys,
            'filled_key_count': filled_key_count,
            'sif_layout_preset': sif_layout_preset,
            'sif_show_fetch_db': sif_show_fetch_db,
            'mode': 'edit',
            'sif_list_url': list_url,
            'sif_pdf_url': pdf_url,
            'sif_pdf_print_url': pdf_print_url,
            'sif_view_url': sif_view_url,
            'selected_phone_sub_page': selected_phone_sub_page,
            'sif_phone_entries_per_page': sif_template.SIF_PHONE_PDF_ENTRIES_PER_PAGE,
            'sif_is_form_fit': sif_is_form_fit,
            'important_field_keys': important_field_keys,
            'aadhar_field_keys': aadhar_field_keys,
            'mobile10_field_keys': mobile10_field_keys,
            'selected_section_sem_no': selected_section_sem_no,
            'marksheet_semester_options': marksheet_semester_options,
            'selected_lock_page_no': selected_lock_page_no,
            'is_page_locked': is_page_locked,
            'is_page_unlocked': is_page_unlocked,
            'selected_display_heading': selected_display_heading,
            'selected_display_subheading': selected_display_subheading,
            'show_admission_photo_placeholder': show_admission_photo_placeholder,
            'admission_sif_form_title': admission_sif_form_title,
            'admission_style_page_progress': admission_style_page_progress,
            'admission_page_index': admission_page_index,
            'admission_page_total': admission_page_total,
            'sif_admission_ditto_ui': sif_admission_ditto_ui,
        },
    )


@login_required
def admin_sif_lock_settings(request):
    """Role-scoped SIF page lock manager: HOD -> own department, semester/super admin -> whole semester."""
    if not user_can_admin(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')

    from core.semester_scope import (
        can_set_sif_unlock_password,
        departments_for_institute_semester,
        get_active_institute_semester,
        get_managed_institute_semester,
        is_full_institute_super_admin,
        is_semester_super_admin,
    )

    scope_kind = ''
    scope_dept = None
    scope_sem = None
    if is_hod(request):
        scope_kind = 'department'
        scope_dept = get_admin_department(request)
        scope_sem = scope_dept.institute_semester if scope_dept else None
    elif is_super_admin(request) or is_semester_super_admin(request):
        scope_kind = 'semester'
        managed_sem = get_managed_institute_semester(request)
        if managed_sem and not is_full_institute_super_admin(request):
            scope_sem = managed_sem
        else:
            scope_sem = get_active_institute_semester(request)
    else:
        messages.error(request, 'Only HOD, semester super admin, or super admin can manage SIF locks.')
        return redirect('core:admin_dashboard')

    if not scope_sem:
        messages.error(request, 'No academic semester context available for SIF lock settings.')
        return redirect('core:admin_dashboard')
    if scope_kind == 'department' and not scope_dept:
        messages.error(request, 'No department assigned to this HOD.')
        return redirect('core:admin_dashboard')

    sections = sif_template.filter_sif_sections_for_portal(sif_template.load_sif_sections())
    sec_map = {s.get('key'): s.get('label') for s in sections}
    lock_qs = SifPageLock.objects.filter(institute_semester=scope_sem)
    if scope_kind == 'department':
        own_locks = {r.section_key: r for r in lock_qs.filter(department=scope_dept)}
        sem_locks = {r.section_key: r for r in lock_qs.filter(department__isnull=True, is_locked=True)}
    else:
        own_locks = {r.section_key: r for r in lock_qs.filter(department__isnull=True)}
        sem_locks = {}
    hod_effective_unlock_configured = False
    if scope_kind == 'department' and scope_dept:
        hod_effective_unlock_configured = bool(sif_unlock_password_hash_for_department(scope_dept))

    department_password_rows = []
    if scope_kind == 'semester':
        for d in departments_for_institute_semester(scope_sem):
            department_password_rows.append(
                {
                    'department': d,
                    'override_set': bool((d.sif_page_unlock_password_hash or '').strip()),
                }
            )

    if request.method == 'POST':
        action = (request.POST.get('action') or '').strip().lower()
        if action == 'set_unlock_password':
            if not can_set_sif_unlock_password(request):
                messages.error(request, 'Only institute super admin can set SIF unlock passwords.')
                return redirect('core:admin_sif_lock_settings')
            if scope_kind != 'semester':
                messages.error(
                    request,
                    'Semester default unlock password is managed from semester scope only.',
                )
                return redirect('core:admin_sif_lock_settings')
            pwd = (request.POST.get('unlock_password') or '').strip()
            pwd2 = (request.POST.get('unlock_password_confirm') or '').strip()
            if not pwd:
                messages.error(request, 'Unlock password is required.')
                return redirect('core:admin_sif_lock_settings')
            if len(pwd) < 4:
                messages.error(request, 'Unlock password must be at least 4 characters.')
                return redirect('core:admin_sif_lock_settings')
            if pwd != pwd2:
                messages.error(request, 'Unlock password confirmation does not match.')
                return redirect('core:admin_sif_lock_settings')
            scope_sem.sif_page_unlock_password_hash = make_password(pwd)
            scope_sem.save(update_fields=['sif_page_unlock_password_hash'])
            messages.success(request, 'Semester default SIF unlock password updated.')
            return redirect('core:admin_sif_lock_settings')

        if action == 'set_dept_unlock_password':
            if not can_set_sif_unlock_password(request) or scope_kind != 'semester':
                messages.error(request, 'Only institute super admin can set department SIF unlock passwords.')
                return redirect('core:admin_sif_lock_settings')
            raw_did = (request.POST.get('department_id') or '').strip()
            if not raw_did.isdigit():
                messages.error(request, 'Invalid department.')
                return redirect('core:admin_sif_lock_settings')
            dept_obj = Department.objects.filter(pk=int(raw_did), institute_semester=scope_sem).first()
            if not dept_obj:
                messages.error(request, 'Department not found in this semester.')
                return redirect('core:admin_sif_lock_settings')
            pwd = (request.POST.get('unlock_password') or '').strip()
            pwd2 = (request.POST.get('unlock_password_confirm') or '').strip()
            if not pwd:
                messages.error(request, 'Unlock password is required.')
                return redirect('core:admin_sif_lock_settings')
            if len(pwd) < 4:
                messages.error(request, 'Unlock password must be at least 4 characters.')
                return redirect('core:admin_sif_lock_settings')
            if pwd != pwd2:
                messages.error(request, 'Unlock password confirmation does not match.')
                return redirect('core:admin_sif_lock_settings')
            dept_obj.sif_page_unlock_password_hash = make_password(pwd)
            dept_obj.save(update_fields=['sif_page_unlock_password_hash'])
            messages.success(request, f'SIF unlock password updated for {dept_obj.name}.')
            return redirect('core:admin_sif_lock_settings')

        if action == 'toggle_page_lock':
            section_key = (request.POST.get('section_key') or '').strip()
            lock_mode = (request.POST.get('lock_mode') or '').strip().lower()
            if section_key not in sec_map:
                messages.error(request, 'Invalid SIF page key.')
                return redirect('core:admin_sif_lock_settings')
            if lock_mode not in {'on', 'off'}:
                messages.error(request, 'Invalid lock mode.')
                return redirect('core:admin_sif_lock_settings')
            if scope_kind == 'department' and section_key in sem_locks and lock_mode == 'off':
                messages.error(request, 'This page is locked semester-wide; department cannot unlock it.')
                return redirect('core:admin_sif_lock_settings')
            lock_obj, _ = SifPageLock.objects.get_or_create(
                institute_semester=scope_sem,
                department=scope_dept if scope_kind == 'department' else None,
                section_key=section_key,
                defaults={'section_label': sec_map.get(section_key) or section_key},
            )
            lock_obj.section_label = sec_map.get(section_key) or section_key
            lock_obj.is_locked = lock_mode == 'on'
            lock_obj.save(update_fields=['section_label', 'is_locked', 'updated_at'])
            if scope_kind == 'semester' and section_key in admission_views.ADMISSION_SIF_SECTION_KEYS:
                page_no = admission_views.ADMISSION_SIF_SECTION_KEYS.index(section_key) + 1
                field = f'sif_page_{page_no}_locked'
                ay_ids = list(
                    AdmissionSifDraft.objects.filter(
                        institute_semester_id=scope_sem.id,
                        is_approved=True,
                    ).values_list('admission_year_id', flat=True).distinct()
                )
                if ay_ids:
                    AdmissionYear.objects.filter(pk__in=ay_ids).update(**{field: lock_obj.is_locked})
            messages.success(
                request,
                f'SIF page "{sec_map.get(section_key) or section_key}" is now {"locked" if lock_obj.is_locked else "unlocked"}.',
            )
            return redirect('core:admin_sif_lock_settings')

    rows = []
    for sec in sections:
        key = sec.get('key') or ''
        own = own_locks.get(key)
        forced = sem_locks.get(key) if scope_kind == 'department' else None
        effective_locked = bool((forced and forced.is_locked) or (own and own.is_locked))
        rows.append(
            {
                'key': key,
                'label': sec.get('label') or key,
                'locked': effective_locked,
                'forced_by_semester': bool(forced and forced.is_locked),
                'scope_locked': bool(own and own.is_locked),
            }
        )
    return render(
        request,
        'core/admin/sif_lock_settings.html',
        {
            'scope_kind': scope_kind,
            'scope_department': scope_dept,
            'scope_semester': scope_sem,
            'rows': rows,
            'unlock_password_set': bool((scope_sem.sif_page_unlock_password_hash or '').strip()),
            'can_configure_sif_unlock_password': can_set_sif_unlock_password(request),
            'hod_effective_unlock_configured': hod_effective_unlock_configured,
            'department_password_rows': department_password_rows,
        },
    )


@login_required
def admin_sif_students(request):
    """HOD / super admin / semester super admin: list students in scope; filter by dept, batch, mentor; open SIF."""
    if not user_can_admin(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    from core.semester_scope import (
        departments_for_admin_request,
        get_active_institute_semester,
        is_full_institute_super_admin,
        is_semester_super_admin,
    )

    depts = list(departments_for_admin_request(request).order_by('name'))
    if not depts:
        messages.error(request, 'No department in your admin scope.')
        return redirect('core:admin_dashboard')

    dept_ids_scope = [d.id for d in depts]
    multi_dept = len(depts) > 1
    active_sem = get_active_institute_semester(request)
    show_semester_banner = is_full_institute_super_admin(request) or is_semester_super_admin(request)

    getp = request.GET
    if request.method == 'POST':
        op = (request.POST.get('op') or '').strip().lower()
        section_key = (request.POST.get('section_key') or '').strip()
        next_qs = (request.POST.get('next_qs') or '').strip()
        sections = sif_template.filter_sif_sections_for_portal(sif_template.load_sif_sections())
        allowed_keys = {s.get('key') for s in sections if s.get('key')}
        if section_key not in allowed_keys:
            messages.error(request, 'Choose a valid SIF page for bulk action.')
            return redirect(f'{reverse("core:admin_sif_students")}?{next_qs}' if next_qs else reverse('core:admin_sif_students'))

        sel_dept_raw_post = (request.POST.get('dept') or '').strip()
        batch_id_post = (request.POST.get('batch') or '').strip()
        mentor_id_post = (request.POST.get('mentor') or '').strip()
        q_post = (request.POST.get('q') or '').strip()
        selected_dept_post = None
        if sel_dept_raw_post:
            try:
                did = int(sel_dept_raw_post)
                if did in dept_ids_scope:
                    selected_dept_post = next((x for x in depts if x.id == did), None)
            except (ValueError, TypeError):
                selected_dept_post = None
        scope_qs = _admin_sif_import_students_queryset(request)
        if selected_dept_post:
            scope_qs = scope_qs.filter(department_id=selected_dept_post.id)
        if batch_id_post:
            try:
                scope_qs = scope_qs.filter(batch_id=int(batch_id_post))
            except (ValueError, TypeError):
                pass
        if mentor_id_post:
            try:
                scope_qs = scope_qs.filter(mentor_id=int(mentor_id_post))
            except (ValueError, TypeError):
                pass
        if q_post:
            scope_qs = scope_qs.filter(
                Q(name__icontains=q_post) | Q(roll_no__icontains=q_post) | Q(enrollment_no__icontains=q_post)
            )
        students_scope = list(scope_qs.select_related('department', 'mentor')[:2500])
        if not students_scope:
            messages.error(request, 'No students match current filters for bulk action.')
            return redirect(f'{reverse("core:admin_sif_students")}?{next_qs}' if next_qs else reverse('core:admin_sif_students'))
        section_label = next((s.get('label') for s in sections if s.get('key') == section_key), section_key)
        if op == 'clear_page':
            deleted, _ = student_sif_queryset_delete_retry(
                StudentSifRecord.objects.filter(
                    student__in=students_scope, section_key=section_key
                )
            )
            messages.success(
                request,
                f'Cleared page "{section_label}" for {len(students_scope)} student(s). '
                f'{deleted} record row(s) removed.',
            )
        elif op == 'copy_page':
            try:
                src_id = int(request.POST.get('source_student_id') or '0')
            except (TypeError, ValueError):
                src_id = 0
            src = next((s for s in students_scope if s.id == src_id), None)
            if not src:
                messages.error(request, 'Select a valid source student from current filtered list.')
                return redirect(f'{reverse("core:admin_sif_students")}?{next_qs}' if next_qs else reverse('core:admin_sif_students'))
            src_rec = StudentSifRecord.objects.filter(student=src, section_key=section_key).first()
            src_payload = dict(src_rec.payload) if src_rec and isinstance(src_rec.payload, dict) else {}
            if not src_payload:
                messages.error(request, 'Source student has no saved data on that page.')
                return redirect(f'{reverse("core:admin_sif_students")}?{next_qs}' if next_qs else reverse('core:admin_sif_students'))
            touched = 0
            for stu in students_scope:
                student_sif_record_update_or_create_retry(
                    student=stu,
                    section_key=section_key,
                    defaults={
                        'department': stu.department,
                        'section_label': section_label,
                        'payload': dict(src_payload),
                        'updated_by': None,
                    },
                )
                touched += 1
            messages.success(
                request,
                f'Applied page "{section_label}" from {src.name} to {touched} student(s).',
            )
        else:
            messages.error(request, 'Unknown bulk SIF operation.')
        return redirect(f'{reverse("core:admin_sif_students")}?{next_qs}' if next_qs else reverse('core:admin_sif_students'))
    sel_dept_raw = (getp.get('dept') or '').strip()
    batch_id = (getp.get('batch') or '').strip()
    mentor_id = (getp.get('mentor') or '').strip()
    q = (getp.get('q') or '').strip()

    selected_dept = None
    if sel_dept_raw:
        try:
            did = int(sel_dept_raw)
            if did in dept_ids_scope:
                selected_dept = next((x for x in depts if x.id == did), None)
        except (ValueError, TypeError):
            pass

    base_qs = _admin_sif_import_students_queryset(request)
    if selected_dept:
        base_qs = base_qs.filter(department_id=selected_dept.id)
    if batch_id:
        try:
            base_qs = base_qs.filter(batch_id=int(batch_id))
        except (ValueError, TypeError):
            pass
    if mentor_id:
        try:
            base_qs = base_qs.filter(mentor_id=int(mentor_id))
        except (ValueError, TypeError):
            pass
    if q:
        base_qs = base_qs.filter(
            Q(name__icontains=q) | Q(roll_no__icontains=q) | Q(enrollment_no__icontains=q)
        )

    students = list(
        base_qs.select_related('batch', 'department', 'mentor')
        .annotate(roll_no_int=Cast('roll_no', IntegerField()))
        .order_by('department__name', 'batch__name', 'roll_no_int', 'roll_no')[:2500]
    )

    dept_for_batches = [selected_dept.id] if selected_dept else dept_ids_scope
    batch_choices = (
        Batch.objects.filter(department_id__in=dept_for_batches)
        .select_related('department')
        .order_by('department__name', 'name')
    )

    scope_for_mentors = _admin_sif_import_students_queryset(request)
    if selected_dept:
        scope_for_mentors = scope_for_mentors.filter(department_id=selected_dept.id)
    mentor_pks = scope_for_mentors.exclude(mentor_id__isnull=True).values_list(
        'mentor_id', flat=True
    ).distinct()
    mentor_choices = Faculty.objects.filter(pk__in=mentor_pks).order_by('full_name')

    ctx = {
        'students': students,
        'departments': depts,
        'multi_dept': multi_dept,
        'selected_dept_id': str(selected_dept.id) if selected_dept else '',
        'batch_choices': batch_choices,
        'mentor_choices': mentor_choices,
        'filter_batch': batch_id,
        'filter_mentor': mentor_id,
        'filter_q': q,
        'active_institute_semester': active_sem,
        'show_semester_banner': show_semester_banner,
        'sif_section_choices': _sif_portal_section_choices(),
    }
    return render(request, 'core/admin/sif_students.html', ctx)


@login_required
def admin_sif_student_detail(request, student_id):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    student = get_object_or_404(Student.objects.select_related('department', 'mentor'), pk=student_id)
    if not _admin_sif_import_students_queryset(request).filter(pk=student_id).exists():
        messages.error(request, 'Student is outside your admin scope or SIF is off for their department.')
        return redirect('core:admin_sif_students')
    dept = student.department
    if not faculty_sif_enabled_for_department(dept):
        messages.error(request, 'SIF is not available for this department period.')
        return redirect('core:admin_sif_students')
    fetch_faculty = student.mentor
    routes = {
        'detail': 'core:admin_sif_student_detail',
        'list': 'core:admin_sif_students',
        'pdf': 'core:admin_sif_student_pdf',
        'view': 'core:admin_sif_student_view',
    }
    return _sif_student_detail_workspace(
        request, student, dept, save_updated_by=None, fetch_faculty=fetch_faculty, routes=routes
    )


def _sif_student_full_web_view_response(
    request,
    *,
    student,
    dept,
    faculty_for_pdf_ctx,
    detail_route: str,
    pdf_route: str,
):
    """Read-only HTML that mirrors the full SIF PDF (portrait 1–4 + landscape tail)."""
    from django.urls import reverse

    record_map = {
        r.section_key: r
        for r in StudentSifRecord.objects.filter(student=student).only('section_key', 'payload')
    }
    payload_by_key = {
        sk: (dict(rec.payload) if isinstance(rec.payload, dict) else {})
        for sk, rec in record_map.items()
    }
    ctx = build_sif_full_web_view_context(
        student=student,
        dept=dept,
        payload_by_key=payload_by_key,
        faculty=faculty_for_pdf_ctx,
    )
    if ctx is None:
        messages.error(
            request,
            'SIF workbook is missing or has no fillable sections; nothing to display.',
        )
        return redirect(reverse(detail_route, args=[student.id]))
    ctx['sif_detail_back_url'] = reverse(detail_route, args=[student.id])
    pdf_url = reverse(pdf_route, args=[student.id])
    ctx['sif_pdf_url'] = pdf_url
    ctx['sif_pdf_print_url'] = f'{pdf_url}?inline=1'
    # Warm PDF cache in background so Download/Print feels faster after opening view.
    prewarm_sif_full_pdf_async(
        student=student,
        dept=dept,
        payload_by_key=payload_by_key,
        faculty=faculty_for_pdf_ctx,
    )
    return render(request, 'core/faculty/sif_full_web_view.html', ctx)


@login_required
def admin_sif_student_view(request, student_id):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    student = get_object_or_404(Student.objects.select_related('department', 'mentor'), pk=student_id)
    if not _admin_sif_import_students_queryset(request).filter(pk=student_id).exists():
        messages.error(request, 'Student is outside your admin scope or SIF is off for their department.')
        return redirect('core:admin_sif_students')
    dept = student.department
    if not faculty_sif_enabled_for_department(dept):
        messages.error(request, 'SIF is not available for this department period.')
        return redirect('core:admin_sif_students')
    return _sif_student_full_web_view_response(
        request,
        student=student,
        dept=dept,
        faculty_for_pdf_ctx=student.mentor,
        detail_route='core:admin_sif_student_detail',
        pdf_route='core:admin_sif_student_pdf',
    )


@login_required
def admin_sif_student_pdf(request, student_id):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    student = get_object_or_404(Student, pk=student_id)
    if not _admin_sif_import_students_queryset(request).filter(pk=student_id).exists():
        messages.error(request, 'Student is outside your admin scope.')
        return redirect('core:admin_sif_students')
    dept = student.department
    if not faculty_sif_enabled_for_department(dept):
        messages.error(request, 'SIF is not available for this department period.')
        return redirect('core:admin_sif_students')

    record_map = {
        r.section_key: r
        for r in StudentSifRecord.objects.filter(student=student).only('section_key', 'payload')
    }
    payload_by_key = {
        sk: (dict(rec.payload) if isinstance(rec.payload, dict) else {})
        for sk, rec in record_map.items()
    }

    pdf_bytes, warning = build_sif_full_pdf_bytes(
        student=student,
        dept=dept,
        payload_by_key=payload_by_key,
        faculty=student.mentor,
    )
    if warning:
        messages.warning(request, warning)

    if pdf_bytes is None:
        messages.error(
            request,
            'Could not generate the PDF. Please try again or contact support if this persists.',
        )
        return redirect(reverse('core:admin_sif_student_detail', args=[student.id]))

    roll = re.sub(r'[^\w\-.]+', '_', str(student.roll_no or '').strip() or 'roll')
    name_slug = slugify(student.name or '') or 'student'
    filename = f'SIF_{roll}_{name_slug}.pdf'
    inline = (request.GET.get('inline') or '').strip().lower() in ('1', 'true', 'yes', 'inline')
    disp = 'inline' if inline else 'attachment'
    response = HttpResponse(pdf_bytes, content_type='application/pdf')
    response['Content-Disposition'] = f'{disp}; filename="{filename}"'
    return response


@login_required
def faculty_sif_student_detail(request, student_id):
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    faculty, dept, student = _faculty_allowed_sif_student(request, student_id)
    if not faculty:
        return redirect('accounts:logout')
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_mentorship')
    if blocked:
        return blocked
    if not faculty_sif_enabled_for_department(dept):
        messages.error(request, 'SIF is not available for this period.')
        return redirect('core:faculty_dashboard')
    if not student:
        messages.error(request, 'Student not found in your mentorship list.')
        return redirect('core:faculty_sif_students')

    routes = {
        'detail': 'core:faculty_sif_student_detail',
        'list': 'core:faculty_sif_students',
        'pdf': 'core:faculty_sif_student_pdf',
        'view': 'core:faculty_sif_student_view',
    }
    return _sif_student_detail_workspace(
        request,
        student,
        dept,
        save_updated_by=faculty,
        fetch_faculty=faculty,
        routes=routes,
    )


@login_required
def faculty_sif_student_view(request, student_id):
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    faculty, dept, student = _faculty_allowed_sif_student(request, student_id)
    if not faculty:
        return redirect('accounts:logout')
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_mentorship')
    if blocked:
        return blocked
    if not faculty_sif_enabled_for_department(dept):
        messages.error(request, 'SIF is not available for this period.')
        return redirect('core:faculty_dashboard')
    if not student:
        messages.error(request, 'Student not found in your mentorship list.')
        return redirect('core:faculty_sif_students')
    return _sif_student_full_web_view_response(
        request,
        student=student,
        dept=dept,
        faculty_for_pdf_ctx=faculty,
        detail_route='core:faculty_sif_student_detail',
        pdf_route='core:faculty_sif_student_pdf',
    )


@login_required
def faculty_sif_student_pdf(request, student_id):
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    faculty, dept, student = _faculty_allowed_sif_student(request, student_id)
    if not faculty:
        return redirect('accounts:logout')
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_mentorship')
    if blocked:
        return blocked
    if not faculty_sif_enabled_for_department(dept):
        messages.error(request, 'SIF is not available for this period.')
        return redirect('core:faculty_dashboard')
    if not student:
        messages.error(request, 'Student not found in your mentorship list.')
        return redirect('core:faculty_sif_students')

    record_map = {
        r.section_key: r
        for r in StudentSifRecord.objects.filter(student=student).only('section_key', 'payload')
    }
    payload_by_key = {
        sk: (dict(rec.payload) if isinstance(rec.payload, dict) else {})
        for sk, rec in record_map.items()
    }

    pdf_bytes, warning = build_sif_full_pdf_bytes(
        student=student,
        dept=dept,
        payload_by_key=payload_by_key,
        faculty=faculty,
    )
    if warning:
        messages.warning(request, warning)

    if pdf_bytes is None:
        messages.error(
            request,
            'Could not generate the PDF. Please try again or contact support if this persists.',
        )
        return redirect(reverse('core:faculty_sif_student_detail', args=[student.id]))

    roll = re.sub(r'[^\w\-.]+', '_', str(student.roll_no or '').strip() or 'roll')
    name_slug = slugify(student.name or '') or 'student'
    filename = f'SIF_{roll}_{name_slug}.pdf'
    inline = (request.GET.get('inline') or '').strip().lower() in ('1', 'true', 'yes', 'inline')
    disp = 'inline' if inline else 'attachment'
    response = HttpResponse(pdf_bytes, content_type='application/pdf')
    response['Content-Disposition'] = f'{disp}; filename="{filename}"'
    return response


def _risk_student_info_excel_week_idx(dept, phase, week_param, batch_for_weeks):
    """Match risk-student UI: 'all' or missing means last week of phase; else 0-based week index."""
    if not batch_for_weeks:
        return 0
    week_map, _, _ = _student_phase_weeks_and_dates(dept, batch_for_weeks)
    weeks = week_map.get(phase, [])
    if not weeks:
        return 0
    if week_param and week_param != 'all':
        try:
            wi = int(week_param)
            if 0 <= wi < len(weeks):
                return wi
        except ValueError:
            pass
    return len(weeks) - 1


def _risk_student_info_excel_mentee_ids_and_batch(dept, faculty):
    m_ids = list(faculty_ids_equivalent_for_portal(faculty))
    mentorship_students = list(
        Student.objects.filter(mentor_id__in=m_ids, department=dept)
        .select_related('batch')
        .annotate(roll_no_int=Cast('roll_no', IntegerField()))
        .order_by('batch__name', 'roll_no_int', 'roll_no')
    )
    mentee_ids = [s.id for s in mentorship_students]
    batch_for_weeks = (
        mentorship_students[0].batch
        if mentorship_students
        else Batch.objects.filter(department=dept).order_by('name').first()
    )
    return mentee_ids, batch_for_weeks


def _risk_student_info_build_context(
    request,
    dept,
    scope_faculty,
    *,
    is_admin_proxy=False,
    faculty_picker_options=None,
):
    """Shared context for risk student contact logs. Logs are loaded by student/key only (not by who saved)."""
    from core.risk_students_excel import _cumulative_attendance_risk_rows, mentee_phase_fail_rows

    phases = ['T1', 'T2', 'T3', 'T4']
    mode = request.GET.get('mode', 'attendance')
    if mode not in ('attendance', 'marks', 'introduction'):
        mode = 'attendance'
    phase = request.GET.get('phase', 'T1')
    if phase not in phases:
        phase = 'T1'
    week_param = request.GET.get('week', 'all')

    mentorship_students = []
    batch_for_weeks = Batch.objects.filter(department=dept).order_by('name').first()
    if scope_faculty:
        m_ids = list(faculty_ids_equivalent_for_portal(scope_faculty))
        mentorship_students = list(
            Student.objects.filter(mentor_id__in=m_ids, department=dept)
            .select_related('batch', 'mentor')
            .annotate(roll_no_int=Cast('roll_no', IntegerField()))
            .order_by('batch__name', 'roll_no_int', 'roll_no')
        )
        if mentorship_students:
            batch_for_weeks = mentorship_students[0].batch

    week_map, _, phase_dates = _student_phase_weeks_and_dates(dept, batch_for_weeks)
    phase_order_idx = phases.index(phase)
    phase_dates_set = set()
    for i in range(phase_order_idx + 1):
        phase_dates_set.update(phase_dates.get(phases[i], []))
    weeks = week_map.get(phase, [])
    week_idx = None
    if week_param and week_param != 'all':
        try:
            week_idx = int(week_param)
            if week_idx < 0 or week_idx >= len(weeks):
                week_idx = None
        except ValueError:
            week_idx = None
    if week_idx is not None and weeks:
        cum_dates = set()
        for i in range(phase_order_idx):
            cum_dates.update(phase_dates.get(phases[i], []))
        for i in range(week_idx + 1):
            cum_dates.update(weeks[i])
        phase_dates_set = cum_dates

    if week_idx is not None:
        log_week_idx = week_idx
    elif weeks:
        log_week_idx = len(weeks) - 1
    else:
        log_week_idx = None

    phase_week_offsets = _get_phase_week_offsets(week_map)
    week_options = [(i, phase_week_offsets.get(phase, 0) + i + 1) for i in range(len(weeks))]
    selected_week_global_num = (
        (phase_week_offsets.get(phase, 0) + week_idx + 1) if week_idx is not None and weeks else None
    )
    log_week_global_num = (
        (phase_week_offsets.get(phase, 0) + log_week_idx + 1) if log_week_idx is not None and weeks else None
    )

    has_mentees = bool(mentorship_students)
    risk_data = []
    if mentorship_students and mode == 'introduction':
        intro_phase = RiskStudentMentorLog.PHASE_INTRODUCTION_CALL
        log_qs = RiskStudentMentorLog.objects.filter(
            department=dept,
            kind=RiskStudentMentorLog.KIND_INTRODUCTION_CALL,
            phase=intro_phase,
            student_id__in=[s.id for s in mentorship_students],
        )
        log_map = {lg.student_id: lg for lg in log_qs}
        for s in mentorship_students:
            m = s.mentor
            risk_data.append(
                {
                    'student_id': s.id,
                    'roll': s.roll_no,
                    'div': s.batch.name if s.batch else '',
                    'name': s.name,
                    'mentor': (m.short_name if m else '') or (m.full_name if m else ''),
                    'log': log_map.get(s.id),
                }
            )
    elif mentorship_students:
        if mode == 'marks':
            risk_data = mentee_phase_fail_rows(dept, [s.id for s in mentorship_students], phase)
            if risk_data:
                log_qs = RiskStudentMentorLog.objects.filter(
                    department=dept,
                    kind=RiskStudentMentorLog.KIND_MARKS_SUBJECT,
                    phase=phase,
                    student_id__in=[r['student_id'] for r in risk_data],
                )
                log_map = {(lg.student_id, lg.subject_name or ''): lg for lg in log_qs}
                for r in risk_data:
                    r['log'] = log_map.get((r['student_id'], r.get('subject') or ''))
        else:
            risk_data = _cumulative_attendance_risk_rows(dept, mentorship_students, phase_dates_set)
            if risk_data and log_week_idx is not None:
                log_qs = RiskStudentMentorLog.objects.filter(
                    department=dept,
                    kind=RiskStudentMentorLog.KIND_ATTENDANCE_WEEK,
                    phase=phase,
                    week_index=log_week_idx,
                    student_id__in=[r['student_id'] for r in risk_data],
                )
                log_map = {lg.student_id: lg for lg in log_qs}
            else:
                log_map = {}
            for r in risk_data:
                r['log'] = log_map.get(r['student_id']) if log_map else None

    sid_key = scope_faculty.pk if scope_faculty else ''
    risk_session_key = f'{dept.id}|{phase}|{week_param}|{mode}|{sid_key}'

    return {
        'department': dept,
        'faculty': scope_faculty,
        'scope_faculty': scope_faculty,
        'is_admin_proxy': is_admin_proxy,
        'needs_faculty_pick': bool(is_admin_proxy and not scope_faculty),
        'faculty_picker_options': faculty_picker_options or [],
        'mode': mode,
        'phase': phase,
        'phases': phases,
        'week_options': week_options,
        'selected_week': week_param,
        'selected_week_global_num': selected_week_global_num,
        'log_week_idx': log_week_idx,
        'log_week_global_num': log_week_global_num,
        'risk_rows': risk_data,
        'contact_choices': RiskStudentMentorLog.CONTACT_CHOICES,
        'has_mentees': has_mentees,
        'risk_session_key': risk_session_key,
        'att_risk_min_pct': float(attendance_risk_min_percent(dept)),
    }


def _risk_student_info_save_commit(request, dept, m_ids_allow) -> tuple[bool, str, bool]:
    """Validate POST and save one log. Returns (ok, redirect_qs, sif_synced=False)."""
    from core.risk_students_excel import mentee_phase_fail_rows

    kind = request.POST.get('kind', '')
    phase = request.POST.get('phase', 'T1')
    week_raw = request.POST.get('week_index', '')
    subject_name = (request.POST.get('subject_name') or '').strip()
    try:
        sid = int(request.POST.get('student_id', '0'))
    except ValueError:
        sid = 0
    q_fallback = request.POST.get('next_qs') or ''
    student = Student.objects.filter(pk=sid, department=dept).select_related('mentor', 'batch').first()
    if not student or not student.mentor_id or student.mentor_id not in m_ids_allow:
        return False, q_fallback, False

    cp_raw = (request.POST.get('contact_person') or '').strip()
    if cp_raw in (RiskStudentMentorLog.CONTACT_FATHER, RiskStudentMentorLog.CONTACT_MOTHER, RiskStudentMentorLog.CONTACT_OTHER):
        contact_person = cp_raw
    else:
        contact_person = RiskStudentMentorLog.CONTACT_FATHER

    call_date = None
    cd_raw = (request.POST.get('call_date') or '').strip()
    if cd_raw:
        try:
            call_date = datetime.strptime(cd_raw, '%Y-%m-%d').date()
        except ValueError:
            pass

    call_time = None
    ct_raw = (request.POST.get('call_time') or '').strip()
    if ct_raw:
        try:
            call_time = datetime.strptime(ct_raw, '%H:%M').time()
        except ValueError:
            try:
                call_time = datetime.strptime(ct_raw, '%H:%M:%S').time()
            except ValueError:
                pass

    remarks = (request.POST.get('remarks') or '').strip()
    mentor_f = student.mentor
    if not mentor_f:
        return False, q_fallback, False

    duration_minutes = None
    dm_raw = (request.POST.get('duration_minutes') or '').strip()
    if dm_raw:
        try:
            duration_minutes = max(0, min(int(float(dm_raw)), 32767))
        except ValueError:
            duration_minutes = None

    if kind == RiskStudentMentorLog.KIND_INTRODUCTION_CALL:
        intro_ph = RiskStudentMentorLog.PHASE_INTRODUCTION_CALL
        RiskStudentMentorLog.objects.update_or_create(
            student=student,
            kind=RiskStudentMentorLog.KIND_INTRODUCTION_CALL,
            phase=intro_ph,
            defaults={
                'department': dept,
                'faculty': mentor_f,
                'week_index': None,
                'subject_name': '',
                'contact_person': contact_person,
                'call_date': call_date,
                'call_time': call_time,
                'duration_minutes': duration_minutes,
                'remarks': remarks,
            },
        )
        return True, q_fallback, False

    phases = {'T1', 'T2', 'T3', 'T4'}
    if phase not in phases:
        phase = 'T1'

    if kind == RiskStudentMentorLog.KIND_MARKS_SUBJECT:
        fails = mentee_phase_fail_rows(dept, [student.id], phase)
        subj_ok = {r['subject'] for r in fails}
        if subject_name not in subj_ok:
            return False, q_fallback, False
        RiskStudentMentorLog.objects.update_or_create(
            student=student,
            kind=RiskStudentMentorLog.KIND_MARKS_SUBJECT,
            phase=phase,
            subject_name=subject_name,
            defaults={
                'department': dept,
                'faculty': mentor_f,
                'week_index': None,
                'duration_minutes': None,
                'contact_person': contact_person,
                'call_date': call_date,
                'call_time': call_time,
                'remarks': remarks,
            },
        )
    elif kind == RiskStudentMentorLog.KIND_ATTENDANCE_WEEK:
        try:
            widx = int(week_raw)
        except ValueError:
            widx = -1
        week_map, _, _ = _student_phase_weeks_and_dates(dept, student.batch)
        weeks = week_map.get(phase, [])
        if widx < 0 or widx >= len(weeks):
            return False, q_fallback, False
        RiskStudentMentorLog.objects.update_or_create(
            student=student,
            kind=RiskStudentMentorLog.KIND_ATTENDANCE_WEEK,
            phase=phase,
            week_index=widx,
            defaults={
                'department': dept,
                'faculty': mentor_f,
                'subject_name': '',
                'duration_minutes': None,
                'contact_person': contact_person,
                'call_date': call_date,
                'call_time': call_time,
                'remarks': remarks,
            },
        )
    else:
        return False, q_fallback, False

    # Row-wise save only stores Risk log data; SIF writes are explicit via
    # "Save to SIF" bulk action for the currently selected phase/week.
    return True, q_fallback, False


@login_required
def faculty_risk_student_info(request):
    """Faculty: parent-call logs for at-risk mentees (attendance/marks) and introduction calls for all mentees."""
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_risk_student_info')
    if blocked:
        return blocked

    ctx = _risk_student_info_build_context(request, dept, faculty, is_admin_proxy=False, faculty_picker_options=None)
    return render(request, 'core/faculty/risk_student_info.html', ctx)


@login_required
def faculty_risk_student_info_excel(request):
    """Faculty: one sheet per export — merged student names, rows for each at-risk week and failed subject through selected phase/week."""
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context.')
        return redirect('core:faculty_dashboard')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_risk_student_info_excel')
    if blocked:
        return blocked

    phases = ['T1', 'T2', 'T3', 'T4']
    phase = (request.GET.get('phase') or 'T1').upper()
    if phase not in phases:
        phase = 'T1'
    week_param = request.GET.get('week', 'all')

    mentee_ids, batch_for_weeks = _risk_student_info_excel_mentee_ids_and_batch(dept, faculty)
    week_idx = _risk_student_info_excel_week_idx(dept, phase, week_param, batch_for_weeks)

    from core.risk_students_excel import build_faculty_risk_studentwise_workbook, workbook_to_bytes

    mentor_lbl = (faculty.short_name or faculty.full_name or str(faculty.pk)).strip()
    wb = build_faculty_risk_studentwise_workbook(
        dept, phase, week_idx, mentee_ids, mentor_label=f'Mentor: {mentor_lbl}'
    )
    data = workbook_to_bytes(wb)
    safe_dept = re.sub(r'[^\w\-]+', '_', dept.name)[:40]
    fname = f'Risk_Students_Studentwise_{safe_dept}_{phase}_W{week_idx + 1}.xlsx'
    resp = HttpResponse(data, content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename="{fname}"'
    return resp


@login_required
def admin_risk_student_info(request):
    """Department admin / HOD: same as faculty risk log UI; pick a faculty to edit their mentees' logs."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'No department selected.')
        return redirect('core:admin_dashboard')
    blocked = _admin_risk_student_features_guard_redirect(request)
    if blocked:
        return blocked

    faculty_options = list(
        Faculty.objects.filter(department=dept).order_by('short_name', 'full_name', 'pk')
    )
    pick_id = request.GET.get('faculty')
    scope = None
    if pick_id:
        scope = Faculty.objects.filter(pk=pick_id, department=dept).first()

    ctx = _risk_student_info_build_context(
        request,
        dept,
        scope,
        is_admin_proxy=True,
        faculty_picker_options=faculty_options,
    )
    return render(request, 'core/faculty/risk_student_info.html', ctx)


@login_required
def admin_risk_student_info_excel(request):
    """Admin proxy: same student-wise workbook as faculty export; requires ?faculty= id."""
    if not user_can_admin(request):
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'No department selected.')
        return redirect('core:admin_dashboard')
    blocked = _admin_risk_student_features_guard_redirect(request)
    if blocked:
        return blocked

    pick_id = request.GET.get('faculty')
    scope = Faculty.objects.filter(pk=pick_id, department=dept).first() if pick_id else None
    if not scope:
        messages.error(request, 'Select a faculty on Risk student info, then download Excel.')
        return redirect('core:admin_risk_student_info')

    phases = ['T1', 'T2', 'T3', 'T4']
    phase = (request.GET.get('phase') or 'T1').upper()
    if phase not in phases:
        phase = 'T1'
    week_param = request.GET.get('week', 'all')

    mentee_ids, batch_for_weeks = _risk_student_info_excel_mentee_ids_and_batch(dept, scope)
    week_idx = _risk_student_info_excel_week_idx(dept, phase, week_param, batch_for_weeks)

    from core.risk_students_excel import build_faculty_risk_studentwise_workbook, workbook_to_bytes

    mentor_lbl = (scope.short_name or scope.full_name or str(scope.pk)).strip()
    wb = build_faculty_risk_studentwise_workbook(
        dept, phase, week_idx, mentee_ids, mentor_label=f'Mentor: {mentor_lbl}'
    )
    data = workbook_to_bytes(wb)
    safe_dept = re.sub(r'[^\w\-]+', '_', dept.name)[:40]
    fname = f'Risk_Students_Studentwise_{safe_dept}_{phase}_W{week_idx + 1}_{mentor_lbl[:20]}.xlsx'
    resp = HttpResponse(data, content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = f'attachment; filename="{fname}"'
    return resp


def _risk_student_info_save_to_sif_commit(request, dept, scope_faculty, m_ids_allow) -> tuple[bool, str, int]:
    """
    Push selected Risk logs to SIF for current filter selection.
    Returns (ok, redirect_qs, synced_students_count).
    """
    mode = (request.POST.get('mode') or '').strip().lower()
    phase = (request.POST.get('phase') or 'T1').strip().upper()
    q_fallback = request.POST.get('next_qs') or ''
    if mode not in {'attendance', 'marks'}:
        return False, q_fallback, 0
    if phase not in {'T1', 'T2', 'T3', 'T4'}:
        phase = 'T1'

    if mode == 'attendance':
        kind = RiskStudentMentorLog.KIND_ATTENDANCE_WEEK
        try:
            widx = int(request.POST.get('log_week_idx', ''))
        except (TypeError, ValueError):
            return False, q_fallback, 0
        logs_qs = RiskStudentMentorLog.objects.filter(
            department=dept,
            kind=kind,
            phase=phase,
            week_index=widx,
            student__mentor_id__in=m_ids_allow,
        )
    else:
        kind = RiskStudentMentorLog.KIND_MARKS_SUBJECT
        widx = None
        logs_qs = RiskStudentMentorLog.objects.filter(
            department=dept,
            kind=kind,
            phase=phase,
            student__mentor_id__in=m_ids_allow,
        )

    student_ids = list(logs_qs.values_list('student_id', flat=True).distinct())
    if not student_ids:
        return True, q_fallback, 0

    from core.sif_risk_sync import sync_sif_from_risk_save

    students = {
        s.id: s
        for s in Student.objects.filter(
            id__in=student_ids,
            department=dept,
            mentor_id__in=m_ids_allow,
        ).select_related('mentor', 'batch')
    }
    synced_n = 0
    for sid in student_ids:
        stu = students.get(sid)
        if not stu:
            continue
        if sync_sif_from_risk_save(
            stu,
            dept,
            scope_faculty,
            kind=kind,
            phase=phase,
            week_index=widx,
        ):
            synced_n += 1
    return True, q_fallback, synced_n


@login_required
@require_POST
def faculty_risk_student_info_save(request):
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context.')
        return redirect(reverse('core:faculty_risk_student_info'))
    blocked = _faculty_portal_guard_redirect(request, 'faculty_risk_student_info_save')
    if blocked:
        return blocked

    m_ids = set(faculty_ids_equivalent_for_portal(faculty))
    ok, q, sif_synced = _risk_student_info_save_commit(request, dept, m_ids)
    if not ok:
        err = 'Invalid student, mentee, or subject/week for this save.'
        k = request.POST.get('kind', '')
        if k == RiskStudentMentorLog.KIND_MARKS_SUBJECT:
            err = 'Invalid student or not an at-risk marks row for this student in the selected phase.'
        elif k == RiskStudentMentorLog.KIND_INTRODUCTION_CALL:
            err = 'Invalid student or this mentee is not assigned to you.'
        messages.error(request, err)
        url = f'{reverse("core:faculty_risk_student_info")}?{q}' if q else reverse('core:faculty_risk_student_info')
        return redirect(url)

    messages.success(request, 'Saved contact log.')
    if sif_synced:
        messages.info(
            request,
            'The same contact details were also written to this student’s SIF phone-call pages (less attendance / poor marks), in order across the relevant sheets.',
        )
    q = request.POST.get('next_qs') or ''
    if q:
        return redirect(f'{reverse("core:faculty_risk_student_info")}?{q}')
    return redirect(reverse('core:faculty_risk_student_info'))


@login_required
@require_POST
def admin_risk_student_info_save(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'No department selected.')
        return redirect(reverse('core:admin_risk_student_info'))
    blocked = _admin_risk_student_features_guard_redirect(request)
    if blocked:
        return blocked

    try:
        ctx_fid = int(request.POST.get('context_faculty_id', '0'))
    except ValueError:
        ctx_fid = 0
    ctx_faculty = Faculty.objects.filter(pk=ctx_fid, department=dept).first()
    if not ctx_faculty:
        messages.error(request, 'Invalid faculty context.')
        return redirect(reverse('core:admin_risk_student_info'))

    m_ids = set(faculty_ids_equivalent_for_portal(ctx_faculty))
    ok, q, sif_synced = _risk_student_info_save_commit(request, dept, m_ids)
    if not ok:
        messages.error(
            request,
            'Could not save. Check student belongs to the selected faculty mentees and week/subject are valid.',
        )
        url = f'{reverse("core:admin_risk_student_info")}?{q}' if q else reverse('core:admin_risk_student_info')
        return redirect(url)

    messages.success(request, 'Saved contact log.')
    if sif_synced:
        messages.info(
            request,
            'The same contact details were also written to this student’s SIF phone-call pages (less attendance / poor marks), in order across the relevant sheets.',
        )
    q = request.POST.get('next_qs') or ''
    if q:
        return redirect(f'{reverse("core:admin_risk_student_info")}?{q}')
    return redirect(reverse('core:admin_risk_student_info'))


@login_required
@require_POST
def faculty_risk_student_info_save_to_sif(request):
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context.')
        return redirect(reverse('core:faculty_risk_student_info'))
    blocked = _faculty_portal_guard_redirect(request, 'faculty_risk_student_info_save')
    if blocked:
        return blocked

    m_ids = set(faculty_ids_equivalent_for_portal(faculty))
    ok, q, synced_n = _risk_student_info_save_to_sif_commit(request, dept, faculty, m_ids)
    if not ok:
        messages.error(request, 'Invalid phase/week selection for Save to SIF.')
    elif synced_n == 0:
        messages.info(request, 'No saved rows found for this selected phase/week to push into SIF.')
    else:
        messages.success(request, f'Save to SIF completed for {synced_n} student(s).')
    if q:
        return redirect(f'{reverse("core:faculty_risk_student_info")}?{q}')
    return redirect(reverse('core:faculty_risk_student_info'))


@login_required
@require_POST
def admin_risk_student_info_save_to_sif(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'No department selected.')
        return redirect(reverse('core:admin_risk_student_info'))
    blocked = _admin_risk_student_features_guard_redirect(request)
    if blocked:
        return blocked
    try:
        ctx_fid = int(request.POST.get('context_faculty_id', '0'))
    except ValueError:
        ctx_fid = 0
    ctx_faculty = Faculty.objects.filter(pk=ctx_fid, department=dept).first()
    if not ctx_faculty:
        messages.error(request, 'Invalid faculty context.')
        return redirect(reverse('core:admin_risk_student_info'))

    m_ids = set(faculty_ids_equivalent_for_portal(ctx_faculty))
    ok, q, synced_n = _risk_student_info_save_to_sif_commit(request, dept, ctx_faculty, m_ids)
    if not ok:
        messages.error(request, 'Invalid phase/week selection for Save to SIF.')
    elif synced_n == 0:
        messages.info(request, 'No saved rows found for this selected phase/week to push into SIF.')
    else:
        messages.success(request, f'Save to SIF completed for {synced_n} student(s).')
    if q:
        return redirect(f'{reverse("core:admin_risk_student_info")}?{q}')
    return redirect(reverse('core:admin_risk_student_info'))


# ---------- Student: Attendance Summary ----------

def _student_lecture_records(student, batch, dept, start_date, end_date):
    """Return list of dicts: date, time_slot, subject_name, attended (bool) for all lectures in date range."""
    from datetime import date as date_type
    atts = FacultyAttendance.objects.filter(
        batch=batch, date__gte=start_date, date__lte=end_date
    ).order_by('date', 'lecture_slot')
    str_roll = str(student.roll_no)
    records = []
    for att in atts:
        absents = set(x.strip() for x in (att.absent_roll_numbers or '').split(',') if x.strip())
        attended = str_roll not in absents
        fac, subj = get_faculty_subject_for_slot(att.date, batch, att.lecture_slot)
        subject_name = subj.name if subj else 'N/A'
        records.append({
            'date': att.date,
            'time_slot': att.lecture_slot,
            'subject_name': subject_name,
            'attended': attended,
        })
    return records


def _student_phase_weeks_and_dates(dept, batch):
    """Return (week_map with date objects, available_dates list, phase_dates dict phase -> list of dates). Excludes holidays.
    Uses get_all_schedule_days so phase dates include all weekdays that have lectures in ANY timetable version."""
    tp = TermPhase.objects.filter(department=dept).first()
    phases = ['T1', 'T2', 'T3', 'T4']
    from core.schedule_utils import get_all_schedule_days
    days_set = get_all_schedule_days(dept)
    if not days_set and batch:
        days_set = _effective_day_set_for_batch(batch, datetime.now().date())
    if not days_set:
        days_set = _effective_day_set_for_dept(dept, datetime.now().date())
    if not days_set:
        days_set = {'monday', 'tuesday', 'wednesday', 'thursday', 'friday'}
    days_set = {d.lower() for d in days_set if d}
    week_map = {}
    phase_dates = {}
    all_dates = []
    for p in phases:
        start = getattr(tp, f'{p.lower()}_start', None) if tp else None
        end = getattr(tp, f'{p.lower()}_end', None) if tp else None
        if not start or not end:
            week_map[p] = []
            phase_dates[p] = []
            continue
        holidays = get_phase_holidays(dept, p)
        dates = []
        cur = start
        while cur <= end:
            if cur not in holidays and cur.strftime('%A').lower() in days_set:
                dates.append(cur)
            cur += timedelta(days=1)
        dates = sorted(dates)
        phase_dates[p] = dates
        weeks = []
        week = []
        last_w = None
        for d in dates:
            w = d.isocalendar()[1]
            if last_w is not None and w != last_w and week:
                weeks.append(week)
                week = []
            week.append(d)
            last_w = w
        if week:
            weeks.append(week)
        week_map[p] = weeks
        all_dates.extend(dates)
    available_dates = sorted(set(all_dates))
    return week_map, available_dates, phase_dates


@login_required
def student_attendance_summary(request):
    """Redirect to student dashboard (My Attendance section removed)."""
    if not user_can_student(request):
        return redirect('accounts:role_redirect')
    return redirect('core:student_dashboard')


@login_required
def student_attendance_analytics(request):
    """Full analytics: held = scheduled (timetable, excluding holidays), attended = where taken and present.
    Totals respect filters and only count lectures up to today (real date-wise)."""
    if not user_can_student(request):
        return redirect('accounts:role_redirect')
    student = get_student_user(request)
    if not student:
        return redirect('accounts:logout')
    dept = student.department
    batch = student.batch
    tp = TermPhase.objects.filter(department=dept).first()
    today = datetime.now().date()
    week_map, available_dates, phase_dates = _student_phase_weeks_and_dates(dept, batch)
    phase_week_offsets = _get_phase_week_offsets(week_map)
    str_roll = str(student.roll_no)
    # Build batch_scheduled and batch_att_map for all phase dates
    phase_dates_all = set()
    for dates in phase_dates.values():
        phase_dates_all.update(dates)
    cancelled_set = get_cancelled_lectures_set(dept)
    batch_scheduled = set()
    _add_batch_schedule_pairs_for_attendance(dept, batch, phase_dates_all, batch_scheduled, cancelled_set)
    batch_scheduled_upto_today = batch_scheduled  # Use all scheduled (include future for demo/test data)
    batch_att_map = {}
    for att in FacultyAttendance.objects.filter(batch=batch, date__in=phase_dates_all):
        batch_att_map[(att.date, att.lecture_slot)] = set(x.strip() for x in (att.absent_roll_numbers or '').split(',') if x.strip())

    period_type = request.GET.get('period_type', 'date')
    date_str = request.GET.get('date')
    phase = request.GET.get('phase', 'T1')
    week_str = request.GET.get('week')
    selected_date = None
    selected_week_idx = None
    if period_type == 'date' and date_str:
        try:
            selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
        except Exception:
            pass
    if period_type in ('week', 'phase') and week_str is not None:
        try:
            selected_week_idx = int(week_str)
        except Exception:
            pass

    # --- Date-wise: selected day P/A and day percentage (only count if date <= today)
    day_slots = []
    day_held = day_attended = 0
    if period_type == 'date' and selected_date:
        weekday = selected_date.strftime('%A')
        slots = [s for s in _effective_slots_for_date(dept, selected_date, extra_filters={'batch': batch}) if s.day == weekday]
        slots = sorted(slots, key=lambda s: s.time_slot or '')
        for s in slots:
            key = (selected_date, s.time_slot)
            attended = None
            if key in batch_att_map:
                attended = str_roll not in batch_att_map[key]
            if key in batch_scheduled:
                day_held += 1
                if attended is not None and attended:
                    day_attended += 1
            day_slots.append({
                'time_slot': s.time_slot,
                'subject': s.subject.name if s.subject else 'N/A',
                'faculty': s.faculty.short_name if s.faculty else 'N/A',
                'attended': attended,
                'status': 'Present' if attended else 'Absent' if attended is False else '—',
            })
        day_pct = round(day_attended / day_held * 100, 2) if day_held else None
    else:
        day_pct = None

    # --- Week-wise: held = scheduled in week (up to today), attended = where taken and present
    weeks_summary = []
    cumulative_held = cumulative_attended = 0
    selected_week_summary = None
    phase_start_date = None
    phase_end_date = None
    if period_type in ('week', 'phase') and tp and week_map.get(phase):
        phase_start_date = getattr(tp, f'{phase.lower()}_start', None)
        phase_end_date = getattr(tp, f'{phase.lower()}_end', None)
        weeks_list = week_map[phase]
        week_dates_sets = [set(w) for w in weeks_list]
        for i, week_dates in enumerate(weeks_list):
            week_set = week_dates_sets[i]
            week_held = sum(1 for (d, slot) in batch_scheduled_upto_today if d in week_set)
            week_attended = sum(1 for (d, slot) in batch_scheduled_upto_today if d in week_set and (d, slot) in batch_att_map and str_roll not in batch_att_map[(d, slot)])
            week_pct = round(week_attended / week_held * 100, 2) if week_held else 0
            cumulative_held += week_held
            cumulative_attended += week_attended
            cum_pct = round(cumulative_attended / cumulative_held * 100, 2) if cumulative_held else 0
            weeks_summary.append({
                'week_num': phase_week_offsets.get(phase, 0) + i + 1,
                'dates': week_dates,
                'held': week_held,
                'attended': week_attended,
                'pct': week_pct,
                'cum_held': cumulative_held,
                'cum_attended': cumulative_attended,
                'cum_pct': cum_pct,
            })
            if selected_week_idx is not None and i == selected_week_idx:
                selected_week_summary = weeks_summary[-1]
        if period_type == 'phase':
            selected_week_summary = weeks_summary[-1] if weeks_summary else None
            selected_week_idx = len(weeks_summary) - 1 if weeks_summary else None

    # --- Subject-wise: use batch_scheduled + batch_att_map, group by subject
    subject_stats = defaultdict(lambda: {'held': 0, 'attended': 0})
    period_dates_set = set()
    if period_type == 'date' and selected_date:
        period_dates_set = {selected_date}
    elif period_type == 'week' and selected_week_idx is not None and week_map.get(phase):
        weeks_list = week_map[phase]
        for i in range(min(selected_week_idx + 1, len(weeks_list))):
            period_dates_set.update(weeks_list[i])
    elif period_type == 'phase' and phase_dates.get(phase):
        period_dates_set = set(phase_dates[phase])
    else:
        period_dates_set = set(phase_dates.get(phase, []) or phase_dates_all)
    for (d, slot) in batch_scheduled_upto_today:
        if d not in period_dates_set:
            continue
        fac, subj = get_faculty_subject_for_slot(d, batch, slot)
        subj_name = subj.name if subj else 'N/A'
        subject_stats[subj_name]['held'] += 1
        if (d, slot) in batch_att_map and str_roll not in batch_att_map[(d, slot)]:
            subject_stats[subj_name]['attended'] += 1
    subject_wise = []
    for name in sorted(subject_stats.keys()):
        s = subject_stats[name]
        pct = round(s['attended'] / s['held'] * 100, 2) if s['held'] else 0
        subject_wise.append({'name': name, 'held': s['held'], 'attended': s['attended'], 'pct': pct})

    # Summary cards: respect filters
    if period_type == 'date' and selected_date:
        total_held = day_held
        total_attended = day_attended
        overall_pct = day_pct if day_pct is not None else 0
    elif period_type in ('week', 'phase') and selected_week_summary is not None:
        total_held = selected_week_summary['cum_held']
        total_attended = selected_week_summary['cum_attended']
        overall_pct = selected_week_summary['cum_pct']
    else:
        # No selection: show selected phase (or all phases)
        phase_dates_set = set(phase_dates.get(phase, []) or phase_dates_all)
        scheduled_in_period = {(d, slot) for (d, slot) in batch_scheduled_upto_today if d in phase_dates_set}
        total_held = len(scheduled_in_period)
        total_attended = sum(1 for (d, slot) in scheduled_in_period if (d, slot) in batch_att_map and str_roll not in batch_att_map[(d, slot)])
        overall_pct = round(total_attended / total_held * 100, 2) if total_held else 0

    phase_weeks = week_map.get(phase, [])
    week_options = [(i, phase_week_offsets.get(phase, 0) + i + 1) for i in range(len(phase_weeks))]

    ctx = {
        'student': student,
        'period_type': period_type,
        'selected_date': selected_date,
        'phase': phase,
        'phases': ['T1', 'T2', 'T3', 'T4'],
        'selected_week_idx': selected_week_idx,
        'week_map': week_map,
        'phase_weeks': phase_weeks,
        'week_options': week_options,
        'available_dates': available_dates,
        'day_slots': day_slots,
        'day_held': day_held,
        'day_attended': day_attended,
        'day_pct': day_pct,
        'weeks_summary': weeks_summary,
        'selected_week_summary': selected_week_summary,
        'phase_start_date': phase_start_date,
        'phase_end_date': phase_end_date,
        'subject_wise': subject_wise,
        'total_held': total_held,
        'total_attended': total_attended,
        'overall_pct': overall_pct,
    }
    return render(request, 'core/student/attendance_analytics.html', ctx)


# ---------- Exam Admin (marks analytics only, all departments) ----------


def _exam_admin_require(request):
    if not user_can_exam_admin(request):
        return None
    depts = exam_admin_analytics.selected_departments(request)
    return depts


def _exam_admin_manage_department(request):
    """Department for exam-admin marks / phases UI; stored in session when chosen."""
    from core.semester_scope import departments_for_institute_semester, get_active_institute_semester

    if not user_can_exam_admin(request):
        return None
    allowed = departments_for_institute_semester(get_active_institute_semester(request))
    raw = request.GET.get('dept_id') or request.POST.get('dept_id')
    if raw:
        try:
            d = allowed.filter(pk=int(raw)).first()
            if d:
                request.session['exam_admin_manage_dept_id'] = d.id
                return d
        except (TypeError, ValueError):
            pass
    sid = request.session.get('exam_admin_manage_dept_id')
    if sid:
        return allowed.filter(pk=sid).first()
    return None


@login_required
def exam_admin_exam_phases_list(request):
    """Exam admin: list/add/delete exam phases for one selected department (dept-wise)."""
    if not user_can_exam_admin(request):
        return redirect('accounts:role_redirect')
    from core.semester_scope import departments_for_institute_semester, get_active_institute_semester

    all_departments = list(
        departments_for_institute_semester(get_active_institute_semester(request)).order_by('name')
    )
    dept = _exam_admin_manage_department(request)

    if request.method == 'POST' and request.POST.get('action') == 'add_phase':
        if not dept:
            messages.error(request, 'Select a department first.')
            return redirect('core:exam_admin_exam_phases_list')
        name = (request.POST.get('name', '') or '').strip().upper()
        if name:
            obj, created = ExamPhase.objects.get_or_create(department=dept, name=name)
            if created:
                messages.success(request, f'Exam phase "{name}" created.')
            else:
                messages.info(request, f'Exam phase "{name}" already exists.')
        else:
            messages.error(request, 'Enter a phase name.')
        return redirect('core:exam_admin_exam_phases_list')

    if request.method == 'POST' and request.POST.get('action') == 'delete_phase':
        if not dept:
            messages.error(request, 'Select a department first.')
            return redirect('core:exam_admin_exam_phases_list')
        pk = request.POST.get('phase_id')
        obj = ExamPhase.objects.filter(pk=pk, department=dept).first()
        if obj:
            obj.delete()
            messages.success(request, f'Exam phase "{obj.name}" deleted.')
        return redirect('core:exam_admin_exam_phases_list')

    phases = sort_exam_phases(ExamPhase.objects.filter(department=dept)) if dept else []
    ctx = {
        'department': dept,
        'all_departments': all_departments,
        'phases': phases,
        'is_exam_admin': True,
    }
    return render(request, 'core/exam_admin/exam_phases_list.html', ctx)


@login_required
def exam_admin_exam_phase_detail(request, phase_id):
    """Exam admin: subjects & marksheet upload for a phase (scoped to selected department)."""
    if not user_can_exam_admin(request):
        return redirect('accounts:role_redirect')
    dept = _exam_admin_manage_department(request)
    if not dept:
        messages.error(request, 'Select a department from Exam phases & uploads.')
        return redirect('core:exam_admin_exam_phases_list')
    phase = ExamPhase.objects.filter(pk=phase_id, department=dept).first()
    if not phase:
        messages.error(request, 'Exam phase not found.')
        return redirect('core:exam_admin_exam_phases_list')

    dept_subjects = list(Subject.objects.filter(department=dept).order_by('name'))
    phase_subject_ids = set(ExamPhaseSubject.objects.filter(exam_phase=phase).values_list('subject_id', flat=True))
    phase_subjects = [s for s in dept_subjects if s.id in phase_subject_ids]
    available_to_add = [s for s in dept_subjects if s.id not in phase_subject_ids]

    if request.method == 'POST' and request.POST.get('action') == 'add_subject':
        sub_id = request.POST.get('subject_id')
        sub = Subject.objects.filter(pk=sub_id, department=dept).first()
        if sub:
            ExamPhaseSubject.objects.get_or_create(exam_phase=phase, subject=sub)
            messages.success(request, f'Added subject "{sub.name}" to phase.')
        return redirect('core:exam_admin_exam_phase_detail', phase_id=phase.id)

    if request.method == 'POST' and request.POST.get('action') == 'remove_subject':
        sub_id = request.POST.get('subject_id')
        ExamPhaseSubject.objects.filter(exam_phase=phase, subject_id=sub_id).delete()
        StudentMark.objects.filter(exam_phase=phase, subject_id=sub_id).delete()
        messages.success(request, 'Subject removed from phase.')
        return redirect('core:exam_admin_exam_phase_detail', phase_id=phase.id)

    if request.method == 'POST' and request.POST.get('action') == 'add_all_subjects':
        added = 0
        for s in dept_subjects:
            _, c = ExamPhaseSubject.objects.get_or_create(exam_phase=phase, subject=s)
            if c:
                added += 1
        messages.success(request, f'Added {added} subject(s) to phase.')
        return redirect('core:exam_admin_exam_phase_detail', phase_id=phase.id)

    batches = list(Batch.objects.filter(department=dept).order_by('name'))
    selected_subject_id = request.GET.get('subject_id')
    selected_batch_id = request.GET.get('batch_id')
    marks_list = []
    selected_subject = None
    if selected_subject_id and phase_subjects:
        sub = next((s for s in phase_subjects if str(s.id) == str(selected_subject_id)), None)
        if sub:
            selected_subject = sub
            qs = StudentMark.objects.filter(exam_phase=phase, subject=sub).select_related('student', 'student__batch')
            if selected_batch_id:
                qs = qs.filter(student__batch_id=selected_batch_id)
            marks_list = list(qs)
            marks_list.sort(key=lambda m: (m.student.batch.name if m.student.batch else '', _roll_sort_key(m.student)))

    subject_ids_with_marks = set(
        StudentMark.objects.filter(exam_phase=phase).values_list('subject_id', flat=True).distinct()
    )

    from core.semester_scope import departments_for_institute_semester, get_active_institute_semester

    bulk_allowed = departments_for_institute_semester(get_active_institute_semester(request))

    ctx = {
        'department': dept,
        'phase': phase,
        'phase_subjects': phase_subjects,
        'available_to_add': available_to_add,
        'dept_subjects': dept_subjects,
        'batches': batches,
        'selected_subject_id': selected_subject_id,
        'selected_batch_id': selected_batch_id,
        'marks_list': marks_list,
        'selected_subject': selected_subject,
        'subject_ids_with_marks': subject_ids_with_marks,
        'is_exam_admin': True,
        'bulk_upload_departments': list(bulk_allowed.order_by('name')),
    }
    return render(request, 'core/exam_admin/exam_phase_detail.html', ctx)


@login_required
def exam_admin_exam_phase_upload_marks(request):
    """Exam admin: same Excel upload as departmental admin; dept from POST."""
    if request.method != 'POST' or not user_can_exam_admin(request):
        return redirect('core:exam_admin_exam_phases_list')
    dept_id = request.POST.get('dept_id')
    from core.marksheet_excel import process_exam_marksheet_worksheet
    from core.semester_scope import departments_for_institute_semester, get_active_institute_semester

    allowed = departments_for_institute_semester(get_active_institute_semester(request))
    allowed_ids = set(allowed.values_list('pk', flat=True))
    try:
        dept = allowed.filter(pk=int(dept_id)).first() if dept_id else None
    except (TypeError, ValueError):
        dept = None
    if not dept:
        messages.error(request, 'Invalid department.')
        return redirect('core:exam_admin_exam_phases_list')
    request.session['exam_admin_manage_dept_id'] = dept.id

    phase_id = request.POST.get('phase_id')
    subject_id = request.POST.get('subject_id')
    phase = ExamPhase.objects.filter(pk=phase_id, department=dept).first()
    subject = Subject.objects.filter(pk=subject_id, department=dept).first()
    if not phase or not subject:
        messages.error(request, 'Invalid phase or subject.')
        return redirect('core:exam_admin_exam_phases_list')
    if not ExamPhaseSubject.objects.filter(exam_phase=phase, subject=subject).exists():
        messages.error(request, 'Subject not in this phase.')
        return redirect('core:exam_admin_exam_phase_detail', phase_id=phase.id)

    if request.POST.get('bulk_multi_department') == '1':
        department_ids = []
        for x in request.POST.getlist('bulk_department_ids'):
            try:
                pid = int(x)
            except (TypeError, ValueError):
                continue
            if pid in allowed_ids:
                department_ids.append(pid)
        if not department_ids:
            messages.error(request, 'For bulk upload, select at least one department.')
            return redirect('core:exam_admin_exam_phase_detail', phase_id=phase.id)
    else:
        department_ids = [dept.pk]

    excel_file = request.FILES.get('marksheet_file')
    if not excel_file:
        messages.error(request, 'Select an Excel file.')
        return redirect('core:exam_admin_exam_phase_detail', phase_id=phase.id)

    try:
        wb = openpyxl.load_workbook(excel_file, read_only=True, data_only=True)
        ws = wb.active
    except Exception as e:
        messages.error(request, f'Invalid Excel file: {e}')
        return redirect('core:exam_admin_exam_phase_detail', phase_id=phase.id)

    try:
        stats = process_exam_marksheet_worksheet(
            ws,
            template_phase=phase,
            template_subject=subject,
            department_ids=department_ids,
        )
    finally:
        wb.close()

    messages.success(
        request,
        f'Marks uploaded: {stats["created"]} new, {stats["updated"]} updated. '
        f'{stats["skipped"]} row(s) skipped (enrollment not found or ambiguous). '
        f'{stats["skipped_no_target"]} skipped (no phase/subject link in that department). '
        f'{stats["branch_filled"]} student(s) had branch filled from the sheet.',
    )
    return redirect('core:exam_admin_exam_phase_detail', phase_id=phase.id)


@login_required
def exam_admin_dashboard(request):
    if not user_can_exam_admin(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    from core.semester_scope import departments_for_institute_semester, get_active_institute_semester

    all_departments = list(
        departments_for_institute_semester(get_active_institute_semester(request)).order_by('name')
    )
    depts = exam_admin_analytics.selected_departments(request)
    ids_param = exam_admin_analytics.parse_department_ids(request)
    if ids_param is None:
        selected_id_set = {d.id for d in all_departments}
    else:
        selected_id_set = set(ids_param)
    excel_q = exam_admin_analytics.dept_ids_query_param(depts) if depts else ''

    student_data = exam_admin_analytics.collect_students(depts, 'all', '') if depts else []
    risk_rows = exam_admin_analytics.build_risk_from_student_data(student_data)
    phase_names = exam_admin_analytics.all_phase_names(depts)
    top_per_dept = exam_admin_analytics.top_students_per_department(student_data, phase_name=None, n=10)
    top_all = exam_admin_analytics.top_students_all_departments(student_data, phase_name=None, n=10)
    top_by_phase = {}
    for pn in phase_names:
        top_by_phase[pn] = {
            'per_dept': exam_admin_analytics.top_students_per_department(student_data, phase_name=pn, n=10),
            'all': exam_admin_analytics.top_students_all_departments(student_data, phase_name=pn, n=10),
        }

    dept_batches = exam_admin_analytics.batches_for_departments(depts) if depts else []

    ctx = {
        'all_departments': all_departments,
        'selected_dept_ids': sorted(selected_id_set),
        'departments_scope': depts,
        'excel_query': excel_q,
        'risk_count': len(risk_rows),
        'student_rows_count': len(student_data),
        'phase_names': phase_names,
        'top_per_dept': top_per_dept,
        'top_all': top_all,
        'top_by_phase': top_by_phase,
        'dept_batches': dept_batches,
    }
    return render(request, 'core/exam_admin/dashboard.html', ctx)


@login_required
def exam_admin_mark_analytics(request):
    if not user_can_exam_admin(request):
        return redirect('accounts:role_redirect')
    depts = exam_admin_analytics.selected_departments(request)
    if not depts:
        messages.warning(request, 'No departments match your selection.')
        return redirect('core:exam_admin_dashboard')
    batch_id = request.GET.get('batch_id') or 'all'
    roll_search = request.GET.get('roll_search', '').strip()
    selected_phase = request.GET.get('phase', '').strip()
    student_data = exam_admin_analytics.collect_students(depts, batch_id, roll_search)
    if selected_phase:
        student_data = exam_admin_analytics.filter_phase(student_data, selected_phase)
    risk_rows = exam_admin_analytics.build_risk_from_student_data(student_data)
    risk_data = exam_admin_analytics.risk_rows_to_subject_groups(risk_rows)
    batches = exam_admin_analytics.batches_for_departments(depts)
    phase_names = exam_admin_analytics.all_phase_names(depts)
    excel_q = exam_admin_analytics.dept_ids_query_param(depts)
    from core.semester_scope import departments_for_institute_semester, get_active_institute_semester

    all_departments = list(
        departments_for_institute_semester(get_active_institute_semester(request)).order_by('name')
    )
    ids_param = exam_admin_analytics.parse_department_ids(request)
    if ids_param is None:
        selected_id_set = {d.id for d in all_departments}
    else:
        selected_id_set = set(ids_param)
    ctx = {
        'student_data': student_data,
        'risk_data': risk_data,
        'batches': batches,
        'exam_phases': [{'name': n} for n in phase_names],
        'selected_batch_id': batch_id,
        'selected_phase': selected_phase,
        'roll_search': roll_search,
        'excel_query': excel_q,
        'is_exam_admin': True,
        'all_departments': all_departments,
        'selected_dept_ids': sorted(selected_id_set),
    }
    return render(request, 'core/exam_admin/mark_analytics.html', ctx)


def _exam_admin_excel_response(bio, filename):
    # openpyxl leaves stream position at end after save; read() must start at 0 or file is empty/corrupt in Excel
    bio.seek(0)
    resp = HttpResponse(
        bio.read(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    resp['Content-Disposition'] = f'attachment; filename="{filename}"'
    return resp


@login_required
def exam_admin_excel_compiled_dept(request):
    depts = _exam_admin_require(request)
    if not depts:
        return redirect('core:exam_admin_dashboard')
    bio = exam_admin_analytics.excel_compiled_per_department(depts)
    return _exam_admin_excel_response(bio, 'marks_compiled_per_department.xlsx')


@login_required
def exam_admin_excel_compiled_all(request):
    depts = _exam_admin_require(request)
    if not depts:
        return redirect('core:exam_admin_dashboard')
    bio = exam_admin_analytics.excel_compiled_all_departments(depts)
    return _exam_admin_excel_response(bio, 'marks_compiled_all_departments.xlsx')


@login_required
def exam_admin_excel_subject_by_dept(request):
    depts = _exam_admin_require(request)
    if not depts:
        return redirect('core:exam_admin_dashboard')
    bio = exam_admin_analytics.excel_subject_wise_per_department(depts)
    return _exam_admin_excel_response(bio, 'marks_subject_wise_per_department.xlsx')


@login_required
def exam_admin_excel_subject_all(request):
    depts = _exam_admin_require(request)
    if not depts:
        return redirect('core:exam_admin_dashboard')
    bio = exam_admin_analytics.excel_subject_wise_all_departments(depts)
    return _exam_admin_excel_response(bio, 'marks_subject_wise_all_departments.xlsx')


@login_required
def exam_admin_excel_phase_compile(request):
    depts = _exam_admin_require(request)
    if not depts:
        return redirect('core:exam_admin_dashboard')
    bio = exam_admin_analytics.excel_phase_compile(depts)
    return _exam_admin_excel_response(bio, 'marks_phase_wise_compile.xlsx')


@login_required
def exam_admin_excel_risk(request):
    depts = _exam_admin_require(request)
    if not depts:
        return redirect('core:exam_admin_dashboard')
    batch_id = request.GET.get('batch_id') or 'all'
    roll_search = request.GET.get('roll_search', '').strip()
    phase = request.GET.get('phase', '').strip()
    student_data = exam_admin_analytics.collect_students(depts, batch_id, roll_search)
    if phase:
        student_data = exam_admin_analytics.filter_phase(student_data, phase)
    subject = request.GET.get('subject', '').strip()
    bio = exam_admin_analytics.excel_risk_students(
        depts,
        student_data=student_data,
        subject_name=subject or None,
    )
    if subject:
        safe = re.sub(r'[^\w\-.]+', '_', subject)[:50].strip('_') or 'subject'
        fn = f'at_risk_{safe}.xlsx'
    else:
        fn = 'marks_at_risk_below_9.xlsx'
    return _exam_admin_excel_response(bio, fn)


@login_required
def exam_admin_excel_top10(request):
    depts = _exam_admin_require(request)
    if not depts:
        return redirect('core:exam_admin_dashboard')
    phase = request.GET.get('phase', '').strip() or None
    bio = exam_admin_analytics.excel_top10_report(depts, phase_name=phase)
    fn = 'marks_top10_per_department.xlsx' if not phase else f'marks_top10_phase_{phase}.xlsx'
    return _exam_admin_excel_response(bio, fn)
