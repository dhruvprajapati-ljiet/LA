"""
Student Friends Details ↔ SIF page 40 (Manishbhai L / Friends' Circle).

Workbook layout per semester band (primary row ``pr = 3 + 2*(sem-1)``):
  Friend #01: name R{pr}C2, photo R{pr}C3, mob R{pr}C4, CPI R{pr}C5, enroll R{pr+1}C2
  Friend #02: name R{pr}C6, photo R{pr}C7, mob R{pr}C8, CPI R{pr}C9, enroll R{pr+1}C6
"""
from __future__ import annotations

from typing import Any

from core.models import Student, StudentSifRecord
from core.sif_d2d_excel_import import normalize_enrollment
from core.sqlite_retry import student_sif_record_update_or_create_retry
from core.student_sif_photos import get_student_portal_photos

FRIENDS_SECTION_KEY = '45_40_manishbhai_l'
FRIEND_PHOTO_COLS = (3, 7)


def _fmt_cell(val: Any) -> str:
    if val is None:
        return ''
    if isinstance(val, bool):
        return 'Yes' if val else 'No'
    s = str(val).strip()
    if s.endswith('.0') and s[:-2].isdigit():
        s = s[:-2]
    return s


def manishbhai_primary_row(sem_num: int) -> int:
    return 3 + 2 * (sem_num - 1)


def friend_field_keys(sem_num: int) -> dict[str, str]:
    """Map logical friend fields → SIF payload keys for one semester (1–8)."""
    if not (1 <= sem_num <= 8):
        return {}
    pr = manishbhai_primary_row(sem_num)
    return {
        'name1': f'R{pr}C2',
        'photo1': f'R{pr}C3',
        'mob1': f'R{pr}C4',
        'cpi1': f'R{pr}C5',
        'enroll1': f'R{pr + 1}C2',
        'name2': f'R{pr}C6',
        'photo2': f'R{pr}C7',
        'mob2': f'R{pr}C8',
        'cpi2': f'R{pr}C9',
        'enroll2': f'R{pr + 1}C6',
    }


def build_manishbhai_friends_semester_patch(sem_num: int, friends: dict[str, Any]) -> dict[str, str]:
    """Correct workbook column mapping (includes photo cells)."""
    keys = friend_field_keys(sem_num)
    if not keys:
        return {}
    f = friends or {}
    return {
        keys['name1']: _fmt_cell(f.get('name1')),
        keys['enroll1']: _fmt_cell(f.get('enroll1')),
        keys['photo1']: _fmt_cell(f.get('photo1')),
        keys['mob1']: _fmt_cell(f.get('mob1')),
        keys['cpi1']: _fmt_cell(f.get('cpi1')),
        keys['name2']: _fmt_cell(f.get('name2')),
        keys['enroll2']: _fmt_cell(f.get('enroll2')),
        keys['photo2']: _fmt_cell(f.get('photo2')),
        keys['mob2']: _fmt_cell(f.get('mob2')),
        keys['cpi2']: _fmt_cell(f.get('cpi2')),
    }


def load_friends_payload(student: Student) -> dict:
    rec = StudentSifRecord.objects.filter(
        student=student,
        section_key=FRIENDS_SECTION_KEY,
    ).first()
    if not rec or not isinstance(rec.payload, dict):
        return {}
    return dict(rec.payload)


def friends_form_data_for_semester(payload: dict, sem_num: int) -> dict[str, str]:
    keys = friend_field_keys(sem_num)
    out: dict[str, str] = {}
    for logical, cell_key in keys.items():
        raw = payload.get(cell_key, '')
        if isinstance(raw, str) and raw.startswith('data:image/'):
            out[logical] = raw
        else:
            out[logical] = str(raw or '').strip()
    return out


def all_semesters_friends_form(payload: dict) -> list[dict]:
    rows = []
    for sem in range(1, 9):
        data = friends_form_data_for_semester(payload, sem)
        data['sem'] = sem
        data['label'] = f'Semester {sem}'
        filled = any(
            (data.get(k) or '').strip()
            for k in (
                'enroll1',
                'name1',
                'mob1',
                'cpi1',
                'enroll2',
                'name2',
                'mob2',
                'cpi2',
            )
        )
        data['has_data'] = filled
        rows.append(data)
    return rows


def lookup_friend_by_enrollment(enrollment_raw: str, *, exclude_student_id: int | None = None) -> dict | None:
    """
    Resolve name, mobile, and portal passport photo for an enrollment number.
    """
    en = normalize_enrollment(enrollment_raw)
    if not en:
        return None
    qs = Student.objects.filter(enrollment_no__iexact=en).select_related('department', 'batch')
    if exclude_student_id:
        qs = qs.exclude(pk=exclude_student_id)
    stu = qs.first()
    if not stu:
        digit = ''.join(ch for ch in en if ch.isdigit())
        if len(digit) >= 8:
            qs2 = Student.objects.filter(enrollment_no__icontains=digit).select_related(
                'department', 'batch'
            )
            if exclude_student_id:
                qs2 = qs2.exclude(pk=exclude_student_id)
            for cand in qs2[:20]:
                if normalize_enrollment(cand.enrollment_no) == en or (
                    ''.join(ch for ch in (cand.enrollment_no or '') if ch.isdigit()) == digit
                ):
                    stu = cand
                    break
    if not stu:
        return None
    photos = get_student_portal_photos(stu, sync_from_draft=True)
    photo = (photos.get('student') or '').strip()
    return {
        'ok': True,
        'student_id': stu.id,
        'enrollment': (stu.enrollment_no or '').strip() or en,
        'name': (stu.name or '').strip(),
        'mobile': (stu.student_phone_number or '').strip(),
        'photo': photo if photo.startswith('data:image/') else '',
        'department': stu.department.name if stu.department_id else '',
        'batch': stu.batch.name if stu.batch_id else '',
    }


def save_friends_semester(student: Student, sem_num: int, friends: dict[str, Any]) -> dict[str, str]:
    """Merge one semester band into StudentSifRecord for page 40. Returns patch written."""
    patch = build_manishbhai_friends_semester_patch(sem_num, friends)
    if not patch:
        return {}
    existing = load_friends_payload(student)
    merged = {**existing, **patch}
    # Drop empty photo keys that would wipe a previous data-URL unless intentionally cleared
    student_sif_record_update_or_create_retry(
        student=student,
        section_key=FRIENDS_SECTION_KEY,
        defaults={
            'department': student.department,
            'section_label': '40 Manishbhai L',
            'payload': merged,
            'updated_by': None,
        },
    )
    return patch


def enrich_manishbhai_rows_with_friend_photos(rows: list, payload: dict | None) -> list:
    """
    Attach ``friend_photo`` on photo columns (C3 / C7) for SIF editor / PDF rendering.
    Prefer payload data-URL; else look up by enrollment on the band's continuation row.
    """
    payload = payload if isinstance(payload, dict) else {}
    enroll_cache: dict[str, str] = {}

    def _photo_for_enroll(en_raw: str) -> str:
        en = normalize_enrollment(en_raw)
        if not en:
            return ''
        if en in enroll_cache:
            return enroll_cache[en]
        found = lookup_friend_by_enrollment(en)
        url = (found or {}).get('photo') or ''
        enroll_cache[en] = url
        return url

    for row in rows:
        cells = row.get('cells') or []
        by_c: dict[int, dict] = {}
        for c in cells:
            if c.get('skip'):
                continue
            try:
                ci = int(c.get('c') or 0)
            except (TypeError, ValueError):
                continue
            by_c[ci] = c
        # Continuation enroll rows only have C2/C6 — photo is on primary row
        for photo_c, enroll_c in ((3, 2), (7, 6)):
            cell = by_c.get(photo_c)
            if not cell:
                continue
            raw = str(cell.get('value') or cell.get('text') or '').strip()
            if raw.startswith('data:image/'):
                cell['friend_photo'] = raw
                cell['value'] = ''
                continue
            # Enrollment lives on same band: primary has photo, next template row has enroll
            enroll_val = ''
            # Prefer enrollment from payload using this cell's row number + 1
            key = cell.get('key') or ''
            # R{n}C3 → enroll R{n+1}C2
            if key.startswith('R') and 'C' in key:
                try:
                    rpart, cpart = key[1:].split('C', 1)
                    rn = int(rpart)
                    enroll_key = f'R{rn + 1}C{enroll_c}'
                    enroll_val = str(payload.get(enroll_key) or '').strip()
                except (TypeError, ValueError):
                    enroll_val = ''
            if not enroll_val:
                # Fallback: sibling enroll cell on next logical row already in rows is hard;
                # use payload only.
                pass
            photo = _photo_for_enroll(enroll_val) if enroll_val else ''
            if photo:
                cell['friend_photo'] = photo
    return rows
