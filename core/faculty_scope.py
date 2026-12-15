"""
Faculty portal: working department in session + multi-department memberships.

Duplicate timetable rows (same person, different ``Department`` / ``Faculty`` PK) are
resolved for **every** faculty user via ``faculty_ids_equivalent_for_portal`` and
``faculty_accessible_departments_qs``: same academic semester + same ``short_name``,
plus either one login, a single "primary" username equal to ``short_name``, or several
``short_name``+digits users (e.g. ``dvp121`` and ``dvp127``) with one full name.
No per-person hardcoding.
"""
from __future__ import annotations

from django.db.models import Q

SESSION_KEY_FACULTY_DEPARTMENT = 'faculty_department_id'


def _username_looks_like_faculty_duplicate_login(username: str, sn_l: str) -> bool:
    """True if username is ``short_name`` or ``short_name`` + digits only (e.g. dvp121)."""
    if not username or not sn_l:
        return False
    u = username.strip().lower()
    if u == sn_l:
        return True
    if not u.startswith(sn_l):
        return False
    rest = u[len(sn_l) :]
    return rest.isdigit() and rest != ''


def portal_faculty_root(faculty):
    """The faculty row that owns the login (never points to portal_canonical)."""
    if not faculty:
        return None
    if faculty.portal_canonical_id:
        return faculty.portal_canonical
    return faculty


def find_existing_faculty_login_root(short_name: str, *, exclude_pk: int | None = None):
    """
    Find an existing Faculty row (any department/semester) that already has a portal login
    for this short_name. Prefers username == short_name, then oldest root row.
    """
    from core.models import Faculty

    sn = (short_name or '').strip()
    if not sn:
        return None
    qs = (
        Faculty.objects.filter(short_name__iexact=sn, user__isnull=False)
        .select_related('user', 'department', 'portal_canonical')
        .order_by('pk')
    )
    if exclude_pk:
        qs = qs.exclude(pk=exclude_pk)
    roots = []
    for f in qs:
        root = portal_faculty_root(f)
        if root and root.user_id and root not in roots:
            roots.append(root)
    if not roots:
        return None
    sn_l = sn.lower()
    for r in roots:
        uname = (getattr(r.user, 'username', '') or '').strip().lower()
        if uname == sn_l:
            return r
    return roots[0]


def link_faculty_row_to_existing_login(faculty, root) -> bool:
    """
    Attach a department Faculty row to an existing login owner (no new User).
    Sets portal_canonical and ensures multi-department membership on the root.
    Returns True if linked.
    """
    from core.models import FacultyDepartmentMembership

    if not faculty or not root or not root.user_id:
        return False
    if faculty.pk == root.pk:
        return False
    faculty.portal_canonical = root
    faculty.user = None
    faculty.save(update_fields=['portal_canonical', 'user'])
    if faculty.department_id:
        FacultyDepartmentMembership.objects.get_or_create(
            faculty_id=root.pk,
            department_id=faculty.department_id,
        )
    return True


def _auto_merged_faculty_pks(faculty) -> set[int] | None:
    """
    When several ``Faculty`` rows share the same academic semester and short name, treat
    them as one person if:

    * exactly one row has a User (duplicate rows without login), **or**
    * more than one row has a User but exactly one is the **primary** account, identified
      by ``User.username`` equal to ``short_name`` (case-insensitive). This covers
      duplicate credentials (e.g. ``mhp`` on SY_4 and ``mhp217`` on SY_3).
    * more than one row has a User and every username looks like ``short_name`` or
      ``short_name``+digits, and all rows share the same ``full_name`` — e.g. ``dvp121``
      on SY_1 and ``dvp127`` on SY_4 for the same superadmin split.

    Returns None if this rule does not apply.
    """
    from core.models import Faculty

    if not faculty or not getattr(faculty, 'department_id', None):
        return None
    sem_id = getattr(faculty.department, 'institute_semester_id', None)
    if not sem_id:
        return None
    sn = (faculty.short_name or '').strip()
    if not sn:
        return None
    sn_l = sn.lower()

    cohort_pks = list(
        Faculty.objects.filter(
            department__institute_semester_id=sem_id,
            short_name__iexact=sn,
        ).values_list('pk', flat=True)
    )
    if len(cohort_pks) < 2:
        return None

    cohort = list(
        Faculty.objects.filter(pk__in=cohort_pks)
        .select_related('user')
        .order_by('pk')
    )
    with_user_rows = [f for f in cohort if f.user_id]
    n_u = len(with_user_rows)
    if n_u == 1:
        return set(cohort_pks)
    if n_u > 1:
        primary = [f for f in with_user_rows if f.user and f.user.username.lower() == sn_l]
        if len(primary) == 1:
            return set(cohort_pks)
        if all(
            f.user and _username_looks_like_faculty_duplicate_login(f.user.username, sn_l)
            for f in with_user_rows
        ):
            # e.g. dvp121 + dvp127 (stub full_name on extra rows); no primary ``dvp`` login required.
            return set(cohort_pks)
    return None


def faculty_ids_equivalent_for_portal(portal_faculty) -> set[int]:
    """
    PKs for the same real person: explicit ``portal_canonical`` links, plus automatic
    merge when same institute semester + short name and exactly one login exists.

    Cached briefly per process — this runs on nearly every faculty page / slot resolve.
    """
    from django.core.cache import cache

    from core.models import Faculty

    if not portal_faculty:
        return set()
    cache_key = f'fac_equiv_ids:v1:{portal_faculty.pk}'
    cached = cache.get(cache_key)
    if cached is not None:
        return set(cached)
    root = portal_faculty_root(portal_faculty)
    ids = {root.pk}
    ids.update(
        Faculty.objects.filter(portal_canonical_id=root.pk).values_list('pk', flat=True)
    )
    auto = _auto_merged_faculty_pks(portal_faculty) or _auto_merged_faculty_pks(root)
    if auto:
        ids |= auto
    cache.set(cache_key, list(ids), timeout=600)
    return ids


def faculty_equivalent_id_set(faculty) -> set[int]:
    """Portal equivalents plus the faculty's own PK (never empty when faculty is set)."""
    if not faculty:
        return set()
    ids = set(faculty_ids_equivalent_for_portal(faculty) or [])
    ids.add(faculty.pk)
    return ids


def faculties_are_portal_equivalent(fac_a, fac_b) -> bool:
    """
    True if two Faculty rows are the same person.

    ``faculty_ids_equivalent_for_portal`` is not always symmetric across duplicate
    profiles (e.g. SY_4 stub vs SY_1 ODD root), so callers must use intersection.
    """
    if not fac_a or not fac_b:
        return False
    if fac_a.pk == fac_b.pk:
        return True
    return bool(faculty_equivalent_id_set(fac_a) & faculty_equivalent_id_set(fac_b))


def _faculty_portal_department_ids(faculty, request=None) -> set[int]:
    from core.models import Faculty, FacultyDepartmentMembership

    if not faculty:
        return set()
    # One faculty page can resolve working/sidebar/exam dept separately — memoize per request.
    if request is not None:
        cache_map = getattr(request, '_fac_portal_dept_ids', None)
        if cache_map is None:
            cache_map = {}
            request._fac_portal_dept_ids = cache_map
        hit = cache_map.get(faculty.pk)
        if hit is not None:
            return set(hit)
    root = portal_faculty_root(faculty)
    ids = set(
        FacultyDepartmentMembership.objects.filter(faculty=root).values_list(
            'department_id', flat=True
        )
    )
    if root.department_id:
        ids.add(root.department_id)
    ids.update(
        Faculty.objects.filter(portal_canonical_id=root.pk).values_list(
            'department_id', flat=True
        )
    )
    equiv = faculty_ids_equivalent_for_portal(faculty)
    ids.update(Faculty.objects.filter(pk__in=equiv).values_list('department_id', flat=True))
    if request is not None:
        request._fac_portal_dept_ids[faculty.pk] = list(ids)
    return ids


def faculty_portal_member_departments_qs(faculty, request=None):
    """Departments with master portal switch on — any academic semester (attendance may still be unavailable if semester portal is off)."""
    from core.models import Department

    ids = _faculty_portal_department_ids(faculty, request=request)
    if not ids:
        return Department.objects.none()
    return (
        Department.objects.filter(pk__in=ids, faculty_portal_enabled=True)
        .select_related('institute_semester')
        .order_by('-institute_semester__sort_order', 'institute_semester_id', 'name')
    )


def faculty_accessible_departments_qs(faculty, request=None):
    """Departments for attendance / marks / DR — only when academic semester Faculty portal is open."""
    return faculty_portal_member_departments_qs(faculty, request=request).filter(
        institute_semester__faculty_portal_active=True
    )


def faculty_exam_eligible_departments_qs(faculty, request=None):
    """Departments where exam menus may appear (ignores semester Faculty portal flag)."""
    from django.db.models import Q

    return faculty_portal_member_departments_qs(faculty, request=request).filter(
        Q(faculty_show_exam_duties=True) | Q(faculty_show_exam_credits_analytics=True)
    )


def _pick_preferred_faculty_department(qs):
    """Prefer a department whose academic semester has faculty portal active."""
    if qs is None:
        return None
    active = qs.filter(institute_semester__faculty_portal_active=True).order_by(
        '-institute_semester__sort_order', 'name'
    ).first()
    if active:
        return active
    return qs.order_by('-institute_semester__sort_order', 'name').first()


def _resolve_faculty_department_choice(request, qs):
    """
    Session selection wins when that department is in ``qs``.
    If session is empty, default to an active-semester department and store it.
    If session points to a dept outside ``qs`` (e.g. inactive while resolving
    attendance-only qs), fall back for this call only — do not overwrite session.
    """
    if qs is None or not qs.exists():
        return None
    raw = request.session.get(SESSION_KEY_FACULTY_DEPARTMENT)
    if raw is not None:
        try:
            did = int(raw)
        except (TypeError, ValueError):
            did = None
        if did:
            d = qs.filter(pk=did).first()
            if d:
                return d
            # Keep session as-is (may be an inactive division chosen on purpose).
            return _pick_preferred_faculty_department(qs)
    preferred = _pick_preferred_faculty_department(qs)
    if preferred:
        request.session[SESSION_KEY_FACULTY_DEPARTMENT] = preferred.pk
    return preferred


def ensure_faculty_default_department_on_login(request, user=None) -> None:
    """
    After login: pick an active department/semester by default when the faculty
    has multiple assignments. Inactive ones remain available in the dropdown.
    """
    user = user or getattr(request, 'user', None)
    if not user or not getattr(user, 'is_authenticated', False):
        return
    from core.models import Faculty

    faculty = getattr(user, 'faculty_profile', None)
    if not faculty:
        faculty = (
            Faculty.objects.filter(user=user)
            .select_related('department', 'department__institute_semester')
            .first()
        )
    if not faculty:
        return
    qs = faculty_portal_member_departments_qs(faculty)
    preferred = _pick_preferred_faculty_department(qs)
    if preferred:
        request.session[SESSION_KEY_FACULTY_DEPARTMENT] = preferred.pk


def get_faculty_sidebar_department(request):
    """
    Division shown in the navbar picker — used for Management sidebar toggles.

    Honours an explicit session selection (including inactive). When unset,
    defaults to a department in an active academic semester.
    """
    if not getattr(request, 'user', None) or not request.user.is_authenticated:
        return None
    if hasattr(request, '_fac_sidebar_dept'):
        return request._fac_sidebar_dept
    faculty = getattr(request.user, 'faculty_profile', None)
    if not faculty:
        request._fac_sidebar_dept = None
        return None
    qs = faculty_portal_member_departments_qs(faculty, request=request)
    request._fac_sidebar_dept = _resolve_faculty_department_choice(request, qs)
    return request._fac_sidebar_dept


def get_faculty_working_department(request):
    """Department context for attendance & closed-semester features: open academic semester only."""
    if not getattr(request, 'user', None) or not request.user.is_authenticated:
        return None
    if hasattr(request, '_fac_working_dept'):
        return request._fac_working_dept
    faculty = getattr(request.user, 'faculty_profile', None)
    if not faculty:
        request._fac_working_dept = None
        return None
    qs = faculty_accessible_departments_qs(faculty, request=request)
    request._fac_working_dept = _resolve_faculty_department_choice(request, qs)
    return request._fac_working_dept


def get_faculty_exam_context_department(request):
    """Department used for exam duties / credits toggles and credit rules (includes closed-semester divisions)."""
    if not getattr(request, 'user', None) or not request.user.is_authenticated:
        return None
    if hasattr(request, '_fac_exam_dept'):
        return request._fac_exam_dept
    faculty = getattr(request.user, 'faculty_profile', None)
    if not faculty:
        request._fac_exam_dept = None
        return None
    qs = faculty_exam_eligible_departments_qs(faculty, request=request)
    request._fac_exam_dept = _resolve_faculty_department_choice(request, qs)
    return request._fac_exam_dept


def faculty_has_department_access(faculty, dept) -> bool:
    if not faculty or not dept:
        return False
    root = portal_faculty_root(faculty)
    if root.department_id == dept.id:
        return True
    from core.models import Faculty, FacultyDepartmentMembership

    if FacultyDepartmentMembership.objects.filter(faculty=root, department=dept).exists():
        return True
    if Faculty.objects.filter(portal_canonical_id=root.pk, department_id=dept.id).exists():
        return True
    equiv = faculty_ids_equivalent_for_portal(faculty)
    return (
        Faculty.objects.filter(pk__in=equiv, department_id=dept.id).exists()
    )


def set_faculty_working_department(request, department_id: int) -> bool:
    """Persist selected department if allowed (master portal on — may be closed-semester for exam context)."""
    faculty = getattr(request.user, 'faculty_profile', None)
    if not faculty:
        return False
    d = faculty_portal_member_departments_qs(faculty).filter(pk=department_id).first()
    if not d:
        return False
    request.session[SESSION_KEY_FACULTY_DEPARTMENT] = d.pk
    return True


def faculty_queryset_for_department_listing(dept):
    """Faculties who belong to this department (primary or extra membership)."""
    from core.models import Faculty

    if not dept:
        return Faculty.objects.none()
    return (
        Faculty.objects.filter(Q(department=dept) | Q(department_memberships__department=dept))
        .select_related('department')
        .distinct()
        .order_by('full_name')
    )
