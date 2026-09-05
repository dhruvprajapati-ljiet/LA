"""NT DR faculty identity helpers (short_name based)."""
from __future__ import annotations


def faculty_merge_key(fac) -> str:
    sn = (getattr(fac, 'short_name', None) or '').strip().upper()
    return sn if sn else f'#{getattr(fac, "pk", 0)}'


def pick_faculty_rep(candidates: list) -> object:
    """Prefer login-linked row, then non-canonical, then stable name/pk."""
    return min(
        candidates,
        key=lambda f: (
            0 if getattr(f, 'user_id', None) else 1,
            1 if getattr(f, 'portal_canonical_id', None) else 0,
            (getattr(f, 'full_name', None) or '').lower(),
            getattr(f, 'pk', 0) or 0,
        ),
    )


def dedupe_faculties_by_short_name(faculties) -> list:
    """One faculty row per short_name (case-insensitive)."""
    groups: dict[str, list] = {}
    for fac in faculties:
        groups.setdefault(faculty_merge_key(fac), []).append(fac)
    out = [pick_faculty_rep(cands) for cands in groups.values()]
    out.sort(
        key=lambda f: (
            (getattr(f, 'short_name', None) or '').upper(),
            (getattr(f, 'full_name', None) or '').lower(),
            getattr(f, 'pk', 0) or 0,
        )
    )
    return out


def faculty_ids_by_short_name(faculties) -> dict[str, set[int]]:
    out: dict[str, set[int]] = {}
    for fac in faculties:
        out.setdefault(faculty_merge_key(fac), set()).add(fac.pk)
    return out
