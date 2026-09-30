"""HTML → PDF for full SIF export (xhtml2pdf).

The full SIF PDF is split into:

  1. admission-style portrait pages (pages 1–4)
  2. landscape tail — split into several section chunks rendered in
     parallel, then merged (cuts cold wall-time vs one giant pisa run)

Also:

  • cache the merged bytes keyed by student id + latest
    ``StudentSifRecord.updated_at`` (plus disk fallback when enabled)
  • optional background prewarm (View page / list hover)

Cold downloads are much faster with chunked parallel landscape; subsequent
downloads with no edits are essentially instant from cache.
"""
from __future__ import annotations

import hashlib
import os
import re
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from io import BytesIO
from pathlib import Path

from django.conf import settings
from django.core.cache import cache


def sif_pdf_link_callback(uri: str, rel: str) -> str:
    """Resolve /static/ URLs to absolute filesystem paths for xhtml2pdf."""
    if not uri:
        return uri
    from django.conf import settings
    from django.contrib.staticfiles import finders

    u = uri.strip()
    if u.startswith('data:'):
        return u
    if u.startswith(('http://', 'https://')):
        return u
    marker = '/static/'
    if marker in u:
        tail = u.split(marker, 1)[-1].lstrip('/')
        path = finders.find(tail)
        if path:
            return str(Path(path).resolve())
    base = (getattr(settings, 'STATIC_URL', None) or '/static/').rstrip('/') + '/'
    if u.startswith(base):
        tail = u[len(base) :].lstrip('/')
        path = finders.find(tail)
        if path:
            return str(Path(path).resolve())
    return u


def sif_html_to_pdf_bytes(html: str) -> tuple[bytes | None, int]:
    """
    Returns (pdf_bytes, err_count). err_count is 0 on success.
    """
    try:
        from xhtml2pdf import pisa
    except ImportError:
        return None, 1

    out = BytesIO()
    pdf = pisa.CreatePDF(
        html,
        dest=out,
        encoding='utf-8',
        link_callback=sif_pdf_link_callback,
    )
    err = int(getattr(pdf, 'err', 0) or 0)
    if err:
        return None, err
    return out.getvalue(), 0


# ---------------------------------------------------------------------------
# Full SIF PDF builder (parallel + cached)
# ---------------------------------------------------------------------------

# Bump this whenever the print/PDF templates or the section builder logic
# changes in a way that should invalidate already-cached PDFs even if no
# StudentSifRecord rows have been touched. (e.g. a CSS tweak in
# `sif_full_pdf.html` affecting layout.)
SIF_PDF_CACHE_VERSION = '2026-09-29-v40-parallel-landscape-chunks'

# Keep cached PDFs around for a week. Per-student records are usually edited
# infrequently, and the cache key already changes on any edit (max-updated-at
# changes), so we lean toward a long TTL.
SIF_PDF_CACHE_TTL_SECONDS = 7 * 24 * 60 * 60
SIF_PDF_PREWARM_LOCK_TTL_SECONDS = 3 * 60
SIF_PDF_BUILD_LOCK_TTL_SECONDS = 10 * 60
SIF_PDF_BUILD_WAIT_SECONDS = 95

# Landscape sections are the slow pole; render N chunks in parallel then merge.
# Override with env SIF_PDF_LANDSCAPE_WORKERS (1–8). Default 4 balances CPU vs RAM.
def _landscape_chunk_workers() -> int:
    raw = (os.environ.get('SIF_PDF_LANDSCAPE_WORKERS') or '').strip()
    if raw.isdigit():
        return max(1, min(8, int(raw)))
    # Default 1 = one landscape pisa job (plus portrait in parallel), matching the
    # fastest cold path on typical machines. Set SIF_PDF_LANDSCAPE_WORKERS=2 to
    # split the landscape half when CPU/RAM allow.
    return max(1, min(8, int(getattr(settings, 'SIF_PDF_LANDSCAPE_WORKERS', 1) or 1)))


def _split_into_chunks(items: list, n_chunks: int) -> list[list]:
    """Split ``items`` into up to ``n_chunks`` near-equal contiguous slices."""
    if not items:
        return []
    n = max(1, min(int(n_chunks), len(items)))
    if n == 1:
        return [list(items)]
    total = len(items)
    base, rem = divmod(total, n)
    out: list[list] = []
    idx = 0
    for i in range(n):
        take = base + (1 if i < rem else 0)
        if take <= 0:
            continue
        out.append(list(items[idx : idx + take]))
        idx += take
    return out or [list(items)]


def _sif_pdf_cache_key(student_id: int, latest_updated_iso: str) -> str:
    raw = f'sif_full_pdf::v={SIF_PDF_CACHE_VERSION}::sid={student_id}::ts={latest_updated_iso}'
    digest = hashlib.sha1(raw.encode('utf-8')).hexdigest()
    return f'sif_pdf::{digest}'


def _sif_pdf_disk_cache_enabled() -> bool:
    return bool(getattr(settings, 'SIF_PDF_DISK_CACHE', False))


def _sif_pdf_disk_cache_path(cache_key: str) -> Path:
    """
    Fallback cache path on disk.

    This keeps repeated SIF PDF downloads fast even when Django cache backend is
    memory-only (common in local/dev), and survives process restarts.
    """
    safe = re.sub(r'[^a-zA-Z0-9_.-]+', '_', cache_key)
    base = Path(getattr(settings, 'BASE_DIR', '.')) / '.cache' / 'sif_pdf'
    return base / f'{safe}.pdf'


def _sif_pdf_disk_cache_get(cache_key: str) -> bytes | None:
    if not _sif_pdf_disk_cache_enabled():
        return None
    p = _sif_pdf_disk_cache_path(cache_key)
    try:
        if not p.exists():
            return None
        age_s = max(0.0, time.time() - p.stat().st_mtime)
        if age_s > SIF_PDF_CACHE_TTL_SECONDS:
            return None
        data = p.read_bytes()
        return data or None
    except Exception:
        return None


def _sif_pdf_disk_cache_set(cache_key: str, pdf_bytes: bytes) -> None:
    if not _sif_pdf_disk_cache_enabled():
        return
    if not pdf_bytes:
        return
    p = _sif_pdf_disk_cache_path(cache_key)
    try:
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_bytes(pdf_bytes)
    except Exception:
        # Disk-cache failures should never block real download.
        return


def _sif_pdf_get_cached_bytes(cache_key: str) -> bytes | None:
    cached = cache.get(cache_key)
    if cached:
        return cached
    disk_cached = _sif_pdf_disk_cache_get(cache_key)
    if disk_cached:
        try:
            cache.set(cache_key, disk_cached, SIF_PDF_CACHE_TTL_SECONDS)
        except Exception:
            pass
        return disk_cached
    return None


def _student_sif_cache_signature(student) -> str:
    """Most-recent updated-at across the student's saved sections.

    A change to any section bumps this signature, so the cache key changes
    and the next download regenerates. If the student has no saved sections
    yet we fall back to the student's pk + a fixed marker so empty-state PDFs
    are also cached.
    """
    from core.models import StudentSifRecord

    latest = (
        StudentSifRecord.objects.filter(student=student)
        .order_by('-updated_at')
        .values_list('updated_at', flat=True)
        .first()
    )
    if latest is None:
        return 'empty'
    return latest.isoformat()


def build_sif_full_web_view_context(
    *,
    student,
    dept,
    payload_by_key: dict,
    faculty,
):
    """Template context for browser read-only SIF view (same data path as full PDF).

    Portrait workbook pages 1–4 (admission-style HTML) plus the landscape tail
    built for ``sif_full_pdf`` — matches ``build_sif_full_pdf_bytes`` without
    running xhtml2pdf.
    """
    from django.utils import timezone

    from core import admission_views, sif_template

    sections = sif_template.filter_sif_sections_for_portal(sif_template.load_sif_sections())
    if not sections:
        return None

    portrait_prefix = admission_views.ADMISSION_SIF_PORTRAIT_PREFIX_KEYS
    portrait_ctx = admission_views.student_sif_admission_first_five_pdf_context(
        student, dept, payload_by_key, keys=portrait_prefix
    )
    omit_first = frozenset(portrait_prefix)
    pdf_sections = sif_template.build_sif_pdf_sections_with_phone_merge(
        sections,
        payload_by_key,
        omit_section_keys=omit_first,
        starting_block_index=len(portrait_prefix),
    )

    view_section_nav: list[dict[str, str]] = []
    for i, b in enumerate(portrait_ctx.get('blocks') or [], start=1):
        label = (b.get('display_heading') or b.get('key') or f'Portrait sheet {i}').strip()
        view_section_nav.append({'anchor': f'sif-view-p{i}', 'label': label[:220]})
    for blk in pdf_sections:
        idx = blk.get('index')
        lab = (blk.get('label') or '').strip()
        view_section_nav.append(
            {'anchor': f'sif-view-L{idx}', 'label': f'{idx}. {lab}'[:220]}
        )

    return {
        'student': student,
        'faculty': faculty,
        'dept': dept,
        'portrait_ctx': portrait_ctx,
        'pdf_sections': pdf_sections,
        'generated_at': timezone.now(),
        'pdf_include_cover': False,
        'view_section_nav': view_section_nav,
    }


def build_sif_full_pdf_bytes(
    *,
    student,
    dept,
    payload_by_key: dict,
    faculty,
    use_cache: bool = True,
) -> tuple[bytes | None, str | None]:
    """Render the full SIF PDF (first-five + tail), with caching + parallel render.

    Returns ``(pdf_bytes, warning)``. ``warning`` is a user-facing message if
    one of the two halves failed (the other is still returned), or ``None``
    on full success / catastrophic failure (in which case ``pdf_bytes`` is
    ``None``).
    """
    from django.template.loader import render_to_string
    from django.utils import timezone

    from core import admission_views, sif_template

    cache_key = None
    build_lock_key: str | None = None
    if use_cache:
        sig = _student_sif_cache_signature(student)
        cache_key = _sif_pdf_cache_key(student.id, sig)
        cached = _sif_pdf_get_cached_bytes(cache_key)
        if cached:
            return cached, None

        # Serialize expensive xhtml2pdf rendering per student/signature:
        # if another request is already building this PDF, wait for cache fill
        # instead of launching a second 60-90s render.
        build_lock_key = f'{cache_key}::building'
        build_lock_acquired = True
        try:
            build_lock_acquired = bool(cache.add(build_lock_key, 1, SIF_PDF_BUILD_LOCK_TTL_SECONDS))
        except Exception:
            build_lock_acquired = True
        if not build_lock_acquired:
            end_at = time.time() + float(SIF_PDF_BUILD_WAIT_SECONDS)
            while time.time() < end_at:
                warmed = _sif_pdf_get_cached_bytes(cache_key)
                if warmed:
                    return warmed, None
                time.sleep(1.0)
            # Timed out waiting; continue and try to build now.
            try:
                build_lock_acquired = bool(cache.add(build_lock_key, 1, SIF_PDF_BUILD_LOCK_TTL_SECONDS))
            except Exception:
                build_lock_acquired = True

    sections = sif_template.filter_sif_sections_for_portal(sif_template.load_sif_sections())
    if not sections:
        if build_lock_key:
            try:
                cache.delete(build_lock_key)
            except Exception:
                pass
        return None, 'SIF template workbook is missing or has no fillable sections.'

    # Only Personal Info 1–4 print as the portrait admission pack at the
    # start of the full SIF PDF; Mentor Details (workbook page 5) is
    # rendered in the landscape tail with the form-fit design so pages 5
    # onward all share the same look.
    portrait_prefix = admission_views.ADMISSION_SIF_PORTRAIT_PREFIX_KEYS
    omit_first = frozenset(portrait_prefix)
    pdf_sections = sif_template.build_sif_pdf_sections_with_phone_merge(
        sections,
        payload_by_key,
        omit_section_keys=omit_first,
        starting_block_index=len(portrait_prefix),
    )

    tail_base = {
        'student': student,
        'faculty': faculty,
        'dept': dept,
        'generated_at': timezone.now(),
        'pdf_include_cover': False,
    }

    landscape_chunks = _split_into_chunks(pdf_sections, _landscape_chunk_workers())

    def _render_first_five() -> tuple[bytes | None, int]:
        return admission_views.student_sif_admission_first_five_pdf_bytes(
            student, dept, payload_by_key, keys=portrait_prefix
        )

    def _render_landscape_chunk(chunk_sections: list) -> tuple[bytes | None, int]:
        ctx = dict(tail_base)
        ctx['pdf_sections'] = chunk_sections
        html = render_to_string('core/faculty/sif_full_pdf.html', ctx)
        return sif_html_to_pdf_bytes(html)

    # Portrait + every landscape chunk in one pool. xhtml2pdf releases the GIL
    # during ReportLab layout, so threads cut wall-clock substantially.
    workers = max(2, 1 + len(landscape_chunks))
    pdf_first: bytes | None = None
    err_first = 1
    chunk_results: list[tuple[bytes | None, int]] = [(None, 1)] * len(landscape_chunks)

    try:
        with ThreadPoolExecutor(max_workers=workers) as pool:
            f_first = pool.submit(_render_first_five)
            f_chunks = {
                pool.submit(_render_landscape_chunk, ch): i
                for i, ch in enumerate(landscape_chunks)
            }
            pdf_first, err_first = f_first.result()
            for fut in as_completed(f_chunks):
                idx = f_chunks[fut]
                chunk_results[idx] = fut.result()
    except RuntimeError:
        # Interpreter/server shutdown — fall back to sequential.
        pdf_first, err_first = _render_first_five()
        chunk_results = [_render_landscape_chunk(ch) for ch in landscape_chunks]

    pdf_tail_parts: list[bytes] = []
    err_tail = 0
    for data, err in chunk_results:
        if data and not err:
            pdf_tail_parts.append(data)
        else:
            err_tail = max(err_tail, int(err or 1))

    pdf_tail: bytes | None = None
    warning_partial = False
    if pdf_tail_parts and not err_tail:
        pdf_tail = (
            pdf_tail_parts[0]
            if len(pdf_tail_parts) == 1
            else admission_views.merge_pdf_documents(pdf_tail_parts)
        )
    elif pdf_tail_parts:
        # Partial landscape success — still use what we have.
        pdf_tail = (
            pdf_tail_parts[0]
            if len(pdf_tail_parts) == 1
            else admission_views.merge_pdf_documents(pdf_tail_parts)
        )
        err_tail = 0
        warning_partial = True

    warning: str | None = None
    if pdf_first and pdf_tail and not err_first and not err_tail:
        pdf_bytes = admission_views.merge_pdf_documents([pdf_first, pdf_tail])
        if warning_partial:
            warning = (
                'Some landscape sections could not be generated; exporting the '
                'remaining pages.'
            )
    elif pdf_tail and not err_tail:
        pdf_bytes = pdf_tail
        if err_first:
            warning = (
                'Portrait pages 1–5 could not be generated; exporting remaining '
                'sections only.'
            )
    elif pdf_first and not err_first:
        pdf_bytes = pdf_first
        if err_tail:
            warning = (
                'Landscape sections could not be generated; exporting pages 1–5 '
                'only.'
            )
    else:
        if build_lock_key:
            try:
                cache.delete(build_lock_key)
            except Exception:
                pass
        return None, None

    if pdf_bytes and cache_key:
        try:
            cache.set(cache_key, pdf_bytes, SIF_PDF_CACHE_TTL_SECONDS)
        except Exception:
            # Caching failures must never break the actual download.
            pass
        _sif_pdf_disk_cache_set(cache_key, pdf_bytes)
    if build_lock_key:
        try:
            cache.delete(build_lock_key)
        except Exception:
            pass

    return pdf_bytes, warning


def prewarm_sif_full_pdf_async(
    *,
    student,
    dept,
    payload_by_key: dict,
    faculty,
) -> bool:
    """
    Start background pre-generation of full SIF PDF cache.

    Used by the HTML "View SIF" page so Download/Print clicks are faster.
    Returns True when a background warm job was started.
    """
    sig = _student_sif_cache_signature(student)
    cache_key = _sif_pdf_cache_key(student.id, sig)
    if _sif_pdf_get_cached_bytes(cache_key):
        return False

    lock_key = f'{cache_key}::warming'
    lock_acquired = True
    try:
        lock_acquired = bool(cache.add(lock_key, 1, SIF_PDF_PREWARM_LOCK_TTL_SECONDS))
    except Exception:
        lock_acquired = True
    if not lock_acquired:
        return False

    payload = dict(payload_by_key or {})

    def _run() -> None:
        try:
            build_sif_full_pdf_bytes(
                student=student,
                dept=dept,
                payload_by_key=payload,
                faculty=faculty,
                use_cache=True,
            )
        finally:
            try:
                cache.delete(lock_key)
            except Exception:
                pass

    threading.Thread(target=_run, name=f'sif-pdf-prewarm-{student.id}', daemon=True).start()
    return True
