"""
SQLite often raises OperationalError: database is locked under concurrent writes.
Retry short write blocks so bulk SIF operations fail less often in dev (and light SQLite prod).
"""
from __future__ import annotations

import time as pytime

from django.db.utils import OperationalError


def retry_on_sqlite_lock(fn, *, attempts: int = 4, base_sleep_s: float = 0.15):
    """Retry ``fn()`` when SQLite returns database/table locked."""
    last_exc = None
    for i in range(max(1, attempts)):
        try:
            return fn()
        except OperationalError as exc:
            msg = str(exc).lower()
            if 'database is locked' not in msg and 'database table is locked' not in msg:
                raise
            last_exc = exc
            if i >= attempts - 1:
                break
            pytime.sleep(base_sleep_s * (i + 1))
    if last_exc:
        raise last_exc


def student_sif_record_update_or_create_retry(
    *,
    student,
    section_key,
    defaults,
    attempts: int = 12,
    base_sleep_s: float = 0.2,
) -> None:
    """``StudentSifRecord.objects.update_or_create`` with SQLite lock retries."""
    from core.models import StudentSifRecord

    def _save():
        StudentSifRecord.objects.update_or_create(
            student=student,
            section_key=section_key,
            defaults=defaults,
        )

    retry_on_sqlite_lock(_save, attempts=attempts, base_sleep_s=base_sleep_s)


def student_sif_queryset_delete_retry(qs, *, attempts: int = 12, base_sleep_s: float = 0.2):
    """Run ``QuerySet.delete()`` with SQLite lock retries. Returns the same tuple as ``delete()``."""

    def _run():
        return qs.delete()

    return retry_on_sqlite_lock(_run, attempts=attempts, base_sleep_s=base_sleep_s)
