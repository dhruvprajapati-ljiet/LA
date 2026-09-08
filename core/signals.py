from django.db.backends.signals import connection_created
from django.db.models.signals import post_delete, post_save
from django.dispatch import receiver
import logging
import os

from .models import (
    ExtraLecture,
    Faculty,
    FacultyAttendance,
    FacultyCombineDrCache,
    FacultyDepartmentMembership,
)

logger = logging.getLogger(__name__)


@receiver(post_save, sender=Faculty)
def faculty_sync_primary_department_membership(sender, instance, **kwargs):
    """Ensure Faculty.department always has a membership row."""
    if not instance.department_id:
        return
    FacultyDepartmentMembership.objects.get_or_create(
        faculty_id=instance.pk,
        department_id=instance.department_id,
    )
    if instance.portal_canonical_id:
        FacultyDepartmentMembership.objects.get_or_create(
            faculty_id=instance.portal_canonical_id,
            department_id=instance.department_id,
        )


@receiver(post_delete, sender=FacultyAttendance)
def faculty_attendance_delete_combine_cache(sender, instance, **kwargs):
    dept = getattr(instance.batch, 'department', None)
    slot_raw = instance.lecture_slot
    slot = (slot_raw or '').strip()
    batch_ids = None
    if dept and slot:
        ex = ExtraLecture.objects.filter(
            date=instance.date, batch_id=instance.batch_id, linked_group_id__isnull=False
        ).first()
        if ex and (ex.time_slot or '').strip() == slot:
            bids = sorted(
                {
                    bid
                    for bid in ExtraLecture.objects.filter(
                        date=instance.date,
                        linked_group_id=ex.linked_group_id,
                        time_slot=ex.time_slot,
                        batch__department=dept,
                    ).values_list('batch_id', flat=True)
                }
            )
            if len(bids) > 1:
                batch_ids = bids
    if batch_ids:
        FacultyCombineDrCache.objects.filter(
            faculty_id=instance.faculty_id,
            date=instance.date,
            batch_id__in=batch_ids,
            lecture_slot=slot_raw,
        ).delete()
    else:
        FacultyCombineDrCache.objects.filter(
            faculty_id=instance.faculty_id,
            date=instance.date,
            batch_id=instance.batch_id,
            lecture_slot=slot_raw,
        ).delete()


@receiver(connection_created)
def sqlite_connection_pragmas(sender, connection, **kwargs):
    """
    SQLite connection tuning.

    Default journal_mode=DELETE (not WAL). WAL + multiple PythonAnywhere web
    workers has repeatedly corrupted live db.sqlite3 (zeroed header).
    Override with SQLITE_JOURNAL_MODE=WAL only if you know you need it.
    """
    if connection.vendor != 'sqlite':
        return
    mode = (os.environ.get('SQLITE_JOURNAL_MODE') or 'DELETE').strip().upper()
    if mode not in ('DELETE', 'TRUNCATE', 'PERSIST', 'MEMORY', 'WAL', 'OFF'):
        mode = 'DELETE'
    sync = (os.environ.get('SQLITE_SYNCHRONOUS') or 'FULL').strip().upper()
    if sync not in ('OFF', 'NORMAL', 'FULL', 'EXTRA'):
        sync = 'FULL'
    try:
        with connection.cursor() as cursor:
            cursor.execute(f'PRAGMA journal_mode={mode};')
            cursor.execute(f'PRAGMA synchronous={sync};')
            cursor.execute('PRAGMA busy_timeout=60000;')
            cursor.execute('PRAGMA foreign_keys=ON;')
    except Exception as exc:  # noqa: BLE001
        # Never crash the whole web worker on a bad/corrupt file during connect hooks.
        logger.exception('SQLite pragma setup failed: %s', exc)
