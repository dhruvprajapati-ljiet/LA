"""SIF Data Management access password (institute default + optional department override)."""

from __future__ import annotations

from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from core.models import Department


def institute_sif_data_management_password_hash() -> str:
    from core.models import InstituteSifDataManagementSetting

    return (InstituteSifDataManagementSetting.get_singleton().access_password_hash or '').strip()


def sif_data_management_password_hash_for_department(dept: Department | None) -> str:
    """Department override if set, otherwise institute-wide default."""
    if dept:
        h = (getattr(dept, 'sif_data_management_password_hash', None) or '').strip()
        if h:
            return h
    return institute_sif_data_management_password_hash()


def sif_data_management_session_key(dept_id: int) -> str:
    return f'sif_data_mgmt_unlock_dept_{int(dept_id)}'
