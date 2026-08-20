"""Remove supervision duties that were imported for standby (SB) faculty rows."""
import re

from django.db import migrations


def _norm(s) -> str:
    if s is None:
        return ''
    return re.sub(r'\s+', ' ', str(s).strip()).upper()


def _is_standby_supervision_entry(faculty_name, faculty_initial) -> bool:
    si = re.sub(r'[\s.]', '', _norm(faculty_initial))
    if si == 'SB':
        return True
    fn = _norm(faculty_name)
    compact = re.sub(r'[\s.]', '', fn)
    if compact == 'SB':
        return True
    if re.match(r'^[\(\[]?\s*SB(\s|[.\)\]\-]|$)', fn):
        return True
    return False


def remove_standby_supervision_duties(apps, schema_editor):
    SupervisionDuty = apps.get_model('core', 'SupervisionDuty')
    Faculty = apps.get_model('core', 'Faculty')
    to_delete: list[int] = []
    for duty in SupervisionDuty.objects.all().iterator():
        if _is_standby_supervision_entry(duty.faculty_name_raw, duty.faculty_short_raw):
            to_delete.append(duty.pk)
            continue
        if duty.faculty_id:
            fac = Faculty.objects.filter(pk=duty.faculty_id).first()
            if fac and _is_standby_supervision_entry(fac.full_name, fac.short_name):
                to_delete.append(duty.pk)
                continue
        if duty.original_faculty_id:
            orig = Faculty.objects.filter(pk=duty.original_faculty_id).first()
            if orig and _is_standby_supervision_entry(orig.full_name, orig.short_name):
                to_delete.append(duty.pk)
    if to_delete:
        SupervisionDuty.objects.filter(pk__in=to_delete).delete()


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0111_paper_duty_proxy_fields'),
    ]

    operations = [
        migrations.RunPython(remove_standby_supervision_duties, migrations.RunPython.noop),
    ]
