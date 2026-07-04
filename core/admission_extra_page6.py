"""
Admission portal only: extra SIF fields (Page 6).

Data is stored on ``AdmissionSifDraft.payloads[ADMISSION_EXTRA_PAGE6_KEY]`` and is
**not** part of ``ADMISSION_SIF_SECTION_KEYS`` / workbook template — it does not
sync to faculty/admin SIF (``copy_admission_draft_to_student`` ignores this key).

Field labels are taken from ``extra data.xlsx`` (row 5); keys are stable slugs.
"""

from __future__ import annotations

ADMISSION_EXTRA_PAGE6_KEY = 'admission_extra_page6'
# POST/GET cell keys for draft_edit (same pattern as workbook ``field_<key>``).
ADMISSION_EXTRA_PAGE6_CELL_PREFIX = 'x6_'
PAGE6_DEFAULT_NATIONALITY = 'INDIAN'

# Row 5 of extra data.xlsx (columns 1–15). ``help_text`` is the full Excel cell text where useful.
ADMISSION_EXTRA_PAGE6_FIELDS = (
    {'key': 'age', 'label': 'Age', 'help_text': '', 'widget': 'text'},
    {'key': 'place_of_birth', 'label': 'Place of Birth', 'help_text': '', 'widget': 'text'},
    {'key': 'nri', 'label': 'NRI', 'help_text': '', 'widget': 'select', 'choices': (('YES', 'YES'), ('NO', 'NO'))},
    {'key': 'nationality', 'label': 'Nationality', 'help_text': '', 'widget': 'text'},
    {'key': 'mother_tongue', 'label': 'Mother Tongue', 'help_text': '', 'widget': 'text'},
    {
        'key': 'father_first_name',
        'label': 'Father first name',
        'help_text': (
            'First Name = Surname\n(If Father name is Patel Ketanbhai Mohanbahi)\nFirst Name  = Patel\n'
            '(If Father name is Ketanbhai Mohanbahi Patel )\nFirst Name  = Patel'
        ),
        'widget': 'text',
    },
    {
        'key': 'father_middle_name',
        'label': 'Father middle name',
        'help_text': (
            'Middle Name = First Name\n(If Father name is Patel Ketanbhai Mohanbahi)\nMiddle Name  = Ketanbhai\n'
            '(If Father name is Ketanbhai Mohanbahi Patel )\nMiddle Name  = Ketanbhai'
        ),
        'widget': 'text',
    },
    {
        'key': 'father_last_name',
        'label': 'Father last name',
        'help_text': (
            'Last Name = Middle Name\n(If Father name is Patel Ketanbhai Mohanbahi)\nLast Name  = Mohanbhai\n'
            '(If Father name is Ketanbhai Mohanbahi Patel)\nLast Name  = Mohanbhai'
        ),
        'widget': 'text',
    },
    {
        'key': 'mother_first_name',
        'label': 'Mother first name',
        'help_text': (
            'First Name = Surname\n(If Mother name is Patel Hinalben Ketanbhai)\nFirst Name  = Patel\n'
            '(If Mother name is Hinalben Ketanbhai Patel )\nFirst Name  = Patel'
        ),
        'widget': 'text',
    },
    {
        'key': 'mother_middle_name',
        'label': 'Mother middle name',
        'help_text': (
            'Middle Name = First Name\n(If Mother name is Patel Hinalben Ketanbhai)\nMiddle Name  = Hinalben\n'
            '(If Mother name is Hinalben Ketanbhai Patel )\nMiddle Name  = Hinalben'
        ),
        'widget': 'text',
    },
    {
        'key': 'mother_last_name',
        'label': 'Mother last name',
        'help_text': (
            'Last Name = Middle Name\n(If Mother name is Patel Hinalben Ketanbhai)\nLast Name  = Ketanbhai\n'
            '(If Mother name is Hinalben Ketanbhai Patel)\nLast Name  = Ketanbhai'
        ),
        'widget': 'text',
    },
    {
        'key': 'living_status',
        'label': 'Living status',
        'help_text': '',
        'widget': 'select',
        'choices': (
            ('HOME', 'HOME'),
            ('HOSTEL', 'HOSTEL'),
            ('PG', 'PG'),
            ('RELATIVES_HOME', "Relative's Home"),
        ),
    },
    {
        'key': 'transport',
        'label': 'Transport',
        'help_text': '',
        'widget': 'select',
        'choices': (('PUBLIC', 'PUBLIC'), ('PERSONAL', 'Personal'), ('COLLEGE', 'College')),
    },
    {
        'key': 'single_girl_child',
        'label': 'Single girl child',
        'help_text': '',
        'widget': 'select',
        'choices': (('YES', 'YES'), ('NO', 'NO')),
    },
    {
        'key': 'hostel_room_type',
        'label': 'Hostel room type',
        'help_text': '',
        'widget': 'select',
        'choices': (('AC', 'AC'), ('NON-AC', 'NON-AC'), ('NA', 'NA')),
    },
)


def admission_extra_page6_values_from_post(post) -> dict[str, str]:
    """Raw strings from POST (one entry per field key)."""
    out: dict[str, str] = {}
    for spec in ADMISSION_EXTRA_PAGE6_FIELDS:
        k = spec['key']
        ck = f'{ADMISSION_EXTRA_PAGE6_CELL_PREFIX}{k}'
        raw = post.get(f'field_{ck}', '')
        out[k] = raw.strip() if isinstance(raw, str) else str(raw).strip()
    return out


def parse_and_validate_admission_extra_page6_post(
    post,
    *,
    required_cell_keys: set[str] | frozenset[str] | None = None,
) -> tuple[dict[str, str], dict[str, str]]:
    """
    Returns ``(values_by_field_key, errors_by_cell_key)``.
    ``errors`` maps ``x6_<field_key>`` → message; empty dict means valid.
    When ``required_cell_keys`` is set, only those cell keys must be filled.
    Text fields are stored uppercased (max 500 chars).
    """
    errors: dict[str, str] = {}
    data: dict[str, str] = {}
    for spec in ADMISSION_EXTRA_PAGE6_FIELDS:
        k = spec['key']
        ck = f'{ADMISSION_EXTRA_PAGE6_CELL_PREFIX}{k}'
        raw = post.get(f'field_{ck}', '')
        if not isinstance(raw, str):
            raw = str(raw)
        raw_st = raw.strip()
        w = spec.get('widget') or 'text'
        must_fill = required_cell_keys is None or ck in required_cell_keys
        if w == 'select':
            allowed = {pair[0] for pair in spec['choices']}
            if not raw_st:
                if must_fill:
                    errors[ck] = f'Required — please fill this field. ({spec["label"]})'
            elif raw_st not in allowed:
                errors[ck] = f"{spec['label']}: choose a valid option."
            else:
                data[k] = raw_st
        else:
            if not raw_st:
                if must_fill:
                    errors[ck] = f'Required — please fill this field. ({spec["label"]})'
            else:
                data[k] = raw_st[:500].upper()
    return data, errors


def admission_extra_page6_filled_count(values: dict | None) -> int:
    v = dict(values or {})
    if not (v.get('nationality') or '').strip():
        v['nationality'] = PAGE6_DEFAULT_NATIONALITY
    return sum(1 for f in ADMISSION_EXTRA_PAGE6_FIELDS if (v.get(f['key']) or '').strip())


def build_admission_extra_page6_rows(
    values: dict | None,
    *,
    apply_defaults: bool = True,
    required_cell_keys: set[str] | frozenset[str] | None = None,
    most_important_cell_keys: set[str] | frozenset[str] | None = None,
) -> list[dict]:
    """
    Rows compatible with ``templates/core/admission/draft_edit.html`` SIF table loop
    (Sr | label | value), matching pages 1–4 personal layout.

    When ``apply_defaults`` is True, empty nationality is shown/saved-as-default as INDIAN.
    Set False when re-rendering after a failed POST so empty fields stay visible.
    """
    values = dict(values or {})
    if apply_defaults and not (values.get('nationality') or '').strip():
        values['nationality'] = PAGE6_DEFAULT_NATIONALITY
    rows: list[dict] = []
    for i, spec in enumerate(ADMISSION_EXTRA_PAGE6_FIELDS, start=1):
        fk = spec['key']
        val = str(values.get(fk) or '')
        label = spec['label']
        help_t = (spec.get('help_text') or '').strip()
        label_td = f'{label}\n{help_t}' if help_t else label
        w = spec.get('widget') or 'text'
        multiline = w == 'textarea'
        cap = 2000 if multiline else 500
        ck = f'{ADMISSION_EXTRA_PAGE6_CELL_PREFIX}{fk}'
        select_options = list(spec['choices']) if w == 'select' else None
        value_cell = {
            'skip': False,
            'editable': True,
            'has_border': True,
            'text': val,
            'value': val,
            'key': ck,
            'colspan': 1,
            'rowspan': 1,
            'c': 3,
            'multiline': multiline,
            'maxlength': cap,
            'textarea_rows': 4,
            'required': required_cell_keys is not None and ck in required_cell_keys,
            'most_important': bool(most_important_cell_keys and ck in most_important_cell_keys),
            'widget': w,
            'select_options': select_options,
        }
        rows.append(
            {
                'cells': [
                    {
                        'skip': False,
                        'editable': False,
                        'has_border': True,
                        'text': str(i),
                        'colspan': 1,
                        'rowspan': 1,
                        'c': 1,
                        'key': None,
                    },
                    {
                        'skip': False,
                        'editable': False,
                        'has_border': True,
                        'text': label_td,
                        'colspan': 1,
                        'rowspan': 1,
                        'c': 2,
                        'key': None,
                        'label_pre_wrap': bool(help_t),
                    },
                    value_cell,
                ],
            }
        )
    return rows


ADMISSION_EXTRA_PAGE6_NAV_HEADING = 'EXTRA INFORMATION (Page 6)'
ADMISSION_EXTRA_PAGE6_NAV_LABEL = 'Extra information'
