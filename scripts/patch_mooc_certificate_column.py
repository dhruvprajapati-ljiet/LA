"""
One-off workbook patch: add column I « Course certificate » on sheet « 31 mooc U ».

Run from repo root:
    python scripts/patch_mooc_certificate_column.py
"""
from __future__ import annotations

from copy import copy
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Border, Side


def main() -> None:
    root = Path(__file__).resolve().parent.parent
    path = root / 'SIF 2025_9-JUL-25.xlsx'
    wb = load_workbook(path)
    ws = wb['31 mooc U']
    ws.insert_cols(9)
    ws.unmerge_cells('A1:H1')
    ws.merge_cells('A1:I1')
    ws['I2'] = 'Course certificate'
    src = ws['H2']
    dst = ws['I2']
    dst.font = copy(src.font)
    dst.fill = copy(src.fill)
    dst.alignment = copy(src.alignment)
    dst.border = copy(src.border)
    thin = Side(style='medium')
    grid = Border(left=thin, right=thin, top=thin, bottom=thin)
    for r in range(3, 11):
        ws.cell(r, 9).border = grid
    wb.save(path)
    print('Updated', path)


if __name__ == '__main__':
    main()
