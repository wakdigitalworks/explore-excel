"""
Final formatting pass over the template downloads in public/downloads.

Run it after build-templates.js and after any hand edit to a template:

    python3 scripts/polish-templates.py public/downloads/*.xlsx

It does three things, the same way on every sheet:

1. Gives every left- or right-aligned cell a one-character indent, so text and
   numbers never touch the cell border.
2. Aligns cells left on "General" alignment explicitly: text left, numbers and
   dates right.
3. Widens any column whose text or numbers would be cut off by the cell next to
   it (or show as ###), allowing for the indent.

openpyxl does not keep the cached results of formulas, so open and save each
file once in Excel (or recalculate it with LibreOffice) before publishing.
"""
import math
import sys
from copy import copy

import openpyxl
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.dimensions import ColumnDimension

MAX_WIDTH = 40


def col_width(ws, c):
    d = ws.column_dimensions.get(get_column_letter(c))
    return d.width if d is not None and d.width else 8.43


def is_date_format(fmt):
    import re
    bare = re.sub(r'"[^"]*"|\\.|\[[^\]]*\]', '', (fmt or '').split(';')[0]).lower()
    return bool(re.search(r'[dmy]', bare)) and 'general' not in bare


def has_left_border(cell):
    return bool(cell.border and cell.border.left and cell.border.left.style)


def shown(v, fmt):
    """The text a value shows as, near enough for sizing."""
    if isinstance(v, bool):
        return 'FALSE'
    if isinstance(v, (int, float)):
        fmt = fmt or 'General'
        if '%' in fmt:
            return f'{v * 100:.1f}%'
        if is_date_format(fmt):
            # As long as the date pattern itself, e.g. dd-mmm-yy is 9 wide.
            pattern = fmt.split(';')[0].replace('\\', '').replace('"', '')
            pattern = pattern.split(']')[-1]
            return 'M' * len(pattern.replace('mmmm', 'mmmmmmmmm'))
        dec = 2 if '0.00' in fmt else 0
        s = f'{abs(v):,.{dec}f}' if (',' in fmt or '#' in fmt) else f'{abs(v):.{dec}f}'
        return f'({s})' if v < 0 else s + ' '
    if hasattr(v, 'year'):
        return shown(1.0, fmt if is_date_format(fmt) else 'mmm d, yyyy')
    return str(v)


def text_width(s, font):
    size = (font.sz or 10) / 10
    bold = 1.1 if font.b else 1.0
    return len(s) * 0.95 * size * bold


def ungroup_columns(ws):
    """openpyxl reads <col min=3 max=15> as one entry under C; split it so each
    column can be sized on its own without overlapping ranges."""
    for key, dim in list(ws.column_dimensions.items()):
        lo, hi = dim.min or 0, dim.max or 0
        if not lo or hi <= lo:
            continue
        for i in range(lo, hi + 1):
            letter = get_column_letter(i)
            new = ColumnDimension(ws, index=letter, width=dim.width, hidden=dim.hidden,
                                  outlineLevel=dim.outlineLevel, collapsed=dim.collapsed,
                                  customWidth=dim.customWidth)
            new._style = copy(dim._style)
            new.min = new.max = i
            ws.column_dimensions[letter] = new


def polish(path):
    wb = openpyxl.load_workbook(path)
    values = openpyxl.load_workbook(path, data_only=True)
    for ws in wb:
        vs = values[ws.title]
        ungroup_columns(ws)
        covered, anchors = set(), {}
        for rg in ws.merged_cells.ranges:
            anchors[(rg.min_row, rg.min_col)] = rg
            for r in range(rg.min_row, rg.max_row + 1):
                for c in range(rg.min_col, rg.max_col + 1):
                    if (r, c) != (rg.min_row, rg.min_col):
                        covered.add((r, c))
        need = {}
        for row in ws.iter_rows():
            for cell in row:
                key = (cell.row, cell.column)
                if key in covered:
                    continue
                if col_width(ws, cell.column) < 4:
                    continue  # narrow grid columns (day or Gantt cells) keep their layout
                cached = vs.cell(cell.row, cell.column).value
                value = cell.value
                is_formula = isinstance(value, str) and value.startswith('=')
                shown_value = cached if is_formula else value
                al = cell.alignment
                h = al.horizontal
                if h in (None, 'general'):
                    if shown_value is None or shown_value == '':
                        if is_formula and cell.number_format not in ('General', '@'):
                            h = 'right'
                        elif not is_formula and not has_left_border(cell) and not cell.fill.fill_type:
                            h = None
                        else:
                            h = 'left' if cell.number_format in ('General', '@') else 'right'
                    elif isinstance(shown_value, (int, float)) or hasattr(shown_value, 'year'):
                        h = 'right'
                    else:
                        h = 'left'
                if h in ('left', 'right'):
                    cell.alignment = Alignment(
                        horizontal=h, vertical=al.vertical, wrap_text=al.wrap_text,
                        shrink_to_fit=al.shrink_to_fit, indent=max(1, al.indent or 0),
                        text_rotation=al.text_rotation)
                # Will it be cut off?
                if shown_value is None or shown_value == '' or al.wrap_text:
                    continue
                if key in anchors:
                    continue  # a merged title sizes itself across its range
                s = shown(shown_value, cell.number_format)
                w = text_width(s, cell.font) + 2.5
                if isinstance(shown_value, (int, float)) or hasattr(shown_value, 'year'):
                    need[cell.column] = max(need.get(cell.column, 0), w)
                    continue
                nxt = ws.cell(cell.row, cell.column + 1)
                blocked = (nxt.value not in (None, '')) or h in ('right', 'center') \
                    or has_left_border(nxt) or (nxt.fill.fill_type and nxt.fill.fgColor.rgb != cell.fill.fgColor.rgb)
                if blocked and w <= MAX_WIDTH:
                    need[cell.column] = max(need.get(cell.column, 0), w)
                elif not blocked:
                    # Text that runs on over empty cells: make sure it ends
                    # before the next filled or bordered cell, or say so.
                    room, c = col_width(ws, cell.column), cell.column + 1
                    while room < w:
                        n = ws.cell(cell.row, c)
                        if (n.value not in (None, '')) or has_left_border(n) or \
                                (n.fill.fill_type and n.fill.fgColor.rgb != cell.fill.fgColor.rgb):
                            print(f'  CHECK {path.split("/")[-1]} {ws.title}!{cell.coordinate}: '
                                  f'"{s[:40]}" runs into {n.coordinate}')
                            break
                        room += col_width(ws, c)
                        c += 1
                        if c > cell.column + 30:
                            break
        for c, w in need.items():
            old = col_width(ws, c)
            if w > old + 0.2:
                ws.column_dimensions[get_column_letter(c)].width = math.ceil(w)
                print(f'  {path.split("/")[-1]} {ws.title} column {get_column_letter(c)}: '
                      f'{old:.1f} -> {math.ceil(w)}')
    wb.save(path)


if __name__ == '__main__':
    for p in sys.argv[1:]:
        polish(p)
