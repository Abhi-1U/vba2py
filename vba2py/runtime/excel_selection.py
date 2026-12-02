"""Rectangle operations for Excel ranges and SpecialCells selections."""

from bisect import bisect_left
from collections import defaultdict
from copy import copy
from datetime import date, time, timedelta
from decimal import Decimal
from itertools import groupby, product

from openpyxl.cell.cell import MergedCell
from openpyxl.utils import column_index_from_string

from .errors import VBAError
from .values import EMPTY, MISSING, ErrorValue, integer

MAX_ROW = 1048576
MAX_COLUMN = 16384

XL_ALL_FORMAT_CONDITIONS, XL_SAME_FORMAT_CONDITIONS = -4172, -4173
XL_ALL_VALIDATION, XL_SAME_VALIDATION = -4174, -4175
XL_BLANKS, XL_CONSTANTS, XL_FORMULAS = 4, 2, -4123
XL_COMMENTS, XL_LAST_CELL, XL_VISIBLE = -4144, 11, 12
XL_NUMBERS, XL_TEXT, XL_LOGICAL, XL_ERRORS = 1, 2, 4, 16

SELECTION_CONSTANTS = {
    "xlcelltypeallformatconditions": XL_ALL_FORMAT_CONDITIONS,
    "xlcelltypesameformatconditions": XL_SAME_FORMAT_CONDITIONS,
    "xlcelltypeallvalidation": XL_ALL_VALIDATION,
    "xlcelltypesamevalidation": XL_SAME_VALIDATION,
    "xlcelltypeblanks": XL_BLANKS, "xlcelltypeconstants": XL_CONSTANTS,
    "xlcelltypeformulas": XL_FORMULAS, "xlcelltypecomments": XL_COMMENTS,
    "xlcelltypelastcell": XL_LAST_CELL, "xlcelltypevisible": XL_VISIBLE,
    "xlnumbers": XL_NUMBERS, "xltextvalues": XL_TEXT, "xllogical": XL_LOGICAL, "xlerrors": XL_ERRORS,
}


def contains(rect, row, col):
    top, left, bottom, right = rect
    return top <= row <= bottom and left <= col <= right


def overlap(first, second):
    top, left = max(first[0], second[0]), max(first[1], second[1])
    bottom, right = min(first[2], second[2]), min(first[3], second[3])
    return (top, left, bottom, right) if top <= bottom and left <= right else None


def intersect_rects(first, second):
    return [intersection for a in first for b in second if (intersection := overlap(a, b)) is not None]


def _subtract(rect, removed):
    intersection = overlap(rect, removed)
    if intersection is None:
        yield rect
        return
    top, left, bottom, right = rect
    a, b, c, d = intersection
    if top < a:
        yield top, left, a - 1, right
    if left < b:
        yield a, left, c, b - 1
    if right > d:
        yield a, d + 1, c, right
    if bottom > c:
        yield c + 1, left, bottom, right


def _coalesce(rects, axis):
    other = 1 - axis
    groups = defaultdict(list)
    for index, rect in enumerate(rects):
        groups[rect[other], rect[other + 2]].append((rect[axis], rect[axis + 2], index))
    merged = []
    for (cross_start, cross_end), spans in groups.items():
        start, end, index = (current := sorted(spans))[0]
        for left, right, order in current[1:]:
            if left == end + 1:
                end, index = right, min(index, order)
            else:
                merged.append((index, (start, cross_start, end, cross_end)))
                start, end, index = left, right, order
        merged.append((index, (start, cross_start, end, cross_end)))
    return [rect if axis == 0 else (rect[1], rect[0], rect[3], rect[2]) for _, rect in sorted(merged)]


def union_rects(rectangles):
    """Remove overlaps and merge adjacent rectangles without expanding to cells."""
    result = []
    for rect in rectangles:
        pieces = [rect]
        for existing in result:
            pieces = [remaining for piece in pieces for remaining in _subtract(piece, existing)]
            if not pieces:
                break
        result.extend(pieces)
    return _coalesce(_coalesce(result, 1), 0)


def _gaps(start, end, exclusions):
    for left, right in sorted(exclusions):
        if right < start:
            continue
        if left > end:
            break
        if start < left:
            yield start, left - 1
        start = max(start, right + 1)
    if start <= end:
        yield start, end


def _rects_from_positions(positions):
    runs = []
    for row, cells in groupby(sorted(positions), key=lambda position: position[0]):
        columns = [col for _, col in cells]
        for _, group in groupby(enumerate(columns), key=lambda pair: pair[1] - pair[0]):
            span = [col for _, col in group]
            runs.append((row, span[0], row, span[-1]))
    return _coalesce(runs, 0)


def _blank_rects(rects, cells):
    result = []
    for top, left, bottom, right in rects:
        by_row = defaultdict(list)
        for (row, col), cell in cells.items():
            if top <= row <= bottom and left <= col <= right and (cell.value is not None or isinstance(cell, MergedCell)):
                by_row[row].append((col, col))
        start = top
        for row in sorted(by_row):
            if start < row:
                result.append((start, left, row - 1, right))
            result.extend((row, a, row, b) for a, b in _gaps(left, right, by_row[row]))
            start = row + 1
        if start <= bottom:
            result.append((start, left, bottom, right))
    return _coalesce(result, 0)


def _visible_rects(rects, raw):
    hidden_rows = [(index, index) for index, dimension in raw.row_dimensions.items() if dimension.hidden]
    hidden_cols = [(dimension.min, dimension.max) for dimension in raw.column_dimensions.values()
                   if dimension.hidden and dimension.min is not None and dimension.max is not None]
    # In-memory column dimensions can have no min/max until the workbook is saved.
    hidden_cols.extend((index, index) for key, dimension in raw.column_dimensions.items()
                       if dimension.hidden and dimension.min is None
                       for index in (column_index_from_string(key),))
    return [(a, b, c, d) for top, left, bottom, right in rects
            for (a, c), (b, d) in product(_gaps(top, bottom, hidden_rows), _gaps(left, right, hidden_cols))]


def rect_size(rect):
    top, left, bottom, right = rect
    return (bottom - top + 1) * (right - left + 1)


def positions(rects):
    for top, left, bottom, right in rects:
        for row in range(top, bottom + 1):
            for col in range(left, right + 1):
                yield row, col


def existing_positions(rects, cells):
    if len(rects) > 1 and sum(map(rect_size, rects)) <= len(cells):
        return (position for position in positions(rects) if position in cells)
    return (position for position in cells if any(contains(rect, *position) for rect in rects))


def current_region(raw, row, col):
    if raw.protection.sheet:
        raise VBAError(1004, "CurrentRegion is unavailable on a protected worksheet")
    rows, cols = defaultdict(list), defaultdict(list)
    for (r, c), cell in raw._cells.items():
        if cell.value is not None:
            rows[r].append(c)
            cols[c].append(r)
    for index in (rows, cols):
        for values in index.values():
            values.sort()

    def occupied(index, axis, first, last):
        values = index.get(axis, ())
        position = bisect_left(values, first)
        return position < len(values) and values[position] <= last

    top = bottom = row
    left = right = col
    while True:
        previous = (top, left, bottom, right)
        while occupied(rows, top - 1, left - 1, right + 1):
            top -= 1
        while occupied(rows, bottom + 1, left - 1, right + 1):
            bottom += 1
        while occupied(cols, left - 1, top - 1, bottom + 1):
            left -= 1
        while occupied(cols, right + 1, top - 1, bottom + 1):
            right += 1
        if previous == (top, left, bottom, right):
            return previous


def _metadata_rects(raw, kind, anchor):
    if kind in {XL_ALL_VALIDATION, XL_SAME_VALIDATION}:
        items = []
        for rule in raw.data_validations.dataValidation:
            settings = copy(rule)
            settings.sqref = ""
            items.append((rule.sqref, settings))
    else:
        items = [(rule.sqref, raw.conditional_formatting[rule]) for rule in raw.conditional_formatting]
    shapes = [([(r.min_row, r.min_col, r.max_row, r.max_col) for r in ranges.ranges], settings)
              for ranges, settings in items]
    if kind not in {XL_SAME_VALIDATION, XL_SAME_FORMAT_CONDITIONS}:
        return union_rects(rect for rectangles, _ in shapes for rect in rectangles)

    grouped = []
    for rectangles, settings in shapes:
        match = next((known for value, known in grouped if value == settings), None)
        if match is None:
            grouped.append((settings, rectangles))
        else:
            match.extend(rectangles)
    selected, other = [], []
    for _, rectangles in grouped:
        target = selected if any(contains(rect, *anchor) for rect in rectangles) else other
        target.append(union_rects(rectangles))
    if not selected:
        return []
    matching = selected[0]
    for rectangles in selected[1:]:
        matching = intersect_rects(matching, rectangles)
    for rectangles in other:
        for rect in rectangles:
            matching = [piece for candidate in matching for piece in _subtract(candidate, rect)]
    return matching


def _value_flag(value, cell_type):
    if isinstance(value, ErrorValue) or cell_type == "e":
        return XL_ERRORS
    if isinstance(value, bool):
        return XL_LOGICAL
    if isinstance(value, (int, float, Decimal, date, time, timedelta)):
        return XL_NUMBERS
    if isinstance(value, str):
        return XL_TEXT
    return 0


def special_cells(raw, rects, anchor, kind, value, read):
    cells = raw._cells
    used = (raw.min_row, raw.min_column, raw.max_row, raw.max_column)
    if kind == XL_LAST_CELL:
        row, col = used[2:]
        return [(row, col, row, col)]
    if kind == XL_VISIBLE:
        return _visible_rects(rects, raw)
    if kind in {XL_ALL_FORMAT_CONDITIONS, XL_ALL_VALIDATION, XL_SAME_FORMAT_CONDITIONS, XL_SAME_VALIDATION}:
        return intersect_rects(rects, _metadata_rects(raw, kind, anchor))
    if kind == XL_BLANKS:
        return _blank_rects(intersect_rects(rects, [used]), cells)
    if kind not in {XL_CONSTANTS, XL_FORMULAS, XL_COMMENTS}:
        raise VBAError(1004, "Unsupported SpecialCells type")
    mask = integer(value) if value is not MISSING and kind != XL_COMMENTS else None
    if mask is not None and (mask < 1 or mask & ~(XL_NUMBERS | XL_TEXT | XL_LOGICAL | XL_ERRORS)):
        raise VBAError(1004, "Invalid SpecialCells value mask")

    def matches(cell, position):
        if kind == XL_COMMENTS:
            return cell.comment is not None
        if cell.value is None or (cell.data_type == "f") != (kind == XL_FORMULAS):
            return False
        if mask is None:
            return True
        result = read(*position) if kind == XL_FORMULAS else cell.value
        return result is not EMPTY and bool(mask & _value_flag(result, cell.data_type))

    return _rects_from_positions(pos for pos in existing_positions(rects, cells) if matches(cells[pos], pos))
