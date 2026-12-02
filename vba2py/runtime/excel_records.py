"""Sorting and duplicate removal for rectangular worksheet data."""

from copy import copy
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from decimal import Decimal

from openpyxl.cell.cell import MergedCell

from .arrays import VBAArray
from .errors import VBAError
from .values import EMPTY, EPOCH, MISSING, ErrorValue, date_serial, integer, numeric, string, truth

XL_GUESS, XL_YES, XL_NO = 0, 1, 2
XL_ASCENDING, XL_DESCENDING = 1, 2
XL_SORT_COLUMNS, XL_SORT_ROWS = 1, 2
XL_SORT_NORMAL, XL_SORT_TEXT_AS_NUMBERS = 0, 1

RECORD_CONSTANTS = {
    "xlguess": XL_GUESS, "xlyes": XL_YES, "xlno": XL_NO,
    "xlascending": XL_ASCENDING, "xldescending": XL_DESCENDING,
    "xlsortcolumns": XL_SORT_COLUMNS, "xlsortrows": XL_SORT_ROWS,
    "xlsortnormal": XL_SORT_NORMAL, "xlsorttextasnumbers": XL_SORT_TEXT_AS_NUMBERS,
    "xlpinyin": 1, "xlstroke": 2,
}


def option(value, allowed, name):
    result = integer(value)
    if result not in allowed:
        raise VBAError(1004, f"Unsupported {name} option")
    return result


def sequence(value, name):
    if isinstance(value, VBAArray) and value.bounds is not None and len(value.bounds) == 1:
        return list(value)
    if isinstance(value, (tuple, list)):
        return list(value)
    raise VBAError(1004, f"{name} requires a one-dimensional array")


def value_domain(value, *, match_case=False, text_as_numbers=False):
    """A sortable type group and comparable payload for worksheet values."""
    if value is EMPTY or value == "":
        return 4, ""
    if isinstance(value, bool):
        return 2, value
    if isinstance(value, ErrorValue):
        return 3, value.code
    if isinstance(value, datetime):
        return 0, date_serial(value)
    if isinstance(value, date):
        return 0, (value - EPOCH.date()).days
    if isinstance(value, time):
        return 0, (value.hour * 3600 + value.minute * 60 + value.second + value.microsecond / 1e6) / 86400
    if isinstance(value, timedelta):
        return 0, value.total_seconds() / 86400
    if isinstance(value, (int, float, Decimal)):
        return 0, value
    text = string(value)
    if text_as_numbers:
        try:
            return 0, numeric(text, exact=True)
        except VBAError as error:
            if error.number not in {6, 13}:
                raise
    return 1, text if match_case else text.casefold()


def _header_present(header, rows):
    header = option(header, {XL_NO, XL_YES, XL_GUESS}, "Header")
    if header != XL_GUESS:
        return header == XL_YES
    if len(rows) < 2:
        return False
    return any(value_domain(first)[0] == 1 and value_domain(second)[0] == 0
               for first, second in zip(rows[0], rows[1]))


@dataclass(frozen=True)
class CellState:
    value: object
    kind: str | None
    style: object
    note: object
    link: object
    cached: object = EMPTY


_CLEAR_CELL = CellState(None, None, None, None, None)


def read_cell(area, row, column):
    cell = area.Parent._raw._cells.get((row, column))
    if cell is None:
        return _CLEAR_CELL
    if isinstance(cell, MergedCell):
        raise VBAError(1004, "Cannot move cells in a merged range")
    if isinstance(cell.value, str) or cell.data_type != "f":
        value = cell.value
    else:
        # Existing OOXML formula objects carry range metadata that cannot be moved safely.
        raise VBAError(1004, "Moving array formulas or data table formulas is unsupported")
    cached = area._read(row, column) if cell.data_type == "f" else EMPTY
    return CellState(value, cell.data_type, cell._style, copy(cell.comment), copy(cell.hyperlink), cached)


def write_cell(area, row, col, state):
    cell = area.Parent._raw._cells.get((row, col))
    if cell is None and state is _CLEAR_CELL:
        return
    if cell is None:
        cell = area._cell(row, col)
    area._store_cell(cell, state.value, state.kind, cached=state.cached)
    # These moves stay within a worksheet, so its style table is shared.
    cell._style = state.style
    cell.comment = copy(state.note)
    cell.hyperlink = copy(state.link)


def preflight_cells(area, coordinates):
    raw = area.Parent._raw
    if any(isinstance(raw._cells.get(coordinate), MergedCell) for coordinate in coordinates):
        raise VBAError(1004, "Cannot change part of a merged cell")


def _grid(area, by_rows):
    if by_rows:
        return [[(row, col) for col in range(area.Column, area._right + 1)]
                for row in range(area.Row, area._bottom + 1)]
    return [[(row, col) for row in range(area.Row, area._bottom + 1)]
            for col in range(area.Column, area._right + 1)]


def _sort_key(area, specifier, by_rows, header):
    if specifier is MISSING:
        return 0
    try:
        key = area.Parent.Range(specifier)
    except VBAError as error:
        if error.number != 1004 or not isinstance(specifier, str):
            raise
    else:
        key._require_single_area("Sort key")
        if key.Parent is not area.Parent:
            raise VBAError(1004, "Sort key must be on the same worksheet")
        offset = key.Column - area.Column if by_rows else key.Row - area.Row
        count = area._width if by_rows else area._bottom - area.Row + 1
        if 0 <= offset < count:
            return offset
    if isinstance(specifier, str):
        name = specifier.casefold()
        for index, value in enumerate(header):
            if isinstance(value, str) and value.casefold() == name:
                return index
    raise VBAError(1004, f"Invalid sort key {specifier!r}")


def _table_data(area, header):
    """Use worksheet data rows for a full-table operation and retain table metadata."""
    table = area.ListObject
    if table is None:
        return area, header, None
    whole = table.Range
    if whole._rects == area._rects:
        header = XL_YES if table.HeaderRowRange is not None else XL_NO
        if table.ShowTotals:
            area = area.Resize(area.Rows.Count - 1)
        return area, header, table
    body = table.DataBodyRange
    return area, header, table if body is not None and body._rects == area._rects else None


def sort_range(area, keys, orders, data_options, header, match_case, orientation, custom, sort_method, sort_type):
    area._require_single_area("Sort")
    if area.CountLarge == 1:
        table = area.ListObject
        area = table.Range if table is not None else area.CurrentRegion
    area._check_materialization()
    if sort_type is not MISSING or custom is not MISSING and integer(custom) != 1 or integer(sort_method) != 1:
        raise VBAError(1004, "Sort supports standard worksheet ordering")
    by_rows = option(orientation, {XL_SORT_ROWS, XL_SORT_COLUMNS}, "Sort.Orientation") == XL_SORT_ROWS
    if by_rows:
        area, header, _ = _table_data(area, header)
    elif area.ListObject is not None:
        raise VBAError(1004, "Sort columns outside an Excel table")
    coordinates = _grid(area, by_rows)
    first_rows = [[area._read(*pos) for pos in record] for record in coordinates[:2]]
    start = int(_header_present(header, first_rows))
    settings = []
    for index, (key, order, data) in enumerate(zip(keys, orders, data_options)):
        if index and key is MISSING:
            continue
        offset = _sort_key(area, key, by_rows, first_rows[0])
        descending = option(order, {XL_ASCENDING, XL_DESCENDING}, "Sort order") == XL_DESCENDING
        text_as_numbers = option(data, {XL_SORT_NORMAL, XL_SORT_TEXT_AS_NUMBERS}, "Sort.DataOption") == XL_SORT_TEXT_AS_NUMBERS
        settings.append((offset, descending, text_as_numbers))

    permutation = list(range(start, len(coordinates)))
    case_sensitive = truth(match_case)
    for offset, descending, text_as_numbers in reversed(settings):
        rank = {index: value_domain(area._read(*coordinates[index][offset]), match_case=case_sensitive,
                                    text_as_numbers=text_as_numbers) for index in permutation}
        nonblank, blank = [], []
        for index in permutation:
            (blank if rank[index][0] == 4 else nonblank).append(index)
        permutation = sorted(nonblank, key=rank.__getitem__, reverse=descending) + blank

    moves = [(target, source) for target, source in enumerate(permutation, start) if target != source]
    if not moves:
        return
    area.Parent._filters.prepare()
    preflight_cells(area, (pos for target, _ in moves for pos in coordinates[target]))
    snapshot = [[read_cell(area, *pos) for pos in coordinates[source]] for _, source in moves]
    for (target, _), record in zip(moves, snapshot):
        for (row, col), state in zip(coordinates[target], record):
            write_cell(area, row, col, state)
    area.Parent._filters.refresh()


def remove_duplicates(area, columns, header):
    area._require_single_area("RemoveDuplicates")
    area._check_materialization()
    area, header, table = _table_data(area, header)
    columns = sequence(columns, "RemoveDuplicates.Columns") if isinstance(columns, (VBAArray, list, tuple)) else [columns]
    offsets = [integer(value) - 1 for value in columns]
    if not offsets or any(not 0 <= index < area._width for index in offsets):
        raise VBAError(1004, "RemoveDuplicates column is outside the range")
    coordinates = _grid(area, True)
    first_rows = [[area._read(*pos) for pos in record] for record in coordinates[:2]]
    start = int(_header_present(header, first_rows))
    keep, seen = [], set()
    for index, record in enumerate(coordinates[start:], start):
        key = tuple(value_domain(area._read(*record[offset])) for offset in offsets)
        if key not in seen:
            seen.add(key)
            keep.append(index)
    removed = len(coordinates) - start - len(keep)
    if not removed:
        return

    moves = [(target, source) for target, source in enumerate(keep, start) if target != source]
    tail = coordinates[len(coordinates) - removed:]
    area.Parent._filters.prepare()
    preflight_cells(area, (pos for target, _ in moves for pos in coordinates[target]))
    preflight_cells(area, (pos for row in tail for pos in row))
    snapshot = [[read_cell(area, *pos) for pos in coordinates[source]] for _, source in moves]
    totals = table.TotalsRowRange if table is not None else None
    if totals is not None:
        totals_snapshot = [(col, read_cell(area, row, col)) for row, col in totals._positions()]
    for (target, _), record in zip(moves, snapshot):
        for (row, col), state in zip(coordinates[target], record):
            write_cell(area, row, col, state)
    for cells in tail:
        for row, col in cells:
            write_cell(area, row, col, _CLEAR_CELL)
    if totals is not None:
        for col, state in totals_snapshot:
            write_cell(area, totals.Row - removed, col, state)
            write_cell(area, totals.Row, col, _CLEAR_CELL)
    if table is not None:
        whole = table.Range
        table._set_range(whole.Resize(whole.Rows.Count - removed))
    else:
        area.Parent._filters.refresh()
