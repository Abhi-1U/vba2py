"""Local Excel ListObjects and their Range-backed rows and columns."""

import re

from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.table import Table, TableColumn, TableStyleInfo

from .errors import VBAError
from .excel_filters import AutoFilterView
from .excel_records import _CLEAR_CELL, XL_GUESS, _header_present, preflight_cells, read_cell, write_cell
from .excel_selection import MAX_COLUMN, MAX_ROW, overlap
from .values import EMPTY, MISSING, integer, string, truth

XL_SRC_RANGE = 1
TABLE_CONSTANTS = {"xlsrcrange": XL_SRC_RANGE, "xlsrcexternal": 0, "xlsrcxml": 2, "xlsrcquery": 3, "xlsrcmodel": 4}
_TABLE_NAME = re.compile(r"(?:[^\W\d]|\\)[\w.]*\Z")
_A1_NAME = re.compile(r"([A-Za-z]{1,3})(\d+)\Z")
_R1C1_NAME = re.compile(r"R\d*C\d*\Z", re.I)


def _rect(sheet, top, left, bottom, right):
    if not (1 <= top <= bottom <= MAX_ROW and 1 <= left <= right <= MAX_COLUMN):
        raise VBAError(1004, "Table range is outside the worksheet")
    return sheet.Range(f"{get_column_letter(left)}{top}:{get_column_letter(right)}{bottom}")


def _check_overlap(area, exclude=None):
    for item in area.Parent._raw.tables.values():
        if item is not exclude:
            left, top, right, bottom = range_boundaries(item.ref)
            if overlap(area._rects[0], (top, left, bottom, right)):
                raise VBAError(1004, "Table range overlaps another table")


def _column_names(area, has_headers):
    used, result = set(), []
    for index, col in enumerate(range(area.Column, area._right + 1), 1):
        value = area._read(area.Row, col) if has_headers else EMPTY
        base = f"Column{index}" if value is EMPTY or not string(value).strip() else string(value)[:255]
        name, suffix = base, 2
        while name.casefold() in used:
            text = str(suffix)
            name = base[:255 - len(text)] + text
            suffix += 1
        used.add(name.casefold())
        result.append(name)
    return result


def _write_headers(area, names):
    for col, name in enumerate(names, area.Column):
        existing = area.Parent._raw._cells.get((area.Row, col))
        if existing is None or existing.value != name or existing.data_type != "s":
            area._store_cell(area._cell(area.Row, col), name, "s")


def _last_column_row(area):
    return max((row for (row, col), cell in area.Parent._raw._cells.items()
                if row > area._bottom and area.Column <= col <= area._right
                and (cell.value is not None or cell.has_style or cell.comment is not None)),
               default=area._bottom)


def _move_rows(area, first, last, delta):
    if last < first:
        return
    source = _rect(area.Parent, first, area.Column, last, area._right)
    target = source.Offset(delta, 0)
    source._check_materialization()
    preflight_cells(target, target._positions())
    snapshot = [(row + delta, col, read_cell(source, row, col)) for row, col in source._positions()]
    for row, col, state in snapshot:
        write_cell(target, row, col, state)


def _clear_row(area, row):
    for col in range(area.Column, area._right + 1):
        write_cell(area, row, col, _CLEAR_CELL)


class ListObjects:
    def __init__(self, sheet):
        self._sheet = sheet
        self._items = {}

    @property
    def Count(self):
        self._sheet.Parent._check()
        return len(self._sheet._raw.tables)

    def _wrap(self, table):
        key = id(table)
        if key not in self._items:
            self._items[key] = ListObject(self._sheet, table)
        return self._items[key]

    def __iter__(self):
        self._sheet.Parent._check()
        return (self._wrap(table) for table in self._sheet._raw.tables.values())

    def Item(self, Index):
        if isinstance(Index, str):
            for table in self:
                if table.Name.casefold() == Index.casefold():
                    return table
        else:
            index = integer(Index)
            if 1 <= index <= self.Count:
                return tuple(self)[index - 1]
        raise VBAError(9, "Table not found")

    _vba_item = Item

    def _at(self, row, col):
        for table in self:
            if table.Range._contains(row, col):
                return table
        return None

    def _lookup(self, name):
        for table in self:
            if table.Name.casefold() == name.casefold() or table.DisplayName.casefold() == name.casefold():
                return table
        return None

    def Add(self, SourceType=XL_SRC_RANGE, Source=MISSING, LinkSource=MISSING,
            XlListObjectHasHeaders=XL_GUESS, Destination=MISSING, TableStyleName=MISSING):
        sheet = self._sheet
        sheet.Parent._check()
        if integer(SourceType) != XL_SRC_RANGE or LinkSource is not MISSING or Destination is not MISSING:
            raise VBAError(1004, "ListObjects.Add supports local worksheet ranges")
        if Source is MISSING:
            app = sheet.Application
            source = app.Selection if app.ActiveWorkbook is sheet.Parent and app.ActiveSheet is sheet else sheet.Cells.Item(1, 1)
            area = source.CurrentRegion
        else:
            area = sheet.Range(Source)
        if area.Parent is not sheet:
            raise VBAError(1004, "Table source must be on this worksheet")
        area._require_single_area("ListObjects.Add")
        area._check_materialization()
        width = area._width
        first_rows = [[area._read(row, col) for col in range(area.Column, area._right + 1)]
                      for row in range(area.Row, min(area._bottom + 1, area.Row + 2))]
        header = _header_present(XlListObjectHasHeaders, first_rows)
        style = "TableStyleMedium2" if TableStyleName is MISSING else string(TableStyleName)
        filters = sheet._filters
        filters.prepare()
        _check_overlap(area)
        preflight_cells(area, area._positions())
        names = _column_names(area, header)
        if not header:
            moved = _rect(sheet, area.Row, area.Column, _last_column_row(area) + 1, area._right)
            _check_overlap(moved)
            _move_rows(area, area.Row, moved._bottom - 1, 1)
            area = area.Resize(area._bottom - area.Row + 2, width)

        workbook = sheet.Parent._raw
        used = {table.name.casefold() for raw in workbook.worksheets for table in raw.tables.values()}
        used.update(key.casefold() for key in workbook.defined_names)
        index = 1
        while f"table{index}" in used:
            index += 1
        name = f"Table{index}"
        _write_headers(area, names)
        table = Table(name=name, displayName=name, ref=area.address(False, False),
                      tableColumns=[TableColumn(id=i, name=label) for i, label in enumerate(names, 1)],
                      autoFilter=AutoFilter(ref=area.address(False, False)),
                      tableStyleInfo=TableStyleInfo(name=style or None, showRowStripes=True))
        sheet._raw.add_table(table)
        sheet.Parent._saved = False
        filters.refresh()
        return self._wrap(table)


class ListObject:
    def __init__(self, sheet, table):
        self._sheet, self._table = sheet, table

    def _check(self):
        self._sheet.Parent._check()
        if self._sheet._raw.tables.get(self._table.name) is not self._table:
            raise VBAError(1004, "Table is no longer in the worksheet")

    @property
    def Parent(self):
        return self._sheet

    @property
    def Name(self):
        self._check()
        return self._table.name

    @Name.setter
    def Name(self, value):
        self._check()
        name = string(value)
        a1 = _A1_NAME.fullmatch(name)
        if (not _TABLE_NAME.fullmatch(name) or len(name) > 255 or _R1C1_NAME.fullmatch(name)
                or name.upper() in {"R", "C"}
                or a1 and int(a1[2]) <= MAX_ROW and column_index_from_string(a1[1]) <= MAX_COLUMN):
            raise VBAError(1004, "Invalid Excel table name")
        workbook = self._sheet.Parent._raw
        if (any(raw is not self._table and raw.name.casefold() == name.casefold()
                for sheet in workbook.worksheets for raw in sheet.tables.values())
                or any(key.casefold() == name.casefold() for key in workbook.defined_names)):
            raise VBAError(1004, "Excel table name is already in use")
        tables = self._sheet._raw.tables
        # Keep the collection order and existing table object when renaming a table.
        entries = [(name if table is self._table else table.name, table) for table in tables.values()]
        self._table.name = self._table.displayName = name
        tables.clear()
        tables.update(entries)
        self._sheet.Parent._saved = False

    DisplayName = Name

    @property
    def Range(self):
        self._check()
        return self._sheet.Range(self._table.ref)

    @property
    def HeaderRowRange(self):
        return self.Range.Rows.Item(1) if self._table.headerRowCount else None

    @property
    def DataBodyRange(self):
        area = self.Range
        start = area.Row + (self._table.headerRowCount or 0)
        end = area._bottom - (self._table.totalsRowCount or 0)
        return _rect(self._sheet, start, area.Column, end, area._right) if start <= end else None

    @property
    def TotalsRowRange(self):
        return self.Range.Rows.Item(self.Range.Rows.Count) if self.ShowTotals else None

    @property
    def ShowTotals(self):
        self._check()
        return bool(self._table.totalsRowCount)

    @ShowTotals.setter
    def ShowTotals(self, value):
        desired = truth(value)
        if desired == self.ShowTotals:
            return
        area = self.Range
        if desired:
            expanded = area.Resize(area.Rows.Count + 1)
            _check_overlap(expanded, self._table)
            extra = expanded.Rows.Item(expanded.Rows.Count)
            if any(extra._read(*pos, formula=True) is not EMPTY for pos in extra._positions()):
                raise VBAError(1004, "Totals row would overwrite data")
            preflight_cells(extra, extra._positions())
            self._table.totalsRowCount = 1
            self._table.totalsRowShown = True
            self._set_range(expanded)
            cell = extra.Item(1)
            cell.Value = "Total"
        else:
            if area.Rows.Count <= 1:
                raise VBAError(1004, "Table requires a header or data row")
            preflight_cells(area, area.Rows.Item(area.Rows.Count)._positions())
            _clear_row(area, area._bottom)
            self._table.totalsRowCount = 0
            self._table.totalsRowShown = False
            self._set_range(area.Resize(area.Rows.Count - 1))

    @property
    def ListRows(self):
        return ListRows(self)

    @property
    def ListColumns(self):
        return ListColumns(self)

    @property
    def TableStyle(self):
        self._check()
        style = self._table.tableStyleInfo
        return style.name or "" if style is not None else ""

    @TableStyle.setter
    def TableStyle(self, value):
        self._check()
        style = self._table.tableStyleInfo
        if style is None:
            style = self._table.tableStyleInfo = TableStyleInfo()
        style.name = string(value) or None
        self._sheet.Parent._saved = False

    @property
    def ShowAutoFilter(self):
        self._check()
        return self._table.autoFilter is not None

    @ShowAutoFilter.setter
    def ShowAutoFilter(self, value):
        enabled = truth(value)
        if enabled != self.ShowAutoFilter:
            ref = self._filter_range().address(False, False)
            self._sheet._filters.install(AutoFilter(ref=ref) if enabled else None, self._table)

    @property
    def AutoFilter(self):
        if not self.ShowAutoFilter:
            return None
        return AutoFilterView(self._sheet, self._table.autoFilter)

    def _filter_range(self):
        area = self.Range
        return area.Resize(max(1, area.Rows.Count - (self._table.totalsRowCount or 0)))

    def _set_range(self, area):
        filters = self._sheet._filters
        filters.prepare()
        self._table.ref = area.address(False, False)
        if self._table.autoFilter is not None:
            self._table.autoFilter.ref = self._filter_range().address(False, False)
            self._table.autoFilter.filterColumn = [col for col in self._table.autoFilter.filterColumn
                                                   if col.colId < area._width]
        self._sheet.Parent._saved = False
        filters.refresh()

    def Resize(self, Range):
        area = self._sheet.Range(Range)
        old = self.Range
        area._require_single_area("ListObject.Resize")
        if area.Parent is not self._sheet or (area.Row, area.Column) != (old.Row, old.Column):
            raise VBAError(1004, "Table Resize must retain its upper-left cell")
        if area.Rows.Count < (self._table.headerRowCount or 0) + (self._table.totalsRowCount or 0):
            raise VBAError(1004, "Range cannot fit the table headers and totals")
        _check_overlap(area, self._table)
        area._check_materialization()
        preflight_cells(area, area._positions())
        headers = bool(self._table.headerRowCount)
        names = _column_names(area, headers)
        cols = list(self._table.tableColumns)[:area._width]
        for index, name in enumerate(names):
            if index < len(cols):
                cols[index].name = name if headers else cols[index].name
            else:
                cols.append(TableColumn(id=max((col.id for col in cols), default=0) + 1, name=name))
        if headers:
            _write_headers(area, names)
        self._table.tableColumns = cols
        self._set_range(area)

    def Unlist(self):
        self._check()
        filters = self._sheet._filters
        filters.prepare()
        del self._sheet._raw.tables[self._table.name]
        self._sheet.Parent._saved = False
        filters.refresh()

    def Delete(self):
        area = self.Range
        area._check_materialization()
        preflight_cells(area, area._positions())
        area.Clear()
        self.Unlist()


class ListRows:
    def __init__(self, table):
        self._list = table

    @property
    def Count(self):
        body = self._list.DataBodyRange
        return body.Rows.Count if body is not None else 0

    def Item(self, Index):
        index = integer(Index)
        if not 1 <= index <= self.Count:
            raise VBAError(9)
        return ListRow(self._list, index)

    _vba_item = Item

    def __iter__(self):
        return (self.Item(index) for index in range(1, self.Count + 1))

    def Add(self, Position=MISSING, AlwaysInsert=True):
        table = self._list
        area = table.Range
        index = self.Count + 1 if Position is MISSING else integer(Position)
        if not 1 <= index <= self.Count + 1:
            raise VBAError(9)
        expanded = area.Resize(area.Rows.Count + 1)
        _check_overlap(expanded, table._table)
        row = area.Row + (table._table.headerRowCount or 0) + index - 1
        raw = area.Parent._raw
        occupied_below = any(
            (cell := raw._cells.get((area._bottom + 1, col))) is not None and cell.value is not None
            for col in range(area.Column, area._right + 1)
        )
        end = _last_column_row(area) if truth(AlwaysInsert) or occupied_below else area._bottom
        affected = _rect(area.Parent, row, area.Column, end + 1, area._right)
        _check_overlap(affected, table._table)
        affected._check_materialization()
        preflight_cells(affected, affected._positions())
        area.Parent._filters.prepare()
        _move_rows(area, row, end, 1)
        _clear_row(area, row)
        table._set_range(expanded)
        return self.Item(index)


class ListRow:
    def __init__(self, table, index):
        self._list, self.Index = table, index

    @property
    def Range(self):
        body = self._list.DataBodyRange
        if body is None or self.Index > body.Rows.Count:
            raise VBAError(9)
        return body.Rows.Item(self.Index)

    def Delete(self):
        area = self._list.Range
        row = self.Range.Row
        preflight_cells(area, area._positions())
        area.Parent._filters.prepare()
        _move_rows(area, row + 1, area._bottom, -1)
        _clear_row(area, area._bottom)
        self._list._set_range(area.Resize(area.Rows.Count - 1))


class ListColumns:
    def __init__(self, table):
        self._list = table

    @property
    def Count(self):
        return self._list.Range._width

    def Item(self, Index):
        if isinstance(Index, str):
            for column in self:
                if column.Name.casefold() == Index.casefold():
                    return column
        else:
            index = integer(Index)
            if 1 <= index <= self.Count:
                return ListColumn(self._list, index)
        raise VBAError(9)

    _vba_item = Item

    def __iter__(self):
        return (self.Item(index) for index in range(1, self.Count + 1))

    def Add(self, Position=MISSING):
        table = self._list
        area = table.Range
        index = self.Count + 1 if Position is MISSING else integer(Position)
        if not 1 <= index <= self.Count + 1:
            raise VBAError(9)
        output = area.Resize(area.Rows.Count, area._width + 1)
        _check_overlap(output, table._table)
        output._check_materialization()
        preflight_cells(output, output._positions())
        extension = output.Columns.Item(output._width)
        if any(extension._read(*pos, formula=True) is not EMPTY for pos in extension._positions()):
            raise VBAError(1004, "New table column would overwrite adjacent data")
        area.Parent._filters.prepare()
        col = area.Column + index - 1
        snapshot = [(r, c + 1, read_cell(area, r, c)) for r, c in area._positions() if c >= col]
        for r, c, state in snapshot:
            write_cell(output, r, c, state)
        for row in range(area.Row, area._bottom + 1):
            write_cell(output, row, col, _CLEAR_CELL)
        names = {column.Name.casefold() for column in self}
        serial = 1
        while f"column{serial}" in names:
            serial += 1
        name = f"Column{serial}"
        cols = list(table._table.tableColumns)
        cols.insert(index - 1, TableColumn(id=max((item.id for item in cols), default=0) + 1, name=name))
        table._table.tableColumns = cols
        raw_filter = table._table.autoFilter
        if raw_filter is not None:
            for criterion in raw_filter.filterColumn:
                if criterion.colId >= index - 1:
                    criterion.colId += 1
        if table._table.headerRowCount:
            output._store_cell(output._cell(area.Row, col), name, "s")
        table._set_range(output)
        return self.Item(index)


class ListColumn:
    def __init__(self, table, index):
        self._list, self.Index = table, index

    @property
    def Range(self):
        return self._list.Range.Columns.Item(self.Index)

    @property
    def DataBodyRange(self):
        body = self._list.DataBodyRange
        return body.Columns.Item(self.Index) if body is not None else None

    @property
    def Name(self):
        self._list._check()
        return self._list._table.tableColumns[self.Index - 1].name

    @Name.setter
    def Name(self, value):
        area = self.Range
        name = string(value)
        if not name.strip() or len(name) > 255 or any(
            col.Index != self.Index and col.Name.casefold() == name.casefold() for col in self._list.ListColumns
        ):
            raise VBAError(1004, "Invalid or duplicate table column name")
        if self._list._table.headerRowCount:
            area._store_cell(area._cell(area.Row, area.Column), name, "s")
        self._list._table.tableColumns[self.Index - 1].name = name
        area.Parent.Parent._saved = False


def structured_range(workbook, address):
    name, bracket, suffix = address.partition("[")
    for worksheet in workbook.Worksheets:
        table = worksheet.ListObjects._lookup(name)
        if table is not None:
            break
    else:
        return MISSING
    if not bracket:
        return table.Range
    if not suffix.endswith("]"):
        return MISSING
    tokens = ([suffix[:-1].strip()] if "[" not in suffix else
              [part.strip() for part in re.findall(r"\[([^\[\]]+)\]", suffix)])
    if len(tokens) == 1 and not tokens[0].startswith("#"):
        return table.ListColumns.Item(tokens[0]).DataBodyRange

    section = {"#all": "Range", "#data": "DataBodyRange", "#headers": "HeaderRowRange", "#totals": "TotalsRowRange"}
    if not tokens or tokens[0].casefold() not in section or len(tokens) > 2:
        raise VBAError(1004, "Unsupported structured table reference")
    area = getattr(table, section[tokens[0].casefold()])
    if len(tokens) == 1 or area is None:
        return area
    return area.Columns.Item(table.ListColumns.Item(tokens[1]).Index)
