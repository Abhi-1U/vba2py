"""Worksheet and table filters persisted through openpyxl."""

import math
import operator
import re
from copy import copy
from datetime import date, datetime, time, timedelta

from openpyxl.worksheet.filters import AutoFilter, CustomFilter, CustomFilters, DateGroupItem, FilterColumn, Filters, Top10

from .arrays import VBAArray
from .errors import VBAError
from .excel_find import FindQuery, XL_WHOLE
from .excel_records import option, preflight_cells, sequence, value_domain
from .excel_selection import MAX_COLUMN
from .locale import parse_date_text
from .values import EMPTY, MISSING, date_serial, integer, string, truth

XL_AND, XL_OR = 1, 2
XL_TOP_ITEMS, XL_BOTTOM_ITEMS, XL_TOP_PERCENT, XL_BOTTOM_PERCENT = 3, 4, 5, 6
XL_FILTER_VALUES = 7
XL_FILTER_IN_PLACE, XL_FILTER_COPY = 1, 2

FILTER_CONSTANTS = {
    "xland": XL_AND, "xlor": XL_OR, "xltop10items": XL_TOP_ITEMS, "xlbottom10items": XL_BOTTOM_ITEMS,
    "xltop10percent": XL_TOP_PERCENT, "xlbottom10percent": XL_BOTTOM_PERCENT,
    "xlfiltervalues": XL_FILTER_VALUES, "xlfiltercellcolor": 8, "xlfilterfontcolor": 9,
    "xlfiltericon": 10, "xlfilterdynamic": 11,
    "xlfilterinplace": XL_FILTER_IN_PLACE, "xlfiltercopy": XL_FILTER_COPY,
}

_OPERATORS = {"=": "equal", "<>": "notEqual", ">": "greaterThan", "<": "lessThan",
              ">=": "greaterThanOrEqual", "<=": "lessThanOrEqual"}
_COMPARE = {"equal": operator.eq, "notEqual": operator.ne, "greaterThan": operator.gt,
            "lessThan": operator.lt, "greaterThanOrEqual": operator.ge, "lessThanOrEqual": operator.le}
_PREFIX = re.compile(r"^(<>|>=|<=|[=<>])")
_DATE_LEVELS = ("year", "month", "day", "hour", "minute", "second")


def _criteria_text(value):
    if value is EMPTY:
        return ""
    if isinstance(value, time):
        return value.isoformat()
    if isinstance(value, timedelta):
        return str(value)
    if isinstance(value, date) and not isinstance(value, datetime):
        return string(datetime.combine(value, time()))
    return string(value)


def _criterion_parts(value):
    text = _criteria_text(value)
    match = _PREFIX.match(text)
    return (_OPERATORS[match[0]], text[match.end():]) if match else ("equal", text)


def _criterion(op, text, *, prefix=False):
    if op not in _COMPARE:
        raise VBAError(1004, f"Unsupported filter operator {op!r}")
    if text == "" and op in {"equal", "notEqual"}:
        return lambda value: (value is EMPTY or value == "") == (op == "equal")
    if text == " " and op == "notEqual":
        # Excel commonly persists its nonblank filter as notEqual + one space.
        return lambda value: value is not EMPTY and value != ""

    simple = op in {"equal", "notEqual"}
    typed = value_domain(text, text_as_numbers=True)
    candidate_date = None
    if typed[0] == 1:
        try:
            candidate_date = date_serial(parse_date_text(text))
        except ValueError:
            pass
    text_pattern = FindQuery(text + "*" if prefix and simple and typed[0] == 1 else text,
                             look_at=XL_WHOLE).matcher()
    compare = _COMPARE[op]

    def matches(value):
        if value is EMPTY or value == "":
            return op == "notEqual"
        if isinstance(value, (date, datetime)) and candidate_date is not None:
            return compare(value_domain(value)[1], candidate_date)
        domain, payload = value_domain(value, text_as_numbers=typed[0] == 0)
        if domain == 2 and text.casefold() in {"true", "false"}:
            return compare(payload, text.casefold() == "true")
        if simple and typed[0] == 1:
            return bool(text_pattern(_criteria_text(value))) == (op == "equal")
        if domain != typed[0]:
            return op == "notEqual"
        return compare(payload, typed[1])

    return matches


def _date_groups(values):
    parts = sequence(values, "AutoFilter.Criteria2")
    if not parts or len(parts) % 2:
        raise VBAError(1004, "Date filters require level and date pairs")
    result = []
    for level, value in zip(parts[::2], parts[1::2]):
        level = option(level, set(range(3)), "AutoFilter date level")
        if not isinstance(value, date):
            try:
                value = parse_date_text(string(value))
            except ValueError:
                raise VBAError(1004, "Invalid AutoFilter date") from None
        attrs = {key: getattr(value, key) for key in _DATE_LEVELS[:level + 1]}
        result.append(DateGroupItem(dateTimeGrouping=_DATE_LEVELS[level], **attrs))
    return result


def _new_column(field, first, mode, second, visible):
    column = FilterColumn(colId=field, hiddenButton=not visible, showButton=visible)
    if isinstance(second, (VBAArray, list, tuple)):
        if mode not in {0, XL_FILTER_VALUES}:
            raise VBAError(1004, "Date groups require xlFilterValues")
        choices = [] if first is MISSING else (
            sequence(first, "AutoFilter.Criteria1") if isinstance(first, (VBAArray, list, tuple)) else [first]
        )
        texts = [_criteria_text(value) for value in choices]
        column.filters = Filters(dateGroupItem=_date_groups(second),
                                 filter=[text for text in texts if text not in {"", "="}],
                                 blank=any(text in {"", "="} for text in texts))
    elif mode == XL_FILTER_VALUES or isinstance(first, (VBAArray, list, tuple)):
        if mode not in {0, XL_FILTER_VALUES} or second is not MISSING:
            raise VBAError(1004, "Invalid AutoFilter value list")
        values = sequence(first, "AutoFilter.Criteria1")
        if not values:
            raise VBAError(1004, "AutoFilter value list is empty")
        texts = [_criteria_text(value) for value in values]
        column.filters = Filters(filter=[text for text in texts if text not in {"", "="}],
                                 blank=any(text in {"", "="} for text in texts))
    elif mode in {XL_TOP_ITEMS, XL_BOTTOM_ITEMS, XL_TOP_PERCENT, XL_BOTTOM_PERCENT}:
        amount = integer(first)
        percent = mode in {XL_TOP_PERCENT, XL_BOTTOM_PERCENT}
        if first is MISSING or second is not MISSING or not 1 <= amount <= (100 if percent else 500):
            raise VBAError(1004, "Invalid top or bottom filter amount")
        column.top10 = Top10(top=mode in {XL_TOP_ITEMS, XL_TOP_PERCENT}, percent=percent, val=amount)
    elif mode not in {0, XL_AND, XL_OR}:
        raise VBAError(1004, "Unsupported AutoFilter operator")
    elif first is not MISSING or second is not MISSING:
        terms = [_criterion_parts(item) for item in (first, second) if item is not MISSING]
        if len(terms) == 1 and terms[0] == ("equal", ""):
            column.filters = Filters(blank=True)
        else:
            column.customFilters = CustomFilters(_and=mode != XL_OR, customFilter=[
                CustomFilter(operator=op, val=" " if op == "notEqual" and text == "" else text) for op, text in terms
            ])
    return column


def _active(column):
    return any(getattr(column, name) is not None for name in
               ("filters", "customFilters", "top10", "colorFilter", "iconFilter", "dynamicFilter"))


def _matches_date(group, value):
    if not isinstance(value, date):
        return False
    size = _DATE_LEVELS.index(group.dateTimeGrouping) + 1
    return all(getattr(group, key) == getattr(value, key, 0) for key in _DATE_LEVELS[:size])


def _column_test(column, values):
    if column.filters is not None:
        group = column.filters
        names = {text.casefold() for text in group.filter}

        def matches(value):
            if value is EMPTY or value == "":
                return bool(group.blank) or "" in names
            return (_criteria_text(value).casefold() in names
                    or any(_matches_date(item, value) for item in group.dateGroupItem))

        return matches

    if column.customFilters is not None:
        group = column.customFilters
        tests = [_criterion(item.operator, item.val) for item in group.customFilter]
        combine = all if group._and else any
        return lambda value: combine(test(value) for test in tests)

    if column.top10 is not None:
        group = column.top10
        numbers = sorted(payload for kind, payload in map(value_domain, values) if kind == 0)
        if not numbers:
            return lambda _: False
        amount = math.ceil(len(numbers) * group.val / 100) if group.percent else integer(group.val)
        amount = max(1, min(len(numbers), amount))
        limit = numbers[-amount] if group.top else numbers[amount - 1]
        compare = operator.ge if group.top else operator.le

        def matches(value):
            kind, payload = value_domain(value)
            return kind == 0 and compare(payload, limit)

        return matches
    return None


class WorksheetFilters:
    """Track row visibility across sheet, table, and in-place advanced filters."""

    def __init__(self, sheet):
        self.sheet = sheet
        self._managed = set()
        self._advanced = None
        self._prepared = False

    def _filters(self):
        raw = self.sheet._raw
        return [(raw.auto_filter, None), *((table.autoFilter, table) for table in raw.tables.values())]

    def _excluded(self, auto, table=None):
        if auto is None or not auto.ref or not any(map(_active, auto.filterColumn)):
            return set()
        area = self.sheet.Range(auto.ref)
        area._check_materialization()
        tests = []
        end = area._bottom
        if table is not None and table.totalsRowCount:
            # Table AutoFilter refs often already exclude the totals row.
            end = min(end, self.sheet.Range(table.ref)._bottom - table.totalsRowCount)
        for column in auto.filterColumn:
            index = area.Column + column.colId
            values = (area._read(row, index) for row in range(area.Row + 1, end + 1))
            test = _column_test(column, values)
            if test is not None:
                tests.append((index, test))
        if not tests:
            return set()
        return {row for row in range(area.Row + 1, end + 1)
                if not all(test(area._read(row, index)) for index, test in tests)}

    def prepare(self):
        if self._prepared:
            return
        dimensions = self.sheet._raw.row_dimensions
        hidden = {row for row, dim in dimensions.items() if dim.hidden}
        if hidden:
            for auto, table in self._filters():
                self._managed.update(self._excluded(auto, table) & hidden)
        self._prepared = True

    @property
    def mode(self):
        return self._advanced is not None or any(
            auto and auto.ref and any(map(_active, auto.filterColumn)) for auto, _ in self._filters()
        ) or bool(self.sheet._raw.sheet_properties.filterMode)

    def refresh(self):
        self.prepare()
        raw = self.sheet._raw
        filters = self._filters()
        excluded = set(self._advanced or ())
        active = self._advanced is not None
        for auto, table in filters:
            if auto and auto.ref and any(map(_active, auto.filterColumn)):
                active = True
                excluded.update(self._excluded(auto, table))
        for row in self._managed - excluded:
            raw.row_dimensions[row].hidden = False
        managed = self._managed & excluded
        for row in excluded - self._managed:
            dim = raw.row_dimensions.get(row)
            if dim is None or not dim.hidden:
                raw.row_dimensions[row].hidden = True
                managed.add(row)
        if managed != self._managed or bool(raw.sheet_properties.filterMode) != active:
            self.sheet.Parent._saved = False
        self._managed = managed
        raw.sheet_properties.filterMode = active

    def install(self, auto, table=None):
        self.prepare()
        self._excluded(auto, table)
        if table is None:
            self.sheet._raw.auto_filter = auto
        else:
            table.autoFilter = auto
        self.sheet.Parent._saved = False
        self.refresh()

    def show_all(self, auto=None):
        self.prepare()
        if auto is not None:
            candidates = (auto,)
        else:
            candidates = tuple(item for item, _ in self._filters())
            self._advanced = None
        for item in candidates:
            if item is not None:
                item.filterColumn = [FilterColumn(colId=col.colId, hiddenButton=True, showButton=False)
                                     for col in item.filterColumn if col.hiddenButton or not col.showButton]
        self.sheet.Parent._saved = False
        self.refresh()

    def in_place(self, excluded):
        self.prepare()
        self._advanced = excluded
        self.refresh()


class FilterView:
    def __init__(self, column):
        self._column = column

    @property
    def On(self):
        return self._column is not None and _active(self._column)

    @property
    def Operator(self):
        if not self.On:
            return 0
        if self._column.filters is not None:
            return XL_FILTER_VALUES
        if (top := self._column.top10) is not None:
            if top.percent:
                return XL_TOP_PERCENT if top.top else XL_BOTTOM_PERCENT
            return XL_TOP_ITEMS if top.top else XL_BOTTOM_ITEMS
        group = self._column.customFilters
        if group is not None and len(group.customFilter) > 1:
            return XL_AND if group._and else XL_OR
        return 0

    def _criteria(self, index):
        if self.On:
            column = self._column
            if (group := column.filters) is not None:
                if index == 0 and (group.filter or group.blank):
                    return VBAArray.from_values([*group.filter, *(["="] if group.blank else [])])
                if index == 1 and group.dateGroupItem:
                    values = []
                    for item in group.dateGroupItem:
                        level = _DATE_LEVELS.index(item.dateTimeGrouping)
                        values.extend((level, datetime(item.year, item.month or 1, item.day or 1)))
                    return VBAArray.from_values(values)
            if index == 0 and column.top10 is not None:
                return string(column.top10.val)
            if column.customFilters is not None and index < len(column.customFilters.customFilter):
                term = column.customFilters.customFilter[index]
                prefix = next((symbol for symbol, name in _OPERATORS.items() if term.operator == name), "")
                return prefix + ("" if prefix == "<>" and term.val == " " else term.val)
        raise VBAError(1004, "AutoFilter criterion is not set")

    @property
    def Criteria1(self):
        return self._criteria(0)

    @property
    def Criteria2(self):
        return self._criteria(1)


class FiltersView:
    def __init__(self, auto):
        self._auto = auto

    @property
    def Count(self):
        return self._auto.Range._width

    def Item(self, Index):
        index = integer(Index)
        if not 1 <= index <= self.Count:
            raise VBAError(9)
        column = next((col for col in self._auto._data.filterColumn if col.colId == index - 1), None)
        return FilterView(column)

    _vba_item = Item

    def __iter__(self):
        return (self.Item(index) for index in range(1, self.Count + 1))


class AutoFilterView:
    def __init__(self, sheet, data):
        self._sheet, self._data = sheet, data

    @property
    def Range(self):
        return self._sheet.Range(self._data.ref)

    @property
    def FilterMode(self):
        return any(map(_active, self._data.filterColumn))

    @property
    def Filters(self):
        return FiltersView(self)

    def ShowAllData(self):
        self._sheet._filters.show_all(self._data)


def range_auto_filter(area, field, first, mode, second, subfield, dropdown):
    area._require_single_area("AutoFilter")
    sheet = area.Parent
    sheet.Parent._check()
    if subfield is not MISSING:
        raise VBAError(1004, "AutoFilter SubField is unsupported")

    table = sheet.ListObjects._at(area.Row, area.Column)
    if table is not None:
        header = table.HeaderRowRange
        if area.CountLarge != 1 and area._rects != table.Range._rects and (header is None or area._rects != header._rects):
            table = None
    raw_table = table._table if table else None
    current = raw_table.autoFilter if raw_table else sheet._raw.auto_filter
    source = table._filter_range() if table else area
    if not table and area.Row == area._bottom:
        existing = sheet.Range(current.ref) if current and current.ref else None
        if existing is not None and existing._contains(area.Row, area.Column):
            source = existing
        else:
            region = area.CurrentRegion
            if area._width in {1, MAX_COLUMN}:
                source = region
            else:
                source = area.Resize(max(1, region._bottom - area.Row + 1))
    reference = source.address(False, False)

    if field is MISSING and all(value is MISSING for value in (first, mode, second, dropdown)):
        if table:
            table.ShowAutoFilter = not table.ShowAutoFilter
        else:
            sheet._filters.install(AutoFilter() if current and current.ref == reference else AutoFilter(ref=reference))
        return

    if field is MISSING:
        raise VBAError(1004, "AutoFilter requires Field when filter options are supplied")
    offset = integer(field) - 1
    if not 0 <= offset < source._width:
        raise VBAError(1004, "AutoFilter field is outside the range")
    auto = copy(current) if current and current.ref == reference else AutoFilter(ref=reference)
    previous = next((col for col in auto.filterColumn if col.colId == offset), None)
    visible = not previous.hiddenButton if previous is not None and dropdown is MISSING else (
        True if dropdown is MISSING else truth(dropdown)
    )
    column = _new_column(offset, first, 0 if mode is MISSING else integer(mode), second, visible)
    auto.filterColumn = [item for item in auto.filterColumn if item.colId != offset]
    if _active(column) or not visible:
        auto.filterColumn.append(column)
    sheet._filters.install(auto, raw_table)


def _advanced_tests(source, criteria, headers):
    if criteria is MISSING:
        return []
    region = source.Parent.Range(criteria)
    region._require_single_area("AdvancedFilter criteria")
    region._check_materialization()
    tests = []
    for row in range(region.Row + 1, region._bottom + 1):
        terms = []
        for col in range(region.Column, region._right + 1):
            condition = region._read(row, col)
            raw = region.Parent._raw._cells.get((row, col))
            if condition is EMPTY and raw is not None and raw.data_type == "f":
                raise VBAError(1004, "AdvancedFilter formula criteria require a saved cell result")
            if condition is EMPTY or condition == "":
                continue
            label = _criteria_text(region._read(region.Row, col)).casefold()
            if label not in headers:
                raise VBAError(1004, "AdvancedFilter requires criteria columns with matching headers")
            op, operand = _criterion_parts(condition)
            terms.append((headers.index(label), _criterion(op, operand, prefix=op == "equal"
                          and isinstance(condition, str) and not _PREFIX.match(condition)
                          and not any(ch in condition for ch in "*?~"))))
        if terms:
            tests.append(terms)
    return tests


def advanced_filter(area, action, criteria, destination, unique):
    mode = option(action, {XL_FILTER_IN_PLACE, XL_FILTER_COPY}, "AdvancedFilter.Action")
    area._require_single_area("AdvancedFilter")
    source = area.CurrentRegion if area.CountLarge == 1 else area
    source._check_materialization()
    columns = range(source.Column, source._right + 1)
    header_row = tuple(source._read(source.Row, col) for col in columns)
    headers = [_criteria_text(value).casefold() for value in header_row]
    tests = _advanced_tests(source, criteria, headers)
    keep_unique = truth(unique)
    seen, excluded, rows = set(), set(), [header_row]
    for row in range(source.Row + 1, source._bottom + 1):
        data = tuple(source._read(row, col) for col in columns)
        matched = not tests or any(all(test(data[index]) for index, test in terms) for terms in tests)
        if matched and keep_unique:
            key = tuple(map(value_domain, data))
            matched = key not in seen
            seen.add(key)
        if matched:
            rows.append(data)
        else:
            excluded.add(row)

    if mode == XL_FILTER_IN_PLACE:
        area.Parent._filters.in_place(excluded)
        return
    if destination is MISSING:
        raise VBAError(1004, "AdvancedFilter copy requires CopyToRange")
    target = area.Parent.Range(destination)
    target._require_single_area("AdvancedFilter destination")
    if target.Parent.Parent is not area.Parent.Parent or target.Row != target._bottom:
        raise VBAError(1004, "AdvancedFilter destination must be a row in the same workbook")
    selected = list(range(len(headers)))
    names = [_criteria_text(target._read(target.Row, col)).casefold()
             for col in range(target.Column, target._right + 1)]
    if target._width > 1 or (names[0] and names[0] in headers):
        if any(not name or name not in headers for name in names):
            raise VBAError(1004, "AdvancedFilter copy headers must match source headers")
        selected = [headers.index(name) for name in names]
    output = target.Resize(len(rows), len(selected))
    output._check_materialization()
    preflight_cells(output, output._positions())
    for target_row, values in enumerate(rows, output.Row):
        for col, index in enumerate(selected, output.Column):
            value = values[index]
            output._store_cell(output._cell(target_row, col), value, "s" if isinstance(value, str) else None)
