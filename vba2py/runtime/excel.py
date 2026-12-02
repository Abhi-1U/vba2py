"""The openpyxl-backed subset of the Excel object model."""

import os
import re
from copy import copy
from dataclasses import dataclass
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl import Workbook as OpenpyxlWorkbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import PatternFill
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
from openpyxl.worksheet.filters import AutoFilter as AutoFilterData
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.utils.exceptions import InvalidFileException
from zipfile import BadZipFile

from .arrays import VBAArray
from .errors import VBAError
from .excel_filters import AutoFilterView, WorksheetFilters, advanced_filter, range_auto_filter
from .excel_find import (
    XL_BY_ROWS, XL_COMMENTS, XL_FORMULAS, XL_NEXT, XL_PREVIOUS,
    XL_REPLACE_FORMULA, XL_REPLACE_FORMULA2, find_query,
)
from .excel_format import CellFormat, excel_color as _excel_color, rgb as _rgb
from .excel_records import (
    XL_ASCENDING, XL_NO, XL_SORT_NORMAL, XL_SORT_ROWS, remove_duplicates, sort_range,
)
from .excel_selection import (
    MAX_COLUMN, MAX_ROW, contains, current_region, existing_positions, intersect_rects,
    positions, rect_size, special_cells, union_rects,
)
from .excel_tables import ListObjects, structured_range
from .excel_text import XL_DELIMITED, XL_DOUBLE_QUOTE, text_to_columns
from .filesystem import FileSystem, file_error
from .values import EMPTY, MISSING, NULL, ErrorValue, integer, numeric, string, truth

MAX_MATERIALIZED_CELLS = 2_000_000
XL_PASTE_ALL, XL_PASTE_VALUES, XL_PASTE_FORMATS = -4104, -4163, -4122
XL_PASTE_NO_OPERATION = -4142
PASTE_CONSTANTS = {
    "xlpasteall": XL_PASTE_ALL, "xlpastevalues": XL_PASTE_VALUES, "xlpasteformats": XL_PASTE_FORMATS,
    "xlpastespecialoperationnone": XL_PASTE_NO_OPERATION, "xlnone": XL_PASTE_NO_OPERATION,
}
EXCEL_ERRORS = {2000: "#NULL!", 2007: "#DIV/0!", 2015: "#VALUE!", 2023: "#REF!",
                2029: "#NAME?", 2036: "#NUM!", 2042: "#N/A", 2043: "#GETTING_DATA"}
EXCEL_ERROR_CODES = {text: code for code, text in EXCEL_ERRORS.items()}


def _sheet_value(cell):
    if cell is None or cell.value is None:
        return EMPTY
    if cell.data_type == "e" and cell.value in EXCEL_ERROR_CODES:
        return ErrorValue(EXCEL_ERROR_CODES[cell.value])
    return cell.value


def _cell_text(value):
    return EXCEL_ERRORS.get(value.code, str(value)) if isinstance(value, ErrorValue) else string(value)


@dataclass
class ClipboardCell:
    row: int
    column: int
    value: object
    data_type: str | None
    cached: object
    styles: dict


class Indexed:
    def _vba_item(self, *args):
        return self.Item(*args)


class Workbooks(Indexed):
    def __init__(self, app):
        self.app = app

    @property
    def Count(self):
        return len(self.app._books)

    def __iter__(self):
        return iter(tuple(self.app._books))

    def Item(self, Index):
        if isinstance(Index, str):
            book = next((item for item in self if item.Name.casefold() == Index.casefold()
                         or item.FullName.casefold() == Index.casefold()), None)
            if book is not None:
                return book
        else:
            index = integer(Index)
            if 1 <= index <= self.Count:
                return self.app._books[index - 1]
        raise VBAError(9)

    def Open(self, Filename, UpdateLinks=MISSING, ReadOnly=False, **options):
        if options or UpdateLinks is not MISSING and integer(UpdateLinks) != 0:
            raise VBAError(1004, "Unsupported Workbooks.Open options")
        path = self.app.files.path(Filename)
        for book in self:
            if book._path == path:
                book.Activate()
                return book
        try:
            raw = load_workbook(path, keep_vba=path.suffix.lower() in {".xlsm", ".xltm"}, data_only=False)
        except OSError as error:
            raise file_error(error) from None
        except (BadZipFile, InvalidFileException, ValueError) as error:
            raise VBAError(1004, str(error)) from None
        return self.app._attach(raw, path, truth(ReadOnly))

    def Add(self):
        return self.app._attach(OpenpyxlWorkbook())


class Application:
    def __init__(self, directory=None):
        self.files = FileSystem(directory)
        self._books = []
        self._unsaved = 0
        self.Workbooks = Workbooks(self)
        self.ActiveWorkbook = None
        self.Selection = None
        self.ActiveCell = None
        self.ScreenUpdating = True
        self.DisplayAlerts = True
        self.EnableEvents = True
        self.Calculation = -4105
        self.StatusBar = False
        self.CutCopyMode = False
        self._clipboard = None
        self._last_find = None
        self._search_options = None
        self._last_replace_case = False
        self._find_format = CellFormat()
        self._replace_format = CellFormat()
        self.WorksheetFunction = WorksheetFunction()

    def _attach(self, raw, path=None, read_only=False):
        if path is None:
            self._unsaved += 1
        book = Workbook(self, raw, path, read_only)
        self._books.append(book)
        book.Activate()
        return book

    @property
    def ActiveSheet(self):
        if self.ActiveWorkbook is None:
            raise VBAError(91)
        return self.ActiveWorkbook.ActiveSheet

    @property
    def Worksheets(self):
        if self.ActiveWorkbook is None:
            raise VBAError(91)
        return self.ActiveWorkbook.Worksheets

    Sheets = Worksheets

    def Range(self, Cell1, Cell2=MISSING):
        return self.ActiveSheet.Range(Cell1, Cell2)

    @property
    def Cells(self):
        return self.ActiveSheet.Cells

    @property
    def Rows(self):
        return self.ActiveSheet.Rows

    @property
    def Columns(self):
        return self.ActiveSheet.Columns

    @property
    def FindFormat(self):
        return self._find_format

    @FindFormat.setter
    def FindFormat(self, value):
        self._find_format._assign(value)

    @property
    def ReplaceFormat(self):
        return self._replace_format

    @ReplaceFormat.setter
    def ReplaceFormat(self, value):
        self._replace_format._assign(value)

    def _range_arguments(self, first, second, rest, named):
        args = [first, second, *rest]
        if len(args) > 30:
            raise VBAError(450)
        optional = {}
        for name, value in named.items():
            if not re.fullmatch(r"arg(?:[3-9]|[12][0-9]|30)", name, re.I):
                raise VBAError(448, f"Invalid range argument {name!r}")
            index = int(name[3:])
            if index <= len(args) or index in optional:
                raise VBAError(448, f"Duplicate range argument {name!r}")
            optional[index] = value
        args.extend(optional[index] for index in sorted(optional))
        if not all(isinstance(arg, Range) for arg in args):
            raise VBAError(13, "Expected Range arguments")
        sheet = first.Parent
        if sheet.Application is not self or any(arg.Parent is not sheet for arg in args):
            raise VBAError(1004, "All ranges must be on the same worksheet")
        sheet.Parent._check()
        return args

    def Union(self, Arg1, Arg2, *ranges, **named):
        args = self._range_arguments(Arg1, Arg2, ranges, named)
        rects = union_rects(rect for arg in args for rect in arg._rects)
        return Range._from_rects(Arg1.Parent, rects)

    def Intersect(self, Arg1, Arg2, *ranges, **named):
        args = self._range_arguments(Arg1, Arg2, ranges, named)
        rects = args[0]._rects
        for arg in args[1:]:
            rects = intersect_rects(rects, arg._rects)
            if not rects:
                return None
        return Range._from_rects(Arg1.Parent, rects)

    def Goto(self, Reference, Scroll=False):
        reference = Reference if isinstance(Reference, Range) else self.Range(Reference)
        reference.Select()

    def Quit(self):
        for book in tuple(self._books):
            book.Close(False)
        self.files.close()


class Workbook:
    def __init__(self, app, raw, path, read_only):
        self.Application = app
        self._raw = raw
        self._path = path
        self._name = f"Book{app._unsaved}" if path is None else path.name
        self._closed = False
        self._saved = path is not None
        self._cache = None
        self._cache_loaded = False
        self._cache_path = path
        self._changed_formulas = set()
        self._moved_formula_results = {}
        self._wrappers = {}
        self.ReadOnly = read_only
        self.Worksheets = Worksheets(self)
        self.Sheets = self.Worksheets

    def _check(self):
        if self._closed:
            raise VBAError(1004, "Workbook is closed")

    @property
    def Name(self):
        return self._name

    @property
    def Path(self):
        return str(self._path.parent) if self._path else ""

    @property
    def FullName(self):
        return str(self._path) if self._path else self.Name

    @property
    def Saved(self):
        return self._saved

    @Saved.setter
    def Saved(self, value):
        self._saved = truth(value)

    @property
    def CodeName(self):
        return self._raw.code_name or "ThisWorkbook"

    @property
    def ActiveSheet(self):
        self._check()
        return self._sheet(self._raw.active)

    def _sheet(self, raw):
        if raw not in self._wrappers:
            self._wrappers[raw] = Worksheet(self, raw)
        return self._wrappers[raw]

    def _cached_value(self, sheet, row, column):
        position = (sheet, row, column)
        if position in self._moved_formula_results:
            return self._moved_formula_results[position]
        if position in self._changed_formulas or self._cache_path is None:
            return EMPTY
        if not self._cache_loaded:
            self._cache = load_workbook(self._cache_path, data_only=True)
            self._cache_loaded = True
        name = self._sheet(sheet)._original_name
        return _sheet_value(self._cache[name]._cells.get((row, column))) if name in self._cache else EMPTY

    def Activate(self):
        self._check()
        app = self.Application
        app.ActiveWorkbook = self
        sheet = self.ActiveSheet
        app.Selection = sheet._selection()
        app.ActiveCell = app.Selection.Item(1, 1)

    def Save(self):
        if self.ReadOnly:
            raise VBAError(1004, "Read-only workbook requires SaveAs")
        if self._path is None:
            raise VBAError(1004, "New workbook requires SaveAs")
        self.SaveAs(self._path)

    def SaveAs(self, Filename, FileFormat=MISSING, **options):
        self._check()
        if options:
            raise VBAError(1004, "Unsupported Workbook.SaveAs options")
        path = Filename if isinstance(Filename, Path) else self.Application.files.path(Filename)
        if not path.suffix:
            path = path.with_suffix(".xlsm" if self._raw.vba_archive else ".xlsx")
        formats = {".xlsx": 51, ".xlsm": 52, ".xltx": 54, ".xltm": 53}
        if path.suffix.lower() not in formats or FileFormat is not MISSING and integer(FileFormat) != formats[path.suffix.lower()]:
            raise VBAError(1004, "Unsupported workbook file format")
        if path.suffix.lower() in {".xlsm", ".xltm"} and self._raw.vba_archive is None:
            raise VBAError(1004, "A macro-enabled output requires a retained VBA project")
        if path == self._path and self.ReadOnly:
            raise VBAError(1004, "Workbook is read-only")
        if any(book is not self and book._path == path for book in self.Application.Workbooks):
            raise VBAError(1004, "A workbook with that path is already open")
        archive = self._raw.vba_archive
        was_template = self._raw.template
        if path.suffix.lower() in {".xlsx", ".xltx"}:
            self._raw.vba_archive = None
        self._raw.template = path.suffix.lower() in {".xltx", ".xltm"}
        temporary = None
        try:
            if self._cache_path == path and not self._cache_loaded:
                self._cache = load_workbook(path, data_only=True)
                self._cache_loaded = True
            with NamedTemporaryFile(dir=path.parent, suffix=path.suffix, delete=False) as handle:
                temporary = Path(handle.name)
            self._raw.save(temporary)
            os.replace(temporary, path)
        except OSError as error:
            self._raw.vba_archive, self._raw.template = archive, was_template
            raise file_error(error) from None
        except BaseException:
            self._raw.vba_archive, self._raw.template = archive, was_template
            raise
        finally:
            if temporary is not None:
                temporary.unlink(missing_ok=True)
        if archive is not None and self._raw.vba_archive is None:
            archive.close()
        self._saved = True
        self._path, self._name, self.ReadOnly = path, path.name, False

    def Close(self, SaveChanges=MISSING, Filename=MISSING, RouteWorkbook=MISSING):
        self._check()
        if RouteWorkbook is not MISSING:
            raise VBAError(1004, "Workbook routing is unsupported")
        if SaveChanges is not MISSING and truth(SaveChanges):
            self.Save() if Filename is MISSING else self.SaveAs(Filename)
        self._raw.close()
        if self._raw.vba_archive is not None:
            self._raw.vba_archive.close()
        if self._cache is not None:
            self._cache.close()
        self._closed = True
        app = self.Application
        app._books.remove(self)
        if app.ActiveWorkbook is self:
            if app._books:
                app._books[-1].Activate()
            else:
                app.ActiveWorkbook = app.ActiveCell = app.Selection = None


class Worksheets(Indexed):
    def __init__(self, book):
        self.book = book

    @property
    def Count(self):
        self.book._check()
        return len(self.book._raw.worksheets)

    def __iter__(self):
        self.book._check()
        return (self.book._sheet(sheet) for sheet in self.book._raw.worksheets)

    def Item(self, Index):
        if isinstance(Index, str):
            for sheet in self:
                if sheet.Name.casefold() == Index.casefold():
                    return sheet
        else:
            index = integer(Index)
            if 1 <= index <= self.Count:
                return self.book._sheet(self.book._raw.worksheets[index - 1])
        raise VBAError(9)

    def Add(self, Before=MISSING, After=MISSING, Count=1, Type=MISSING):
        self.book._check()
        if (Before is not MISSING and After is not MISSING or Type is not MISSING
                and integer(Type) != -4167 or integer(Count) < 1):
            raise VBAError(1004)
        existing = Before if Before is not MISSING else After
        if existing is MISSING:
            existing = self.book.ActiveSheet
        if not isinstance(existing, Worksheet) or existing.Parent is not self.book:
            raise VBAError(1004)
        position = self.book._raw.index(existing._raw) + int(After is not MISSING)
        created = []
        for offset in range(integer(Count)):
            created.append(self.book._sheet(self.book._raw.create_sheet(index=position + offset)))
        self.book._saved = False
        created[0].Activate()
        return created[0]


def _address_parts(address):
    # Sheet names can contain commas, including when the name is quoted in A1 notation.
    quoted = False
    brackets = 0
    start = 0
    for index, char in enumerate(address):
        if char == "'" and not brackets:
            quoted = not quoted
        elif not quoted and char in "[]":
            brackets += 1 if char == "[" else -1
        elif char == "," and not quoted and not brackets:
            yield address[start:index].strip()
            start = index + 1
    yield address[start:].strip()


class Worksheet:
    def __init__(self, book, raw):
        self.Parent = book
        self.Application = book.Application
        self._raw = raw
        self._original_name = raw.title
        self._selected = "A1"
        self._list_objects = ListObjects(self)
        self._filters = WorksheetFilters(self)

    @property
    def ListObjects(self):
        self.Parent._check()
        return self._list_objects

    @property
    def AutoFilter(self):
        self.Parent._check()
        auto = self._raw.auto_filter
        return AutoFilterView(self, auto) if auto.ref else None

    @property
    def AutoFilterMode(self):
        self.Parent._check()
        return bool(self._raw.auto_filter.ref)

    @AutoFilterMode.setter
    def AutoFilterMode(self, value):
        self.Parent._check()
        if truth(value):
            raise VBAError(1004, "Use Range.AutoFilter to enable filter dropdowns")
        self._filters.install(AutoFilterData())

    @property
    def FilterMode(self):
        self.Parent._check()
        return self._filters.mode

    def ShowAllData(self):
        self.Parent._check()
        if not self.FilterMode:
            raise VBAError(1004, "No filtering is active")
        self._filters.show_all()

    @property
    def Name(self):
        self.Parent._check()
        return self._raw.title

    @Name.setter
    def Name(self, value):
        self.Parent._check()
        name = string(value)
        if len(name) > 31 or any(sheet is not self and sheet.Name.casefold() == name.casefold()
                                 for sheet in self.Parent.Worksheets):
            raise VBAError(1004)
        self._raw.title = name
        self.Parent._saved = False

    @property
    def CodeName(self):
        return self._raw.sheet_properties.codeName or ""

    @property
    def Index(self):
        return self.Parent._raw.index(self._raw) + 1

    @property
    def Visible(self):
        return {"visible": -1, "hidden": 0, "veryHidden": 2}[self._raw.sheet_state]

    @Visible.setter
    def Visible(self, value):
        visibility = integer(value)
        if visibility not in {-1, 0, 2}:
            raise VBAError(1004)
        self._raw.sheet_state = {-1: "visible", 0: "hidden", 2: "veryHidden"}[visibility]
        self.Parent._saved = False

    @property
    def Cells(self):
        return Range(self, 1, 1, MAX_ROW, MAX_COLUMN)

    @property
    def Rows(self):
        return self.Cells.Rows

    @property
    def Columns(self):
        return self.Cells.Columns

    @property
    def UsedRange(self):
        raw = self._raw
        return Range(self, raw.min_row, raw.min_column, raw.max_row, raw.max_column)

    def Range(self, Cell1, Cell2=MISSING):
        self.Parent._check()
        if Cell2 is not MISSING:
            first, last = self.Range(Cell1), self.Range(Cell2)
            if first.Parent is not self or last.Parent is not self:
                raise VBAError(1004)
            return Range(self, min(first.Row, last.Row), min(first.Column, last.Column),
                         max(first._bottom, last._bottom), max(first._right, last._right))
        if isinstance(Cell1, Range):
            return Cell1
        address = string(Cell1)
        parts = list(_address_parts(address))
        if len(parts) > 1:
            first = self.Range(parts[0])
            sheet = first.Parent
            areas = [first, *(sheet.Range(part) for part in parts[1:])]
            if any(area.Parent is not sheet for area in areas):
                raise VBAError(1004, "All range areas must be on the same worksheet")
            return Range._from_rects(sheet, union_rects(rect for area in areas for rect in area._rects))
        if "!" in address:
            sheet, address = address.rsplit("!", 1)
            return self.Parent.Worksheets.Item(sheet.strip("'").replace("''", "'")).Range(address)
        try:
            left, top, right, bottom = range_boundaries(address)
        except ValueError:
            definition = self._raw.defined_names.get(address) or self.Parent._raw.defined_names.get(address)
            if definition is None:
                target = structured_range(self.Parent, address)
                if target is not MISSING and target is not None:
                    return target
                raise VBAError(1004, f"Invalid range {address!r}") from None
            destinations = list(definition.destinations)
            areas = [self.Parent.Worksheets.Item(name).Range(part) for name, part in destinations]
            if not areas or any(area.Parent is not areas[0].Parent for area in areas):
                raise VBAError(1004, "Expected a named range with destinations on one worksheet")
            return Range._from_rects(areas[0].Parent, union_rects(rect for area in areas for rect in area._rects))
        return Range(self, top or 1, left or 1, bottom or MAX_ROW, right or MAX_COLUMN)

    def _selection(self):
        return self.Range(self._selected)

    def Activate(self):
        self.Parent._check()
        if self.Visible != -1:
            raise VBAError(1004, "Cannot activate a hidden worksheet")
        self.Parent._raw.active = self.Parent._raw.index(self._raw)
        self.Parent.Activate()

    Select = Activate

    def Delete(self):
        book = self.Parent
        book._check()
        if self.Visible == -1 and sum(sheet.Visible == -1 for sheet in book.Worksheets) <= 1:
            raise VBAError(1004, "A workbook requires at least one visible worksheet")
        active = book._raw.active
        book._raw.remove(self._raw)
        book._saved = False
        if active is self._raw:
            active = next(raw for raw in book._raw.worksheets if raw.sheet_state == "visible")
        book._raw.active = active
        if self.Application.ActiveWorkbook is book:
            book.Activate()


class Range(Indexed):
    def __init__(self, sheet, top, left, bottom, right):
        if not (1 <= top <= bottom <= MAX_ROW and 1 <= left <= right <= MAX_COLUMN):
            raise VBAError(1004, "Range coordinates are outside the worksheet")
        self.Parent, self.Row, self.Column = sheet, top, left
        self._bottom, self._right = bottom, right
        self._rects = ((top, left, bottom, right),)
        self.Application = sheet.Application

    @classmethod
    def _from_rects(cls, sheet, rectangles):
        rects = tuple(rectangles)
        if not rects:
            raise VBAError(1004, "No cells were found")
        if any(not (1 <= r1 <= r2 <= MAX_ROW and 1 <= c1 <= c2 <= MAX_COLUMN)
               for r1, c1, r2, c2 in rects):
            raise VBAError(1004, "Range coordinates are outside the worksheet")
        result = cls(sheet, *rects[0])
        result._rects = rects
        return result

    @property
    def Areas(self):
        self.Parent.Parent._check()
        return Areas(self)

    @property
    def CurrentRegion(self):
        self.Parent.Parent._check()
        return Range(self.Parent, *current_region(self.Parent._raw, self.Row, self.Column))

    @property
    def ListObject(self):
        return self.Parent.ListObjects._at(self.Row, self.Column)

    def AutoFilter(self, Field=MISSING, Criteria1=MISSING, Operator=MISSING, Criteria2=MISSING,
                   SubField=MISSING, VisibleDropDown=MISSING):
        range_auto_filter(self, Field, Criteria1, Operator, Criteria2, SubField, VisibleDropDown)

    def AdvancedFilter(self, Action, CriteriaRange=MISSING, CopyToRange=MISSING, Unique=False):
        advanced_filter(self, Action, CriteriaRange, CopyToRange, Unique)

    def TextToColumns(self, Destination=MISSING, DataType=XL_DELIMITED, TextQualifier=XL_DOUBLE_QUOTE,
                      ConsecutiveDelimiter=False, Tab=True, Semicolon=False, Comma=False, Space=False,
                      Other=False, OtherChar=MISSING, FieldInfo=MISSING, DecimalSeparator=MISSING,
                      ThousandsSeparator=MISSING, TrailingMinusNumbers=False):
        text_to_columns(self, Destination, DataType, TextQualifier, ConsecutiveDelimiter,
                        Tab, Semicolon, Comma, Space, Other, OtherChar, FieldInfo,
                        DecimalSeparator, ThousandsSeparator, TrailingMinusNumbers)

    def Sort(self, Key1=MISSING, Order1=XL_ASCENDING, Key2=MISSING, Type=MISSING,
             Order2=XL_ASCENDING, Key3=MISSING, Order3=XL_ASCENDING, Header=XL_NO,
             OrderCustom=MISSING, MatchCase=False, Orientation=XL_SORT_ROWS, SortMethod=1,
             DataOption1=XL_SORT_NORMAL, DataOption2=XL_SORT_NORMAL, DataOption3=XL_SORT_NORMAL):
        sort_range(self, (Key1, Key2, Key3), (Order1, Order2, Order3),
                   (DataOption1, DataOption2, DataOption3), Header, MatchCase, Orientation,
                   OrderCustom, SortMethod, Type)

    def RemoveDuplicates(self, Columns, Header=XL_NO):
        remove_duplicates(self, Columns, Header)

    def SpecialCells(self, Type, Value=MISSING):
        self.Parent.Parent._check()
        rects = special_cells(self.Parent._raw, self._rects, (self.Row, self.Column),
                             integer(Type), Value, self._read)
        return Range._from_rects(self.Parent, rects)

    @property
    def Cells(self):
        return self

    @property
    def Count(self):
        size = self.CountLarge
        if size > 2**31 - 1:
            raise VBAError(6)
        return size

    @property
    def CountLarge(self):
        return sum(map(rect_size, self._rects))

    @property
    def _width(self):
        return self._right - self.Column + 1

    @property
    def Rows(self):
        return RangeAxis(self.Areas.Item(1), True)

    @property
    def Columns(self):
        return RangeAxis(self.Areas.Item(1), False)

    @property
    def EntireRow(self):
        return Range._from_rects(self.Parent, union_rects(
            (top, 1, bottom, MAX_COLUMN) for top, _, bottom, _ in self._rects
        ))

    @property
    def EntireColumn(self):
        return Range._from_rects(self.Parent, union_rects(
            (1, left, MAX_ROW, right) for _, left, _, right in self._rects
        ))

    def Item(self, RowIndex, ColumnIndex=MISSING):
        row = integer(RowIndex)
        if ColumnIndex is MISSING:
            pos, offset = divmod(row - 1, self._width)
            return Range(self.Parent, self.Row + pos, self.Column + offset,
                         self.Row + pos, self.Column + offset)
        column = column_index_from_string(ColumnIndex) if isinstance(ColumnIndex, str) and ColumnIndex.isalpha() else integer(ColumnIndex)
        row, column = self.Row + row - 1, self.Column + column - 1
        return Range(self.Parent, row, column, row, column)

    def __iter__(self):
        for row, column in self._positions():
            yield Range(self.Parent, row, column, row, column)

    def _positions(self):
        self.Parent.Parent._check()
        yield from positions(self._rects)

    def _contains(self, row, col):
        return any(contains(rect, row, col) for rect in self._rects)

    def _existing_positions(self):
        return existing_positions(self._rects, self.Parent._raw._cells)

    def _check_materialization(self):
        if self.CountLarge > MAX_MATERIALIZED_CELLS:
            raise VBAError(1004, "Range operation exceeds the supported cell count")

    def _cell(self, row, column):
        self.Parent.Parent._check()
        return self.Parent._raw.cell(row, column)

    def _read(self, row, col, formula=False):
        self.Parent.Parent._check()
        cell = self.Parent._raw._cells.get((row, col))
        if cell is not None and cell.data_type == "f" and not formula:
            return self.Parent.Parent._cached_value(self.Parent._raw, row, col)
        return _sheet_value(cell)

    def Find(self, What, After=MISSING, LookIn=MISSING, LookAt=MISSING, SearchOrder=MISSING,
             SearchDirection=XL_NEXT, MatchCase=False, MatchByte=MISSING, SearchFormat=False):
        direction = integer(SearchDirection)
        if direction not in {XL_NEXT, XL_PREVIOUS}:
            raise VBAError(1004, "Invalid Range.Find SearchDirection")
        app = self.Application
        query = find_query(app._search_options, _cell_text(What), LookIn, LookAt, SearchOrder,
                           MatchCase, MatchByte, SearchFormat)
        result = self._find(query, After, direction)
        app._search_options = app._last_find = query
        return result

    def FindNext(self, After=MISSING):
        return self._find(self.Application._last_find, After, XL_NEXT)

    def FindPrevious(self, After=MISSING):
        return self._find(self.Application._last_find, After, XL_PREVIOUS)

    def _find(self, query, after, direction):
        self.Parent.Parent._check()
        if after is MISSING or after is None:
            start = (self.Row, self.Column)
        elif (isinstance(after, Range) and after.Parent is self.Parent and after.CountLarge == 1
              and self._contains(after.Row, after.Column)):
            start = (after.Row, after.Column)
        else:
            raise VBAError(1004, "Range.Find After must be a single cell in the search range")
        if query is None:
            return None

        def order(position):
            row, col = position
            first, second = (row, col) if query.order == XL_BY_ROWS else (col, row)
            return (-first, -second) if direction == XL_PREVIOUS else (first, second)

        start_order = order(start)
        matches = query.matcher()
        best, best_rank = None, None
        # Use the sparse worksheet cells even when VBA searches all of Cells.
        for position in self._existing_positions():
            position_order = order(position)
            rank = (position_order <= start_order, position_order)
            if best_rank is not None and rank >= best_rank:
                continue
            if query.search_format and not self._matches_format(position):
                continue
            if query.search_format and not query.text:
                best, best_rank = position, rank
                continue
            value = self._find_value(*position, query.look_in)
            if value is not EMPTY and matches(_cell_text(value)):
                best, best_rank = position, rank
        if best is None:
            return None
        row, column = best
        return Range(self.Parent, row, column, row, column)

    def _matches_format(self, position):
        cell = self.Parent._raw._cells[position]
        return not isinstance(cell, MergedCell) and self.Application.FindFormat._matches(cell)

    def Replace(self, What, Replacement, LookAt=MISSING, SearchOrder=MISSING, MatchCase=MISSING,
                MatchByte=MISSING, SearchFormat=False, ReplaceFormat=False, FormulaVersion=MISSING):
        book = self.Parent.Parent
        book._check()
        if FormulaVersion is not MISSING and integer(FormulaVersion) not in {XL_REPLACE_FORMULA, XL_REPLACE_FORMULA2}:
            raise VBAError(1004, "Invalid Range.Replace FormulaVersion")
        app = self.Application
        query = find_query(app._search_options, _cell_text(What), MISSING, LookAt, SearchOrder,
                           app._last_replace_case if MatchCase is MISSING else MatchCase,
                           MatchByte, SearchFormat)
        replacement = _cell_text(Replacement)
        replace_format = truth(ReplaceFormat)
        substitute = query.replacer(replacement)
        found = False
        if query.text or query.search_format:
            for position in self._existing_positions():
                cell = self.Parent._raw._cells[position]
                if isinstance(cell, MergedCell) or (query.search_format and not self._matches_format(position)):
                    continue
                value = self._find_value(*position, XL_FORMULAS)
                original = "" if value is EMPTY else _cell_text(value)
                if not query.text:
                    new_text, matched = replacement or original, True
                elif value is EMPTY:
                    continue
                else:
                    new_text, matched = substitute(original)
                if not matched:
                    continue
                if new_text != original:
                    self._replace_cell_text(cell, new_text)
                if replace_format:
                    app.ReplaceFormat._apply(cell)
                    book._saved = False
                found = True
        app._search_options = query
        app._last_replace_case = query.match_case
        return found

    def _replace_cell_text(self, cell, text):
        if not text:
            self._store_cell(cell, EMPTY)
            return
        if cell.data_type == "f" and isinstance(cell.value, ArrayFormula) and text.startswith("="):
            formula = copy(cell.value)
            formula.text = text
            self._store_cell(cell, formula)
            return
        value = text
        if cell.data_type == "n":
            try:
                value = numeric(text)
            except VBAError as error:
                if error.number not in {6, 13}:
                    raise
        elif cell.data_type == "b" and text.casefold() in {"true", "false"}:
            value = text.casefold() == "true"
        data_type = "s" if cell.number_format == "@" and isinstance(value, str) and cell.data_type != "f" else None
        self._store_cell(cell, value, data_type)

    def _find_value(self, row, col, look_in):
        if look_in == XL_COMMENTS:
            note = self.Parent._raw._cells[row, col].comment
            return note.text if note is not None else EMPTY
        value = self._read(row, col, formula=look_in == XL_FORMULAS)
        if isinstance(value, ArrayFormula):
            return value.text if value.text is not None else EMPTY
        if isinstance(value, DataTableFormula):
            return EMPTY
        return value

    def _values(self, formula):
        if len(self._rects) > 1:
            return self.Areas.Item(1)._values(formula)
        if self.CountLarge == 1:
            return self._read(self.Row, self.Column, formula)
        self._check_materialization()
        array = VBAArray(((1, self._bottom - self.Row + 1), (1, self._width)))
        for row, column in self._positions():
            value = self._read(row, column, formula)
            if value is not EMPTY:
                array.set((row - self.Row + 1, column - self.Column + 1), value)
        return array

    def _store_cell(self, cell, value, data_type=None, *, cached=EMPTY):
        if isinstance(cell, MergedCell):
            raise VBAError(1004, "Cannot change part of a merged cell")
        if isinstance(value, ErrorValue):
            if value.code not in EXCEL_ERRORS:
                raise VBAError(1004, f"Excel cannot store error code {value.code}")
            cell.value = EXCEL_ERRORS[value.code]
            cell.data_type = "e"
        else:
            cell.value = None if value is EMPTY or value is NULL else value
            if data_type is not None and cell.value is not None:
                cell.data_type = data_type
        book = self.Parent.Parent
        position = self.Parent._raw, cell.row, cell.column
        book._changed_formulas.add(position)
        if cell.data_type == "f" and cached is not EMPTY:
            book._moved_formula_results[position] = cached
        else:
            book._moved_formula_results.pop(position, None)
        book._saved = False

    def _write(self, value):
        if isinstance(value, Range):
            value = value.Value
        array = value if isinstance(value, VBAArray) else None
        if array is not None and len(self._rects) > 1:
            raise VBAError(1004, "Array assignment requires a single area")
        if array is not None and (array.bounds is None or len(array.bounds) not in {1, 2}):
            raise VBAError(1004, "Expected a one- or two-dimensional array")
        book = self.Parent.Parent
        book._check()
        if value is EMPTY or value is NULL:
            positions = self._existing_positions()
        else:
            self._check_materialization()
            positions = self._positions()
        for row, col in positions:
            cell = self._cell(row, col)
            item = value
            if array is not None:
                rows = row - self.Row
                columns = col - self.Column
                offsets = (columns,) if len(array.bounds) == 1 else (rows, columns)
                indices = tuple(lower + offset for offset, (lower, _) in zip(offsets, array.bounds))
                if any(index > bound[1] for index, bound in zip(indices, array.bounds)):
                    self._store_cell(cell, "#N/A")
                    continue
                item = array.get(indices)
            self._store_cell(cell, item)

    @property
    def Value(self):
        return self._values(False)

    @Value.setter
    def Value(self, value):
        self._write(value)

    Value2 = Value

    @property
    def Formula(self):
        return self._values(True)

    @Formula.setter
    def Formula(self, value):
        self._write(value)

    def _vba_default_value(self):
        return self.Value

    def _vba_assign_default(self, value):
        self.Value = value

    @property
    def Text(self):
        if self.CountLarge != 1:
            return NULL
        return _cell_text(self.Value)

    @property
    def Font(self):
        return RangeFont(self)

    @property
    def Interior(self):
        return RangeInterior(self)

    @property
    def NumberFormat(self):
        self.Parent.Parent._check()
        formats = {self._cell(r, c).number_format for r, c in self._existing_positions()}
        if not formats:
            return "General"
        if len(formats) > 1:
            return NULL
        first = formats.pop()
        if first == "General" or sum(1 for _ in self._existing_positions()) == self.CountLarge:
            return first
        return NULL

    @NumberFormat.setter
    def NumberFormat(self, value):
        self._check_materialization()
        for row, col in self._positions():
            self._cell(row, col).number_format = string(value)
        self.Parent.Parent._saved = False

    @property
    def Address(self):
        return self.address()

    def address(self, RowAbsolute=True, ColumnAbsolute=True, ReferenceStyle=1, External=False,
                RelativeTo=MISSING):
        if integer(ReferenceStyle) != 1 or RelativeTo is not MISSING:
            raise VBAError(1004, "Only A1-style addresses are supported")

        def coordinate(row, col):
            return ("$" if truth(ColumnAbsolute) else "") + get_column_letter(col) + (
                "$" if truth(RowAbsolute) else "") + str(row)

        prefix = ""
        if truth(External):
            sheet = self.Parent.Name.replace("'", "''")
            prefix = f"'[{self.Parent.Parent.Name}]{sheet}'!"
        addresses = []
        for top, left, bottom, right in self._rects:
            result = coordinate(top, left)
            if (top, left) != (bottom, right):
                result += ":" + coordinate(bottom, right)
            addresses.append(prefix + result)
        return ",".join(addresses)

    def Offset(self, RowOffset=0, ColumnOffset=0):
        row, column = integer(RowOffset), integer(ColumnOffset)
        return Range._from_rects(self.Parent, (
            (top + row, left + column, bottom + row, right + column)
            for top, left, bottom, right in self._rects
        ))

    def Resize(self, RowSize=MISSING, ColumnSize=MISSING):
        height = self._bottom - self.Row + 1 if RowSize is MISSING else integer(RowSize)
        width = self._width if ColumnSize is MISSING else integer(ColumnSize)
        return Range(self.Parent, self.Row, self.Column, self.Row + height - 1, self.Column + width - 1)

    def Range(self, Cell1, Cell2=MISSING):
        relative = self.Parent.Range(Cell1, Cell2)
        return relative.Offset(self.Row - 1, self.Column - 1)

    def End(self, Direction):
        steps = {-4162: (-1, 0), -4121: (1, 0), -4159: (0, -1), -4161: (0, 1)}
        if integer(Direction) not in steps:
            raise VBAError(1004)
        dy, dx = steps[integer(Direction)]
        row, col = self.Row, self.Column
        raw = self.Parent._raw
        self.Parent.Parent._check()

        def filled(r, c):
            cell = raw._cells.get((r, c))
            return cell is not None and cell.value is not None

        def inside(r, c):
            return 1 <= r <= MAX_ROW and 1 <= c <= MAX_COLUMN

        adjacent = row + dy, col + dx
        if inside(*adjacent) and filled(row, col) and filled(*adjacent):
            while inside(row + dy, col + dx) and filled(row + dy, col + dx):
                row, col = row + dy, col + dx
        elif inside(*adjacent):
            candidates = [((r - row) * dy + (c - col) * dx, r, c)
                          for (r, c), cell in raw._cells.items() if cell.value is not None
                          and (not dy and r == row or not dx and c == col)
                          and (r - row) * dy + (c - col) * dx > 0]
            if candidates:
                _, row, col = min(candidates)
            else:
                row = (MAX_ROW if dy > 0 else 1) if dy else row
                col = (MAX_COLUMN if dx > 0 else 1) if dx else col
        return Range(self.Parent, row, col, row, col)

    def Select(self):
        if self.Application.ActiveWorkbook is not self.Parent.Parent or self.Application.ActiveSheet is not self.Parent:
            raise VBAError(1004, "Selection requires an active worksheet")
        self.Parent._selected = self.Address
        self.Application.Selection = self
        self.Application.ActiveCell = self.Item(1, 1)

    def Activate(self):
        self.Select()

    def ClearContents(self):
        self.Value = EMPTY

    def Clear(self):
        self.ClearContents()
        for row, col in self._existing_positions():
            self._cell(row, col)._style = None

    def _require_single_area(self, operation):
        if len(self._rects) != 1:
            raise VBAError(1004, f"{operation} requires a single area")

    def Copy(self, Destination=MISSING):
        self._require_single_area("Copy")
        self._check_materialization()
        if Destination is not MISSING and not isinstance(Destination, Range):
            raise VBAError(424)

        entries = []
        style_names = ("alignment", "border", "fill", "font", "number_format", "protection")
        for row, col in self._positions():
            cell = self.Parent._raw._cells.get((row, col))
            value, data_type, cached, styles = None, None, EMPTY, {}
            if cell is not None:
                value, data_type = copy(cell.value), cell.data_type
                if Destination is MISSING and data_type == "f":
                    cached = self._read(row, col)
                if cell.has_style:
                    styles = {name: copy(getattr(cell, name)) for name in style_names}
            entries.append(ClipboardCell(row - self.Row, col - self.Column, value, data_type, cached, styles))
        if Destination is MISSING:
            self.Application._clipboard = entries
            self.Application.CutCopyMode = 1
        else:
            Destination._paste(entries)

    def _paste(self, entries, mode=XL_PASTE_ALL, transpose=False):
        self._require_single_area("Paste")
        self.Parent.Parent._check()

        def coordinates(entry):
            if transpose:
                return self.Row + entry.column, self.Column + entry.row
            return self.Row + entry.row, self.Column + entry.column

        last_row, last_col = coordinates(entries[-1])
        if last_row > MAX_ROW or last_col > MAX_COLUMN:
            raise VBAError(1004, "Paste area falls outside the worksheet")
        raw = self.Parent._raw
        if any(isinstance(raw._cells.get(coordinates(entry)), MergedCell) for entry in entries):
            raise VBAError(1004, "Cannot paste into part of a merged cell")

        for entry in entries:
            target = self._cell(*coordinates(entry))
            if mode != XL_PASTE_FORMATS:
                if mode == XL_PASTE_VALUES and entry.data_type == "f":
                    result = entry.cached
                    self._store_cell(target, result, "s" if isinstance(result, str) else None)
                else:
                    self._store_cell(target, copy(entry.value), entry.data_type)
            if mode != XL_PASTE_VALUES:
                target._style = None
                for name, style in entry.styles.items():
                    setattr(target, name, copy(style))
                self.Parent.Parent._saved = False

    def PasteSpecial(self, Paste=XL_PASTE_ALL, Operation=XL_PASTE_NO_OPERATION, SkipBlanks=False, Transpose=False):
        mode = integer(Paste)
        if (mode not in {XL_PASTE_ALL, XL_PASTE_VALUES, XL_PASTE_FORMATS}
                or integer(Operation) != XL_PASTE_NO_OPERATION or truth(SkipBlanks)):
            raise VBAError(1004, "Unsupported PasteSpecial options")
        if self.Application._clipboard is None or not self.Application.CutCopyMode:
            raise VBAError(1004, "Clipboard is empty")
        self._paste(self.Application._clipboard, mode, truth(Transpose))



class RangeStyle:
    def __init__(self, cells):
        self._range = cells

    def _get(self, kind, transform):
        region = self._range
        region._check_materialization()
        sample = set()
        for row, col in region._positions():
            cell = region.Parent._raw._cells.get((row, col))
            style = getattr(cell, kind) if cell is not None else None
            sample.add(transform(style))
            if len(sample) > 1:
                return NULL
        return sample.pop()

    def _set(self, kind, transform):
        region = self._range
        region._check_materialization()
        for row, col in region._positions():
            cell = region._cell(row, col)
            setattr(cell, kind, transform(copy(getattr(cell, kind))))
        region.Parent.Parent._saved = False


class RangeFont(RangeStyle):
    def _field(self, name, default=None):
        return self._get("font", lambda font: getattr(font, name) if font else default)

    def _format(self, name, value):
        def apply(font):
            setattr(font, name, value)
            return font
        self._set("font", apply)

    @property
    def Bold(self):
        return self._field("bold", False)

    @Bold.setter
    def Bold(self, value):
        self._format("bold", truth(value))

    @property
    def Italic(self):
        return self._field("italic", False)

    @Italic.setter
    def Italic(self, value):
        self._format("italic", truth(value))

    @property
    def Size(self):
        return self._field("sz", 11)

    @Size.setter
    def Size(self, value):
        from .values import numeric
        size = float(numeric(value))
        if not 0 < size <= 409:
            raise VBAError(1004)
        self._format("sz", size)

    @property
    def Name(self):
        return self._field("name", "Calibri")

    @Name.setter
    def Name(self, value):
        self._format("name", string(value))

    @property
    def Color(self):
        return self._get("font", lambda font: _excel_color(font.color) if font else 0)

    @Color.setter
    def Color(self, value):
        self._format("color", _rgb(value))


class RangeInterior(RangeStyle):
    @property
    def Color(self):
        return self._get("fill", lambda fill: _excel_color(fill.fgColor) if fill and fill.patternType else 0)

    @Color.setter
    def Color(self, value):
        color = _rgb(value)
        self._set("fill", lambda _: PatternFill(patternType="solid", fgColor=color))


class Areas(Indexed):
    def __init__(self, parent):
        self.Parent = parent

    @property
    def Count(self):
        return len(self.Parent._rects)

    def Item(self, Index):
        index = integer(Index)
        if not 1 <= index <= self.Count:
            raise VBAError(1004, "Area index is outside the range")
        if self.Count == 1:
            return self.Parent
        return Range(self.Parent.Parent, *self.Parent._rects[index - 1])

    def __iter__(self):
        return (self.Item(index) for index in range(1, self.Count + 1))


class RangeAxis(Indexed):
    def __init__(self, parent, rows):
        self.parent, self.rows = parent, rows

    @property
    def Count(self):
        parent = self.parent
        return parent._bottom - parent.Row + 1 if self.rows else parent._width

    @property
    def EntireRow(self):
        return self.parent.EntireRow

    @property
    def EntireColumn(self):
        return self.parent.EntireColumn

    def Item(self, Index):
        index = column_index_from_string(Index) if not self.rows and isinstance(Index, str) and Index.isalpha() else integer(Index)
        offset = index - 1
        p = self.parent
        if self.rows:
            return Range(p.Parent, p.Row + offset, p.Column, p.Row + offset, p._right)
        return Range(p.Parent, p.Row, p.Column + offset, p._bottom, p.Column + offset)

    def __iter__(self):
        return (self.Item(i) for i in range(1, self.Count + 1))


class WorksheetFunction:
    def _values(self, args):
        from .values import numeric
        for arg in args:
            if isinstance(arg, Range):
                for row, col in arg._positions():
                    value = arg._read(row, col)
                    if isinstance(value, (int, float)) and not isinstance(value, bool):
                        yield value
            elif isinstance(arg, VBAArray):
                yield from (value for value in arg if isinstance(value, (int, float)) and not isinstance(value, bool))
            else:
                yield numeric(arg)

    def Sum(self, *args):
        return sum(self._values(args))

    def Min(self, *args):
        return min(self._values(args), default=0)

    def Max(self, *args):
        return max(self._values(args), default=0)

    def Count(self, *args):
        return sum(1 for _ in self._values(args))

    def Average(self, *args):
        values = list(self._values(args))
        if not values:
            raise VBAError(1004)
        return sum(values) / len(values)
