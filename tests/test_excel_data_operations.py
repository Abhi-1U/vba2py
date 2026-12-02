from datetime import datetime
from pathlib import Path

import pytest
from openpyxl import load_workbook

from vba2py import VBAError, compile_source
from vba2py.runtime.values import EMPTY

FIXTURE = Path(__file__).parent / "fixtures" / "sample.xlsm"

SOURCE = """
Option Explicit
Sub SortData()
    Range("A1:D6").Sort Key1:="Group", Order1:=xlAscending, Key2:=Range("B1"), _
        Order2:=xlDescending, Header:=xlYes, DataOption2:=xlSortTextAsNumbers
End Sub

Sub SortColumns()
    Range("A1:D2").Sort Key1:=Range("A1"), SortMethod:=xlPinYin, Orientation:=xlSortColumns, _
        Header:=xlYes, Order1:=xlAscending
End Sub

Sub Deduplicate()
    Range("A1:D6").RemoveDuplicates Columns:=Array(1, 2), Header:=xlYes
End Sub

Sub FilterRows()
    With Range("A1:C7")
        .AutoFilter Field:=1, Criteria1:=Array("North", "West"), Operator:=xlFilterValues
        .AutoFilter Field:=2, Criteria1:=">=10", Operator:=xlAnd, Criteria2:="<25"
    End With
End Sub

Sub ClearQuantityCriteria()
    Range("A1").AutoFilter Field:=2
End Sub

Sub ShowRows()
    If ActiveSheet.FilterMode Then ActiveSheet.ShowAllData
End Sub

Sub ToggleAutoFilter()
    Range("A1:C7").AutoFilter
End Sub

Sub TopScores()
    Range("A1:B6").AutoFilter Field:=2, Criteria1:="2", Operator:=xlTop10Items
End Sub

Sub FilterMonths()
    Range("A1:B6").AutoFilter Field:=2, Criteria2:=Array(1, "2/29/2024", 2, "3/3/2024")
End Sub

Sub AdvancedCopy()
    Range("A1").AdvancedFilter Action:=xlFilterCopy, CriteriaRange:=Range("E1:G3"), _
        CopyToRange:=Range("I1:J1"), Unique:=True
End Sub

Sub AdvancedInPlace()
    Range("A1:C6").AdvancedFilter Action:=xlFilterInPlace, CriteriaRange:=Range("E1:G3"), Unique:=True
End Sub

Function CreateTable() As String
    Dim tbl As ListObject, added As ListRow, fld As ListColumn
    Set tbl = ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1:B3"), , xlYes, , "TableStyleMedium4")
    tbl.Name = "SalesData"
    Set fld = tbl.ListColumns.Add
    fld.Name = "Tag"
    Set added = tbl.ListRows.Add(AlwaysInsert:=False)
    added.Range.Cells(1, 1).Value = "North"
    added.Range.Cells(1, 2).Value = 20
    added.Range.Cells(1, 3).Value = "new"
    tbl.Range.AutoFilter Field:=1, Criteria1:="North"
    CreateTable = CStr(ActiveSheet.ListObjects.Count) & "|" & tbl.Range.Address & "|" & _
        Range("SalesData[Amount]").Address & "|" & Range("SalesData[[#Headers],[Tag]]").Address
    If Range("A1").ListObject Is ActiveSheet.ListObjects("salesdata") Then CreateTable = CreateTable & "|same"
End Function

Sub DeleteTableRow()
    ActiveSheet.ListObjects("SalesData").ListRows(1).Delete
End Sub

Sub UnlistTable()
    ActiveSheet.ListObjects("SalesData").Unlist
End Sub

Sub BuildHeaderlessTable()
    ActiveSheet.ListObjects.Add SourceType:=xlSrcRange, Source:=Range("A1:B2"), XlListObjectHasHeaders:=xlNo
End Sub

Sub SplitDelimited()
    Range("A1:A2").TextToColumns Destination:=Range("C1"), DataType:=xlDelimited, _
        Tab:=False, Comma:=True, FieldInfo:=Array(Array(1, xlTextFormat), Array(3, xlSkipColumn), _
        Array(4, xlDMYFormat)), DecimalSeparator:=",", ThousandsSeparator:=".", TrailingMinusNumbers:=True
End Sub

Sub SplitFixed()
    Range("A4").TextToColumns Destination:=Range("C4"), DataType:=xlFixedWidth, _
        FieldInfo:=Array(Array(0, xlTextFormat), Array(3, xlSkipColumn), Array(5, xlYMDFormat))
End Sub

Sub SplitOther()
    Range("A5").TextToColumns Destination:=Range("C5"), DataType:=xlDelimited, Tab:=False, _
        TextQualifier:=xlTextQualifierSingleQuote, Other:=True, OtherChar:="|", ConsecutiveDelimiter:=True
End Sub

Sub SplitOutOfBounds()
    Range("A1").TextToColumns Destination:=Range("XFD1"), Tab:=False, Comma:=True
End Sub
"""


@pytest.fixture(scope="module")
def compiled():
    return compile_source(SOURCE)


@pytest.fixture
def program(compiled):
    project = compiled.create_program()
    project.app.Workbooks.Add()
    try:
        yield project
    finally:
        project.close()


def fill(sheet, rows, *, row=1, col=1):
    for y, values in enumerate(rows, row):
        for x, value in enumerate(values, col):
            if value is not None:
                sheet.Cells.Item(y, x).Value = value


def hidden(sheet):
    return {row for row, dim in sheet._raw.row_dimensions.items() if dim.hidden}


def test_sort_uses_multiple_keys_and_moves_formula_and_style(program):
    sheet = program.app.ActiveSheet
    fill(sheet, [("Group", "Score", "Label", "Formula"), ("b", 5, "b-low", "=5*2"),
                 ("a", "10", "a-ten", "=10*2"), ("A", 2, "a-two", "=2*2"),
                 ("b", 15, "b-high", "=15*2"), ("b", None, "blank", None)])
    sheet.Range("C5").Font.Bold = True
    sheet.Range("E2").Value = "outside"
    program.run("SortData")
    assert [sheet.Cells.Item(row, 3).Value for row in range(1, 7)] == [
        "Label", "a-ten", "a-two", "b-high", "b-low", "blank",
    ]
    assert sheet.Range("D4").Formula == "=15*2"
    assert sheet.Range("C4").Font.Bold is True
    assert sheet.Range("E2").Value == "outside"


def test_sort_columns_keeps_first_column_as_header(program):
    sheet = program.app.ActiveSheet
    fill(sheet, [("header", 6, 2, 4), ("label", "six", "two", "four")])
    program.run("SortColumns")
    assert [sheet.Cells.Item(2, col).Value for col in range(1, 5)] == ["label", "two", "four", "six"]


def test_remove_duplicates_preserves_first_row_and_compacts_only_the_range(program):
    sheet = program.app.ActiveSheet
    fill(sheet, [("Group", "Score", "Label", "Formula"), ("a", 5, "first", "=1*2"),
                 ("A", 5, "discard", "=2*2"), ("a", 7, "second", "=3*2"),
                 ("b", 15, "third", "=4*2"), ("b", 15, "discard", None)])
    sheet.Range("C5").Font.Bold = True
    sheet.Range("E6").Value = "outside"
    program.run("Deduplicate")
    assert [sheet.Cells.Item(row, 3).Value for row in range(1, 7)] == [
        "Label", "first", "second", "third", EMPTY, EMPTY,
    ]
    assert sheet.Range("D4").Formula == "=4*2"
    assert sheet.Range("C4").Font.Bold is True
    assert sheet.Range("E6").Value == "outside"


def test_autofilter_combines_fields_preserves_manual_rows_and_toggles(program):
    sheet = program.app.ActiveSheet
    fill(sheet, [("Region", "Score", "Name"), ("North", 10, "one"), ("West", 11, "two"),
                 ("South", 10, "three"), ("West", 32, "four"), ("North", 2, "five"),
                 ("west", 23, "six")])
    sheet._raw.row_dimensions[3].hidden = True
    program.run("FilterRows")
    assert hidden(sheet) == {3, 4, 5, 6}
    assert sheet.AutoFilterMode and sheet.FilterMode and sheet.AutoFilter.Range.Address == "$A$1:$C$7"
    assert sheet.Range("A1:A7").SpecialCells(12).Address == "$A$1:$A$2,$A$7"
    program.run("ClearQuantityCriteria")
    assert hidden(sheet) == {3, 4}
    program.run("ShowRows")
    assert hidden(sheet) == {3}
    assert sheet.AutoFilterMode and not sheet.FilterMode
    program.run("ToggleAutoFilter")
    assert not sheet.AutoFilterMode


def test_autofilter_top_ties_and_date_groups(program):
    sheet = program.app.ActiveSheet
    fill(sheet, [("Name", "Score"), ("one", 99), ("two", 80), ("three", 80), ("four", 50), ("five", 20)])
    program.run("TopScores")
    assert hidden(sheet) == {5, 6}
    for row, stamp in enumerate((datetime(2024, 2, 10), datetime(2024, 2, 29), datetime(2024, 3, 3),
                                 datetime(2024, 3, 4), datetime(2025, 2, 10)), 2):
        sheet.Cells.Item(row, 2).Value = stamp
    program.run("FilterMonths")
    assert hidden(sheet) == {5, 6}


def test_advanced_filter_projects_columns_and_combines_criteria(program):
    sheet = program.app.ActiveSheet
    fill(sheet, [("Region", "Amount", "Tag"), ("North", 12, "a"), ("north", 12, "a"),
                 ("North", 20, "b"), ("South", 13, "c"), ("West", 14, "d")])
    # The repeated Amount header forms a bounded condition, and the second criteria row is ORed.
    fill(sheet, [("Region", "Amount", "Amount"), ("North", ">=10", "<15"), ("West", None, None)], col=5)
    fill(sheet, [("Tag", "Amount")], col=9)
    program.run("AdvancedCopy")
    assert [[sheet.Cells.Item(r, c).Value for c in (9, 10)] for r in range(1, 5)] == [
        ["Tag", "Amount"], ["a", 12], ["d", 14], [EMPTY, EMPTY],
    ]
    assert not hidden(sheet)
    program.run("AdvancedInPlace")
    assert hidden(sheet) == {3, 4, 5}
    program.run("ShowRows")
    assert not hidden(sheet)


def test_listobjects_structured_refs_table_filter_and_roundtrip(compiled, tmp_path):
    project = compiled.create_program()
    sheet = project.app.Workbooks.Add().ActiveSheet
    output = tmp_path / "table.xlsx"
    try:
        fill(sheet, [("Region", "Amount"), ("North", 10), ("West", 11)])
        assert project.run("CreateTable") == "1|$A$1:$C$4|$B$2:$B$4|$C$1|same"
        assert hidden(sheet) == {3}
        sheet.Parent.SaveAs(output)
    finally:
        project.close()

    raw_book = load_workbook(output)
    try:
        raw = raw_book.active
        assert raw.tables["SalesData"].ref == "A1:C4"
        assert [col.name for col in raw.tables["SalesData"].tableColumns] == ["Region", "Amount", "Tag"]
        assert raw.tables["SalesData"].tableStyleInfo.name == "TableStyleMedium4"
        assert raw.tables["SalesData"].autoFilter.filterColumn[0].customFilters.customFilter[0].val == "North"
        assert raw.row_dimensions[3].hidden
    finally:
        raw_book.close()

    reloaded = compiled.create_program(output)
    try:
        sheet = reloaded.app.ActiveSheet
        assert sheet.ListObjects.Item("SalesData").DataBodyRange.Address == "$A$2:$C$4"
        reloaded.run("ShowRows")
        assert not hidden(sheet)
        reloaded.run("DeleteTableRow")
        assert sheet.ListObjects.Item(1).Range.Address == "$A$1:$C$3"
        assert sheet.Range("A2").Value == "West"
        reloaded.run("UnlistTable")
        assert sheet.ListObjects.Count == 0 and sheet.Range("C3").Value == "new"
    finally:
        reloaded.close()


def test_table_can_create_headers_and_shift_source_values(program):
    sheet = program.app.ActiveSheet
    fill(sheet, [(1, 2), (3, 4), (99, None)])
    program.run("BuildHeaderlessTable")
    assert sheet.ListObjects.Item(1).Range.Address == "$A$1:$B$3"
    assert sheet.Range("A1").Value == "Column1"
    assert sheet.Range("A2").Value == 1
    assert sheet.Range("A3").Value == 3
    assert sheet.Range("A4").Value == 99


def test_text_to_columns_delimiters_types_quotes_and_fixed_width(program):
    sheet = program.app.ActiveSheet
    fill(sheet, [('001,"1.234,56",skip,31/12/2025',), ('002,"10,25-",skip,01/01/2026',),
                 (None,), ("003xx20260420",), ("'a|b'||5|TRUE",)])
    program.run("SplitDelimited")
    assert [sheet.Cells.Item(1, c).Value for c in (3, 4, 5)] == [
        "001", pytest.approx(1234.56), datetime(2025, 12, 31),
    ]
    assert sheet.Range("C1").NumberFormat == "@" and sheet.Range("D2").Value == pytest.approx(-10.25)
    assert sheet.Range("A1").Value.startswith("001,")
    program.run("SplitFixed")
    assert sheet.Range("C4").Value == "003" and sheet.Range("D4").Value == datetime(2026, 4, 20)
    program.run("SplitOther")
    assert [sheet.Cells.Item(5, c).Value for c in (3, 4, 5)] == ["a|b", 5, True]


def test_text_to_columns_validates_output_before_writing(program):
    sheet = program.app.ActiveSheet
    sheet.Range("A1").Value = "1,2"
    sheet.Range("XFD1").Value = "keep"
    with pytest.raises(VBAError, match="outside the worksheet") as failure:
        program.run("SplitOutOfBounds")
    assert failure.value.number == 1004
    assert sheet.Range("XFD1").Value == "keep"


def test_sort_preserves_saved_formula_result_at_new_position():
    compiled = compile_source("""
Option Explicit
Sub SortCached()
    Range("A1:B2").Sort Key1:=Range("B1"), Order1:=xlAscending
End Sub
""")
    project = compiled.create_program(FIXTURE)
    try:
        sheet = project.app.ActiveSheet
        fill(sheet, [(None, 2), ("before", 1)])
        project.run("SortCached")
        assert sheet.Range("A1").Value == "before"
        assert sheet.Range("A2").Formula == "=1+2"
        assert sheet.Range("A2").Value == 3
        sheet.Range("A2").Formula = "=2+2"
        assert sheet.Range("A2").Value is EMPTY
    finally:
        project.close()


def test_table_deduplication_resizes_table_and_preserves_totals():
    compiled = compile_source("""
Option Explicit
Function ShrinkTable() As String
    Dim tbl As ListObject
    Set tbl = ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1:B4"), , xlYes)
    tbl.ShowTotals = True
    tbl.TotalsRowRange.Cells(1, 2).Formula = "=SUM(B2:B4)"
    tbl.Range.RemoveDuplicates Columns:=Array(1)
    ShrinkTable = tbl.Range.Address & "|" & tbl.TotalsRowRange.Address & "|" & CStr(tbl.ListRows.Count)
End Function
""")
    project = compiled.create_program()
    try:
        sheet = project.app.Workbooks.Add().ActiveSheet
        fill(sheet, [("Region", "Amount"), ("North", 3), ("north", 4), ("West", 5)])
        assert project.run("ShrinkTable") == "$A$1:$B$4|$A$4:$B$4|2"
        assert sheet.Range("A3").Value == "West"
        assert sheet.Range("A4").Value == "Total"
        assert sheet.Range("B4").Formula == "=SUM(B2:B4)"
        assert sheet.Range("A5").Value is EMPTY
    finally:
        project.close()


def test_filter_header_only_expands_and_exposes_filter_criteria():
    compiled = compile_source("""
Option Explicit
Function ActiveCriteria() As String
    Range("A1:B1").AutoFilter Field:=2, Criteria1:=">=10"
    ActiveCriteria = ActiveSheet.AutoFilter.Range.Address & "|" & _
        ActiveSheet.AutoFilter.Filters(2).Criteria1 & "|" & CStr(ActiveSheet.AutoFilter.Filters(2).On)
End Function
""")
    project = compiled.create_program()
    try:
        sheet = project.app.Workbooks.Add().ActiveSheet
        fill(sheet, [("Region", "Amount"), ("North", 10), ("South", 3)])
        assert project.run("ActiveCriteria") == "$A$1:$B$3|>=10|True"
        assert hidden(sheet) == {3}
    finally:
        project.close()
