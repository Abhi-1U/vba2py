from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font
from openpyxl.worksheet.datavalidation import DataValidation

from vba2py import VBAError, compile_source

FIXTURE = Path(__file__).parent / "fixtures" / "sample.xlsm"

SOURCE = """
Option Explicit

Sub PasteModes()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Data")
    With ws
        .Range("B1").Value = "keep types"
        .Range("A2").Value = False
        .Range("A1").NumberFormat = "0.000"
        .Range("A2").NumberFormat = "0.00"
        .Range("C3").NumberFormat = "0"
        .Range("G3").Formula = "=8+9"
        .Range("H3").NumberFormat = "0.00"
        .Range("A1:B2").Copy
        .Range("C3").PasteSpecial Paste:=xlPasteValues, Transpose:=True
        .Range("G3").PasteSpecial Paste:=xlPasteFormats, Transpose:=True
        .Range("K3").PasteSpecial Paste:=xlPasteAll, Transpose:=True
    End With
End Sub

Function FindAndReplace() As String
    Dim area As Range, hit As Range, found As Boolean
    Set area = Range("A1:E2")
    Application.FindFormat.Clear
    Application.FindFormat.Font.Bold = True
    Application.FindFormat.NumberFormat = "0.00"
    Set hit = area.Find(What:="ap?le", LookAt:=xlPart, SearchFormat:=True)
    FindAndReplace = hit.Address
    Set hit = area.Find(What:="", SearchFormat:=True)
    FindAndReplace = FindAndReplace & "|" & hit.Address
    Application.ReplaceFormat.Interior.Color = RGB(10, 20, 30)
    found = area.Replace(What:="apple", Replacement:="pear", LookAt:=xlPart, _
                         SearchFormat:=True, ReplaceFormat:=True)
    FindAndReplace = FindAndReplace & "|" & CStr(found)
    Application.FindFormat.Clear
    found = area.Replace(What:="K~*Y", Replacement:="x", LookAt:=xlWhole)
    FindAndReplace = FindAndReplace & "|" & CStr(found)
    found = area.Replace(What:="SUM", Replacement:="MAX", LookAt:=xlPart, MatchCase:=True, _
                         FormulaVersion:=xlReplaceFormula2)
    FindAndReplace = FindAndReplace & "|" & CStr(found)
    found = area.Replace(What:="missing", Replacement:="none")
    FindAndReplace = FindAndReplace & "|" & CStr(found)
End Function

Sub ReplaceTypes()
    Range("A2").Replace What:="5", Replacement:="8", LookAt:=xlPart
    Range("B2").Replace What:="false", Replacement:="true", LookAt:=xlWhole
    Range("C2").Replace What:="ガ", Replacement:="x", LookAt:=xlPart
End Sub

Function RegionAddress() As String
    RegionAddress = Range("B2").CurrentRegion.Address & "|" & Range("J20").CurrentRegion.Address
End Function

Function AreaSummary() As String
    Dim items As Range, item As Range, shared As Range
    Set items = Union(Range("B2:B4"), Range("D2:D5"), Arg3:=Range("B3:B5"))
    AreaSummary = CStr(items.CountLarge) & ":" & CStr(items.Areas.Count)
    For Each item In items.Areas
        AreaSummary = AreaSummary & "|" & item.Address(False, False)
    Next
    Set shared = Application.Intersect(items, Range("B3:D4"))
    AreaSummary = AreaSummary & "|" & shared.Address
    Set shared = Intersect(shared, Range("D4"), Range("F1:F5"))
    AreaSummary = AreaSummary & "|" & CStr(shared Is Nothing)
    items.Value = "marked"
End Function

Function Special(ByVal cellType As Long, Optional ByVal mask As Variant) As String
    Dim result As Range
    On Error Resume Next
    If IsMissing(mask) Then
        Set result = Range("A1:E5").SpecialCells(cellType)
    Else
        Set result = Range("A1:E5").SpecialCells(Type:=cellType, Value:=mask)
    End If
    If result Is Nothing Then
        Special = CStr(Err.Number)
    Else
        Special = result.Address & "|" & CStr(result.CountLarge)
    End If
End Function

Function MultiAreaSpecial() As String
    Dim result As Range
    Set result = Range("A1,A3,C1:C3").SpecialCells(xlCellTypeConstants, xlNumbers + xlLogical)
    MultiAreaSpecial = result.Address & "|" & result.Areas(2).Address
End Function

Sub CrossSheet()
    Dim result As Range
    Set result = Application.Union(Worksheets(1).Cells(1, 1), Worksheets(2).Cells(1, 1))
End Sub

Sub InvalidPaste()
    Range("A1:B2").Copy
    Range("XFD1048576").PasteSpecial Paste:=xlPasteValues, Transpose:=True
End Sub
"""


@pytest.fixture(scope="module")
def compiled():
    return compile_source(SOURCE)


@pytest.fixture
def program(compiled):
    p = compiled.create_program()
    p.app.Workbooks.Add()
    try:
        yield p
    finally:
        p.close()


def test_paste_modes_preserve_values_or_format_and_transpose(compiled, tmp_path):
    p = compiled.create_program(FIXTURE)
    output = tmp_path / "transposed.xlsx"
    try:
        p.run("PasteModes")
        p.this_workbook.SaveAs(output)
    finally:
        p.close()

    workbook = load_workbook(output)
    try:
        cells = workbook["Data"]
        assert [cells[key].value for key in ("C3", "C4", "D3", "D4")] == [3, "keep types", False, None]
        assert cells["C3"].data_type == "n"
        assert cells["C3"].number_format == "0"
        assert cells["D3"].number_format == "General"
        assert cells["G3"].value == "=8+9" and cells["G3"].number_format == "0.000"
        assert cells["H3"].value is None and cells["H3"].number_format == "0.00"
        assert cells["K3"].value == "=1+2" and cells["K3"].number_format == "0.000"
        assert cells["K4"].value == "keep types"
    finally:
        workbook.close()


def test_paste_invalid_transposed_destination_is_rejected_before_writing(program):
    dest = program.app.Range("XFD1048576")
    dest.Value = "keep"
    with pytest.raises(VBAError, match="Paste area falls outside"):
        program.run("InvalidPaste")
    assert dest.Value == "keep"


def test_find_format_replace_format_and_wildcards(program):
    for address, value in {"A1": "APPLE + apple", "B1": "apple", "C1": "K*Y", "E1": "=SUM(1,2)"}.items():
        program.app.Range(address).Value = value
    match = program.app.Range("A1")
    match.Font.Bold = True
    match.NumberFormat = "0.00"
    program.app.Range("B1").NumberFormat = "0.00"
    # A styled empty cell can be found using only format criteria.
    blank = program.app.Range("B2")
    blank.Font.Bold = True
    blank.NumberFormat = "0.00"
    assert program.run("FindAndReplace") == "$A$1|$B$2|True|True|True|False"
    assert match.Value == "pear + pear"
    assert match.Font.Bold is True and match.Interior.Color == 1971210
    assert program.app.Range("B1").Value == "apple"
    assert program.app.Range("C1").Value == "x"
    assert program.app.Range("E1").Formula == "=MAX(1,2)"
    assert program.app.ActiveCell.Address == "$A$1"


def test_replace_preserves_number_boolean_and_unmatched_text(program):
    area = program.app.Range
    area("A2").Value = 15
    area("B2").Value = False
    area("C2").Value = "ｶﾞ / Ｔｅｘｔ"
    program.run("ReplaceTypes")
    assert area("A2").Value == 18
    assert area("B2").Value is True
    assert area("C2").Value == "x / Ｔｅｘｔ"


def test_current_region_stops_at_blank_rows_and_columns(program):
    for address in ("A1", "A2", "B1", "B2", "C1", "C3", "E1", "B5"):
        program.app.Range(address).Value = address
    assert program.run("RegionAddress") == "$A$1:$C$3|$J$20"


def test_union_intersection_and_area_iteration_preserve_gaps(program):
    assert program.run("AreaSummary") == "8:2|B2:B5|D2:D5|$B$3:$B$4,$D$3:$D$4|True"
    assert program.app.Range("B5").Value == "marked"
    assert program.app.Range("D5").Value == "marked"
    assert program.app.Range("C3").Value != "marked"


def test_union_rejects_ranges_from_different_sheets(program):
    program.app.ActiveWorkbook.Worksheets.Add()
    with pytest.raises(VBAError, match="same worksheet") as error:
        program.run("CrossSheet")
    assert error.value.number == 1004


def test_special_cells_selects_blanks_constants_errors_and_multi_area(program):
    for address, value in {"A1": 11, "A3": "label", "C2": True, "C3": 12, "B3": "#N/A", "E5": 99}.items():
        program.app.Range(address).Value = value
    program.app.Range("E2").Formula = "=1+2"
    assert program.run("MultiAreaSpecial") == "$A$1,$C$2:$C$3|$C$2:$C$3"
    assert program.run("Special", 2, 2 + 16) == "$A$3:$B$3|2"
    assert program.run("Special", -4123) == "$E$2|1"
    assert program.run("Special", -4123, 1) == "1004"
    assert program.run("Special", 11) == "$E$5|1"
    assert program.run("Special", 4).endswith("|18")


def test_special_cells_uses_cached_formula_results(compiled):
    p = compiled.create_program(FIXTURE)
    try:
        assert p.run("Special", -4123, 1) == "$A$1|1"
        assert p.run("Special", -4123, 2) == "1004"
    finally:
        p.close()


def test_special_cells_observes_hidden_dimensions_and_cell_metadata(compiled, tmp_path):
    raw = Workbook()
    sheet = raw.active
    sheet.row_dimensions[2].hidden = True
    sheet.column_dimensions.group("B", "D", hidden=True)
    sheet["C5"].comment = Comment("review", "Author")
    for addresses, limit in (("A1 A3", "10"), ("E1", "9")):
        rule = DataValidation(type="whole", operator="lessThan", formula1=limit)
        rule.sqref = addresses
        sheet.add_data_validation(rule)
    sheet.conditional_formatting.add("B1:B2", CellIsRule(operator="greaterThan", formula=["2"], font=Font(bold=True)))
    path = tmp_path / "special.xlsx"
    raw.save(path)
    raw.close()

    p = compiled.create_program(path)
    try:
        assert p.run("Special", 12) == "$A$1,$E$1,$A$3:$A$5,$E$3:$E$5|8"
        assert p.run("Special", -4144) == "$C$5|1"
        validation, count = p.run("Special", -4174).split("|")
        assert set(validation.split(",")) == {"$A$1", "$A$3", "$E$1"} and count == "3"
        matching, count = p.run("Special", -4175).split("|")
        assert set(matching.split(",")) == {"$A$1", "$A$3"} and count == "2"
        assert p.run("Special", -4172) == "$B$1:$B$2|2"
        assert p.run("Special", -4173) == "1004"
    finally:
        p.close()


def test_current_region_follows_diagonal_cells_within_blank_boundaries(program):
    sheet = program.app.ActiveSheet
    sheet.Range("A1").Value = "one"
    sheet.Range("B2").Value = "two"
    sheet.Range("D3").Value = "separate"
    assert sheet.Range("A1").CurrentRegion.Address == "$A$1:$B$2"


def test_multi_area_addresses_accept_quoted_names_with_commas(program):
    sheet = program.app.ActiveSheet
    sheet.Name = "One, Two"
    area = program.app.Range("'One, Two'!A1,'One, Two'!C1")
    assert area.Address == "$A$1,$C$1"
    assert area.Areas.Count == 2
    assert area.Areas.Item(2).Parent is sheet
