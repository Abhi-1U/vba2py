from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.comments import Comment

from vba2py import VBAError, compile_source

FIXTURE = Path(__file__).parent / "fixtures" / "sample.xlsm"

SOURCE = """
Option Explicit

Function LastRow() As Long
    Dim hit As Range
    Set hit = Cells.Find(What:="*", After:=Cells(1, 1), LookIn:=xlFormulas, _
                         LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious, _
                         MatchCase:=False, SearchFormat:=False)
    If Not hit Is Nothing Then LastRow = hit.Row
End Function

Function Lookup(ByVal needle, ByVal lookInMode As Long, ByVal matchMode As Long, _
                Optional ByVal exactCase As Boolean = False, _
                Optional ByVal exactWidth As Boolean = False) As String
    Dim hit As Range
    Set hit = Cells.Find(What:=needle, LookIn:=lookInMode, LookAt:=matchMode, _
                         MatchCase:=exactCase, MatchByte:=exactWidth)
    If hit Is Nothing Then
        Lookup = "missing"
    Else
        Lookup = hit.Address
    End If
End Function

Function WalkMatches() As String
    Dim area As Range, start As Range, a As Range, b As Range, c As Range, d As Range, e As Range
    Set area = Range("A1:B3")
    Set start = area.Cells(1, 1)
    Set a = area.Find("match", start, xlValues, xlWhole, xlByColumns)
    Set b = area.FindNext(After:=a)
    Set c = area.FindNext(b)
    Set d = area.FindPrevious(c)
    Set e = area.Find("match")
    WalkMatches = a.Address & "|" & b.Address & "|" & c.Address & "|" & d.Address & "|" & e.Address
End Function

Sub InvalidStart()
    Dim hit As Range
    Set hit = Range("A1:A3").Find(What:="needle", After:=Range("B2"))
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


def test_whole_sheet_find_uses_sparse_cells_and_returns_nothing(program):
    assert program.run("LastRow") == 0
    program.app.Range("A1").Value = "Title"
    program.app.Range("XFD1048576").Value = "Last cell"
    assert program.run("LastRow") == 1048576
    assert program.app.ActiveCell.Address == "$A$1"


def test_find_options_are_retained_and_repeat_methods_wrap(program):
    for address, value in {"A1": "match", "A3": "match", "B1": "match", "A2": "matching"}.items():
        program.app.Range(address).Value = value
    assert program.run("WalkMatches") == "$A$3|$B$1|$A$1|$B$1|$A$3"


@pytest.mark.parametrize(("needle", "mode", "match_case", "match_byte", "expected"), [
    ("key", 1, False, False, "$B$3"),
    ("key", 1, True, False, "missing"),
    ("key", 2, False, False, "$B$2"),
    ("??-Key", 1, False, False, "$B$2"),
    ("K~*Y", 1, False, False, "$C$2"),
    ("[tag]~~", 1, False, False, "$C$3"),
    ("ガ", 1, False, False, "$D$2"),
    ("ガ", 1, False, True, "missing"),
    (17, 1, False, False, "$D$3"),
])
def test_find_matches_text_wildcards_case_width_and_numbers(program, needle, mode, match_case, match_byte, expected):
    values = {"B2": "AB-Key", "B3": "KEY", "C2": "K*Y", "C3": "[tag]~", "D2": "ｶﾞ", "D3": 17}
    for address, value in values.items():
        program.app.Range(address).Value = value
    assert program.run("Lookup", needle, -4163, mode, match_case, match_byte) == expected


def test_find_searches_formula_text_or_cached_values(compiled):
    p = compiled.create_program(FIXTURE)
    try:
        assert p.run("Lookup", "=1+2", -4123, 1) == "$A$1"
        assert p.run("Lookup", 3, -4163, 1) == "$A$1"
        assert p.run("Lookup", 3, -4123, 1) == "missing"
        p.app.Range("A1").Formula = "=2+2"
        assert p.run("Lookup", 4, -4163, 1) == "missing"
        assert p.run("Lookup", "=2+2", -4123, 1) == "$A$1"
    finally:
        p.close()


def test_find_searches_workbook_notes(compiled, tmp_path):
    raw = Workbook()
    raw.active["B2"].comment = Comment("review this", "Author")
    path = tmp_path / "notes.xlsx"
    raw.save(path)
    raw.close()
    p = compiled.create_program(path)
    try:
        assert p.run("Lookup", "review", -4144, 2) == "$B$2"
        assert p.run("Lookup", "review", -4163, 2) == "missing"
    finally:
        p.close()


def test_find_rejects_after_outside_the_search_range(program):
    with pytest.raises(VBAError, match="After must be a single cell") as error:
        program.run("InvalidStart")
    assert error.value.number == 1004
