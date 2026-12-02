"""Excel TextToColumns parsing and conversion."""

import re
from datetime import datetime
from decimal import Decimal, DecimalException

from babel.numbers import get_decimal_symbol, get_group_symbol

from .errors import VBAError
from .excel_records import option, preflight_cells, sequence
from .excel_selection import MAX_COLUMN, MAX_ROW
from .locale import current_locale, parse_date_text, parse_local_number
from .values import EMPTY, MISSING, integer, string, truth

XL_DELIMITED, XL_FIXED_WIDTH = 1, 2
XL_DOUBLE_QUOTE, XL_SINGLE_QUOTE, XL_NO_QUOTE = 1, 2, -4142
XL_GENERAL, XL_TEXT, XL_SKIP = 1, 2, 9
_DATE_FIELDS = {3: "mdy", 4: "dmy", 5: "ymd", 6: "myd", 7: "dym", 8: "ydm"}

TEXT_CONSTANTS = {
    "xldelimited": XL_DELIMITED, "xlfixedwidth": XL_FIXED_WIDTH,
    "xltextqualifierdoublequote": XL_DOUBLE_QUOTE, "xltextqualifiersinglequote": XL_SINGLE_QUOTE,
    "xltextqualifiernone": XL_NO_QUOTE, "xlgeneralformat": XL_GENERAL, "xltextformat": XL_TEXT,
    "xlmdyformat": 3, "xldmyformat": 4, "xlymdformat": 5, "xlmydformat": 6,
    "xldymformat": 7, "xlydmformat": 8, "xlskipcolumn": XL_SKIP, "xlemdformat": 10,
}


def _field_info(value, fixed):
    if value is MISSING:
        return {0: XL_GENERAL} if fixed else {}
    entries = sequence(value, "TextToColumns.FieldInfo")
    if len(entries) == 2 and all(isinstance(entry, (int, float)) for entry in entries):
        entries = [entries]
    fields = {}
    for pair in entries:
        fieldspec = sequence(pair, "TextToColumns.FieldInfo entry")
        if len(fieldspec) != 2:
            raise VBAError(1004, "TextToColumns expects position and format pairs")
        index = integer(fieldspec[0])
        if index < (0 if fixed else 1) or index in fields:
            raise VBAError(1004, "Invalid or repeated TextToColumns field position")
        fields[index] = option(fieldspec[1], {XL_GENERAL, XL_TEXT, XL_SKIP, *_DATE_FIELDS}, "column data type")
    if fixed and 0 not in fields:
        raise VBAError(1004, "Fixed-width fields must start at position zero")
    return fields


def _split_delimited(text, delimiters, quote, consecutive):
    fields, field = [], []
    index = 0
    in_quote, started = False, False
    while index < len(text):
        char = text[index]
        index += 1
        if in_quote and char == quote:
            if index < len(text) and text[index] == quote:
                field.append(char)
                index += 1
            else:
                in_quote = False
        elif not in_quote and char in delimiters:
            fields.append("".join(field))
            field, started = [], False
            if consecutive:
                while index < len(text) and text[index] in delimiters:
                    index += 1
        elif not started and char == quote:
            in_quote, started = True, True
        else:
            field.append(char)
            started = True
    fields.append("".join(field))
    return fields


def _parse_explicit_date(text, order):
    parts = re.split(r"[-/.\s]+", text.strip())
    if len(parts) == 1 and parts[0].isdecimal() and len(parts[0]) in {6, 8}:
        remaining = parts[0]
        parts = []
        for name in order:
            count = len(remaining) - 2 * (2 - len(parts)) if name == "y" else 2
            parts.append(remaining[:count])
            remaining = remaining[count:]
    if len(parts) != 3 or not all(part.isdecimal() for part in parts):
        return text
    d = {name: int(value) for name, value in zip(order, parts)}
    if d["y"] < 100 and len(parts[order.index("y")]) <= 2:
        d["y"] += 2000 if d["y"] < 30 else 1900
    try:
        if d["y"] >= 100:
            return datetime(d["y"], d["m"], d["d"])
    except ValueError:
        pass
    return text


def _general_value(text, decimal, grouping, trailing_minus):
    if not text.strip():
        return EMPTY
    candidate = text.strip()
    percent = candidate.endswith("%")
    if percent:
        candidate = candidate[:-1].rstrip()
    if trailing_minus and candidate.endswith("-") and candidate[0] not in "+-−":
        candidate = "-" + candidate[:-1].rstrip()
    try:
        value = parse_local_number(candidate, decimal_symbol=decimal, group_symbol=grouping)
        if percent:
            value = value.scaleb(-2)
        if value.is_finite() and value.adjusted() <= 308:
            rounded = Decimal(format(value, ".15g"))
            if rounded == rounded.to_integral_value() and abs(rounded) < 10**15:
                return int(rounded)
            result = float(rounded)
            if result not in (float("inf"), float("-inf")):
                return result
    except (ValueError, DecimalException):
        pass
    if candidate.casefold() in {"true", "false"} and not percent:
        return candidate.casefold() == "true"
    if not percent:
        try:
            return parse_date_text(text)
        except ValueError:
            pass
    return text


def text_to_columns(area, destination, data_type, qualifier, consecutive, tabs, semicolons,
                    commas, spaces, other, other_char, field_info, decimal, grouping, trailing_minus):
    area._require_single_area("TextToColumns")
    area.Parent.Parent._check()
    if area._width != 1:
        raise VBAError(1004, "TextToColumns source must be one column")
    target = area if destination is MISSING else area.Parent.Range(destination)
    target._require_single_area("TextToColumns destination")
    if target.Parent.Parent is not area.Parent.Parent:
        raise VBAError(1004, "TextToColumns destination must be in the same workbook")
    fixed = option(data_type, {XL_DELIMITED, XL_FIXED_WIDTH}, "TextToColumns.DataType") == XL_FIXED_WIDTH
    quote = {XL_DOUBLE_QUOTE: '"', XL_SINGLE_QUOTE: "'", XL_NO_QUOTE: None}[
        option(qualifier, {XL_DOUBLE_QUOTE, XL_SINGLE_QUOTE, XL_NO_QUOTE}, "TextToColumns.TextQualifier")
    ]
    fields = _field_info(field_info, fixed)
    delimiters = {char for char, flag in zip(("\t", ";", ",", " "), (tabs, semicolons, commas, spaces)) if truth(flag)}
    if truth(other):
        char = "" if other_char is MISSING else string(other_char)
        if not char:
            raise VBAError(1004, "TextToColumns Other requires OtherChar")
        delimiters.add(char[0])
    consecutive, trailing_minus = truth(consecutive), truth(trailing_minus)
    locale = current_locale()
    decimal = get_decimal_symbol(locale) if decimal is MISSING else string(decimal)
    grouping = get_group_symbol(locale) if grouping is MISSING else string(grouping)
    if len(decimal) != 1 or len(grouping) > 1 or decimal == grouping:
        raise VBAError(1004, "Invalid TextToColumns numeric separators")

    pending = []
    boundaries = sorted(fields) if fixed else None
    height, width = 0, 0
    for row, col in sorted(area._existing_positions()):
        value = area._read(row, col)
        if value is EMPTY:
            continue
        if not isinstance(value, str) and not fixed:
            pieces = [value]
        elif fixed:
            raw = string(value)
            pieces = [raw[start:end] for start, end in zip(boundaries, [*boundaries[1:], None])]
        else:
            pieces = _split_delimited(value, delimiters, quote, consecutive)
        record = []
        for index, part in enumerate(pieces):
            field = fields.get(boundaries[index] if fixed else index + 1, XL_GENERAL)
            if field == XL_SKIP:
                continue
            if field == XL_TEXT:
                converted = string(part)
            elif not isinstance(part, str):
                converted = part
            elif field in _DATE_FIELDS:
                converted = _parse_explicit_date(part, _DATE_FIELDS[field])
            else:
                converted = _general_value(part, decimal, grouping, trailing_minus)
            record.append((converted, field))
        if record:
            height = max(height, row - area.Row + 1)
            width = max(width, len(record))
            pending.append((target.Row + row - area.Row, record))
    if not pending:
        return
    if target.Row + height - 1 > MAX_ROW or target.Column + width - 1 > MAX_COLUMN:
        raise VBAError(1004, "TextToColumns output is outside the worksheet")
    output = target.Resize(height, width)
    # The source can be sparse even when its coordinate span is large.
    if sum(len(record) for _, record in pending) > 2_000_000:
        raise VBAError(1004, "TextToColumns output exceeds the supported cell count")
    coordinates = ((row, col) for row, record in pending for col in range(output.Column, output.Column + len(record)))
    preflight_cells(output, coordinates)
    for row, record in pending:
        for col, (value, field) in enumerate(record, output.Column):
            cell = output._cell(row, col)
            output._store_cell(cell, value, "s" if isinstance(value, str) else None)
            if field == XL_TEXT:
                cell.number_format = "@"
