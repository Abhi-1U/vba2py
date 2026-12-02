"""Stored cell-format criteria for Excel FindFormat and ReplaceFormat."""

from copy import copy

from .errors import VBAError
from .values import NULL, integer, numeric, string, truth

FORMAT_CONSTANTS = {"xlpatternnone": -4142, "xlpatternsolid": 1, "xlsolid": 1}
_PATTERNS = {-4142: None, 1: "solid"}


def excel_color(color):
    if color is None or color.type != "rgb":
        return 0
    rgb = color.rgb[-6:]
    red, green, blue = (int(rgb[index:index + 2], 16) for index in (0, 2, 4))
    return red + 256 * green + 65536 * blue


def rgb(color):
    value = integer(color)
    if not 0 <= value <= 0xFFFFFF:
        raise VBAError(1004, "Expected a 24-bit Excel color")
    return "FF" + "".join(f"{(value >> shift) & 255:02X}" for shift in (0, 8, 16))


class FormatField:
    def __init__(self, component, attribute=None, convert=string):
        self.component, self.attribute, self.convert = component, attribute, convert

    def __get__(self, instance, owner):
        if instance is None:
            return self
        return instance._settings.get(self, NULL)

    def __set__(self, instance, value):
        if value is NULL:
            instance._settings.pop(self, None)
        else:
            instance._settings[self] = self.convert(value)

    def _raw_value(self, cell):
        component = getattr(cell, self.component)
        return component if self.attribute is None else getattr(component, self.attribute, None)

    def matches(self, cell, expected):
        raw = self._raw_value(cell)
        if self.attribute in {"color", "fgColor"}:
            if self.component == "fill" and not getattr(cell.fill, "patternType", None):
                return False
            return raw is not None and raw.type == "rgb" and excel_color(raw) == expected
        if self.attribute == "patternType":
            return raw == _PATTERNS[expected]
        if self.attribute == "name":
            return raw is not None and raw.casefold() == expected.casefold()
        if isinstance(expected, bool):
            return bool(raw) == expected
        return raw == expected

    def apply(self, cell, value):
        if self.attribute is None:
            setattr(cell, self.component, value)
            return
        component = copy(getattr(cell, self.component))
        if self.attribute in {"color", "fgColor"}:
            if self.component == "fill" and component.patternType is None:
                component.patternType = "solid"
            value = rgb(value)
        elif self.attribute == "patternType":
            value = _PATTERNS[value]
        setattr(component, self.attribute, value)
        setattr(cell, self.component, component)


def _pattern(value):
    key = integer(value)
    if key not in _PATTERNS:
        raise VBAError(1004, "Expected xlPatternNone or xlPatternSolid")
    return key


def _color(value):
    key = integer(value)
    rgb(key)
    return key


def _size(value):
    result = float(numeric(value))
    if not 0 < result <= 409:
        raise VBAError(1004, "Invalid font size")
    return result


class FormatFont:
    Name = FormatField("font", "name")
    Size = FormatField("font", "sz", _size)
    Bold = FormatField("font", "bold", truth)
    Italic = FormatField("font", "italic", truth)
    Strikethrough = FormatField("font", "strike", truth)
    Color = FormatField("font", "color", _color)

    def __init__(self, settings):
        self._settings = settings

    @property
    def FontStyle(self):
        if self.Bold is NULL and self.Italic is NULL:
            return NULL
        return _FONT_STYLES[(self.Bold is True, self.Italic is True)]

    @FontStyle.setter
    def FontStyle(self, value):
        if value is NULL:
            self.Bold = self.Italic = NULL
            return
        style = string(value).casefold()
        for (bold, italic), label in _FONT_STYLES.items():
            if style == label.casefold():
                self.Bold, self.Italic = bold, italic
                return
        raise VBAError(1004, "Unsupported font style")


_FONT_STYLES = {(False, False): "Regular", (True, False): "Bold",
                (False, True): "Italic", (True, True): "Bold Italic"}


class FormatInterior:
    Color = FormatField("fill", "fgColor", _color)
    Pattern = FormatField("fill", "patternType", _pattern)

    def __init__(self, settings):
        self._settings = settings


class CellFormat:
    NumberFormat = FormatField("number_format")
    WrapText = FormatField("alignment", "wrap_text", truth)
    Locked = FormatField("protection", "locked", truth)
    FormulaHidden = FormatField("protection", "hidden", truth)

    def __init__(self):
        self._settings = {}
        self._font = FormatFont(self._settings)
        self._interior = FormatInterior(self._settings)

    @property
    def Font(self):
        return self._font

    @property
    def Interior(self):
        return self._interior

    def Clear(self):
        self._settings.clear()

    def _assign(self, other):
        if not isinstance(other, CellFormat):
            raise VBAError(13, "Expected a CellFormat")
        if other is not self:
            self._settings.clear()
            self._settings.update(other._settings)

    def _matches(self, cell):
        return all(field.matches(cell, value) for field, value in self._settings.items())

    def _apply(self, cell):
        for field, value in self._settings.items():
            field.apply(cell, value)
