"""Options and text matching for Excel's Range.Find family."""

import re
import unicodedata
from dataclasses import dataclass
from fnmatch import translate

from .errors import VBAError
from .values import MISSING, integer, truth

XL_FORMULAS = -4123
XL_VALUES = -4163
XL_COMMENTS = -4144
XL_COMMENTS_THREADED = -4184
XL_WHOLE, XL_PART = 1, 2
XL_BY_ROWS, XL_BY_COLUMNS = 1, 2
XL_NEXT, XL_PREVIOUS = 1, 2
XL_REPLACE_FORMULA, XL_REPLACE_FORMULA2 = 0, 1

FIND_CONSTANTS = {
    "xlformulas": XL_FORMULAS, "xlvalues": XL_VALUES,
    "xlcomments": XL_COMMENTS, "xlcommentsthreaded": XL_COMMENTS_THREADED,
    "xlwhole": XL_WHOLE, "xlpart": XL_PART,
    "xlbyrows": XL_BY_ROWS, "xlbycolumns": XL_BY_COLUMNS,
    "xlnext": XL_NEXT, "xlprevious": XL_PREVIOUS,
    "xlreplaceformula": XL_REPLACE_FORMULA, "xlreplaceformula2": XL_REPLACE_FORMULA2,
}


_WILDCARD = re.compile(r"~([?*~])|([?*])|(?:[^~?*]|~(?![?*~]))+")


def _width_units(text):
    index = 0
    while index < len(text):
        char = text[index]
        index += 1
        parts = unicodedata.decomposition(char).split()
        if parts and parts[0] in {"<wide>", "<narrow>"}:
            char = "".join(chr(int(code, 16)) for code in parts[1:])
        if index < len(text) and text[index] in {"\uff9e", "\uff9f"}:
            mark = "\u3099" if text[index] == "\uff9e" else "\u309a"
            combined = unicodedata.normalize("NFC", char + mark)
            if len(combined) == 1:
                char = combined
                index += 1
        yield char, index


def _fold_width(text):
    return text if text.isascii() else "".join(char for char, _ in _width_units(text))


@dataclass(frozen=True)
class FindQuery:
    text: str = ""
    look_in: int = XL_FORMULAS
    look_at: int = XL_PART
    order: int = XL_BY_ROWS
    match_case: bool = False
    match_byte: bool = False
    search_format: bool = False

    @property
    def _flags(self):
        return 0 if self.match_case else re.IGNORECASE

    def _tokens(self):
        for token in _WILDCARD.finditer(self.text):
            escaped, wildcard = token.groups()
            literal = escaped or token[0]
            if not wildcard and not self.match_byte:
                literal = _fold_width(literal)
            yield literal, bool(wildcard)

    def matcher(self):
        pattern = []
        literals = {"[": "[[]", "*": "[*]", "?": "[?]"}
        for token, is_wildcard in self._tokens():
            if is_wildcard:
                pattern.append(token)
            else:
                pattern.extend(literals.get(char, char) for char in token)
        glob = "".join(pattern)
        if self.look_at == XL_PART:
            glob = f"*{glob}*"
        expression = re.compile(translate(glob), self._flags)
        if self.match_byte:
            return expression.fullmatch
        return lambda value: expression.fullmatch(_fold_width(value))


    def replacer(self, replacement):
        syntax = {"*": ".*", "?": "."}
        if self.look_at == XL_WHOLE:
            matches = self.matcher()
            return lambda text: (replacement, True) if matches(text) else (text, False)

        parts = (syntax[token] if is_wildcard else re.escape(token) for token, is_wildcard in self._tokens())
        expression = re.compile("".join(parts), re.DOTALL | self._flags)

        def substitute(original):
            if self.match_byte or original.isascii():
                normalized = original
                offsets = range(len(original) + 1)
            else:
                width = list(_width_units(original))
                normalized = "".join(char for char, _ in width)
                offsets = [0, *(position for _, position in width)]
            result = []
            previous = 0
            for match in expression.finditer(normalized):
                start, end = match.span()
                if start != end:
                    result.extend((original[previous:offsets[start]], replacement))
                    previous = offsets[end]
            if not result:
                return original, False
            result.append(original[previous:])
            return "".join(result), True

        return substitute


def find_query(previous, text, look_in, look_at, order, match_case, match_byte, search_format):
    previous = previous or FindQuery()
    query = FindQuery(
        text,
        previous.look_in if look_in is MISSING else integer(look_in),
        previous.look_at if look_at is MISSING else integer(look_at),
        previous.order if order is MISSING else integer(order),
        truth(match_case),
        previous.match_byte if match_byte is MISSING else truth(match_byte),
        truth(search_format),
    )
    if query.look_in not in {XL_VALUES, XL_FORMULAS, XL_COMMENTS}:
        raise VBAError(1004, "Range.Find LookIn supports xlValues, xlFormulas, and xlComments")
    if query.look_at not in {XL_WHOLE, XL_PART} or query.order not in {XL_BY_ROWS, XL_BY_COLUMNS}:
        raise VBAError(1004, "Invalid Range.Find LookAt or SearchOrder")
    return query
