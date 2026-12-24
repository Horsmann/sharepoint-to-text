"""Read text fragments and painted rules in PDF user space (origin at bottom left)."""

import re
import unicodedata
from bisect import bisect_left
from collections.abc import Iterable, Iterator
from dataclasses import dataclass, field, replace
from math import hypot
from typing import Any, NamedTuple, cast

from pypdf import PageObject
from pypdf._codecs import adobe_glyphs
from pypdf._page import _get_font_resources
from pypdf._text_extraction import mult
from pypdf.generic import (
    ContentStream,
    DictionaryObject,
    IndirectObject,
    create_string_object,
)
from pypdf.generic._font import Font

IDENTITY = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0]
# Bound retained measurements even on pages with many distinct text operands.
_MAX_RUN_BYTES = 12
_MAX_RUN_ENTRIES = 2048
_RunKey = tuple[int, bytes, float, float, float, float]
_Run = tuple[str, float]

FONT_UNITS = 1000
MIN_RULE_LENGTH = 4
AXIS_TOLERANCE = 0.6
BOLD_WEIGHT = 600
ITALIC_OR_FORCE_BOLD = 64 | 262144
Point = tuple[float, float]
FontCache = dict[IndirectObject, Font]


class Fragment(NamedTuple):
    """Describe a word or word fragment and its baseline in page coordinates."""

    x: float
    y: float
    width: float
    size: float
    text: str
    direction: int  # 0 horizontal, +/-1 for vertical reading direction
    emphasized: bool = False


class Rule(NamedTuple):
    """Describe a horizontal or vertical line by fixed axis and extent."""

    axis: float
    start: float
    end: float


def _emphasized(font: Font) -> bool:
    descriptor = font.font_descriptor
    weight = descriptor.weight
    return bool(
        re.search(
            r"bold|black|heavy|italic|oblique|demi", f"{font.name} {weight}", re.I
        )
        or isinstance(weight, (int, float))
        and weight >= BOLD_WEIGHT
        or descriptor.italic_angle
        or (descriptor.flags or 0) & ITALIC_OR_FORCE_BOLD
    )


@dataclass
class _State:
    """Track graphics parameters saved and restored by q and Q."""

    matrix: list[float] = field(default_factory=IDENTITY.copy)
    font: Font | None = None
    size: float = 1
    scale: float = 1
    leading: float = 0
    char_space: float = 0
    word_space: float = 0
    rise: float = 0
    emphasized: bool = False

    def _transform(self, x: float, y: float) -> Point:
        a, b, c, d, e, f = self.matrix
        return (a * x + c * y + e, b * x + d * y + f)

    def _configure(self, op: bytes, args: list[Any], fonts: dict[str, Font]) -> None:
        if op == b"cm":
            self.matrix = mult(args, self.matrix)
        elif op == b"Tf":
            self.font = fonts.get(args[0])
            self.emphasized = bool(self.font and _emphasized(self.font))
            self.size = float(args[1])
        elif op == b"Tz":
            self.scale = float(args[0]) / 100
        elif op == b"TL":
            self.leading = float(args[0])
        elif op == b"Tc":
            self.char_space = float(args[0])
        elif op == b"Tw":
            self.word_space = float(args[0])
        elif op == b"Ts":
            self.rise = float(args[0])


@dataclass
class _Cursor:
    """Keep the text cursor separate from the line origin, including TJ kerning."""

    line: list[float] = field(default_factory=IDENTITY.copy)
    offset: float = 0
    measurements: dict[_RunKey, tuple[_Run, ...]] = field(default_factory=dict)

    def _measure(self, font: Font, item: bytes, state: _State) -> Iterable[_Run]:
        """Cache short runs before positioning them, for this page's fonts only."""
        if len(item) > _MAX_RUN_BYTES:
            return _runs(font, item, state)
        key = (
            id(font),
            item,
            state.size,
            state.scale,
            state.char_space,
            state.word_space,
        )
        cached = self.measurements.get(key)
        if cached is not None:
            return cached
        if len(self.measurements) >= _MAX_RUN_ENTRIES:
            return _runs(font, item, state)
        measured = tuple(_runs(font, item, state))
        self.measurements[key] = measured
        return measured

    def _move(self, op: bytes, args: list[Any], state: _State) -> None:
        if op in (b"BT", b"Tm"):
            self.line = args if op == b"Tm" else IDENTITY
        else:
            if op == b"TD":
                state.leading = -args[1]
            if op == b'"':
                state.word_space, state.char_space = args[:2]
            dx, dy = args if op in (b"Td", b"TD") else (0, -state.leading)
            self.line = mult([1, 0, 0, 1, dx, dy], self.line)
        self.offset = 0

    def _show(self, items: list[Any], state: _State, fragments: list[Fragment]) -> None:
        font = state.font
        if font is None:
            return
        a, b, c, d, x, y = mult(self.line, state.matrix)
        direction = (1 if b > 0 else -1) if abs(b) > abs(a) else 0
        for item in items:
            if isinstance(item, (int, float)):
                self.offset -= float(item) * state.size * state.scale / FONT_UNITS
                continue
            for text, advance in self._measure(font, item, state):
                if text:
                    # Tc advances the next origin but adds no ink after the last glyph.
                    width = advance - state.scale * state.char_space
                    fragments.append(
                        Fragment(
                            x + a * self.offset + c * state.rise,
                            y + b * self.offset + d * state.rise,
                            width * hypot(a, b),
                            state.size * hypot(c, d),
                            text,
                            direction,
                            state.emphasized,
                        )
                    )
                self.offset += advance


def _runs(font: Font, item: bytes, state: _State) -> Iterator[tuple[str, float]]:
    """Measure each word or space in text coordinates before applying the page transform."""
    codes = font.decode(item)
    chars = font.get_unicode_characters(codes)
    # One code can map to a ligature or several Unicode characters.
    mask = "".join(" " if ch.isspace() else "x" for ch in chars)
    # A large Tc can position separate cell values inside one text operand.
    pattern = r" +|x" if state.char_space > state.size else r" +|x+"
    for match in re.finditer(pattern, mask):
        start, end = match.span()
        run = codes[start:end]
        advance = state.scale * (
            font.get_text_width(run) * state.size / FONT_UNITS
            + len(run) * state.char_space
            + run.count(" ") * state.word_space
        )
        yield ("" if mask[start] == " " else "".join(chars[start:end])), advance


def _is_symbol(text: str) -> bool:
    """Include the full Dingbats block, including its punctuation and circled digits."""
    return len(text) == 1 and (
        "\u2700" <= text <= "\u27bf" or unicodedata.category(text).startswith("S")
    )


@dataclass
class _TaggedSymbol:
    """Collect all painted strokes in one ActualText span."""

    text: str
    points: list[Point] = field(default_factory=list)


def _actual_symbol(value: object) -> _TaggedSymbol | None:
    """Decode a marked-content replacement string from the byte-mode stream."""
    if isinstance(value, bytes):
        value = create_string_object(value)
    return (
        _TaggedSymbol(value) if isinstance(value, str) and _is_symbol(value) else None
    )


def _symbol_fragment(points: list[Point], text: str) -> Fragment | None:
    """Position a symbol using its painted bounds."""
    if not points:
        return None
    xs, ys = zip(*points)
    width, height = max(xs) - min(xs), max(ys) - min(ys)
    if width and height:
        return Fragment(min(xs), min(ys), width, height, text, 0)
    return None


@dataclass
class _Path:
    """Collect edges until the path is painted or discarded as a clip."""

    horizontal: list[Rule] = field(default_factory=list)
    vertical: list[Rule] = field(default_factory=list)
    pending: list[tuple[list[Rule], Rule]] = field(default_factory=list)
    point: Point | None = None
    origin: Point | None = None

    curves: list[Point] = field(default_factory=list)
    marks: list[Fragment] = field(default_factory=list)

    tagged_points: list[Point] = field(default_factory=list)

    def _outline_symbol(self) -> None:
        """Infer a symbol only for recognizable outlines without a character mapping."""
        if not self.origin or self.point != self.origin or len(self.curves) < 4:
            return
        if len(self.curves) == 4:
            dot = _symbol_fragment(self.curves, "●")
            if dot and abs(dot.width - dot.size) <= AXIS_TOLERANCE:
                center = (dot.x + dot.width / 2, dot.y + dot.size / 2)
                if all(
                    abs(hypot(x - center[0], y - center[1]) - dot.width / 2)
                    <= AXIS_TOLERANCE
                    for x, y in self.curves
                ):
                    self.marks.append(dot)
                    return
        left, start = self.origin
        right, top = max(self.curves, key=lambda point: point[1])
        elbow, bottom = min(self.curves, key=lambda point: point[1])
        width, height = right - left, top - bottom
        if not (0 < height <= 2 * width and width <= 2 * height):
            return
        if not (
            left < elbow < left + width / 2 and bottom < start < bottom + height / 2
        ):
            return
        if all(left <= x <= right + AXIS_TOLERANCE for x, _ in self.curves):
            self.marks.append(Fragment(left, bottom, width, height, "✓", 0))

    def _edge(self, destination: Point | None) -> None:
        start, self.point = self.point, destination
        if start is None or destination is None:
            return
        x, y = start
        u, v = destination
        if abs(y - v) < AXIS_TOLERANCE and abs(x - u) > MIN_RULE_LENGTH:
            self.pending.append((self.horizontal, Rule(y, min(x, u), max(x, u))))
        elif abs(x - u) < AXIS_TOLERANCE and abs(y - v) > MIN_RULE_LENGTH:
            self.pending.append((self.vertical, Rule(x, min(y, v), max(y, v))))

    def _draw(
        self, op: bytes, args: list[Any], state: _State, symbol: _TaggedSymbol | None
    ) -> None:
        if op == b"re":
            x, y, width, height = args
            self.curves.clear()
            self.point = self.origin = state._transform(x, y)
            if symbol:
                self.tagged_points.extend(
                    [self.origin, state._transform(x + width, y + height)]
                )
            self._edge(state._transform(x + width, y))
            self._edge(state._transform(x + width, y + height))
            self._edge(state._transform(x, y + height))
            self._edge(self.origin)
        elif op == b"m":
            self.curves.clear()
            self.point = self.origin = state._transform(*args)
        elif op == b"l":
            self._edge(state._transform(*args))
        elif op in (b"c", b"v", b"y"):
            self.point = state._transform(*args[-2:])
            self.curves.append(self.point)
        elif op == b"h":
            self._edge(self.origin)
        elif op in (b"n", b"S", b"s", b"f", b"F", b"f*", b"b", b"b*", b"B", b"B*"):
            self._paint(op, symbol)
        if symbol and self.point is not None and op in (b"m", b"l", b"c", b"v", b"y"):
            self.tagged_points.append(self.point)

    def _paint(self, op: bytes, symbol: _TaggedSymbol | None) -> None:
        """Prefer the PDF's character label over inferred geometry."""
        if op != b"n":
            if symbol:
                symbol.points.extend(self.tagged_points)
            else:
                if op in (b"s", b"b", b"b*"):
                    self._edge(self.origin)
                for target, rule in self.pending:
                    target.append(rule)
                if op in (b"f", b"F", b"f*") and self.curves:
                    self._outline_symbol()
        self.tagged_points.clear()
        self.curves.clear()
        self.pending.clear()
        self.point = self.origin = None


# Helvetica Neue subsets can retain original glyph IDs with a partial ToUnicode
# map. Check distinguishing glyph widths before filling in missing entries.
def _complete_helvetica_map(font: Font) -> None:
    """Recover unmapped glyphs in known Identity-H Helvetica Neue encodings."""
    face = font.name.split("+")[-1]
    widths = font.character_widths
    if (
        face == "HelveticaNeue-Medium"
        and font.character_map.get(chr(36)) == "A"
        and widths.get(chr(58)) == 944
    ):
        # Printable ASCII starts at glyph 3 in this encoding.
        mapping = {index: chr(index + 29) for index in range(3, 98)}
        mapping.update({195: "ä", 242: "–"})
    elif (
        face == "HelveticaNeue-Light"
        and widths.get(chr(107)) == 741
        and widths.get(chr(1116)) == 500
    ):
        # This version places lowercase a at glyph 72.
        mapping = {index: chr(index + 25) for index in range(40, 98)}
        mapping.update({3: " ", 19: ",", 107: "Ö", 1116: "ff"})
    else:
        return
    for code, text in mapping.items():
        font.character_map.setdefault(chr(code), text)


def _complete_times_map(font: Font) -> None:
    """Recover missing glyphs in compact subsets with Times Roman metrics."""
    # Check the code offsets in each run and the Times Roman advance widths.
    anchors = {3: "$", 7: "(", 27: "A", 38: "L", 46: "T", 55: "a", 79: "y"}
    if not all(
        font.character_map.get(chr(code)) == text for code, text in anchors.items()
    ):
        return
    glyphs = {4: ("%", 833), 39: ("M", 889), 49: ("W", 944), 80: ("z", 444)}
    for code, (text, width) in glyphs.items():
        if font.character_widths.get(chr(code)) == width:
            font.character_map.setdefault(chr(code), text)


def _layout_font(resource: DictionaryObject) -> Font:
    """Prefer explicit symbol glyphs when a subset retains a stale Unicode map."""
    font = Font.from_font_resource(resource)
    encoding = resource.get("/Encoding")
    if encoding == "/Identity-H":
        _complete_helvetica_map(font)
        _complete_times_map(font)
    if not isinstance(encoding, DictionaryObject) or font.sub_type != "Type1":
        return font
    code = 0
    differences = encoding.get("/Differences")
    if not isinstance(differences, list):
        return font
    for entry in differences:
        if isinstance(entry, int):
            code = entry
            continue
        glyph = adobe_glyphs.get(str(entry), "")
        if (
            0 <= code <= 0xFF
            and _is_symbol(glyph)
            and _is_symbol(font.character_map.get(chr(code), ""))
        ):
            font.character_map[chr(code)] = glyph
        code += 1
    return font


def _page_fonts(resources: DictionaryObject, cache: FontCache) -> dict[str, Font]:
    """Bind page-local names to layout fonts shared by indirect reference."""
    fonts: dict[str, Font] = {}
    for key in resources:
        reference = resources.raw_get(key)
        if isinstance(reference, IndirectObject) and reference in cache:
            fonts[str(key)] = cache[reference]
            continue
        resource = resources[key]
        if not isinstance(resource, DictionaryObject):
            continue
        font = _layout_font(resource)
        if isinstance(reference, IndirectObject):
            cache[reference] = font
        fonts[str(key)] = font
    return fonts


def read_layout(
    page: PageObject, *, font_cache: FontCache | None = None
) -> tuple[list[Fragment], list[Rule], list[Rule]]:
    """Read positioned text and painted lines without coalescing adjacent cells.

    Args:
        page: Source PDF page.
        font_cache: Layout fonts shared by pages of the same document, if supplied.

    Returns:
        Text fragments, horizontal rules and vertical rules in points.

    Example:
        >>> read_layout(PageObject.create_blank_page(width=100, height=100))
        ([], [], [])
    """
    if "/Contents" not in page or "/Resources" not in page:
        return [], [], []
    resources = _get_font_resources(page["/Resources"])
    fonts = _page_fonts(resources, font_cache if font_cache is not None else {})
    if not fonts:
        return [], [], []
    stream = page["/Contents"]
    if not isinstance(stream, ContentStream) or stream.forced_encoding != "bytes":
        stream = ContentStream(stream, page.pdf, "bytes")
    return _interpret(stream, fonts)


def _aligned_marks(parts: list[Fragment], marks: list[Fragment]) -> Iterator[Fragment]:
    """Exclude decorative artwork outside columns with rotated headings."""
    columns = sorted(part.x for part in parts if part.direction == 1)
    for mark in marks:
        index = bisect_left(columns, mark.x - AXIS_TOLERANCE)
        if (
            index < len(columns)
            and columns[index] <= mark.x + mark.width + AXIS_TOLERANCE
        ):
            yield mark


@dataclass
class _Content:
    """Track nested marked content, including pagination and symbol labels."""

    pagination: bool = False
    symbol: _TaggedSymbol | None = None

    def _nested(self, args: list[Any]) -> "_Content":
        props = args[1] if len(args) > 1 and isinstance(args[1], dict) else {}
        pagination = (
            self.pagination
            or props.get("/Type") == "/Pagination"
            or props.get("/Subtype") in ("/Header", "/Footer")
        )
        symbol = _actual_symbol(props.get("/ActualText")) or self.symbol
        return _Content(pagination, None if pagination else symbol)


def _interpret(
    stream: ContentStream, fonts: dict[str, Font]
) -> tuple[list[Fragment], list[Rule], list[Rule]]:
    fragments: list[Fragment] = []
    stack: list[_State] = []
    content = [_Content()]
    state, cursor, path = _State(), _Cursor(), _Path()
    for operands, op in stream.operations:
        args = cast(list[Any], operands)
        if op in (b"BDC", b"BMC"):
            content.append(content[-1]._nested(args))
        elif op == b"EMC" and len(content) > 1:
            symbol = content.pop().symbol
            if symbol and symbol is not content[-1].symbol:
                if mark := _symbol_fragment(symbol.points, symbol.text):
                    fragments.append(mark)
        elif op == b"q":
            stack.append(replace(state))
        elif op == b"Q" and stack:
            state = stack.pop()
        elif op in (b"BT", b"Tm", b"Td", b"TD", b"T*", b"'", b'"'):
            cursor._move(op, args, state)
        else:
            state._configure(op, args, fonts)
            path._draw(op, args, state, content[-1].symbol)
        if op in (b"Tj", b"TJ", b"'", b'"'):
            cursor._show(
                args[0] if op == b"TJ" else [args[-1]],
                state,
                [] if content[-1].pagination else fragments,
            )
    fragments.extend(_aligned_marks(fragments, path.marks))
    return fragments, path.horizontal, path.vertical
