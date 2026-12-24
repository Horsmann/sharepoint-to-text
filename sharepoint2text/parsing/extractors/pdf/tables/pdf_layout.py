"""Read text fragments and painted rules in PDF user space (origin at bottom left)."""

import re
from collections.abc import Iterator
from dataclasses import dataclass, field, replace
from math import hypot
from typing import Any, NamedTuple, cast

from pypdf import PageObject
from pypdf._page import _get_font_resources
from pypdf._text_extraction import mult
from pypdf.generic import ContentStream, DictionaryObject
from pypdf.generic._font import Font

IDENTITY = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0]
FONT_UNITS = 1000
MIN_RULE_LENGTH = 4
AXIS_TOLERANCE = 0.6
BOLD_WEIGHT = 600
ITALIC_OR_FORCE_BOLD = 64 | 262144
Point = tuple[float, float]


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
            for text, advance in _runs(font, item, state):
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

    def _checkmark(self) -> None:
        """Recognize a closed tick by its low left elbow and high right tip."""
        if not self.origin or self.point != self.origin or len(self.curves) < 4:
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

    def _draw(self, op: bytes, args: list[Any], state: _State) -> None:
        if op == b"re":
            x, y, width, height = args
            self.point = self.origin = state._transform(x, y)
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
            if op != b"n":
                if op in (b"s", b"b", b"b*"):
                    self._edge(self.origin)
                for target, rule in self.pending:
                    target.append(rule)
            if op in (b"f", b"f*") and self.curves:
                self._checkmark()
            self.curves.clear()
            self.pending.clear()
            self.point = self.origin = None


def read_layout(page: PageObject) -> tuple[list[Fragment], list[Rule], list[Rule]]:
    """Read positioned text and painted lines without coalescing adjacent cells.

    Args:
        page: Source PDF page.

    Returns:
        Text fragments, horizontal rules and vertical rules in points.

    Example:
        >>> read_layout(PageObject.create_blank_page(width=100, height=100))
        ([], [], [])
    """
    if "/Contents" not in page or "/Resources" not in page:
        return [], [], []
    resources = _get_font_resources(page["/Resources"])
    fonts = {
        str(key): Font.from_font_resource(cast(DictionaryObject, resources[key]))
        for key in resources
        if isinstance(resources[key], DictionaryObject)
    }
    if not fonts:
        return [], [], []
    stream = ContentStream(page["/Contents"], page.pdf, "bytes")
    return _interpret(stream, fonts)


def _interpret(
    stream: ContentStream, fonts: dict[str, Font]
) -> tuple[list[Fragment], list[Rule], list[Rule]]:
    fragments: list[Fragment] = []
    stack: list[_State] = []
    pagination: list[bool] = []
    state, cursor, path = _State(), _Cursor(), _Path()
    for operands, op in stream.operations:
        args = cast(list[Any], operands)
        if op in (b"BDC", b"BMC"):
            props = args[1] if len(args) > 1 and isinstance(args[1], dict) else {}
            pagination.append(
                props.get("/Type") == "/Pagination"
                or props.get("/Subtype") in ("/Header", "/Footer")
            )
        elif op == b"EMC" and pagination:
            pagination.pop()
        elif op == b"q":
            stack.append(replace(state))
        elif op == b"Q" and stack:
            state = stack.pop()
        elif op in (b"BT", b"Tm", b"Td", b"TD", b"T*", b"'", b'"'):
            cursor._move(op, args, state)
        else:
            state._configure(op, args, fonts)
            path._draw(op, args, state)
        if op in (b"Tj", b"TJ", b"'", b'"'):
            cursor._show(
                args[0] if op == b"TJ" else [args[-1]],
                state,
                [] if any(pagination) else fragments,
            )
    if any(part.direction for part in fragments):
        fragments.extend(path.marks)
    return fragments, path.horizontal, path.vertical
