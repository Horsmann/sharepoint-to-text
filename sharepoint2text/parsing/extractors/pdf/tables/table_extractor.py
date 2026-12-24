"""Automatic, page-local table detection and extraction for text PDFs."""

import logging
import re
import unicodedata
from bisect import bisect_right
from collections import Counter, defaultdict
from collections.abc import Callable, Iterable, Iterator
from contextlib import contextmanager
from itertools import groupby, pairwise
from operator import attrgetter
from statistics import mean, median
from typing import TypeVar

from pypdf import PageObject
from pypdf.errors import LimitReachedError, PyPdfError
from pypdf.generic import RectangleObject

from sharepoint2text.parsing.models import CellValue, Table

from .pdf_layout import FontCache, Fragment, Rule, _is_symbol, read_layout

logger = logging.getLogger(__name__)
Item = TypeVar("Item")
Fields = list[list[float]]
Row = tuple[float, float, Fields]
Grid = tuple[list[float], list[float]]
Levels = list[tuple[float, set[float]]]
Cells = list[list[list[Fragment]]]
LAYOUT_ERRORS = (PyPdfError, ValueError, TypeError, LookupError, ArithmeticError)
CAPTION_GAP = 2  # Maximum baseline distance below a table in body ems.
CAPTION_FILL = 0.85  # Minimum share of available width before a line wraps.
FRAME_INSET = 6  # Maximum gap in points at rounded frame corners.
ROW_GAP = 1.6  # Baseline distance in ems separating rows from wrapped lines.
MIN_ALIGNED_ROWS = 3
MIN_HEADER_TIERS = 3  # Two-level headings use the simpler group-label pass.
MIN_TABLE_GAP = 60  # Points between separate ruled tables with shared margins.
ALIGNMENT_TOLERANCE = 3
BASELINE_TOLERANCE = 2
WORD_GAP = 0.13  # Fraction of the local font size.
FIELD_GAP = 0.85
COMPACT_FIELD_GAP = 0.6  # Minimum gutter in ems for tightly grouped columns.
PROSE_COLUMN_WIDTH = 15  # Minimum justified line width in ems.
PROSE_GUTTER = 2  # Maximum gap in ems between justified columns.
HEADER_SCALE = 1.12
FOOTNOTE_SCALE = 0.8  # Marker size relative to the largest text in the cell.
FOOTNOTE_RISE = 0.6  # Maximum baseline shift in ems.
FOOTNOTE_GAP = 2  # Maximum horizontal distance from the label in points.
MAX_GRID_CELLS = 100_000  # Bound allocations on pages with dense vector artwork.
SNAP = 1.5  # points, also collapses the two faces of a thin filled rule
CELL_GUTTER = 2 * SNAP  # Adjacent cell borders can each be inset by SNAP.


def _clusters(
    values: Iterable[Item], key: Callable[[Item], float], tolerance: float = SNAP
) -> Iterator[list[Item]]:
    group: list[Item] = []
    for value in sorted(values, key=key):
        if group and key(value) - key(group[0]) > tolerance:
            yield group
            group = []
        group.append(value)
    if group:
        yield group


def _horizontal_lines(parts: Iterable[Fragment]) -> Iterator[list[Fragment]]:
    """Group horizontal runs from top to bottom and sort each line left to right."""
    for line in _clusters(parts, lambda part: -part.y, BASELINE_TOLERANCE):
        line.sort(key=attrgetter("x"))
        yield line


def _lines(parts: list[Fragment]) -> Iterator[list[Fragment]]:
    """Sort in reading coordinates, including quarter-turn column headings."""
    if len(parts) < 2:
        if parts:
            yield parts
        return
    direction: int
    for direction, items in groupby(
        sorted(parts, key=lambda p: p.direction), lambda p: p.direction
    ):
        if not direction:
            yield from _horizontal_lines(items)
            continue

        def baseline(part: Fragment) -> float:
            return direction * part.x

        def start(part: Fragment) -> float:
            return direction * part.y

        for line in _clusters(items, baseline, BASELINE_TOLERANCE):
            yield sorted(line, key=start)


def _adjust_footnotes(parts: list[Fragment]) -> list[Fragment]:
    """Keep raised footnote markers after the label they annotate."""
    size = max(part.size for part in parts)
    cutoff = FOOTNOTE_SCALE * size
    normal = [part for part in parts if part.size >= cutoff]
    if len(normal) == len(parts):
        return parts
    adjusted = []
    for part in parts:
        if part.size < cutoff and part.text.isdigit():
            for label in normal:
                offset = label.x + label.width - part.x
                if (
                    0 < part.y - label.y < FOOTNOTE_RISE * size
                    and abs(offset) < FOOTNOTE_GAP
                ):
                    part = part._replace(y=label.y)
                    break
        adjusted.append(part)
    return adjusted


def _cell_text(parts: list[Fragment]) -> str:
    """Normalize cell text, bypassing line detection for isolated fragments."""
    if not parts:
        return ""
    if len(parts) == 1:
        text = parts[0].text
    elif any(part.direction for part in parts):
        text = _join_lines(_lines(parts))
    else:
        text = _join_lines(_horizontal_lines(_adjust_footnotes(parts)))
    return unicodedata.normalize("NFC", text.replace("\xad", "")).strip()


def _join_lines(lines: Iterable[list[Fragment]]) -> str:
    """Join words in reading order and resolve hyphenated line breaks."""
    result = ""
    for line in lines:
        text = ""
        end = None
        for part in line:
            start = part.direction * part.y if part.direction else part.x
            if end is not None and start - end > WORD_GAP * part.size:
                text += " "
            text += part.text
            end = start + part.width
        if result.endswith("/-") or (result.endswith("/") and text.startswith("-")):
            result += text
        elif result.endswith("-") and text[:1].islower():
            result = result[:-1] + text
        elif result.endswith("-"):
            result += text
        else:
            result += " " + text
    return result


def _spaced_rows(parts: list[Fragment], gap: float = FIELD_GAP) -> Iterator[Row]:
    """Split horizontal lines into fields at gaps relative to font size."""
    for line in _horizontal_lines(p for p in parts if not p.direction):
        end = line[0].x
        fields: Fields = []
        for p in line:
            if not fields or p.x - end > gap * p.size:
                fields.append([p.x, p.x + p.width])
            end = p.x + p.width
            fields[-1][1] = end
        yield line[0].y, median(p.size for p in line), fields


def _infer_cuts(rows: list[Row]) -> list[float]:
    """Find whitespace shared by the dominant row layout (left or right aligned)."""
    counts = Counter(len(fields) for _, _, fields in rows if len(fields) > 1)
    if not counts:
        return []
    n, count = counts.most_common(1)[0]
    if count < 2:
        return []
    samples = [fields for _, _, fields in rows if len(fields) == n]
    cuts = []
    for left, right in pairwise(zip(*samples)):
        lo = max(b for a, b in left)
        hi = min(a for a, b in right)
        if hi <= lo:
            return []
        cuts.append((hi + lo) / 2)
    return cuts


def _body_cuts(rows: list[Row]) -> list[float]:
    """Recover a sparse leading label column beside repeated aligned fields."""
    cuts = _infer_cuts(rows)
    if not cuts:
        return []
    full = [fields for _, _, fields in rows if len(fields) == len(cuts) + 2]
    if len(full) >= MIN_ALIGNED_ROWS:
        end = max(fields[0][1] for fields in full)
        start = min(fields[1][0] for fields in full)
        if end < start < cuts[0] and all(
            _aligned(fields[1:], full[0][1:]) for fields in full
        ):
            cuts.insert(0, (end + start) / 2)
    return cuts


def _spans(horizontal: list[Rule]) -> dict[tuple[int, int], Levels]:
    # Combine adjacent strokes into a row boundary but retain their junctions.
    spans: dict[tuple[int, int], Levels] = defaultdict(list)

    def add_span(left: float, right: float, y: float, joints: set[float]) -> None:
        # Slightly thicker closing strokes can round to a different integer.
        key = next(
            (
                k
                for k in spans
                if abs(k[0] - left) <= SNAP and abs(k[1] - right) <= SNAP
            ),
            (round(left), round(right)),
        )
        spans[key].append((y, joints))

    for level in _clusters(horizontal, lambda r: r.axis):
        y = median(r.axis for r in level)
        level.sort(key=lambda rule: rule.start)
        left, right = level[0].start, level[0].end
        joints: set[float] = set()
        for rule in level:
            if rule.start > right + CELL_GUTTER:
                add_span(left, right, y, joints)
                left, right, joints = rule.start, rule.end, set()
            right = max(right, rule.end)
            joints.update((rule.start, rule.end))
        add_span(left, right, y, joints)

    return spans


def _group_rules(
    horizontal: list[Rule], left: float, right: float, bottom: float, top: float
) -> Iterator[Rule]:
    """Find partial underlines inside a band of full-width rules."""
    for rule in horizontal:
        if (
            bottom + SNAP < rule.axis < top - SNAP
            and left + SNAP < rule.start < rule.end <= right + SNAP
        ):
            yield rule


def _implicit_group_rules(
    horizontal: list[Rule], vertical: list[Rule]
) -> Iterator[Rule]:
    """Infer group underlines where inner dividers stop below a taller separator."""
    # Only inspect segmented boundaries immediately below a possible header.
    bases = {
        round(levels[-2][0])
        for levels in _spans(horizontal).values()
        if len(levels) >= MIN_ALIGNED_ROWS and len(levels[-2][1]) > 2
    }
    for base in horizontal:
        if round(base.axis) not in bases:
            continue
        dividers = [
            divider
            for divider in vertical
            if divider.start <= base.axis + SNAP < divider.end
            and base.start - SNAP <= divider.axis <= base.end + SNAP
        ]
        inner = [
            rule.end
            for rule in dividers
            if base.start + SNAP < rule.axis < base.end - SNAP
        ]
        if len(inner) < 2 or max(inner) - min(inner) > SNAP:
            continue
        if max(rule.end for rule in dividers) > max(inner) + SNAP:
            yield Rule(median(inner), base.start, base.end)


def _sections(
    levels: Levels,
    vertical: list[Rule],
    horizontal: list[Rule],
    left: float,
    right: float,
) -> Iterator[Levels]:
    ys = [y for y, _ in levels]
    # Split separate tables sharing page margins across a large blank gap.
    limit = median(b - a for a, b in pairwise(ys)) * 3
    breaks = (
        [0]
        + [
            i
            for i, (a, b) in enumerate(pairwise(ys), 1)
            if b - a > limit
            and (b - a > MIN_TABLE_GAP or len(levels[i - 1][1]) != len(levels[i][1]))
            and not any(_group_rules(horizontal, left, right, a, b))
            and not any(
                v.start <= a + SNAP
                and v.end >= b - SNAP
                and left - SNAP <= v.axis <= right + SNAP
                for v in vertical
            )
        ]
        + [len(ys)]
    )
    for start, end in pairwise(breaks):
        if end - start >= 3:
            yield levels[start:end]


def _extra_cuts(
    parts: Iterable[Fragment], edges: list[float], low: float, high: float
) -> list[float]:
    """Partition fragments once to find aligned fields inside each shaded band."""
    if len(edges) < 2:
        return []
    bands: list[list[Fragment]] = [[] for _ in pairwise(edges)]
    for part in parts:
        if low < part.y < high and edges[0] <= part.x < edges[-1]:
            bands[bisect_right(edges, part.x) - 1].append(part)

    extra = []
    for band in bands:
        rows = [fields for _, _, fields in _spaced_rows(band)]
        if not rows:
            continue
        count, freq = Counter(map(len, rows)).most_common(1)[0]
        if count < 2 or freq < max(3, len(rows) * 0.5):
            continue
        samples = [fields for fields in rows if len(fields) == count]
        for lhs, rhs in pairwise(zip(*samples)):
            lo = max(x[1] for x in lhs)
            hi = min(x[0] for x in rhs)
            if hi > lo and max(x[1] for x in rhs) - min(x[1] for x in rhs) < 4:
                # Right-aligned numbers often have wider headings.
                extra.append(lo + min(2, (hi - lo) / 2))
    return extra


def _column_cuts(
    levels: Levels, vertical: list[Rule], left: float, right: float
) -> list[float]:
    low, high = levels[0][0], levels[-1][0]
    votes: list[tuple[float, float]] = []
    for y, joints in levels:
        votes.extend((x, y) for x in joints)
    for v in vertical:
        if v.start <= low + SNAP and v.end >= high - SNAP:
            votes.extend([(v.axis, low), (v.axis, high)])
    cuts = [
        median(x for x, y in group)
        for group in _clusters(votes, lambda v: v[0], CELL_GUTTER)
        if len({y for x, y in group}) >= 2
    ]
    cuts = [x for x in cuts if left + 4 < x < right - 4]
    return cuts


def _nested_rows(spans: dict[tuple[int, int], Levels]) -> None:
    """Combine full-width group separators with shorter rules under detail columns."""
    for (left, right), levels in list(spans.items()):
        if len(levels) < 3 or (left, right) not in spans:
            continue
        # Segmented full rows already define cells. Shorter strokes over them
        # can be shading, not additional row boundaries.
        if any(len(joints) > 2 for _, joints in levels):
            continue
        low, high = levels[0][0], levels[-1][0]
        for key, details in list(spans.items()):
            if key[0] <= left or abs(key[1] - right) > SNAP or len(details) < 3:
                continue
            inside = [(y, joints) for y, joints in details if low < y < high]
            if len(inside) < len(details) - 1 or len(inside) < MIN_ALIGNED_ROWS:
                continue
            if not all(len(joints) > 2 for _, joints in inside):
                continue
            levels.extend(inside)
            levels.sort(key=lambda level: level[0])
            del spans[key]


def _external_header(
    parts: list[Fragment], left: float, right: float, top: float
) -> list[Fragment]:
    """Collect adjacent bold lines directly above a grid without a top border."""
    header: list[Fragment] = []
    baseline = top
    nearby = [f for f in parts if left <= f.x < right and f.y > top and not f.direction]
    for line in reversed(list(_horizontal_lines(nearby))):
        size = median(f.size for f in line)
        if line[0].y - baseline > 1.4 * size or not all(f.emphasized for f in line):
            break
        header.extend(line)
        baseline = line[0].y
    return header


def _header_cuts(header: list[Fragment], inside: list[Fragment]) -> list[float]:
    """Place boundaries in shared gaps near the spaces between header labels."""
    rows = list(_spaced_rows(header))
    if not rows or len(rows[-1][2]) < 3:
        return []
    fields = [field for _, _, line in _spaced_rows(inside + header) for field in line]
    cuts = []
    for first, second in pairwise(rows[-1][2]):
        midpoint = (first[1] + second[0]) / 2
        before = [end for start, end in fields if (start + end) / 2 < midpoint]
        after = [start for start, end in fields if (start + end) / 2 >= midpoint]
        if not before or not after or max(before) >= min(after):
            return []
        cuts.append((max(before) + min(after)) / 2)
    return cuts


def _matrix_grid(
    parts: list[Fragment], left: float, right: float, edges: list[float]
) -> Grid | None:
    """Use rotated labels as column centers for a ruled symbol matrix."""
    top = edges[-1]
    labels = [
        f
        for f in parts
        if f.direction == 1 and left <= f.x < right and top <= f.y < top + 3 * f.size
    ]
    if len(labels) < MIN_ALIGNED_ROWS:
        return None
    marks = [
        f
        for f in parts
        if not f.direction
        and edges[0] < f.y < top
        and left <= f.x < right
        and _is_symbol(f.text)
    ]
    if len(marks) < MIN_ALIGNED_ROWS:
        return None
    size = median(f.size for f in labels)
    centers = [
        mean(f.x for f in group) for group in _clusters(labels, lambda f: f.x, size)
    ]
    if len(centers) < MIN_ALIGNED_ROWS:
        return None
    pitch = median(b - a for a, b in pairwise(centers))
    cuts = [centers[0] - pitch / 2] + [(a + b) / 2 for a, b in pairwise(centers)]
    bottom = max(edge for edge in edges if edge < min(f.y for f in marks))
    header_top = max(f.y + f.width for f in labels)
    return [left, *cuts, right], [edge for edge in edges if edge >= bottom] + [
        header_top
    ]


def _unruled_column_cuts(
    parts: list[Fragment],
    header: list[Fragment],
    horizontal: list[Rule],
    left: float,
    right: float,
    edges: list[float],
) -> list[float]:
    """Infer columns between horizontal rules when no vertical borders exist."""
    inside = [p for p in parts if edges[0] < p.y < edges[-1] and left <= p.x < right]
    cuts = _header_cuts(header, inside) or _body_cuts(list(_spaced_rows(inside)))
    if cuts or not any(_group_rules(horizontal, left, right, edges[-2], edges[-1])):
        return cuts
    # Grouped headers can obscure narrow but consistent gaps between scores.
    body = [part for part in inside if part.y < edges[-2]]
    return _infer_cuts(list(_spaced_rows(body, COMPACT_FIELD_GAP)))


def _framed_grid(
    left: float,
    right: float,
    levels: Levels,
    vertical: list[Rule],
    parts: list[Fragment],
) -> Iterator[Grid]:
    """Infer rows from whitespace when only the columns have internal rules."""
    bottom, top = levels[0][0], levels[-1][0]
    borders = [
        rule.axis
        for rule in vertical
        if left - FRAME_INSET <= rule.axis <= right + FRAME_INSET
        and abs(rule.start - bottom) <= FRAME_INSET
        and abs(rule.end - top) <= FRAME_INSET
    ]
    xs = [median(group) for group in _clusters(borders, float)]
    if (
        len(xs) < 3
        or abs(xs[0] - left) > FRAME_INSET
        or abs(xs[-1] - right) > FRAME_INSET
    ):
        return
    cuts = _row_gaps(parts, xs, bottom, top)
    if len(cuts) + 1 >= MIN_ALIGNED_ROWS:
        yield xs, [bottom, *reversed(cuts), top]


def _row_gaps(
    parts: list[Fragment], xs: list[float], bottom: float, top: float
) -> list[float]:
    """Place cuts between an upper baseline and the next row's text box."""
    lines = _horizontal_lines(
        part
        for part in parts
        if not part.direction and bottom < part.y < top and xs[0] <= part.x < xs[-1]
    )
    cuts = []
    for upper, lower in pairwise(lines):
        size = median(part.size for part in lower)
        if upper[0].y - lower[0].y > ROW_GAP * size:
            cuts.append((upper[0].y + lower[0].y + size) / 2)
    return cuts


def _rule_grids(
    horizontal: list[Rule], vertical: list[Rule], parts: list[Fragment]
) -> Iterator[Grid]:
    spans = _spans(horizontal)
    _nested_rows(spans)
    for (left, right), levels in spans.items():
        if len(levels) == 2:
            yield from _framed_grid(left, right, levels, vertical, parts)
        if len(levels) < 3:
            continue
        for section in _sections(levels, vertical, horizontal, left, right):
            edges = [y for y, _ in section]
            low, high = edges[0], edges[-1]
            matrix = _matrix_grid(parts, left, right, edges)
            if matrix:
                yield matrix
                continue
            header = _external_header(parts, left, right, high)
            cuts = _column_cuts(section, vertical, left, right)
            if not cuts:
                cuts = _unruled_column_cuts(
                    parts, header, horizontal, left, right, edges
                )
            else:
                cuts = sorted(
                    cuts + _extra_cuts(parts, [left, *cuts, right], low, high)
                )
            if cuts:
                if (
                    header
                    and len({bisect_right(cuts, f.x + f.width / 2) for f in header})
                    == len(cuts) + 1
                ):
                    edges.append(max(f.y + f.size for f in header))
                yield [left, *cuts, right], edges


def _aligned(a: Fields, b: Fields) -> bool:
    # Compare left edges, centres and right edges independently per column.
    return len(a) == len(b) and all(
        min(abs(left - x), abs(right - y), abs(left + right - x - y) / 2)
        < ALIGNMENT_TOLERANCE
        for (left, right), (x, y) in zip(a, b)
    )


def _header_gap(first: Row, second: Row, parts: list[Fragment]) -> bool:
    """Allow extra whitespace after a styled column header."""
    y, size, anchor = first
    base, height, fields = second
    return (
        _aligned(anchor, fields)
        and y - base <= 6 * height
        and (
            size >= HEADER_SCALE * height
            or all(
                any(
                    p.emphasized
                    and abs(p.y - y) < BASELINE_TOLERANCE
                    and left <= p.x < right
                    for p in parts
                )
                for left, right in anchor
            )
        )
    )


def _aligned_block(
    rows: list[Row], i: int, parts: list[Fragment]
) -> tuple[list[int], int, float]:
    y, size, anchor = rows[i]
    j = i + 1
    starts = [i]
    if j < len(rows) and _header_gap(rows[i], rows[j], parts):
        starts.append(j)
        size = rows[j][1]
        j += 1
    while j < len(rows):
        base, height, fields = rows[j]
        if rows[j - 1][0] - base > 2.6 * size or abs(height - size) > size * 0.35:
            break
        if _aligned(anchor, fields):
            starts.append(j)
        elif len(fields) != 1 or not any(
            abs(fields[0][0] - x) < 3 for x, _ in anchor[1:]
        ):
            break
        j += 1
    return starts, j, size


def _decoration(
    block: list[Row], horizontal: list[Rule], size: float, count: int, cut: float
) -> bool:
    y, _, anchor = block[0]
    # Justified prose fills most columns, even beside a short paragraph ending.
    if (
        sum(
            sum(end - start > PROSE_COLUMN_WIDTH * size for start, end in fields)
            > len(anchor) / 2
            and any(
                second[0] - first[1] < PROSE_GUTTER * size
                for first, second in pairwise(fields)
            )
            for _, _, fields in block
        )
        >= len(block) / 2
    ):
        return True
    # A rule on the baseline connecting fields is often a TOC leader.
    if (
        sum(
            any(abs(h.axis - base) < 1 and h.start < cut < h.end for h in horizontal)
            for base, _, _ in block
        )
        >= count / 2
    ):
        return True
    # Small repeated swatches next to text indicate a chart legend.
    ticks = [
        h
        for h in horizontal
        if block[-1][0] - size < h.axis < y + size and h.end - h.start < size * 1.2
    ]
    return len(ticks) >= count * len(anchor)


def _text_grids(parts: list[Fragment], horizontal: list[Rule]) -> Iterator[Grid]:
    rows = list(_spaced_rows(parts))
    i = 0
    while i < len(rows):
        if len(rows[i][2]) < 2:
            i += 1
            continue
        starts, j, size = _aligned_block(rows, i, parts)
        if len(starts) < MIN_ALIGNED_ROWS:
            i += 1
            continue
        block = rows[i:j]
        i = j
        cuts = _infer_cuts(block)
        if not cuts or _decoration(block, horizontal, size, len(starts), cuts[-1]):
            continue
        xs = [
            min(fields[0][0] for _, _, fields in block) - 1,
            *cuts,
            max(fields[-1][1] for _, _, fields in block) + 1,
        ]
        ys = [rows[j - 1][0] - 0.3 * size] + [
            rows[k][0] + 0.85 * size for k in reversed(starts)
        ]
        yield xs, ys


CAPTION = re.compile(r"^(?:table|tabelle|tab\.?)\s*(?:[A-Z]?\d+|[IVX]+\b|[:–—])", re.I)


def _headings(
    parts: list[Fragment], bbox: tuple[float, float, float, float], body_size: float
) -> tuple[str | None, str | None]:
    """Prefer a heading above, then an explicit label immediately below."""
    subtitle, caption = _headings_above(parts, bbox, body_size)
    if caption:
        return subtitle, caption
    left, bottom, right, _ = bbox
    nearby = (
        part
        for part in parts
        if not part.direction
        and bottom - (CAPTION_GAP + ROW_GAP) * body_size <= part.y < bottom
        and left <= part.x + part.width / 2 < right
    )
    lines = _horizontal_lines(nearby)
    first = next(lines, [])
    if (
        not first
        or bottom - first[0].y > CAPTION_GAP * body_size
        or not CAPTION.match(_cell_text(first))
    ):
        return subtitle, None
    return subtitle, _wrapped_caption(first, lines, right)


def _wrapped_caption(
    first: list[Fragment], lines: Iterator[list[Fragment]], right: float
) -> str:
    """Continue a labeled caption only where a full line wraps at the grid edge."""
    block = [first]
    wrap_at = first[0].x + CAPTION_FILL * (right - first[0].x)
    size = median(part.size for part in first)
    for line in lines:
        previous = block[-1]
        if (
            previous[-1].x + previous[-1].width < wrap_at
            or previous[0].y - line[0].y > ROW_GAP * size
            or abs(line[0].x - first[0].x) > ALIGNMENT_TOLERANCE
            or abs(median(part.size for part in line) - size) > SNAP
            or CAPTION.match(_cell_text(line))
        ):
            break
        block.append(line)
    return _cell_text([part for line in block for part in line])


def _headings_above(
    parts: list[Fragment], bbox: tuple[float, float, float, float], body_size: float
) -> tuple[str | None, str | None]:
    """Return a period subtitle and caption without skipping intervening prose."""
    left, _, right, top = bbox
    nearby = [
        p
        for p in parts
        if not p.direction
        and top < p.y <= top + 10 * body_size
        and left - body_size <= p.x + p.width / 2 <= right + body_size
    ]
    block: list[list[Fragment]] = []
    for line in reversed(list(_horizontal_lines(nearby))):
        size = median(p.size for p in line)
        if block and line[0].y - block[-1][0].y > 1.8 * size:
            # A date range may sit between the larger statement heading and the grid.
            subtitle = _cell_text(block[0])
            if (
                len(block) == 1
                and subtitle[:1].isdigit()
                and size > HEADER_SCALE * median(part.size for part in block[0])
                and (caption := _caption_text([line], body_size))
            ):
                return subtitle, caption
            break
        text = _cell_text(line)
        labeled = CAPTION.match(text)
        # Exclude running heads with a distant page number, and prior data rows.
        if not labeled and any(
            b.x - a.x - a.width > 3 * size for a, b in pairwise(line)
        ):
            break
        block.append(line)
        if labeled or len(block) == 4:
            break
    return None, _caption_text(block, body_size) if block else None


def _caption_text(block: list[list[Fragment]], body_size: float) -> str | None:
    text = _cell_text(block[-1])
    if not CAPTION.match(text):
        # Trim ordinary prose above an unnumbered heading.
        for i, line in enumerate(block):
            if median(p.size for p in line) < HEADER_SCALE * body_size and sum(
                p.width for p in line if p.emphasized
            ) < 0.5 * sum(p.width for p in line):
                block = block[:i]
                break
        if not block:
            return None
        text = _cell_text(block[-1])
        if not any(c.isalpha() for c in text) or _cell_text(block[0]).endswith(
            (".", "!", "?")
        ):
            return None
    return _cell_text([p for line in block for p in line])


def _assign_cells(parts: list[Fragment], xs: list[float], ys: list[float]) -> Cells:
    grid: Cells = [[[] for _ in xs[1:]] for _ in ys[1:]]
    for p in parts:
        x = p.x + (p.width / 2 if not p.direction else -p.direction * p.size * 0.3)
        y = p.y + (p.direction * p.width / 2 if p.direction else p.size * 0.3)
        if xs[0] <= x < xs[-1] and ys[0] <= y < ys[-1]:
            cell = grid[-bisect_right(ys, y)][bisect_right(xs, x) - 1]
            # Slightly angled headings may use several rotated text runs.
            if p.direction and cell and abs(cell[0].x - p.x) < p.size / 2:
                p = p._replace(x=cell[0].x)
            cell.append(p)
    return grid


def _numbered_list(rows: list[list[str]]) -> bool:
    # Contents pages can place two independent lists of numbered headings side by side.
    if len(rows[0]) in (2, 3) and all(
        re.match(r"^\d{1,4}\s*[^\W\d_]", " ".join(row[:-1]))
        and re.match(r"^\d{1,4}\s*[^\W\d_]", row[-1])
        for row in rows
    ):
        return True
    if len(rows[0]) == 2:
        # Sequential superscript-like identifiers beside prose are footnotes.
        ids = [row[0].strip("().") for row in rows]
        if (
            all(i.isdecimal() and len(i) < 6 for i in ids)
            and all(int(b) == int(a) + 1 for a, b in pairwise(ids))
            and mean(len(row[1]) for row in rows) > 35
        ):
            return True

    return False


def _title(grid: Cells, rows: list[list[str]]) -> str | None:
    # A spanning title can straddle multiple leaf columns, even mid-word.
    top = [p for cell in grid[0] for p in cell]
    runs = list(_spaced_rows(top))
    if (
        len(rows) > 2
        and len(runs) == 1
        and len(runs[0][2]) == 1
        and not any(p.direction for p in top)
        and sum(map(bool, rows[0])) < len(rows[0])
    ):
        return _cell_text(top)
    return None


def _has_header(
    grid: Cells,
    rows: list[list[str]],
    ruled: bool,
    body: list[Fragment],
    body_size: float,
) -> bool:
    def numbers(row: list[str]) -> int:
        return sum(bool(re.fullmatch(r"[+−-]?\d+(?:[.,]\d+)?%?", v)) for v in row)

    first = [p for cell in grid[0] for p in cell]
    styled_header = bool(first) and (
        median(p.size for p in first) >= HEADER_SCALE * body_size
        or (
            all(any(p.emphasized for p in cell) for cell in grid[0] if cell)
            and mean(p.emphasized for p in body) < 0.4
        )
    )
    return (
        styled_header
        or any(p.direction for cell in grid[0] for p in cell)
        or numbers(rows[0]) < median(numbers(row) for row in rows[1:])
        or (ruled and not numbers(rows[0]))
        or (
            ruled
            and not rows[0][0]
            and all(re.fullmatch(r"(?:19|20)\d{2}", label) for label in rows[0][1:])
        )
        or (
            ruled
            and any(len(list(_lines(cell))) > 1 for cell in grid[0])
            and numbers(rows[0]) > 0
        )
    )


def _values(rows: list[list[str]], header: bool) -> list[list[CellValue]]:
    values: list[list[CellValue]] = []
    if header:
        # Keep duplicate and blank labels. Some PDFs omit the gap before a year.
        values.append(
            [
                re.sub(r"^([HQ][1-4])((?:19|20)\d{2})$", r"\1 \2", label)
                for label in rows.pop(0)
            ]
        )
    values.extend([[value or None for value in row] for row in rows])
    return values


def _group_labels(
    grid: Cells, xs: list[float], ys: list[float], horizontal: list[Rule]
) -> list[CellValue]:
    """Anchor a heading spanning several columns in its leftmost cell."""
    labels: list[CellValue] = [""] * len(grid[0])
    # Partial underlines may stop in the gutter between numeric columns.
    centers = [(left + right) / 2 for left, right in pairwise(xs)]
    for rule in _group_rules(horizontal, xs[0], xs[-1], ys[-2], ys[-1]):
        start = bisect_right(centers, rule.start)
        end = bisect_right(centers, rule.end)
        if end - start < 2:
            continue
        cells = grid[0][start:end]
        above = [part for cell in cells for part in cell if part.y > rule.axis]
        if not above or not all(
            any(part.y < rule.axis for part in cell) for cell in cells
        ):
            continue
        labels[start] = _cell_text(above)
        for cell in cells:
            cell[:] = [part for part in cell if part.y <= rule.axis]
    if any(labels):
        for index, cell in enumerate(grid[0]):
            if (
                not labels[index]
                and cell
                and min(part.y for part in cell) > (ys[-2] + ys[-1]) / 2 - SNAP
            ):
                labels[index] = _cell_text(cell)
                cell.clear()
        return labels
    return []


def _trim_bands(grid: Cells, ys: list[float]) -> list[float]:
    # Narrow decorative bands at either edge can look like empty header rows.
    while grid and not any(grid[0]):
        grid.pop(0)
        ys = ys[:-1]
    while grid and not any(grid[-1]):
        grid.pop()
        ys = ys[1:]
    return ys


def _detail_rows(band: list[list[Fragment]]) -> Cells:
    """Split aligned numeric lines under a vertically spanning row label."""
    if len(band) < MIN_ALIGNED_ROWS or len(list(_lines(band[0]))) != 1:
        return [band]
    columns = [list(_lines(cell)) for cell in band[1:]]
    count = len(columns[0])
    if count < 2 or any(len(column) != count for column in columns):
        return [band]
    rows: Cells = []
    for lines in zip(*columns):
        bases = [line[0].y for line in lines]
        if max(bases) - min(bases) > BASELINE_TOLERANCE:
            return [band]
        if not all(any(part.text[:1].isdigit() for part in line) for line in lines[1:]):
            return [band]
        rows.append([band[0] if not rows else [], *lines])
    return rows


def _header_tiers(
    cells: list[list[Fragment]],
    xs: list[float],
    bottom: float,
    top: float,
    horizontal: list[Rule],
) -> list[list[CellValue]]:
    """Use partial borders to preserve three or more nested header levels."""
    borders = [
        rule
        for rule in horizontal
        if bottom + SNAP < rule.axis < top - SNAP
        and xs[0] - SNAP <= rule.start < rule.end <= xs[-1] + SNAP
    ]
    levels = list(_clusters(borders, lambda rule: rule.axis))
    if (
        len(levels) + 1 < MIN_HEADER_TIERS
        or (len(levels) + 1) * len(cells) > MAX_GRID_CELLS
    ):
        return []
    edges = [bottom, *(level[0].axis for level in levels), top]
    grid = _split_header(cells, xs, levels)
    if not all(any(row) for row in grid):
        return []
    _merge_section_labels(grid, xs, edges, horizontal)
    return [[_cell_text(cell) for cell in row] for row in grid]


def _split_header(
    cells: list[list[Fragment]], xs: list[float], levels: list[list[Rule]]
) -> Cells:
    """Assign each fragment to the closest border above its column."""
    grid: Cells = [[[] for _ in cells] for _ in range(len(levels) + 1)]
    for column, cell in enumerate(cells):
        center = (xs[column] + xs[column + 1]) / 2
        # A vertically merged label belongs to its highest row.
        ceilings = [
            (index, level[0].axis)
            for index, level in enumerate(levels, 1)
            if any(rule.start < center < rule.end for rule in level)
        ]
        for part in cell:
            ceiling = next(
                (index for index, axis in ceilings if part.y < axis), len(grid)
            )
            grid[-ceiling][column].append(part)
    return grid


def _merge_section_labels(
    grid: Cells, xs: list[float], ys: list[float], horizontal: list[Rule]
) -> None:
    """Reunite a continuous section label enclosed by matching wide rules."""
    centers = [(left + right) / 2 for left, right in pairwise(xs)]
    borders: dict[int, set[tuple[int, int]]] = defaultdict(set)
    for rule in horizontal:
        start, end = bisect_right(centers, rule.start), bisect_right(centers, rule.end)
        if end - start < 2:
            continue
        index = bisect_right(ys, rule.axis + SNAP) - 1
        if index >= 0 and abs(ys[index] - rule.axis) <= SNAP:
            borders[index].add((start, end))
    for index, row in enumerate(reversed(grid)):
        for start, end in sorted(
            borders.get(index, set()) & borders.get(index + 1, set())
        ):
            cells = row[start:end]
            if sum(map(bool, cells)) < 2:
                continue
            parts = [part for cell in cells for part in cell]
            lines = list(_spaced_rows(parts))
            if (
                len(lines) == 1
                and len(lines[0][2]) == 1
                and not any(part.direction for part in parts)
            ):
                row[start:end] = [parts, *[[] for _ in cells[1:]]]


def _prepare_ruled_grid(
    grid: Cells, xs: list[float], ys: list[float], horizontal: list[Rule]
) -> list[list[CellValue]]:
    """Resolve spanning labels and omit empty decorative strips before reading rows."""
    tiers = _header_tiers(grid[0], xs, ys[-2], ys[-1], horizontal)
    groups = [] if tiers else _group_labels(grid, xs, ys, horizontal)
    _merge_section_labels(grid, xs, ys, horizontal)
    # A thin, empty strip under the column headings can be a double border.
    if len(grid) > 2 and not any(grid[1]):
        height = median(upper - lower for lower, upper in pairwise(ys))
        if ys[-2] - ys[-3] < height / 2:
            grid.pop(1)
    if groups:
        grid[1:] = [row for band in grid[1:] for row in _detail_rows(band)]
        return [groups]
    return tiers


def _make_table(
    parts: list[Fragment],
    xs: list[float],
    ys: list[float],
    horizontal: list[Rule] | None = None,
) -> Table | None:
    """Read a bounded candidate grid and reject sparsely populated results."""
    if (len(xs) - 1) * (len(ys) - 1) > MAX_GRID_CELLS:
        return None
    grid = _assign_cells(parts, xs, ys)
    ys = _trim_bands(grid, ys)
    if len(grid) < 2:
        return None
    ruled, trimmed_height = horizontal is not None, len(grid)
    headers = _prepare_ruled_grid(grid, xs, ys, horizontal) if horizontal else []
    added_rows = len(headers) - 1 if len(headers) > 1 else len(headers)
    if (len(grid) + added_rows) * len(grid[0]) > MAX_GRID_CELLS:
        return None
    rows = [[_cell_text(cell) for cell in row] for row in grid]
    populated = sum(sum(bool(v) for v in row) >= 2 for row in rows)
    if populated < max(2, trimmed_height * 0.5):
        return None
    if not ruled and _numbered_list(rows):
        return None
    title = _title(grid, rows) if ruled and not headers else None
    if title:
        rows.pop(0)
        grid.pop(0)
    body = [p for row in grid[1:] for cell in row for p in cell]
    body_size = median(p.size for p in body)
    values = _values(rows, _has_header(grid, rows, ruled, body, body_size))
    subtitle, caption = _headings(parts, (xs[0], ys[0], xs[-1], ys[-1]), body_size)
    if len(headers) == 1:
        values.insert(0, headers[0])
    elif headers:
        values[:1] = headers
    return Table(rows=values, name=title or subtitle, caption=caption)


def _clip_rules(
    rules: list[Rule], low: float, high: float, start: float, end: float
) -> list[Rule]:
    """Intersect each rule with the crop along its fixed and varying axes."""
    visible = []
    for rule in rules:
        if low <= rule.axis <= high:
            clipped_start = max(start, rule.start)
            clipped_end = min(end, rule.end)
            if clipped_start < clipped_end:
                visible.append(Rule(rule.axis, clipped_start, clipped_end))
    return visible


def _clip_fragment(part: Fragment, box: RectangleObject) -> Fragment | None:
    """Clip the estimated word box in reading coordinates, keeping its text intact."""
    x, y = part.x, part.y
    left, right = box.left - x, box.right - x
    bottom, top = box.bottom - y, box.top - y
    if part.direction == 1:
        left, right, bottom, top = bottom, top, -right, -left
    elif part.direction == -1:
        left, right, bottom, top = -top, -bottom, left, right

    start, end = max(0.0, left), min(part.width, right)
    base, height = max(0.0, bottom), min(part.size, top)
    if start >= end or base >= height:
        return None
    if start == base == 0 and end == part.width and height == part.size:
        return part
    if part.direction:
        x -= part.direction * base
        y += part.direction * start
    else:
        x += start
        y += base
    return part._replace(x=x, y=y, width=end - start, size=height - base)


def _visible_layout(
    page: PageObject, font_cache: FontCache | None = None
) -> tuple[list[Fragment], list[Rule], list[Rule]]:
    """Clip fragments and rules to the page crop bounds."""
    parts, horizontal, vertical = read_layout(page, font_cache=font_cache)
    if not parts:
        return [], [], []
    box = page.cropbox
    visible = [clipped for part in parts if (clipped := _clip_fragment(part, box))]
    if not visible:
        return [], [], []
    left, bottom, right, top = box.left, box.bottom, box.right, box.top
    return (
        visible,
        _clip_rules(horizontal, bottom, top, left, right),
        _clip_rules(vertical, left, right, bottom, top),
    )


# Forms use short vertical borders for each row and narrow gutters between panels.
FormBand = tuple[float, float, list[float]]
MIN_FORM_PAIRS = 3
MIN_FIELD_HEIGHT = 1.5
GUTTER_WIDTH = 3.2  # Maximum blank panel gap in units of the median font size.


def _form_bands(vertical: list[Rule], size: float) -> Iterator[FormBand]:
    """Group borders with matching endpoints, ignoring checkbox-sized marks."""
    borders = [
        rule for rule in vertical if rule.end - rule.start >= MIN_FIELD_HEIGHT * size
    ]
    for base in _clusters(borders, lambda rule: -rule.start):
        for band in _clusters(base, lambda rule: rule.end):
            edges = [
                median(group)
                for group in _clusters((rule.axis for rule in band), float, 2 * SNAP)
            ]
            if len(edges) >= 3:
                yield median(rule.start for rule in band), median(
                    rule.end for rule in band
                ), edges


def _field_row(
    parts: list[Fragment], edges: list[float], size: float
) -> list[CellValue]:
    """Retain empty entry fields and omit narrow blank gutters between panels."""
    row: list[CellValue] = []
    after_gutter = False
    for left, right in pairwise(edges):
        label = _cell_text(
            [part for part in parts if left <= part.x + part.width / 2 < right]
        )
        if not label and right - left < GUTTER_WIDTH * size:
            after_gutter = right - left > size
            continue
        if not label and after_gutter and right == edges[-1]:
            continue
        row.append(label or None)
        after_gutter = False
    return row


def _form_rows(
    parts: list[Fragment], bands: list[FormBand], size: float
) -> tuple[float, list[list[CellValue]]]:
    """Read each row independently and join wrapped text in a shared final box."""
    rows: list[list[CellValue]] = []
    top = 0.0
    for bottom, upper, edges in bands:
        inside = [part for part in parts if bottom <= part.y < upper]
        row = _field_row(inside, edges, size)
        if len(row) < 2 or not any(row):
            continue
        if not rows:
            if sum(map(bool, row)) < 2:
                continue
            top = upper
        if rows and not any(row[:-1]) and row[:-1] == rows[-1][:-1] and rows[-1][-1]:
            rows[-1][-1] = f"{rows[-1][-1]} {row[-1]}"
        else:
            rows.append(row)
    return top, rows


def _paired_fields(row: list[CellValue]) -> bool:
    """Identify two labels each followed by a blank answer box."""
    return (
        len(row) == 4 and bool(row[0] and row[2]) and row[1] is None and row[3] is None
    )


def _form_table(parts: list[Fragment], vertical: list[Rule]) -> Table | None:
    """Recognize repeated label and entry pairs with row-specific column spans."""
    if not parts or not vertical:
        return None
    size = median(part.size for part in parts)
    bands = list(_form_bands(vertical, size))
    if len(bands) < MIN_FORM_PAIRS:
        return None
    left = min(edges[0] for _, _, edges in bands)
    right = max(edges[-1] for _, _, edges in bands)
    bands = [
        band
        for band in bands
        if band[2][0] <= left + 2 * SNAP and band[2][-1] >= right - 2 * SNAP
    ]
    if sum(len(edges) == 5 for _, _, edges in bands) < MIN_FORM_PAIRS:
        return None
    top, rows = _form_rows(parts, bands, size)
    if (
        sum(map(_paired_fields, rows)) < MIN_FORM_PAIRS
        or len({len(row) for row in rows}) < 2
    ):
        return None
    # Only replace page-wide grid detection when the form occupies most of the text area.
    bottom = min(band[0] for band in bands)
    if (
        sum(bottom <= part.y <= top and left <= part.x <= right for part in parts)
        <= len(parts) / 2
    ):
        return None
    name, caption = _headings(parts, (left, bottom, right, top), size)
    return Table(rows=rows, name=name, caption=caption)


@contextmanager
def _recover_layout_error(stage: str) -> Iterator[None]:
    """Log a failed detection pass or grid while preserving resource limits."""
    try:
        yield
    except LimitReachedError:
        raise
    except LAYOUT_ERRORS:
        logger.warning("Unable to read PDF %s", stage, exc_info=True)


def _detect(page: PageObject, font_cache: FontCache | None) -> list[Table]:
    """Collect successful candidates in reading order across detection passes."""
    parts, horizontal, vertical = _visible_layout(page, font_cache)
    with _recover_layout_error("form"):
        form = _form_table(parts, vertical)
        if form is not None:
            return [form]
    found: list[tuple[float, float, Table]] = []
    with _recover_layout_error("ruled layout"):
        rules = [*horizontal, *_implicit_group_rules(horizontal, vertical)]
        for xs, ys in _rule_grids(rules, vertical, parts):
            with _recover_layout_error("ruled table"):
                table = _make_table(parts, xs, ys, rules)
                if table is not None:
                    found.append((-ys[-1], xs[0], table))
                    # Exclude accepted cells from the borderless pass.
                    parts = [
                        p
                        for p in parts
                        if not (xs[0] <= p.x < xs[-1] and ys[0] <= p.y < ys[-1])
                    ]
    with _recover_layout_error("borderless layout"):
        for xs, ys in _text_grids(parts, horizontal):
            with _recover_layout_error("borderless table"):
                table = _make_table(parts, xs, ys)
                if table is not None:
                    found.append((-ys[-1], xs[0], table))
    return [entry[2] for entry in sorted(found, key=lambda entry: entry[:2])]


def extract_page_tables(
    page: PageObject, *, font_cache: FontCache | None = None
) -> list[Table]:
    """Detect ruled and whitespace-aligned tables on one PDF page.

    Args:
        page: Source page from the open PDF reader.
        font_cache: Layout fonts shared by pages of the same document, if supplied.

    Returns:
        Tables in reading order, or an empty list for unreadable layouts.

    Raises:
        LimitReachedError: If pypdf reaches a decompression limit.

    Example:
        >>> extract_page_tables(PageObject.create_blank_page(width=100, height=100))
        []
    """
    try:
        return _detect(page, font_cache)
    except LimitReachedError:
        raise
    except LAYOUT_ERRORS:
        logger.warning("Unable to read PDF table layout", exc_info=True)
        return []
