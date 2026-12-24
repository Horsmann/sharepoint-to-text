"""Read PDF bookmarks and reconcile them with printed contents pages."""

import logging
import re
from collections.abc import Iterator, Sequence
from dataclasses import dataclass

from pypdf import PdfReader
from pypdf.errors import LimitReachedError, PyPdfError
from pypdf.generic import Destination

from sharepoint2text.parsing.extractors.pdf.pdf_notes import _NoteIndex, split_notes
from sharepoint2text.parsing.models import ContentUnit, TableOfContents, TocEntry

logger = logging.getLogger(__name__)
_WORD_WRAP = re.compile(r"(?<=\w)[-\u00ad]\r?\n(?=\w)")
_NUMBERED_TITLE = re.compile(r"^(\d+(?:\.\d+)*)\.?\s+(.+)$")


@dataclass
class _Bookmark:
    """Keep the physical destination separate from the displayed page label."""

    entry: TocEntry
    page: int | None
    depth: int


def _destinations(
    outline: Sequence[object], depth: int = 0
) -> Iterator[tuple[int, Destination]]:
    """Walk pypdf's alternating bookmarks and lists of children in reading order."""
    for item in outline:
        if isinstance(item, list):
            yield from _destinations(item, depth + 1)
        elif isinstance(item, Destination):
            yield depth, item


def _bookmarks(reader: PdfReader) -> list[_Bookmark]:
    """Build the hierarchy while retaining the flat order for section boundaries."""
    outline = reader.outline
    if not outline:
        return []
    labels = reader.page_labels
    bookmarks: list[_Bookmark] = []
    parents: list[TocEntry] = []
    for depth, destination in _destinations(outline):
        title = " ".join((destination.title or "").replace("\x07", "").split())
        match = _NUMBERED_TITLE.match(title)
        level, name = match.groups() if match else ("", title)
        page = reader.get_destination_page_number(destination)
        if page is not None and not 0 <= page < len(labels):
            page = None
        entry = TocEntry(
            name=name, level=level, start_page=labels[page] if page is not None else ""
        )
        del parents[depth:]
        if parents:
            parents[-1].sections.append(entry)
        bookmarks.append(_Bookmark(entry, page, len(parents)))
        parents.append(entry)
    return bookmarks


def _compact(text: str) -> str:
    """Ignore line wraps, dot leaders and discretionary hyphens when matching rows."""
    return re.sub(r"[\s.\u00ad…]+", "", text).casefold()


def _printed_table(roots: list[_Bookmark], units: list[ContentUnit]) -> TableOfContents:
    """Recognize a contents bookmark by two successive title and page references."""
    keys = [_compact(item.entry.name + item.entry.start_page) for item in roots]
    for index, (current, following) in enumerate(zip(roots, roots[1:])):
        start, stop = current.page, following.page
        if start is None or stop is None or start >= stop or current.entry.sections:
            continue
        printed = _compact("\n".join(unit.text for unit in units[start:stop]))
        first = index + 1
        if first + 1 >= len(roots):
            break
        if keys[first] not in printed or keys[first + 1] not in printed:
            continue
        listed = [
            roots[position].entry
            for position in range(first, len(roots))
            if keys[position] in printed
        ]
        return TableOfContents(name=current.entry.name, entries=listed)
    return TableOfContents(entries=[bookmark.entry for bookmark in roots])


def _heading_offset(entry: TocEntry, text: str) -> int:
    """Prefer a numbered heading over a running header on the destination page."""
    title = r"\s+".join(re.escape(word) for word in entry.name.split())
    patterns = [title]
    if entry.level:
        patterns.insert(0, rf"{re.escape(entry.level)}\.?\s+{title}")
    joined = _WORD_WRAP.sub("", text)
    for pattern in patterns:
        match = re.search(rf"(?im)^[ \t]*{pattern}", joined)
        if match:
            offset = match.start()
            for wrap in _WORD_WRAP.finditer(text):
                if wrap.start() >= offset:
                    break
                offset += len(wrap.group())
            return offset
    return 0


def _populate_entry(
    entry: TocEntry, text: str, start: int, end: int, notes: list[tuple[int, int, str]]
) -> None:
    """Keep note text separate without shifting any bookmark offsets."""
    parts = []
    for left, right, value in notes:
        if left >= end:
            break
        if start <= left and right <= end:
            parts.append(text[start:left])
            entry.footnote.append(value)
            start = right
    parts.append(text[start:end])
    entry.text = "".join(parts).strip()


def _section_text(
    reader: PdfReader,
    bookmarks: list[_Bookmark],
    units: list[ContentUnit],
    index: _NoteIndex | None,
) -> None:
    """End each section at the next bookmark of equal or higher rank."""
    offsets: list[int] = []
    position = 0
    for unit in units:
        offsets.append(position)
        position += len(unit.text) + 1
    text = "\n".join(unit.text for unit in units)
    notes = (
        index._joined(offsets)
        if index is not None
        else split_notes(reader, units, offsets)
    )
    boundaries: list[tuple[int, int]] = []
    for bookmark in reversed(bookmarks):
        page = bookmark.page
        if page is None:
            continue
        while boundaries and boundaries[-1][0] > bookmark.depth:
            boundaries.pop()
        end = boundaries[-1][1] if boundaries else len(text)
        start = offsets[page] + _heading_offset(bookmark.entry, units[page].text)
        if start <= end:
            _populate_entry(bookmark.entry, text, start, end, notes)
        boundaries.append((bookmark.depth, start))


def extract_tables_of_contents(
    reader: PdfReader, units: list[ContentUnit], *, notes: _NoteIndex | None = None
) -> list[TableOfContents]:
    """Extract the PDF outline, preferring entries listed in a printed table.

    Args:
        reader: Open PDF reader with accessible bookmarks.
        units: Extracted page units in physical page order.
        notes: Optional note index collected during page extraction.

    Returns:
        A single hierarchical table or an empty list for an unavailable outline.

    Raises:
        LimitReachedError: If pypdf reaches a configured resource limit.

    Example:
        >>> tables = extract_tables_of_contents(reader, units)  # doctest: +SKIP
    """
    try:
        bookmarks = _bookmarks(reader)
    except LimitReachedError:
        raise
    except (
        PyPdfError,
        ValueError,
        TypeError,
        KeyError,
        IndexError,
        RecursionError,
    ) as exc:
        logger.warning(
            "Cannot read PDF outline", extra={"error_type": type(exc).__name__}
        )
        return []
    if not bookmarks:
        return []
    roots = [bookmark for bookmark in bookmarks if bookmark.depth == 0]
    table = _printed_table(roots, units)
    _section_text(reader, bookmarks, units, notes)
    return [table]
