"""Locate footnotes through the logical structure of tagged PDF pages."""

import logging
from collections import defaultdict
from collections.abc import Iterator
from copy import copy
from dataclasses import dataclass, field
from typing import Any

from pypdf import PageObject, PdfReader
from pypdf.errors import LimitReachedError, PyPdfError
from pypdf.generic import ContentStream, DictionaryObject, IndirectObject, NameObject

from sharepoint2text.parsing.models import ContentUnit

logger = logging.getLogger(__name__)
_TEXT_OPERATORS = {b"Tj", b"TJ", b"'", b'"'}


def _marked_notes(root: DictionaryObject) -> Iterator[tuple[int, int, int]]:
    """Yield page, note and marked-content IDs, inheriting roles through descendants."""
    role_map = root["/RoleMap"] if "/RoleMap" in root else None
    roles = role_map if isinstance(role_map, DictionaryObject) else DictionaryObject()
    stack: list[tuple[Any, int | None, int | None]] = [(root, None, None)]
    seen: set[int] = set()
    while stack:
        item, page, note = stack.pop()
        if isinstance(item, IndirectObject):
            if item.idnum in seen:
                continue
            seen.add(item.idnum)
            item = item.get_object()
        if isinstance(item, list):
            stack.extend((child, page, note) for child in reversed(item))
            continue
        if isinstance(item, DictionaryObject):
            if "/Pg" in item:
                reference = item.raw_get("/Pg")
                if isinstance(reference, IndirectObject):
                    page = reference.idnum
            role = item.get("/S")
            if roles.get(role, role) in ("/Note", "/FENote"):
                note = id(item)
            if "/K" in item:
                stack.append((item.raw_get("/K"), page, note))
            item = item.get("/MCID")
        if note is not None and page is not None and isinstance(item, int):
            yield page, note, item


def _note_ranges(
    stream: ContentStream, owners: dict[int, int]
) -> Iterator[tuple[int, int]]:
    """Locate consecutive text drawing operations owned by the same note."""
    stack: list[int | None] = [None]
    previous = None
    start = end = 0
    for index, (args, operator) in enumerate(stream.operations):
        if operator == b"BDC":
            props = args[1] if len(args) > 1 else None
            marked_id = props.get("/MCID") if isinstance(props, dict) else None
            stack.append(
                owners.get(marked_id, stack[-1])
                if isinstance(marked_id, int)
                else stack[-1]
            )
        elif operator == b"BMC":
            stack.append(stack[-1])
        elif operator == b"EMC" and len(stack) > 1:
            stack.pop()
        if operator not in _TEXT_OPERATORS:
            continue
        if previous != stack[-1]:
            if previous is not None:
                yield start, end
            start = index
            previous = stack[-1]
        end = index + 1
    if previous is not None:
        yield start, end


def _prefix(page: PageObject, stream: ContentStream, stop: int) -> str:
    """Decode up to an operator boundary using the page's fonts and spacing."""
    selected = copy(page)
    filtered = ContentStream(None, page.pdf)
    filtered.operations = stream.operations[:stop]
    selected[NameObject("/Contents")] = filtered
    text: str = selected.extract_text()
    return text


_Span = tuple[int, int, str]
_NOTE_ERRORS = (PyPdfError, ValueError, TypeError, KeyError, IndexError)


@dataclass
class _TextBoundaries:
    """Track only confirmed text boundaries on pages with tagged notes."""

    parts: list[str] = field(default_factory=list)
    positions: dict[int, int] = field(default_factory=dict)
    length: int = 0
    flushed_length: int = 0
    index: int = 0
    pending: int | None = None
    nested: bool = False

    def _text(self, text: str, *args: Any) -> None:
        """Count characters exactly as pypdf emits them."""
        self.parts.append(text)
        self.length += len(text)

    def _after(self, operator: bytes, *args: Any) -> None:
        """Record offsets only when no text remains buffered between operators."""
        if operator == b"Do":
            # Visitors can descend into forms with their own operator numbering.
            self.nested = True
        elif operator in _TEXT_OPERATORS:
            if self.pending is None:
                self.positions[self.index] = self.flushed_length
            self.pending = self.index + 1
        elif operator in (b"BT", b"ET", b"Tf", b"cm"):
            if self.pending is not None:
                self.positions[self.pending] = self.length
                self.pending = None
            self.flushed_length = self.length
        self.index += 1

    def _verified(self, text: str, stream: ContentStream) -> dict[int, int]:
        """Discard uncertain offsets, including nested or incomplete visitor output."""
        if (
            self.nested
            or self.index != len(stream.operations)
            or "".join(self.parts) != text
        ):
            return {}
        return self.positions


def _page_spans(
    page: PageObject,
    stream: ContentStream,
    owners: dict[int, int],
    text: str,
    positions: dict[int, int],
) -> Iterator[_Span]:
    """Decode prefixes only at boundaries inside an unflushed text run."""
    for start, end in _note_ranges(stream, owners):
        left = positions.get(start)
        right = positions.get(end)
        if left is None or right is None:
            before = _prefix(page, stream, start)
            through = _prefix(page, stream, end)
            if not through.startswith(before) or not text.startswith(through):
                continue
            left, right = len(before), len(through)
        value = text[left:right].strip()
        if value:
            yield left, right, value


class _NoteIndex:
    """Keep note owners and page-relative spans without retaining parsed streams."""

    def __init__(self, reader: PdfReader, *, require_outline: bool = True) -> None:
        """Skip the structure tree when no outline needs section text."""
        self.owners: dict[int, dict[int, int]] = defaultdict(dict)
        self.pages: dict[int, list[_Span]] = {}
        try:
            if (
                require_outline and "/Outlines" not in reader.root_object
            ) or "/StructTreeRoot" not in reader.root_object:
                return
            root = reader.root_object["/StructTreeRoot"]
            if isinstance(root, DictionaryObject):
                for page_id, note, marked_id in _marked_notes(root):
                    self.owners[page_id][marked_id] = note
        except LimitReachedError:
            raise
        except _NOTE_ERRORS as exc:
            self._discard(exc)

    def _discard(self, exc: Exception) -> None:
        """Drop partial results if the PDF note structure is unreadable."""
        self.owners.clear()
        self.pages.clear()
        logger.warning(
            "Cannot read PDF notes", extra={"error_type": type(exc).__name__}
        )

    def _read_text(self, page: PageObject, stream: ContentStream, page_num: int) -> str:
        """Collect note offsets during normal text extraction on tagged pages."""
        reference = page.indirect_reference
        if reference is None or reference.idnum not in self.owners:
            return page.extract_text() or ""
        boundaries = _TextBoundaries()
        text = (
            page.extract_text(
                visitor_text=boundaries._text, visitor_operand_after=boundaries._after
            )
            or ""
        )
        try:
            self.pages[page_num - 1] = list(
                _page_spans(
                    page,
                    stream,
                    self.owners[reference.idnum],
                    text,
                    boundaries._verified(text, stream),
                )
            )
        except LimitReachedError:
            raise
        except _NOTE_ERRORS as exc:
            self._discard(exc)
        return text

    def _joined(self, offsets: list[int]) -> list[_Span]:
        """Translate page-relative positions to offsets in joined page text."""
        return sorted(
            (offsets[index] + start, offsets[index] + end, value)
            for index, spans in self.pages.items()
            for start, end, value in spans
        )


def split_notes(
    reader: PdfReader, units: list[ContentUnit], offsets: list[int]
) -> list[tuple[int, int, str]]:
    """Locate tagged notes in the joined page text.

    Args:
        reader: Open PDF reader.
        units: Original page units in file order.
        offsets: Character offsets of those units in the joined text.

    Returns:
        Ordered start and end offsets with the decoded text of each note.

    Raises:
        LimitReachedError: If pypdf reaches a configured resource limit.

    Example:
        >>> split_notes(reader, units, offsets)  # doctest: +SKIP
    """
    try:
        notes = _NoteIndex(reader, require_outline=False)
        for index, page in enumerate(reader.pages):
            reference = page.indirect_reference
            if reference is None or reference.idnum not in notes.owners:
                continue
            stream = ContentStream(page.get_contents(), reader, "bytes")
            notes.pages[index] = list(
                _page_spans(
                    page,
                    stream,
                    notes.owners[reference.idnum],
                    units[index].text,
                    {},
                )
            )
        return notes._joined(offsets)
    except LimitReachedError:
        raise
    except _NOTE_ERRORS as exc:
        logger.warning(
            "Cannot read PDF notes", extra={"error_type": type(exc).__name__}
        )
        return []
