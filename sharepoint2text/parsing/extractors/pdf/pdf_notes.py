"""Locate footnotes through the logical structure of tagged PDF pages."""

import logging
from collections import defaultdict
from collections.abc import Iterator
from copy import copy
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


def _note_spans(
    reader: PdfReader, units: list[ContentUnit], offsets: list[int]
) -> Iterator[tuple[int, int, str]]:
    """Map each tagged note to its original span without changing page units."""
    if "/StructTreeRoot" not in reader.root_object:
        return
    root = reader.root_object["/StructTreeRoot"]
    if not isinstance(root, DictionaryObject):
        return
    groups: dict[int, dict[int, int]] = defaultdict(dict)
    for page_id, note, marked_id in _marked_notes(root):
        groups[page_id][marked_id] = note
    for index, page in enumerate(reader.pages):
        reference = page.indirect_reference
        if reference is None or reference.idnum not in groups:
            continue
        stream = ContentStream(page.get_contents(), reader, "bytes")
        text = units[index].text
        for start, end in _note_ranges(stream, groups[reference.idnum]):
            before = _prefix(page, stream, start)
            through = _prefix(page, stream, end)
            if not through.startswith(before) or not text.startswith(through):
                continue
            value = through[len(before) :].strip()
            if value:
                yield offsets[index] + len(before), offsets[index] + len(through), value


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
        return sorted(_note_spans(reader, units, offsets))
    except LimitReachedError:
        raise
    except (PyPdfError, ValueError, TypeError, KeyError, IndexError) as exc:
        logger.warning(
            "Cannot read PDF notes", extra={"error_type": type(exc).__name__}
        )
        return []
