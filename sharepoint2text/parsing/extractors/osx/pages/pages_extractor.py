"""Extract modern Apple Pages documents from zipped iWork archives."""

import io
import re
import struct
import zlib
from collections.abc import Iterator
from dataclasses import dataclass
from pathlib import PurePosixPath
from zipfile import BadZipFile, ZipFile

from sharepoint2text.parsing.exceptions import ExtractionFailedError
from sharepoint2text.parsing.extractors._model import source_metadata
from sharepoint2text.parsing.extractors.util.zip_bomb import open_zipfile
from sharepoint2text.parsing.models import (
    ContentUnit,
    ExtractedDocument,
    JsonValue,
    TableOfContents,
    TocEntry,
)

from ..shared._iwa import _Fields
from ..shared._iwork import (
    _CHART,
    _DRAWABLE_TYPES,
    _IMAGE,
    _MODEL,
    _MODEL_REF,
    _ORIGINAL,
    _PREVIEW,
    _TABLE,
    _chart,
    _image,
    _index,
)
from ..shared._table import _Objects, _table

_MIME = "application/vnd.apple.pages"
_DOCUMENT, _STORAGE, _ATTACHMENT, _STYLE, _TOC = 10000, 2001, 2003, 2022, 2051
_REQUIRED = {_DOCUMENT, _STORAGE, _ATTACHMENT, _STYLE, _TOC} | _DRAWABLE_TYPES
# TSWP.StorageArchive and its paragraph and attachment runs.
_STORAGE_KIND, _TEXT, _STYLES, _ATTACHMENTS = 1, 3, 5, 9
_ENTRIES, _OFFSET, _REFERENCE, _TARGET = 1, 1, 2, 1
_STYLE_INFO, _IDENTIFIER = 1, 2
_TOC_NAME, _TOC_STYLES, _STYLE_REF = 1, 3, 1
_HEADING = re.compile(r"paragraphstyle-Heading\s*(\d+)?$", re.I)
_UTF16_BYTES = 2


def _drawables(
    package: ZipFile,
    objects: _Objects,
    assets: dict[int, str],
    unit: ContentUnit,
    ignore_images: bool,
) -> dict[int, str]:
    """Associate inline object IDs with the corresponding extracted content."""
    labels: dict[int, str] = {}
    charts: list[JsonValue] = []
    for identifier, (kind, item) in objects.items():
        if kind == _IMAGE:
            asset = (item._references(_ORIGINAL) or item._references(_PREVIEW))[0]
            labels[identifier] = f"image-{asset}{PurePosixPath(assets[asset]).suffix}"
            if not ignore_images:
                unit.images.append(_image(package, assets, item, len(unit.images) + 1))
        elif kind == _MODEL:
            unit.tables.append(_table(item, objects))
            labels[identifier] = f"table-{len(unit.tables)}.csv"
        elif kind == _CHART:
            charts.append(_chart(item))
            labels[identifier] = f"chart-{len(charts)}.csv"
    for identifier, (kind, item) in objects.items():
        if kind == _TABLE:
            for model in item._references(_MODEL_REF):
                if model in labels:
                    labels[identifier] = labels[model]
    if charts:
        unit.properties["pages.charts"] = charts
    return labels


def _runs(storage: _Fields, field: int) -> Iterator[tuple[int, int]]:
    """Read UTF-16 offsets and skip runs that reset the current style."""
    for group in storage.blocks.get(field, ()):
        for raw in _Fields(group).blocks.get(_ENTRIES, ()):
            entry = _Fields(raw)
            for reference in entry._references(_REFERENCE):
                yield entry.numbers.get(_OFFSET, 0), reference


@dataclass
class _Paragraph:
    """Track rendered text and its original style for outline and TOC selection."""

    text: str
    style: int | None
    level: int = 0
    title: bool = False


def _paragraphs(
    storage: _Fields, objects: _Objects, labels: dict[int, str]
) -> Iterator[_Paragraph]:
    """Resolve styles before substitutions change the length of a paragraph."""
    text = b"".join(storage.blocks[_TEXT]).decode()
    styles = dict(_runs(storage, _STYLES))
    attachments = dict(_runs(storage, _ATTACHMENTS))
    offset = 0
    for line in text.split("\n"):
        style = styles.get(offset)
        paragraph = _Paragraph(line, style)
        if style is not None and style in objects and line.strip():
            info = _Fields(objects[style][1]._first(_STYLE_INFO))
            identifier = info._first(_IDENTIFIER).decode()
            heading = _HEADING.search(identifier)
            paragraph.level = int(heading[1] or 1) if heading else 0
            paragraph.title = identifier.endswith("paragraphstyle-Title")
        if "\ufffc" in line:
            paragraph.text = _inline(line, offset, attachments, objects, labels)
        yield paragraph
        offset += len(line.encode("utf-16-le")) // _UTF16_BYTES + 1


def _inline(
    line: str,
    offset: int,
    attachments: dict[int, int],
    objects: _Objects,
    labels: dict[int, str],
) -> str:
    """Replace object markers while counting astral characters as two code units."""
    result = []
    for char in line:
        marker = attachments.get(offset)
        offset += 2 if ord(char) > 0xFFFF else 1
        if char == "\ufffc" and marker is not None and marker in objects:
            for target in objects[marker][1]._references(_TARGET):
                char = f"[{labels.get(target, f'object {target}')}]"
        result.append(char)
    return "".join(result)


def _hierarchy(lines: list[_Paragraph], selected: set[int]) -> list[TocEntry]:
    """Nest headings and close each section at the next peer or ancestor."""
    roots: list[TocEntry] = []
    stack: list[tuple[int, int, TocEntry]] = []
    for index, line in enumerate(lines):
        if line.style not in selected or not line.text.strip():
            continue
        level = line.level or 1
        while stack and stack[-1][0] >= level:
            _, start, previous = stack.pop()
            previous.text = "\n".join(item.text for item in lines[start:index]) + "\n"
        entry = TocEntry(name=line.text)
        (stack[-1][2].sections if stack else roots).append(entry)
        stack.append((level, index, entry))
    for _, start, entry in stack:
        entry.text = "\n".join(item.text for item in lines[start:])
    return roots


def _outline(lines: list[_Paragraph]) -> list[JsonValue]:
    """Preserve source levels even when a document skips heading styles."""
    roots: list[JsonValue] = []
    stack: list[tuple[int, list[JsonValue]]] = [(0, roots)]
    for line in lines:
        if not line.level:
            continue
        while stack[-1][0] >= line.level:
            stack.pop()
        children: list[JsonValue] = []
        stack[-1][1].append(
            {"text": line.text, "level": line.level, "children": children}
        )
        stack.append((line.level, children))
    return roots


def _contents(objects: _Objects, lines: list[_Paragraph]) -> Iterator[TableOfContents]:
    """Resolve the paragraph styles selected by each table of contents."""
    for kind, item in objects.values():
        if kind == _TOC:
            selected = {
                reference
                for raw in item.blocks.get(_TOC_STYLES, ())
                for reference in _Fields(raw)._references(_STYLE_REF)
            }
            yield TableOfContents(
                name=item._first(_TOC_NAME).decode(),
                entries=_hierarchy(lines, selected),
            )


def _content(doc: ExtractedDocument, objects: _Objects, labels: dict[int, str]) -> None:
    """Keep supplementary text separate from the main document flow."""
    unit = doc.units[0]
    lines: list[_Paragraph] = []
    extra: list[JsonValue] = []
    for identifier, (kind, item) in objects.items():
        if kind != _STORAGE or _TEXT not in item.blocks:
            continue
        paragraphs = _paragraphs(item, objects, labels)
        if item.numbers.get(_STORAGE_KIND):
            extra.append(
                {"id": identifier, "text": "\n".join(p.text for p in paragraphs)}
            )
        else:
            lines.extend(paragraphs)
    unit.text = "\n".join(line.text for line in lines)
    doc.properties["document.full_text"] = unit.text
    titles = [line.text for line in lines if line.title]
    doc.metadata.title = titles[0] if titles else None
    unit.properties["pages.titles"] = list(titles)
    unit.properties["pages.additional_text"] = extra
    unit.properties["pages.outline"] = _outline(lines)
    doc.tables_of_contents.extend(_contents(objects, lines))


def read_pages(
    file_like: io.BytesIO, path: str | None = None, *, ignore_images: bool = False
) -> Iterator[ExtractedDocument]:
    """Read a modern zipped Apple Pages document.

    Args:
        file_like: Binary stream containing the Pages archive.
        path: Optional source path for metadata.
        ignore_images: Skip image bytes while retaining inline labels.

    Yields:
        One document with a single continuous text unit.

    Raises:
        ExtractionFailedError: If the input is malformed or unsupported.
        ExtractionFileEncryptedError: If the ZIP contains encrypted entries.
        ExtractionZipBombError: If the package exceeds configured limits.

    Example:
        >>> document = next(read_pages(io.BytesIO(data), "report.pages"))
    """
    unit = ContentUnit(number=1, kind="document")
    doc = ExtractedDocument(
        format="pages", source=source_metadata(path, media_type=_MIME), units=[unit]
    )
    try:
        with open_zipfile(file_like, source="Pages") as package:
            # Asset names are required for text markers even when skipping bytes.
            objects, assets = _index(package, _REQUIRED, "Pages", ignore_images=False)
            if not any(kind == _DOCUMENT for kind, _ in objects.values()):
                raise ValueError("Missing Pages document")
            labels = _drawables(package, objects, assets, unit, ignore_images)
        _content(doc, objects, labels)
    except (
        BadZipFile,
        EOFError,
        IndexError,
        KeyError,
        OSError,
        OverflowError,
        RuntimeError,
        ValueError,
        struct.error,
        zlib.error,
    ) as exc:
        raise ExtractionFailedError("Failed to extract Pages file", cause=exc) from exc
    yield doc
