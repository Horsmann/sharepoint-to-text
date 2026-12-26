"""Extract Apple Numbers spreadsheets from modern zipped iWork archives."""

import io
import struct
import zlib
from collections.abc import Iterator
from zipfile import BadZipFile, ZipFile

from sharepoint2text.parsing.exceptions import (
    ExtractionFailedError,
)
from sharepoint2text.parsing.extractors._model import source_metadata
from sharepoint2text.parsing.extractors.util.zip_bomb import open_zipfile
from sharepoint2text.parsing.models import (
    ContentUnit,
    ExtractedDocument,
    JsonValue,
    Table,
)

from ..shared._iwork import (
    _CHART,
    _DRAWABLE_TYPES,
    _IMAGE,
    _MODEL_REF,
    _TABLE,
    _chart,
    _image,
    _index,
)
from ..shared._table import _table

_MIME = "application/vnd.apple.numbers"
_ROOT = 1
_DOCUMENT, _SHEET = 1, 2
_REQUIRED_TYPES = {_DOCUMENT, _SHEET} | _DRAWABLE_TYPES
_SHEET_REFS, _TITLE, _DRAWABLES = 1, 1, 2


def _text(title: str, tables: list[Table]) -> str:
    """Include sheet and table labels and tab-separated nonempty rows."""
    lines = [title] if title else []
    for table in tables:
        if table.name:
            lines.append(table.name)
        for row in table.rows:
            line = "\t".join(
                "" if value is None else str(value) for value in row
            ).rstrip("\t")
            if line:
                lines.append(line)
    return "\n".join(lines)


def _sheets(package: ZipFile, ignore_images: bool) -> Iterator[ContentUnit]:
    """Resolve sheets and their drawables in document order."""
    objects, assets = _index(
        package, _REQUIRED_TYPES, "Numbers", ignore_images=ignore_images
    )
    kind, document = objects[_ROOT]
    if kind != _DOCUMENT or _SHEET_REFS not in document.blocks:
        raise ValueError("Missing Numbers workbook")
    image_number = 0
    for number, reference in enumerate(document._references(_SHEET_REFS), 1):
        kind, sheet = objects[reference]
        if kind != _SHEET:
            raise ValueError("Invalid Numbers sheet")
        title = sheet._first(_TITLE).decode()
        unit = ContentUnit(number=number, kind="sheet", title=title or None)
        charts: list[JsonValue] = []
        for drawable in sheet._references(_DRAWABLES):
            if drawable not in objects:
                continue
            kind, item = objects[drawable]
            if kind == _TABLE:
                model = objects[item._references(_MODEL_REF)[0]][1]
                unit.tables.append(_table(model, objects))
            elif kind == _CHART:
                charts.append(_chart(item))
            elif kind == _IMAGE:
                image_number += 1
                unit.images.append(_image(package, assets, item, image_number))
        if charts:
            unit.properties["numbers.charts"] = charts
        unit.text = _text(title, unit.tables)
        yield unit


def read_numbers(
    file_like: io.BytesIO, path: str | None = None, *, ignore_images: bool = False
) -> Iterator[ExtractedDocument]:
    """Extract one Numbers workbook with one unit per sheet.

    Args:
        file_like: Binary stream containing a zipped Numbers workbook.
        path: Optional source path for document metadata.
        ignore_images: Skip embedded image data and asset catalogs.

    Yields:
        The workbook with tables, cached charts and optional images.

    Raises:
        ExtractionFailedError: If the workbook is malformed or unsupported.
        ExtractionFileEncryptedError: If the ZIP contains encrypted entries.
        ExtractionZipBombError: If the archive exceeds configured limits.

    Example:
        >>> book = next(read_numbers(io.BytesIO(data), path="sales.numbers"))
    """
    try:
        with open_zipfile(file_like, source="Numbers") as package:
            units = list(_sheets(package, ignore_images))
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
        raise ExtractionFailedError(
            "Failed to extract Numbers file", cause=exc
        ) from exc
    yield ExtractedDocument(
        format="numbers", source=source_metadata(path, media_type=_MIME), units=units
    )
