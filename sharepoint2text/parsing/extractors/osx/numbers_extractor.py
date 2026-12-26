"""Extract Apple Numbers spreadsheets from modern zipped iWork archives."""

import io
import mimetypes
import struct
import zlib
from collections.abc import Iterator
from pathlib import PurePosixPath
from zipfile import BadZipFile, ZipFile

from sharepoint2text.parsing.exceptions import (
    ExtractionFailedError,
    ExtractionFileEncryptedError,
)
from sharepoint2text.parsing.extractors._model import source_metadata
from sharepoint2text.parsing.extractors.util.zip_bomb import open_zipfile
from sharepoint2text.parsing.models import (
    ContentUnit,
    ExtractedDocument,
    ImageAsset,
    JsonValue,
    Table,
)

from ._iwa import _Fields, _records
from ._numbers_table import _finite, _Objects, _table

_MIME = "application/vnd.apple.numbers"
_ZIP_ENCRYPTED = 1
# Numbers IWA object types and root object identifier.
_ROOT = 1
_DOCUMENT, _SHEET, _IMAGE, _CHART = 1, 2, 3005, 5021
_TABLE, _MODEL, _TILE, _STRING_LIST, _METADATA = 6000, 6001, 6002, 6005, 11006
_REQUIRED_TYPES = {_DOCUMENT, _SHEET, _CHART, _TABLE, _MODEL, _TILE, _STRING_LIST}
_SHEET_REFS, _TITLE, _DRAWABLES, _MODEL_REF = 1, 1, 2, 2
_ASSETS, _ASSET_ID, _FILENAME = 4, 1, 4
_ORIGINAL, _PREVIEW = 11, 12
_CHART_INFO, _CACHE = 10000, 7
_NAMES, _CATEGORIES, _SERIES, _POINTS, _VALUE = 1, 2, 3, 1, 1


def _index(package: ZipFile, ignore_images: bool) -> tuple[_Objects, dict[int, str]]:
    """Collect workbook objects and optional asset names across IWA members."""
    if any(entry.flag_bits & _ZIP_ENCRYPTED for entry in package.infolist()):
        raise ExtractionFileEncryptedError("Numbers file is encrypted")
    objects: _Objects = {}
    assets = {}
    for name in package.namelist():
        if not name.startswith("Index/") or not name.endswith(".iwa"):
            continue
        if ignore_images and name == "Index/Metadata.iwa":
            continue
        for identifier, kind, data in _records(package.read(name)):
            if kind in _REQUIRED_TYPES or (kind == _IMAGE and not ignore_images):
                objects[identifier] = kind, _Fields(data)
            elif kind == _METADATA and not ignore_images:
                for entry in _Fields(data).blocks.get(_ASSETS, ()):
                    asset = _Fields(entry)
                    if _FILENAME in asset.blocks:
                        assets[asset.numbers[_ASSET_ID]] = asset._first(
                            _FILENAME
                        ).decode()
    return objects, assets


def _chart(chart: _Fields) -> JsonValue:
    """Preserve cached category labels, series names and missing data points."""
    cache = _Fields(_Fields(chart._first(_CHART_INFO))._first(_CACHE))
    names = cache.blocks.get(_NAMES, [])
    series: list[JsonValue] = []
    for index, encoded in enumerate(cache.blocks.get(_SERIES, ())):
        values: list[JsonValue] = []
        for point in _Fields(encoded).blocks.get(_POINTS, ()):
            raw = _Fields(point).fixed64.get(_VALUE)
            values.append(_finite(struct.unpack("<d", raw)[0]) if raw else None)
        name = names[index].decode() if index < len(names) else ""
        series.append({"name": name, "values": values})
    return {
        "categories": [label.decode() for label in cache.blocks.get(_CATEGORIES, ())],
        "series": series,
    }


def _image(
    package: ZipFile, assets: dict[int, str], image: _Fields, number: int
) -> ImageAsset:
    """Use the original embedded image or its preview when no original is linked."""
    reference = (image._references(_ORIGINAL) or image._references(_PREVIEW))[0]
    filename = assets[reference]
    if not filename or PurePosixPath(filename).name != filename or filename == "..":
        raise ValueError("Invalid Numbers image name")
    return ImageAsset(
        number=number,
        filename=filename,
        data=package.read("Data/" + filename),
        media_type=mimetypes.guess_type(filename)[0] or "application/octet-stream",
    )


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
    objects, assets = _index(package, ignore_images)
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
