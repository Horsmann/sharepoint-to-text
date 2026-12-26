"""Read the object index and shared drawables in zipped iWork documents."""

import mimetypes
import struct
from pathlib import PurePosixPath
from zipfile import ZipFile

from sharepoint2text.parsing.exceptions import ExtractionFileEncryptedError
from sharepoint2text.parsing.models import ImageAsset, JsonValue

from ._iwa import _Fields, _records
from ._numbers_table import _finite, _Objects

_ZIP_ENCRYPTED = 1
# Shared iWork object types and protobuf fields.
_IMAGE, _CHART = 3005, 5021
_TABLE, _MODEL, _TILE, _STRING_LIST, _METADATA = 6000, 6001, 6002, 6005, 11006
_DRAWABLE_TYPES = {_CHART, _TABLE, _MODEL, _TILE, _STRING_LIST}
_MODEL_REF = 2
_ASSETS, _ASSET_ID, _FILENAME = 4, 1, 4
_ORIGINAL, _PREVIEW = 11, 12
_CHART_INFO, _CACHE = 10000, 7
_NAMES, _CATEGORIES, _SERIES, _POINTS, _VALUE = 1, 2, 3, 1, 1


def _index(
    package: ZipFile, required: set[int], format_name: str, *, ignore_images: bool
) -> tuple[_Objects, dict[int, str]]:
    """Collect document objects and optional asset names across IWA members."""
    if any(entry.flag_bits & _ZIP_ENCRYPTED for entry in package.infolist()):
        raise ExtractionFileEncryptedError(f"{format_name} file is encrypted")
    objects: _Objects = {}
    assets = {}
    for name in package.namelist():
        if not name.startswith("Index/") or not name.endswith(".iwa"):
            continue
        if ignore_images and name == "Index/Metadata.iwa":
            continue
        for identifier, kind, data in _records(package.read(name)):
            if kind in required or (kind == _IMAGE and not ignore_images):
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
        raise ValueError("Invalid iWork image name")
    return ImageAsset(
        number=number,
        filename=filename,
        data=package.read("Data/" + filename),
        media_type=mimetypes.guess_type(filename)[0] or "application/octet-stream",
    )
