"""Extract slide text, speaker notes and images from zipped Keynote files.

Read modern IWA indexes or legacy APXL. Preserve the stored object order,
including grouped shapes. Tables and charts are not rendered.
"""

import io
import mimetypes
import zlib
from collections.abc import Callable, Generator, Iterable, Iterator
from pathlib import PurePosixPath
from zipfile import BadZipFile, ZipFile

from sharepoint2text.parsing import _defused_xml as ET
from sharepoint2text.parsing.exceptions import (
    ExtractionFailedError,
    ExtractionFileEncryptedError,
)
from sharepoint2text.parsing.extractors._model import source_metadata
from sharepoint2text.parsing.extractors.util.zip_bomb import open_zipfile
from sharepoint2text.parsing.models import (
    Annotation,
    ContentUnit,
    ExtractedDocument,
    ImageAsset,
)

from ._keynote_apxl import _apxl_slides
from ._keynote_iwa import _iwa_slides
from ._slide import _Slide

_KEYNOTE_MIME = "application/vnd.apple.keynote"
_APXL_INDEXES = ("index.apxl", "index.apxl.gz")
_DOCUMENT_INDEX = "Index/Document.iwa"
_IMAGE_INDEXES = ("Index/Metadata.iwa", "Index/MasterSlide", "Index/TemplateSlide")
_ZIP_ENCRYPTED = 1


def _read_slides(
    names: Iterable[str],
    read: Callable[[str], bytes],
    *,
    with_images: bool,
    include_hidden: bool = False,
) -> Iterator[_Slide]:
    """Select the index format and skip media catalogs for text-only reads."""
    members = tuple(names)
    for name in _APXL_INDEXES:
        if name in members:
            yield from _apxl_slides(read(name), include_hidden, with_images)
            return
    if _DOCUMENT_INDEX not in members:
        raise ValueError("Missing Keynote document index")
    indexes = (
        read(name)
        for name in members
        if name.endswith(".iwa")
        and (
            name == _DOCUMENT_INDEX
            or name.startswith("Index/Slide")
            or (with_images and name.startswith(_IMAGE_INDEXES))
        )
    )
    yield from _iwa_slides(indexes, include_hidden, with_images)


def _image(
    package: ZipFile, cache: dict[str, bytes], path: str, number: int, layout: bool
) -> ImageAsset:
    """Share immutable media bytes across repeated placements and layouts."""
    member = PurePosixPath(path)
    if member.is_absolute() or ".." in member.parts:
        raise ValueError(f"Invalid embedded image path {path!r}")
    if path not in cache:
        cache[path] = package.read(path)
    return ImageAsset(
        number=number,
        filename=member.name,
        data=cache[path],
        media_type=mimetypes.guess_type(path)[0] or "application/octet-stream",
        properties={"key.path": path, "key.layout": layout},
    )


def _units(
    package: ZipFile, ignore_images: bool, extract_annotations: bool
) -> list[ContentUnit]:
    """Build ordered slide units with presentation-wide image numbers."""
    if any(entry.flag_bits & _ZIP_ENCRYPTED for entry in package.infolist()):
        raise ExtractionFileEncryptedError("Keynote file is encrypted")
    slides = _read_slides(
        package.namelist(), package.read, with_images=not ignore_images
    )
    cache: dict[str, bytes] = {}
    image_number = 0
    units = []
    for number, slide in enumerate(slides, 1):
        unit = ContentUnit(
            number=number, kind="slide", text=slide.text, title=slide.title
        )
        if slide.notes.strip():
            unit.annotations.append(Annotation(kind="note", text=slide.notes))
            if extract_annotations:
                note = f"[Note: {slide.notes}]"
                unit.text = "\n".join(filter(None, (unit.text, note)))
        for layout, paths in ((False, slide.images), (True, slide.layout_images)):
            for path in paths:
                image_number += 1
                unit.images.append(_image(package, cache, path, image_number, layout))
        units.append(unit)
    return units


def read_keynote(
    file_like: io.BytesIO,
    path: str | None = None,
    *,
    ignore_images: bool = False,
    extract_annotations: bool = False,
) -> Generator[ExtractedDocument, None, None]:
    """Extract a Keynote presentation as one document with a unit per slide.

    Args:
        file_like: Binary stream containing the zipped .key file.
        path: Optional source path for document metadata.
        ignore_images: Skip image catalogs, layouts and embedded media.
        extract_annotations: Append presenter notes to slide text.

    Yields:
        The presentation with speaker notes stored as slide annotations.

    Raises:
        ExtractionFailedError: If the package or its indexes are malformed.
        ExtractionFileEncryptedError: If the ZIP contains encrypted entries.
        ExtractionZipBombError: If the package exceeds the configured limits.

    Example:
        >>> deck = next(read_keynote(io.BytesIO(data), path="slides.key"))
    """
    try:
        with open_zipfile(file_like, source="Keynote") as package:
            units = _units(package, ignore_images, extract_annotations)
    except (
        BadZipFile,
        EOFError,
        ET.ParseError,
        IndexError,
        KeyError,
        OSError,
        RuntimeError,
        ValueError,
        zlib.error,
    ) as exc:
        raise ExtractionFailedError(
            "Failed to extract Keynote file", cause=exc
        ) from exc
    yield ExtractedDocument(
        format="key",
        source=source_metadata(path, media_type=_KEYNOTE_MIME),
        units=units,
    )
