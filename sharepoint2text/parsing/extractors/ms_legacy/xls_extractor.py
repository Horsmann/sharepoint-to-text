"""
XLS Spreadsheet Extractor

Extracts text content and metadata from legacy Microsoft Excel .xls files
(Excel 97-2003 binary format, BIFF8).

Uses xlrd for cell/sheet parsing and olefile for OLE metadata extraction.
"""

import hashlib
import io
import logging
import re
import struct
import zipfile
from collections.abc import Iterator
from typing import Any, Generator, cast

import olefile  # type: ignore[import-untyped]
import xlrd  # type: ignore[import-untyped]

from sharepoint2text.parsing.exceptions import (
    ExtractionError,
    ExtractionFileEncryptedError,
    ExtractionLegacyMicrosoftParsingError,
)
from sharepoint2text.parsing.extractors._model import source_metadata
from sharepoint2text.parsing.extractors._spreadsheet import (
    _append_cell_comments,
    _cell_address,
)
from sharepoint2text.parsing.extractors.util.encryption import is_xls_encrypted
from sharepoint2text.parsing.extractors.util.image_utils import (
    BLIP_INSTANCE_JPEG_2,
    BLIP_INSTANCE_PNG_2,
    BLIP_TYPE_DIB,
    BLIP_TYPE_EMF,
    BLIP_TYPE_WMF,
    BLIP_TYPES,
    detect_image_type,
    get_image_dimensions,
    wrap_dib_as_bmp,
)
from sharepoint2text.parsing.models import (
    Annotation,
    CellValue,
    ContentUnit,
    DocumentMetadata,
    ExtractedDocument,
    ImageAsset,
    Table,
)

logger = logging.getLogger(__name__)

# =============================================================================
# Pre-compiled struct for record header parsing (performance optimization)
# =============================================================================

_RECORD_HEADER = struct.Struct("<HHI")  # ver_instance, type, length
_RECORD_HEADER_SIZE = _RECORD_HEADER.size
_RECORD_TYPE_OFFSET = 2  # The first word contains the version and instance.
_BLIP_SIGNATURE = re.compile(
    b"|".join(re.escape(struct.pack("<H", record_type)) for record_type in BLIP_TYPES)
)
_BLIP_HEADER_SIZE = 17  # One 16-byte UID and a tag byte.
_BLIP_DOUBLE_UID_SIZE = 33  # Two UIDs and a tag byte.
_VERSION_BITS = 4  # Low bits of the first word, below the 12-bit instance.

# =============================================================================
# Cell value handling
# =============================================================================

# Cell type constants for quick comparison
_CELL_EMPTY = xlrd.XL_CELL_EMPTY
_CELL_TEXT = xlrd.XL_CELL_TEXT
_CELL_NUMBER = xlrd.XL_CELL_NUMBER
_CELL_DATE = xlrd.XL_CELL_DATE
_CELL_BOOLEAN = xlrd.XL_CELL_BOOLEAN
_CELL_ERROR = xlrd.XL_CELL_ERROR


def _format_date_tuple(dt: tuple) -> str:
    """Format xlrd date tuple as ISO date/datetime string."""
    if dt[3:] == (0, 0, 0):
        return f"{dt[0]:04d}-{dt[1]:02d}-{dt[2]:02d}"
    return f"{dt[0]:04d}-{dt[1]:02d}-{dt[2]:02d} {dt[3]:02d}:{dt[4]:02d}:{dt[5]:02d}"


def _get_cell_value(
    cell: xlrd.sheet.Cell, workbook: xlrd.Book, as_string: bool = False
) -> Any:
    """
    Get cell value as native Python type or string representation.

    Args:
        cell: xlrd Cell object.
        workbook: xlrd Book object (for date conversion).
        as_string: If True, return string representation; else native type.

    Returns:
        Native Python value or string representation based on as_string flag.
    """
    ctype = cell.ctype
    value = cell.value

    if ctype == _CELL_EMPTY:
        return "" if as_string else None

    if ctype == _CELL_TEXT:
        return str(value) if as_string else value

    if ctype == _CELL_NUMBER:
        # Check if it's an integer
        int_val = int(value)
        if value == int_val:
            return str(int_val) if as_string else int_val
        return str(value) if as_string else value

    if ctype == _CELL_DATE:
        try:
            dt = xlrd.xldate_as_tuple(value, workbook.datemode)
            return _format_date_tuple(dt)
        except (xlrd.XLDateError, ValueError, OverflowError) as exc:
            logger.warning(
                "Keeping unconverted XLS date", extra={"error_type": type(exc).__name__}
            )
            return str(value) if as_string else value

    if ctype == _CELL_BOOLEAN:
        if as_string:
            return "True" if value else "False"
        return bool(value)

    if ctype == _CELL_ERROR:
        return "#ERROR" if as_string else None

    return str(value) if as_string else value


def _get_cell_values(cell: xlrd.sheet.Cell, workbook: xlrd.Book) -> tuple[Any, str]:
    """Compute both native and string values for a cell in one pass."""
    ctype = cell.ctype
    value = cell.value

    if ctype == _CELL_EMPTY:
        return None, ""

    if ctype == _CELL_TEXT:
        text = str(value)
        return value, text

    if ctype == _CELL_NUMBER:
        int_val = int(value)
        if value == int_val:
            return int_val, str(int_val)
        return value, str(value)

    if ctype == _CELL_DATE:
        try:
            dt = xlrd.xldate_as_tuple(value, workbook.datemode)
            text = _format_date_tuple(dt)
            return text, text
        except (xlrd.XLDateError, ValueError, OverflowError) as exc:
            logger.warning(
                "Keeping unconverted XLS date", extra={"error_type": type(exc).__name__}
            )
            text = str(value)
            return value, text

    if ctype == _CELL_BOOLEAN:
        text = "True" if value else "False"
        return bool(value), text

    if ctype == _CELL_ERROR:
        return None, "#ERROR"

    text = str(value)
    return value, text


# =============================================================================
# Sheet formatting
# =============================================================================


def _format_sheet_as_text(headers: list[str], rows: list[list[str]]) -> str:
    """Format sheet data as aligned text table."""
    if not headers and not rows:
        return ""

    all_rows = [headers] + rows if headers else rows
    if not all_rows:
        return ""

    # Calculate column widths in single pass
    num_cols = max(len(row) for row in all_rows)
    col_widths = [0] * num_cols

    for row in all_rows:
        for i, val in enumerate(row):
            width = len(val)
            if width > col_widths[i]:
                col_widths[i] = width

    # Build output with pre-allocated list
    lines = []
    for row in all_rows:
        parts = []
        for i, val in enumerate(row):
            width = col_widths[i] if i < num_cols else len(val)
            parts.append(val.rjust(width))
        lines.append("  ".join(parts))

    return "\n".join(lines)


# =============================================================================
# Content extraction
# =============================================================================


def _read_content(file_like: io.BytesIO) -> list[ContentUnit]:
    """Read all sheets from XLS file and extract content."""
    file_like.seek(0)
    workbook = xlrd.open_workbook(
        file_contents=file_like.read(),
        # xlrd's OLE parser may emit warnings via `print(...)` for slightly
        # malformed containers; keep extraction quiet by redirecting its logfile.
        logfile=io.StringIO(),
    )

    sheets = []
    for sheet_number, sheet in enumerate(workbook.sheets(), start=1):

        comments = [
            Annotation(
                kind="comment",
                text=note.text,
                author=note.author or None,
                target=_cell_address(row, column),
            )
            for (row, column), note in sorted(sheet.cell_note_map.items())
        ]
        if sheet.nrows == 0:
            sheets.append(
                ContentUnit(
                    number=sheet_number,
                    kind="sheet",
                    title=sheet.name,
                    annotations=comments,
                    properties={"xls.hidden": bool(sheet.visibility)},
                )
            )
            continue

        nrows = sheet.nrows
        ncols = sheet.ncols

        # Get headers from first row
        headers = [
            _get_cell_value(sheet.cell(0, col), workbook, as_string=True)
            for col in range(ncols)
        ]

        # Build data and text rows
        data_rows: list[list[CellValue]] = []
        text_rows: list[list[str]] = []

        for row_idx in range(1, nrows):
            row_values: list[CellValue] = []
            row_text: list[str] = []

            for col_idx in range(ncols):
                cell = sheet.cell(row_idx, col_idx)
                native, text = _get_cell_values(cell, workbook)
                row_values.append(cast(CellValue, native))
                row_text.append(text)

            data_rows.append(row_values)
            text_rows.append(row_text)

        sheets.append(
            ContentUnit(
                number=sheet_number,
                kind="sheet",
                title=sheet.name,
                annotations=comments,
                properties={"xls.hidden": bool(sheet.visibility)},
                text=_format_sheet_as_text(headers, text_rows).strip(),
                tables=[
                    Table(
                        rows=[cast(list[CellValue], headers), *data_rows],
                        name=sheet.name,
                    )
                ],
            )
        )

    return sheets


# =============================================================================
# Metadata extraction
# =============================================================================


def _read_metadata(file_like: io.BytesIO) -> DocumentMetadata:
    """Extract document metadata from OLE container."""
    file_like.seek(0)
    if not olefile.isOleFile(file_like):
        return DocumentMetadata()
    file_like.seek(0)
    with olefile.OleFileIO(file_like) as ole:
        meta = ole.get_metadata()

        def decode(val: bytes | None) -> str:
            return val.decode("utf-8") if val else ""

        company = decode(meta.company)
        last_saved_by = decode(meta.last_saved_by)
        return DocumentMetadata(
            title=decode(meta.title) or None,
            author=decode(meta.author) or None,
            subject=decode(meta.subject) or None,
            created=meta.create_time.isoformat() if meta.create_time else None,
            modified=meta.last_saved_time.isoformat() if meta.last_saved_time else None,
            properties={
                key: value
                for key, value in {
                    "xls.company": company,
                    "xls.last_saved_by": last_saved_by,
                }.items()
                if value
            },
        )


# =============================================================================
# Main entry point
# =============================================================================


def read_xls(
    file_like: io.BytesIO,
    path: str | None = None,
    *,
    ignore_images: bool = False,
    extract_annotations: bool = False,
) -> Generator[ExtractedDocument, Any, None]:
    """
    Extract content from a legacy Excel .xls file.

    Uses a generator pattern for API consistency. XLS files yield exactly one
    canonical document containing sheets, metadata, and images.

    Args:
        file_like: Binary workbook stream.
        path: Source name for metadata.
        ignore_images: If True, skip image extraction.
        extract_annotations: Include cell comments in sheet text.
    """
    try:
        file_like.seek(0)
        if is_xls_encrypted(file_like):
            raise ExtractionFileEncryptedError("XLS is encrypted or password-protected")

        file_like.seek(0)
        sheets = _read_content(file_like)
        if extract_annotations:
            _append_cell_comments(sheets)
        metadata = _read_metadata(file_like)
        images = [] if ignore_images else _extract_images_from_workbook(file_like)
        if sheets:
            sheets[0].images = images

        if logger.isEnabledFor(logging.DEBUG):
            logger.debug(
                "Extracted XLS",
                extra={
                    "sheet_count": len(sheets),
                    "row_count": sum(
                        len(unit.tables[0].rows) for unit in sheets if unit.tables
                    ),
                    "image_count": len(images),
                },
            )

        yield ExtractedDocument(
            format="xls",
            source=source_metadata(path),
            metadata=metadata,
            units=sheets,
        )
    except ExtractionError:
        raise
    except (
        xlrd.XLRDError,
        zipfile.BadZipFile,
        OSError,
        struct.error,
        ValueError,
    ) as exc:
        raise ExtractionLegacyMicrosoftParsingError(
            "Failed to extract XLS file", cause=exc
        ) from exc


# =============================================================================
# Image extraction
# =============================================================================


def _extract_images_from_workbook(file_like: io.BytesIO) -> list[ImageAsset]:
    """Extract images from the Workbook stream (BLIP format)."""
    file_like.seek(0)
    if not olefile.isOleFile(file_like):
        return []

    file_like.seek(0)

    try:
        with olefile.OleFileIO(file_like) as ole:
            if not ole.exists("Workbook"):
                return []
            data = ole.openstream("Workbook").read()
    except (OSError, IOError) as e:
        logger.warning(
            "Failed to read XLS Workbook stream", extra={"error_type": type(e).__name__}
        )
        return []

    return _workbook_images(data)


def _iter_blips(data: bytes) -> Iterator[tuple[int, bytes]]:
    """Find OfficeArt record types and validate complete headers before slicing."""
    offset = 0
    while match := _BLIP_SIGNATURE.search(data, offset + _RECORD_TYPE_OFFSET):
        start = match.start() - _RECORD_TYPE_OFFSET
        payload = start + _RECORD_HEADER_SIZE
        if payload > len(data):
            return
        version_instance, record_type, length = _RECORD_HEADER.unpack_from(data, start)
        if not length or length > len(data) - payload:
            # A false match may overlap the next valid header.
            offset = start + 1
            continue

        offset = payload + length
        instance = version_instance >> _VERSION_BITS
        header_size = (
            _BLIP_DOUBLE_UID_SIZE
            if instance in (BLIP_INSTANCE_PNG_2, BLIP_INSTANCE_JPEG_2)
            else _BLIP_HEADER_SIZE
        )
        if length > header_size:
            yield record_type, data[payload + header_size : offset]


def _image_payload(record_type: int, data: bytes) -> tuple[str, str, bytes] | None:
    """Identify bitmap signatures and handle metafiles or headerless DIBs."""
    detected = detect_image_type(data)
    if detected:
        return detected[0], detected[1], data
    if record_type == BLIP_TYPE_EMF:
        return "emf", "image/x-emf", data
    if record_type == BLIP_TYPE_WMF:
        return "wmf", "image/x-wmf", data
    if record_type == BLIP_TYPE_DIB and (bitmap := wrap_dib_as_bmp(data)):
        return "bmp", "image/bmp", bitmap
    return None


def _workbook_images(data: bytes) -> list[ImageAsset]:
    """Build unique image assets in workbook stream order."""
    images: list[ImageAsset] = []
    seen_hashes: set[bytes] = set()
    for record_type, payload in _iter_blips(data):
        image = _image_payload(record_type, payload)
        if image is None:
            continue
        extension, media_type, image_data = image
        digest = hashlib.sha256(image_data).digest()
        if digest in seen_hashes:
            continue
        seen_hashes.add(digest)
        width, height = get_image_dimensions(image_data, extension)
        images.append(
            ImageAsset(
                number=len(images) + 1,
                media_type=media_type,
                data=image_data,
                width=width,
                height=height,
                properties={"xls.size_bytes": len(image_data)},
            )
        )
    return images
