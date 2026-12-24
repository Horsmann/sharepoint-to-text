"""
XLSX/XLSB Spreadsheet Extractor

Extracts text content and metadata from Microsoft Excel spreadsheet files.

- .xlsx/.xlsm: Parsed with openpyxl.
- .xlsb: Parsed with pyxlsb.
"""

import datetime
import io
import logging
import posixpath
import shutil
import struct
import tempfile
import zipfile
from collections.abc import Iterable, Sequence
from pathlib import Path
from typing import Any, Generator, cast

from openpyxl import load_workbook  # type: ignore[import-untyped]
from pyxlsb import BIFF12Reader, biff12, open_workbook  # type: ignore[import-untyped]

from sharepoint2text.parsing import _defused_xml as ET
from sharepoint2text.parsing.exceptions import (
    ExtractionError,
    ExtractionFailedError,
    ExtractionFileEncryptedError,
)
from sharepoint2text.parsing.extractors._model import source_metadata
from sharepoint2text.parsing.extractors._spreadsheet import (
    _append_cell_comments,
    _cell_address,
)
from sharepoint2text.parsing.extractors.ms_modern.ooxml_namespaces import (
    _CP_KEYWORDS,
    _CP_LASTMODIFIEDBY,
    _CP_REVISION,
    _DC_CREATOR,
    _DC_DESCRIPTION,
    _DC_SUBJECT,
    _DC_TITLE,
    _DCTERMS_CREATED,
    _DCTERMS_MODIFIED,
    A_BLIP_XLSX,
    ANCHOR_TYPES,
    DC_NS_B,
    EMU_PER_PIXEL,
    R_EMBED_XLSX,
    XDR_BLIPFILL,
    XDR_CNVPR,
    XDR_EXT,
    XDR_NVPICPR,
    XDR_PIC,
)
from sharepoint2text.parsing.extractors.ms_modern.ooxml_shared import (
    OOXMLZipContext,
    get_element_text,
    get_image_content_type,
    get_image_pixel_dimensions,
)
from sharepoint2text.parsing.extractors.util.encryption import is_ooxml_encrypted
from sharepoint2text.parsing.extractors.util.zip_bomb import validate_zip_bytesio
from sharepoint2text.parsing.extractors.util.zip_utils import (
    parse_relationships,
    read_zip_xml_root,
)
from sharepoint2text.parsing.models import (
    Annotation,
    CellValue,
    ContentUnit,
    DocumentMetadata,
    ExtractedDocument,
    ImageAsset,
    JsonValue,
    Table,
)

logger = logging.getLogger(__name__)

# Datetime types for isinstance check
_DATETIME_TYPES = (datetime.datetime, datetime.date, datetime.time)


def _is_xlsb_path(path: str | None) -> bool:
    return bool(path and path.lower().endswith(".xlsb"))


# =============================================================================
# Cell value handling
# =============================================================================


def _get_cell_value(cell_value: Any) -> Any:
    """Convert cell value to appropriate Python type (datetime -> ISO string)."""
    if cell_value is None:
        return None
    if isinstance(cell_value, _DATETIME_TYPES):
        return cell_value.isoformat()
    return cell_value


def _format_value_for_display(value: Any) -> str:
    """Format a value as string for text table display."""
    if value is None:
        return ""
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    return str(value)


def _is_cell_non_empty(val: Any) -> bool:
    """Check if a cell value is non-empty."""
    return val is not None and (not isinstance(val, str) or val.strip() != "")


def _is_meaningful_value(val: Any) -> bool:
    """Check if value is meaningful (not None, empty, or 'Unnamed:' placeholder)."""
    if val is None:
        return False
    if isinstance(val, str):
        return bool(val.strip()) and not val.startswith("Unnamed: ")
    return True


def _is_table_name_row(row: list[Any]) -> bool:
    """Check if row has exactly one meaningful cell (table name pattern)."""
    non_empty = sum(1 for val in row if _is_meaningful_value(val))
    return non_empty == 1 and len(row) > 1


# =============================================================================
# Sheet data extraction
# =============================================================================


def _pad_rows(rows: list[list[Any]], width: int) -> None:
    """Normalize typed values and pad only the final data rectangle."""
    for index, values in enumerate(rows):
        del values[width:]
        if index:
            values = [_get_cell_value(value) for value in values]
        if len(values) < width:
            values.extend([None] * (width - len(values)))
        rows[index] = values
    if rows:
        rows[0] = [
            str(value) if _is_cell_non_empty(value) else f"Unnamed: {index}"
            for index, value in enumerate(rows[0])
        ]


def _read_sheet_data(source: Iterable[Sequence[Any]]) -> list[list[Any]]:
    """Retain variable-width rows until the last populated column is known."""
    rows: list[list[Any]] = []
    height = width = 0
    for index, row in enumerate(source):
        end = len(row)
        while end and row[end - 1] is None:
            end -= 1
        if not end:
            continue
        # A distant formatted cell can leave a long tail of empty rows.
        if index > len(rows):
            rows.extend([] for _ in range(index - len(rows)))
        rows.append(list(row[:end]))
        # Preserve internal whitespace without counting it towards the extent.
        while end and not _is_cell_non_empty(row[end - 1]):
            end -= 1
        if end:
            height = len(rows)
            width = max(width, end)

    del rows[height:]
    _pad_rows(rows, width)
    return rows


def _format_sheet_as_text(all_rows: list[list[Any]]) -> str:
    """Format sheet data as an aligned text table."""
    if not all_rows:
        return ""

    num_cols = max(len(row) for row in all_rows)
    col_widths = [0] * num_cols

    # Format all values and calculate column widths in one pass
    formatted_rows: list[list[str]] = []
    for row in all_rows:
        formatted_row = [
            _format_value_for_display(row[i] if i < len(row) else None)
            for i in range(num_cols)
        ]
        for i, val in enumerate(formatted_row):
            if len(val) > col_widths[i]:
                col_widths[i] = len(val)
        formatted_rows.append(formatted_row)

    return "\n".join(
        " ".join(val.rjust(col_widths[i]) for i, val in enumerate(row))
        for row in formatted_rows
    )


# =============================================================================
# Metadata extraction
# =============================================================================


def _excel_metadata(archive: zipfile.ZipFile, namespace: str) -> DocumentMetadata:
    """Read only authored core properties, avoiding library defaults for missing fields."""
    try:
        root = read_zip_xml_root(archive, "docProps/core.xml")
    except KeyError:
        return DocumentMetadata()
    except (ValueError, ET.ParseError) as error:
        logger.warning(
            "Ignoring invalid workbook metadata",
            extra={"error_type": type(error).__name__},
        )
        return DocumentMetadata()

    return _core_metadata(root, namespace)


def _core_metadata(root: ET.Element, namespace: str) -> DocumentMetadata:
    """Map authored Excel core properties to standard and format-specific fields."""
    properties: dict[str, JsonValue] = {}
    for key, tag in (
        ("description", _DC_DESCRIPTION),
        ("last_modified_by", _CP_LASTMODIFIEDBY),
        ("revision", _CP_REVISION),
    ):
        if value := get_element_text(root, tag):
            properties[f"{namespace}.{key}"] = value
    keywords = get_element_text(root, _CP_KEYWORDS) or ""
    created = get_element_text(root, _DCTERMS_CREATED)
    modified = get_element_text(root, _DCTERMS_MODIFIED)
    return DocumentMetadata(
        title=get_element_text(root, _DC_TITLE),
        subject=get_element_text(root, _DC_SUBJECT),
        author=get_element_text(root, _DC_CREATOR),
        created=created.removesuffix("Z") if created else None,
        modified=modified.removesuffix("Z") if modified else None,
        keywords=[
            item.strip()
            for item in keywords.replace(";", ",").split(",")
            if item.strip()
        ],
        language=get_element_text(root, f"{DC_NS_B}language"),
        properties=properties,
    )


# =============================================================================
# Image extraction
# =============================================================================


def _resolve_drawing_path(target: str) -> str:
    """Normalize drawing relationship targets to ZIP paths."""
    if target.startswith("/"):
        return target[1:]
    if target.startswith(".."):
        return "xl/" + target[3:]
    return "xl/worksheets/" + target


def _resolve_image_path(target: str) -> str:
    """Normalize image relationship targets to ZIP paths."""
    if target.startswith("/"):
        return target[1:]
    return "xl/media/" + target.rsplit("/", 1)[-1]


def _extract_images_from_zip(
    file_like: io.BytesIO, sheet_names: list[str]
) -> dict[int, list[ImageAsset]]:
    """Extract all images from XLSX by parsing the ZIP archive directly."""
    images_by_sheet: dict[int, list[ImageAsset]] = {}
    image_counter = 0

    ctx = OOXMLZipContext(file_like)
    try:
        # Build mapping of sheet index to drawing file
        sheet_to_drawing: dict[int, str] = {}
        for sheet_idx in range(len(sheet_names)):
            rels_path = f"xl/worksheets/_rels/sheet{sheet_idx + 1}.xml.rels"
            for rel in ctx.read_relationships_if_exists(rels_path):
                if "drawing" in rel["type"]:
                    sheet_to_drawing[sheet_idx] = _resolve_drawing_path(rel["target"])
                    break

        # Process each drawing file
        for sheet_idx, drawing_path in sheet_to_drawing.items():
            drawing_root = ctx.read_xml_root_if_exists(drawing_path)
            if drawing_root is None:
                continue

            # Parse drawing relationships to get image file paths
            drawing_rels_path = drawing_path.replace(
                "drawings/", "drawings/_rels/"
            ).replace(".xml", ".xml.rels")

            rid_to_image: dict[str, str] = {}
            for rel in ctx.read_relationships_if_exists(drawing_rels_path):
                if "image" in rel["type"]:
                    rid_to_image[rel["id"]] = _resolve_image_path(rel["target"])

            sheet_images: list[ImageAsset] = []

            for anchor_type in ANCHOR_TYPES:
                for anchor in drawing_root.iter(anchor_type):
                    pic = anchor.find(XDR_PIC)
                    if pic is None:
                        continue

                    try:
                        # Get dimensions from ext element
                        width, height = 0, 0
                        ext = anchor.find(XDR_EXT)
                        if ext is not None:
                            try:
                                width = int(ext.get("cx", "0")) // EMU_PER_PIXEL
                                height = int(ext.get("cy", "0")) // EMU_PER_PIXEL
                            except ValueError as exc:
                                logger.warning(
                                    "Ignoring invalid XLSX image dimensions",
                                    extra={"error_type": type(exc).__name__},
                                )

                        # Get caption and description
                        caption, description = "", ""
                        nvPicPr = pic.find(XDR_NVPICPR)
                        if nvPicPr is not None:
                            cNvPr = nvPicPr.find(XDR_CNVPR)
                            if cNvPr is not None:
                                caption = cNvPr.get("name", "")
                                description = cNvPr.get("descr", "")

                        # Get the blip reference
                        blipFill = pic.find(XDR_BLIPFILL)
                        if blipFill is None:
                            continue

                        blip = blipFill.find(A_BLIP_XLSX)
                        if blip is None:
                            continue

                        embed_rid = blip.get(R_EMBED_XLSX, "")
                        if not embed_rid or embed_rid not in rid_to_image:
                            continue

                        image_path = rid_to_image[embed_rid]
                        image_bytes = ctx.read_bytes_if_exists(image_path)
                        if image_bytes is None:
                            continue
                        filename = image_path.rsplit("/", 1)[-1]

                        if width <= 0 or height <= 0:
                            dims = get_image_pixel_dimensions(image_bytes)
                            width = dims[0] or 0 if dims else 0
                            height = dims[1] or 0 if dims else 0

                        image_counter += 1
                        sheet_images.append(
                            ImageAsset(
                                number=image_counter,
                                filename=filename,
                                media_type=get_image_content_type(filename),
                                data=image_bytes,
                                width=width or None,
                                height=height or None,
                                caption=caption or None,
                                description=description or None,
                                properties={
                                    "xlsx.sheet_index": sheet_idx + 1,
                                    "xlsx.size_bytes": len(image_bytes),
                                },
                            )
                        )

                    except (KeyError, ValueError, OSError) as e:
                        logger.warning(
                            "Failed to extract image from drawing",
                            extra={"error_type": type(e).__name__},
                        )

            if sheet_images:
                images_by_sheet[sheet_idx] = sheet_images

    except (zipfile.BadZipFile, KeyError, ValueError, OSError) as e:
        logger.warning(
            "Failed to extract images from XLSX", extra={"error_type": type(e).__name__}
        )
    finally:
        ctx.close()

    return images_by_sheet


# =============================================================================
# Content extraction
# =============================================================================


def _read_content(file_like: io.BytesIO) -> list[ContentUnit]:
    """Read all sheets from XLSX file and extract content."""
    file_like.seek(0)
    wb = load_workbook(file_like, read_only=True, data_only=True)
    try:
        sheet_names = list(wb.sheetnames)
        sheets = _read_content_from_workbook(wb, sheet_names)
    finally:
        wb.close()

    file_like.seek(0)
    images_by_sheet = _extract_images_from_zip(file_like, sheet_names)
    for sheet_idx, sheet_images in images_by_sheet.items():
        if sheet_idx < len(sheets):
            sheets[sheet_idx].images = sheet_images

    return sheets


def _sheet_comments(archive: zipfile.ZipFile, sheet_path: str) -> list[Annotation]:
    """Follow internal comments relationships, even when sheet numbers differ."""
    folder, filename = posixpath.split(sheet_path)
    rels = posixpath.join(folder, "_rels", filename + ".rels")
    if rels not in archive.NameToInfo:
        return []
    try:
        for rel in parse_relationships(read_zip_xml_root(archive, rels)):
            if (
                not rel["type"].endswith("/comments")
                or rel["target_mode"] == "External"
            ):
                continue
            target = posixpath.normpath(posixpath.join(folder, rel["target"])).lstrip(
                "/"
            )
            if target.endswith(".bin"):
                return _binary_comments(archive, target)
            return _xml_comments(read_zip_xml_root(archive, target))
    except (KeyError, ValueError, ET.ParseError, struct.error) as error:
        logger.warning(
            "Ignoring invalid worksheet comments",
            extra={"error_type": type(error).__name__},
        )
    return []


def _xml_comments(root: ET.Element) -> list[Annotation]:
    """Collect all text runs and resolve author IDs for traditional Excel comments."""
    authors = [author.text for author in root.findall("{*}authors/{*}author")]
    comments = []
    for comment in root.findall("{*}commentList/{*}comment"):
        author_id = int(comment.get("authorId", "-1"))
        author = authors[author_id] if 0 <= author_id < len(authors) else None
        text = "".join(run.text or "" for run in comment.findall("{*}text//{*}t"))
        comments.append(Annotation("comment", text, author or None, comment.get("ref")))
    return comments


def _binary_string(data: bytes, offset: int = 0) -> str:
    """Read an XLSB length-prefixed UTF-16 string without rich-text formatting runs."""
    (length,) = struct.unpack_from("<I", data, offset)
    start = offset + struct.calcsize("<I")
    return data[start : start + length * 2].decode("utf-16le")


def _binary_comments(archive: zipfile.ZipFile, target: str) -> list[Annotation]:
    """Read author, cell range and rich string records from an XLSB comments part."""
    authors: list[str] = []
    comments: list[Annotation] = []
    current: Annotation | None = None
    with archive.open(target) as stream:
        reader = BIFF12Reader(stream)
        while (tag := reader.read_id()) is not None:
            size = reader.read_len()
            if size is None:
                break
            data = stream.read(size)
            if tag == biff12.AUTHOR:
                authors.append(_binary_string(data))
            elif tag == biff12.COMMENT:
                author_id, row, _, column, _ = struct.unpack_from("<IIIII", data)
                author = authors[author_id] if author_id < len(authors) else None
                current = Annotation(
                    "comment", author=author or None, target=_cell_address(row, column)
                )
            elif tag == biff12.TEXT and current is not None:
                current.text = _binary_string(data, offset=1)  # Skip rich string flags.
            elif tag == biff12.COMMENT_END and current is not None:
                comments.append(current)
                current = None
    return comments


def _read_content_from_workbook(wb: Any, sheet_names: list[str]) -> list[ContentUnit]:
    """Read all sheets from an openpyxl workbook and extract content."""
    sheets: list[ContentUnit] = []

    for sheet_number, sheet_name in enumerate(sheet_names, start=1):
        ws = wb[sheet_name]
        # A single formatted cell can otherwise pad every row to column XFD.
        ws.reset_dimensions()
        all_rows = _read_sheet_data(ws.iter_rows(values_only=True))
        text = _format_sheet_as_text(all_rows)

        # Skip first row if it's just a table name
        data_rows = (
            all_rows[1:] if all_rows and _is_table_name_row(all_rows[0]) else all_rows
        )

        sheets.append(
            ContentUnit(
                number=sheet_number,
                kind="sheet",
                title=str(sheet_name),
                properties={"xlsx.hidden": ws.sheet_state != "visible"},
                annotations=_sheet_comments(wb._archive, ws._worksheet_path),
                text=str(sheet_name) + "\n" + text.strip(),
                tables=[
                    Table(
                        rows=cast(list[list[CellValue]], data_rows),
                        name=str(sheet_name),
                    )
                ],
            )
        )
    return sheets


# =============================================================================
# Main entry point
# =============================================================================


def _read_xlsb_sheet(workbook: Any, sheet_index: int, sheet_name: str) -> ContentUnit:
    """Extract cell values and display text from one XLSB worksheet."""
    rows: list[list[Any]] = []
    with workbook.get_sheet(sheet_index) as worksheet:
        for row in worksheet.rows(sparse=False):
            values = [_get_cell_value(getattr(cell, "v", None)) for cell in row]
            if any(_is_cell_non_empty(value) for value in values):
                rows.append(values)

    table_rows = cast(list[list[CellValue]], rows)
    return ContentUnit(
        number=sheet_index,
        kind="sheet",
        title=sheet_name,
        text=sheet_name + "\n" + _format_sheet_as_text(rows).strip(),
        tables=[Table(rows=table_rows, name=sheet_name)],
    )


# BrtBundleSh begins with a little-endian 32-bit sheet visibility value.
_XLSB_VISIBILITY_BYTES = 4


def _xlsb_visibility(archive: zipfile.ZipFile) -> list[bool]:
    """Read the leading visibility field that pyxlsb skips in each BrtBundleSh."""
    states: list[bool] = []
    with archive.open("xl/workbook.bin") as stream:
        reader = BIFF12Reader(stream)
        while True:
            record_id = reader.read_id()
            if record_id is None or record_id == biff12.SHEETS_END:
                break
            length = reader.read_len()
            if length is None:
                break
            if record_id == biff12.SHEET:
                state = stream.read(min(length, _XLSB_VISIBILITY_BYTES))
                if len(state) != _XLSB_VISIBILITY_BYTES:
                    break
                states.append(bool(int.from_bytes(state, "little")))
                length -= len(state)
            stream.seek(length, io.SEEK_CUR)
    return states


def _read_xlsb(file_like: io.BytesIO, path: str | None = None) -> ExtractedDocument:
    """Extract row-accurate worksheet content from an XLSB workbook."""
    with tempfile.TemporaryDirectory() as temp_directory:
        workbook_path = Path(temp_directory) / "workbook.xlsb"
        file_like.seek(0)
        with workbook_path.open("wb") as workbook_file:
            shutil.copyfileobj(file_like, workbook_file)

        with open_workbook(str(workbook_path)) as workbook:
            sheet_names = [str(name) for name in workbook.sheets]
            sheet_paths = [
                posixpath.join("xl", path).lstrip("/") for _, path in workbook._sheets
            ]
            sheets = [
                _read_xlsb_sheet(workbook, sheet_index, sheet_name)
                for sheet_index, sheet_name in enumerate(sheet_names, start=1)
            ]

    with zipfile.ZipFile(file_like) as archive:
        metadata = _excel_metadata(archive, "xlsb")
        for sheet, sheet_path in zip(sheets, sheet_paths):
            sheet.annotations = _sheet_comments(archive, sheet_path)
        for unit, hidden in zip(sheets, _xlsb_visibility(archive)):
            unit.properties["xlsb.hidden"] = hidden
    return ExtractedDocument(
        format="xlsb",
        metadata=metadata,
        source=source_metadata(path),
        units=sheets,
    )


def read_xlsx(
    file_like: io.BytesIO,
    path: str | None = None,
    *,
    ignore_images: bool = False,
    extract_annotations: bool = False,
) -> Generator[ExtractedDocument, Any, None]:
    """
    Extract all relevant content from an Excel XLSX or XLSB file.

    Uses a generator pattern for API consistency. Excel files yield exactly one
    canonical document containing sheets, metadata, and images.

    Args:
        file_like: BytesIO object containing the XLSX or XLSB file data.
        path: Optional path to the source file for metadata.
        ignore_images: If True, skip image extraction.
        extract_annotations: Include cell comments in sheet text.
    """
    try:
        file_like.seek(0)
        if is_ooxml_encrypted(file_like):
            raise ExtractionFileEncryptedError(
                "XLSX is encrypted or password-protected"
            )

        if _is_xlsb_path(path):
            file_like.seek(0)
            validate_zip_bytesio(file_like, source="read_xlsb")
            file_like.seek(0)
            content = _read_xlsb(file_like, path=path)
            if logger.isEnabledFor(logging.DEBUG):
                logger.debug(
                    "Extracted XLSB",
                    extra={
                        "sheet_count": len(content.units),
                        "row_count": sum(
                            (
                                len(unit.tables[0].rows)
                                for unit in content.units
                                if unit.tables
                            )
                        ),
                    },
                )
            if extract_annotations:
                _append_cell_comments(content.units)
            yield content
            return

        file_like.seek(0)
        validate_zip_bytesio(file_like, source="read_xlsx")

        file_like.seek(0)
        with zipfile.ZipFile(file_like) as archive:
            metadata = _excel_metadata(archive, "xlsx")
        file_like.seek(0)
        wb = load_workbook(file_like, read_only=True, data_only=True)
        try:
            sheet_names = list(wb.sheetnames)
            sheets = _read_content_from_workbook(wb, sheet_names)
        finally:
            wb.close()

        if extract_annotations:
            _append_cell_comments(sheets)

        if not ignore_images:
            file_like.seek(0)
            images_by_sheet = _extract_images_from_zip(file_like, sheet_names)
            for sheet_idx, sheet_images in images_by_sheet.items():
                if sheet_idx < len(sheets):
                    sheets[sheet_idx].images = sheet_images

        if logger.isEnabledFor(logging.DEBUG):
            logger.debug(
                "Extracted XLSX",
                extra={
                    "sheet_count": len(sheets),
                    "row_count": sum(
                        len(unit.tables[0].rows) for unit in sheets if unit.tables
                    ),
                    "image_count": sum(len(sheet.images) for sheet in sheets),
                },
            )

        source_format = Path(path).suffix.lower().lstrip(".") if path else "xlsx"
        yield ExtractedDocument(
            format=source_format or "xlsx",
            source=source_metadata(path),
            metadata=metadata,
            units=sheets,
        )
    except ExtractionError:
        raise
    except (zipfile.BadZipFile, KeyError, ValueError, OSError) as exc:
        raise ExtractionFailedError("Failed to extract XLSX file", cause=exc) from exc
