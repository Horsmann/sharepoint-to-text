"""
PDF Content Extractor
=====================

Extracts text, tables, metadata, and embedded images from Portable Document
Format (PDF) files using the pypdf library.

File Format Background
----------------------
PDF (Portable Document Format) is a file format developed by Adobe for
document exchange. Key characteristics:
    - Fixed-layout format preserving visual appearance
    - Can contain text, images, vector graphics, annotations
    - Text may be stored as character codes with font mappings
    - Images stored as XObject resources with various compressions
    - Page-based structure with independent page content streams

PDF Internal Structure
----------------------
Relevant components for text extraction:
    - Page objects: Define content streams and resources
    - Content streams: Drawing operators including text operators
    - Font resources: Character encoding mappings
    - XObject resources: Images and reusable graphics
    - Catalog/Info: Document metadata

Image Compression Types
-----------------------
PDF supports multiple image compression filters:
    - /DCTDecode: JPEG compression (lossy)
    - /JPXDecode: JPEG 2000 compression
    - /FlateDecode: PNG-style deflate compression
    - /CCITTFaxDecode: TIFF Group 3/4 fax compression
    - /JBIG2Decode: JBIG2 compression for bi-level images
    - /LZWDecode: LZW compression (legacy)

Dependencies
------------
pypdf (https://pypdf.readthedocs.io/):
    - Pure Python PDF library (no external dependencies)
    - Successor to PyPDF2
    - Provides text extraction via content stream parsing
    - Handles encrypted PDFs (with password)
    - Image extraction from XObject resources

Extracted Content
-----------------
Per-page content includes:
    - text: Extracted text content (may have layout artifacts)
    - tables: Ruled and whitespace-aligned tables in page reading order
    - images: List of PdfImage objects with:
        - Binary data in original format
        - Dimensions (width, height)
        - Color space information
        - Compression filter type

Metadata extraction includes:
    - total_pages: Number of pages in document
    - File metadata from path (if provided)

Text Extraction Caveats
-----------------------
PDF text extraction is inherently imperfect:
    - Text order depends on content stream order, not visual layout
    - Columns may interleave incorrectly
    - Hyphenation at line breaks may not be detected
    - Ligatures may extract as single characters
    - Some fonts use custom encodings (CID fonts, symbolic)
    - Rotated text may extract in unexpected order

Known Limitations
-----------------
- Scanned PDFs (image-only) return empty text (no OCR)
- Form field values (AcroForms/XFA) are not extracted
- Annotations and comments are not extracted
- Digital signatures are not reported
- Embedded files/attachments are not extracted
- Very complex layouts may have garbled text order
- Password-protected PDFs require the password

Usage
-----
    >>> import io
    >>> from sharepoint2text.parsing.extractors.pdf.pdf_extractor import read_pdf
    >>>
    >>> with open("document.pdf", "rb") as f:
    ...     for doc in read_pdf(io.BytesIO(f.read()), path="document.pdf"):
    ...         print(f"Pages: {doc.properties['pdf.total_pages']}")
    ...         for page_num, page in enumerate(doc.units, start=1):
    ...             print(f"Page {page_num}: {len(page.text)} chars, {len(page.images)} images")

See Also
--------
- pypdf documentation: https://pypdf.readthedocs.io/
- PDF Reference: https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/PDF32000_2008.pdf

Maintenance Notes
-----------------
- pypdf handles most PDF quirks internally
- Image extraction accesses raw XObject data
- Failed image extractions are logged and skipped (not raised)
- Color space reported as string for debugging
- Format detection based on compression filter type
"""

import io
import logging
import re
from collections import defaultdict
from collections.abc import Iterator, Sequence
from copy import copy
from dataclasses import dataclass, field
from typing import Any, Generator, Optional

from pypdf import PageObject, PdfReader
from pypdf.errors import DependencyError, LimitReachedError, PyPdfError
from pypdf.generic import (
    ContentStream,
    Destination,
    DictionaryObject,
    IndirectObject,
    NameObject,
    create_string_object,
)

from sharepoint2text.parsing.exceptions import (
    ExtractionError,
    ExtractionFailedError,
    ExtractionFileEncryptedError,
    ExtractionFileTooLargeError,
)
from sharepoint2text.parsing.extractors._model import source_metadata
from sharepoint2text.parsing.extractors.pdf.tables.pdf_layout import FontCache
from sharepoint2text.parsing.extractors.pdf.tables.table_extractor import (
    extract_page_tables,
)
from sharepoint2text.parsing.models import (
    ContentUnit,
    DocumentMetadata,
    ExtractedDocument,
    ImageAsset,
    JsonValue,
    TableOfContents,
    TocEntry,
)

logger = logging.getLogger(__name__)

# PERFORMANCE OPTIMIZATION: Pre-compiled regex patterns for better performance
_DATE_HEADER_PATTERN = re.compile(r"\d{2}/\d{2}/\d{4}")
_MONTH_PATTERN = re.compile(
    r"\b(January|February|March|April|May|June|July|August|"
    r"September|October|November|December)\b",
    re.IGNORECASE,
)
_NUMERIC_RE = re.compile(r"\d")
_TRAILING_NUMBER_RE = re.compile(r"([\d.,]+)$")
_TRAILING_NUMBER_BLOCK_RE = re.compile(r"[\d.,]+$")
_LINE_NUMBER_PREFIX_RE = re.compile(r"^\d+\.")
_SECTION_BREAK_RE = re.compile(r"[.;:]")
_NON_UNIT_CHARS_RE = re.compile(r"[^A-Za-z\\s&]")
_DASH_RANGE_RE = re.compile(r"[\u2010-\u2013\u2212]")
_WHITESPACE_RE = re.compile(r"\s+")

# =============================================================================
# PDF Filter to Image Format Mapping
# =============================================================================
# Maps PDF compression filter names to image format identifiers
FILTER_TO_FORMAT: dict[str, str] = {
    "/DCTDecode": "jpeg",  # JPEG compression
    "/JPXDecode": "jp2",  # JPEG 2000 compression
    "/FlateDecode": "png",  # PNG-style deflate compression
    "/CCITTFaxDecode": "tiff",  # TIFF Group 3/4 fax compression
    "/JBIG2Decode": "jbig2",  # JBIG2 bi-level compression
    "/LZWDecode": "png",  # LZW compression (legacy)
}

# Maps PDF compression filter names to MIME content types
FILTER_TO_CONTENT_TYPE: dict[str, str] = {
    "/DCTDecode": "image/jpeg",
    "/JPXDecode": "image/jp2",
    "/FlateDecode": "image/png",
    "/CCITTFaxDecode": "image/tiff",
    "/JBIG2Decode": "image/jbig2",
    "/LZWDecode": "image/png",
}

_AES_FALLBACK_IMAGE_SKIP_THRESHOLD_BYTES = 10 * 1024 * 1024


# =============================================================================
# Tagged PDF footnotes
# =============================================================================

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


# =============================================================================
# Bookmarks and tables of contents
# =============================================================================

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


# =============================================================================
# PDF document extraction
# =============================================================================


def _open_pdf_reader(file_like: io.BytesIO) -> PdfReader:
    file_like.seek(0)
    return PdfReader(file_like)


def _extract_pdf_metadata(reader: PdfReader) -> DocumentMetadata:
    """Extract document metadata from PDF info dictionary.

    Args:
        reader: An open PdfReader with access to document metadata.

    Returns:
        DocumentMetadata populated with available PDF properties.

    Example:
        >>> reader = PdfReader("document.pdf")
        >>> metadata = _extract_pdf_metadata(reader)
        >>> print(metadata.title)
        'Sample Document'
    """
    properties: dict[str, JsonValue] = {"pdf.total_pages": len(reader.pages)}
    metadata = DocumentMetadata(properties=properties)

    info = reader.metadata
    if info is None:
        return metadata

    # Standard metadata fields
    if info.title:
        metadata.title = str(info.title)

    if info.author:
        metadata.author = str(info.author)

    if info.subject:
        metadata.subject = str(info.subject)

    # Keywords - may be comma or semicolon separated
    if info.get("/Keywords"):
        raw_keywords = str(info.get("/Keywords"))
        metadata.keywords = [
            kw.strip() for kw in raw_keywords.replace(";", ",").split(",") if kw.strip()
        ]

    # Creation and modification dates
    if info.creation_date:
        try:
            metadata.created = info.creation_date.isoformat()
        except (AttributeError, ValueError) as exc:
            logger.warning(
                "Ignoring invalid PDF creation date",
                extra={"error_type": type(exc).__name__},
            )

    if info.modification_date:
        try:
            metadata.modified = info.modification_date.isoformat()
        except (AttributeError, ValueError) as exc:
            logger.warning(
                "Ignoring invalid PDF modification date",
                extra={"error_type": type(exc).__name__},
            )

    # Format-specific properties
    if info.creator:
        properties["pdf.creator"] = str(info.creator)

    if info.producer:
        properties["pdf.producer"] = str(info.producer)

    return metadata


def _should_skip_images(reader: PdfReader, file_like: io.BytesIO) -> bool:
    if not reader.is_encrypted:
        return False
    try:
        import pypdf._crypt_providers as providers
    except (ImportError, AttributeError):
        return False
    if providers.crypt_provider[0] != "local_crypt_fallback":
        return False
    try:
        if hasattr(file_like, "getbuffer"):
            data_size = file_like.getbuffer().nbytes
        else:
            pos = file_like.tell()
            file_like.seek(0, io.SEEK_END)
            data_size = file_like.tell()
            file_like.seek(pos)
    except (AttributeError, BufferError, OSError, ValueError) as exc:
        logger.warning(
            "Could not determine encrypted PDF size",
            extra={"error_type": type(exc).__name__},
        )
        return False
    return data_size >= _AES_FALLBACK_IMAGE_SKIP_THRESHOLD_BYTES


def read_pdf(
    file_like: io.BytesIO, path: Optional[str] = None, *, ignore_images: bool = False
) -> Generator[ExtractedDocument, Any, None]:
    """
    Extract all relevant content from a PDF file.

    Primary entry point for PDF extraction. Uses pypdf to parse the document
    structure, detect tables and text on each page, and extract
    embedded images from XObject resources.

    This function uses a generator pattern for API consistency with other
    extractors, even though PDF files contain exactly one document.

    Args:
        file_like: BytesIO object containing the complete PDF file data.
            The stream position is reset to the beginning before reading.
        path: Optional filesystem path to the source file. If provided,
            populates file metadata (filename, extension, folder) in the
            returned document source metadata.
        ignore_images: If True, skip image extraction.

    Yields:
        ExtractedDocument: Single canonical PDF document containing:
            - units: Pages with text, tables and images in document order
            - metadata: Canonical document and source metadata

    Note:
        Scanned PDFs containing only images will yield pages with empty
        text strings. OCR is not performed. For scanned documents, the
        images are still extracted and could be processed separately.

    Example:
        >>> import io
        >>> with open("report.pdf", "rb") as f:
        ...     data = io.BytesIO(f.read())
        ...     for doc in read_pdf(data, path="report.pdf"):
        ...         print(f"Total pages: {doc.properties['pdf.total_pages']}")
        ...         for page_num, page in enumerate(doc.units, start=1):
        ...             print(f"Page {page_num}:")
        ...             print(f"  Text: {page.text[:100]}...")
        ...             print(f"  Images: {len(page.images)}")
    """
    try:
        reader = _open_pdf_reader(file_like)
        if reader.is_encrypted:
            try:
                decrypt_result = int(reader.decrypt(""))
            except (ValueError, TypeError, NotImplementedError):
                decrypt_result = 0
            # decrypt returns int (PasswordType enum) but we need to compare to int
            if decrypt_result == 0:
                raise ExtractionFileEncryptedError(
                    "PDF is encrypted or password-protected"
                )

        skip_images = ignore_images or _should_skip_images(reader, file_like)
        if skip_images and not ignore_images:
            logger.debug(
                "Skipping image extraction for large AES-encrypted PDF using fallback crypto"
            )

        notes = _NoteIndex(reader)
        units = _extract_pages(reader, skip_images, notes)

        yield ExtractedDocument(
            format="pdf",
            source=source_metadata(path),
            metadata=_extract_pdf_metadata(reader),
            units=units,
            tables_of_contents=extract_tables_of_contents(reader, units, notes=notes),
        )
    except ExtractionError:
        raise
    except LimitReachedError as exc:
        raise ExtractionFileTooLargeError(
            f"PDF decompression limit reached: {exc}",
            max_size=0,
            actual_size=0,
            cause=exc,
        ) from exc
    except (
        DependencyError,
        PyPdfError,
        OSError,
        ValueError,
        TypeError,
        KeyError,
    ) as exc:
        raise ExtractionFailedError("Failed to extract PDF file", cause=exc) from exc


def _image_candidates(
    page: PageObject, stream: ContentStream | None
) -> list[tuple[Any, Any, str]]:
    """Resolve images in paint order, falling back to resource order without draws."""
    resources = page.get("/Resources", {})
    if "/XObject" not in resources:
        return []
    objects = resources["/XObject"].get_object()
    images = {
        name: obj
        for name in objects
        if (obj := objects[name]).get("/Subtype") == "/Image"
    }
    if stream is not None and any(
        not _extract_image_alt_text(obj) for obj in images.values()
    ):
        occurrences, captions = _extract_page_mcid_data(stream)
        if occurrences:
            return [
                (
                    name,
                    images[name],
                    captions.get(marked_id, "") if marked_id is not None else "",
                )
                for name, marked_id in occurrences
                if name in images
            ]
    return [(name, obj, _extract_image_alt_text(obj)) for name, obj in images.items()]


def _extract_image_bytes(
    page: PageObject, page_num: int, stream: ContentStream | None
) -> list[ImageAsset]:
    """Extract image data and skip damaged images without losing the page."""
    candidates = _image_candidates(page, stream)
    found_images: list[ImageAsset] = []
    for image_index, (obj_name, obj, caption) in enumerate(candidates, start=1):
        try:
            image_data = _extract_image(obj, obj_name, image_index, page_num, caption)
            found_images.append(image_data)
        except (KeyError, TypeError, ValueError, NotImplementedError) as e:
            logger.warning(
                "Failed to extract PDF image",
                extra={
                    "error_type": type(e).__name__,
                    "page_number": page_num,
                    "image_index": image_index,
                },
            )

    return found_images


def _extract_pages(
    reader: PdfReader, skip_images: bool, notes: _NoteIndex
) -> list[ContentUnit]:
    """Share layout fonts until the last page, then release them before TOC extraction."""
    font_cache: FontCache = {}
    units: list[ContentUnit] = []
    total_images = 0
    for page_num, page in enumerate(reader.pages, start=1):
        unit = _extract_page(page, page_num, skip_images, font_cache, notes)
        total_images += len(unit.images)
        units.append(unit)

    logger.debug(
        "Extracted PDF",
        extra={"page_count": len(units), "image_count": total_images},
    )
    return units


def _extract_page(
    page: PageObject,
    page_num: int,
    skip_images: bool,
    font_cache: FontCache,
    notes: _NoteIndex,
) -> ContentUnit:
    """Share one page-local byte stream across text, notes, tables and captions."""
    unit = ContentUnit(number=page_num, kind="page")
    stream = page.get_contents()
    if stream is not None:
        # Read text first: pypdf can check the raw stream for text operators
        # without serializing an already parsed operations list.
        stream.forced_encoding = "bytes"
        local_page = copy(page)
        local_page[NameObject("/Contents")] = stream
        unit.text = notes._read_text(local_page, stream, page_num)
        unit.tables = extract_page_tables(local_page, font_cache=font_cache)
    if not skip_images:
        unit.images = _extract_image_bytes(page, page_num, stream)
    return unit


def _extract_image(
    image_obj: Any,
    name: Any,
    index: int,
    page_num: int,
    caption: str,
) -> ImageAsset:
    """
    Extract image data and properties from a PDF image XObject.

    Reads the image object's attributes to determine dimensions, color
    space, and compression filter. Maps the filter type to a standard
    image format identifier and extracts the raw binary data.

    Args:
        image_obj: A pypdf image object from the XObject dictionary.
        name: The XObject name (e.g., "/Im0") for identification.
        index: 1-based index for ordering extracted images on the page.

    Returns:
        PdfImage with binary data and image properties.
    """

    width = image_obj.get("/Width", 0)
    height = image_obj.get("/Height", 0)
    color_space = str(image_obj.get("/ColorSpace", "unknown"))
    bits = image_obj.get("/BitsPerComponent", 8)

    # Determine image format based on compression filter
    filter_type = image_obj.get("/Filter", "")
    if isinstance(filter_type, list):
        filter_type = filter_type[-1] if filter_type else ""
    filter_type = str(filter_type)

    img_format = FILTER_TO_FORMAT.get(filter_type, "raw")
    content_type = FILTER_TO_CONTENT_TYPE.get(filter_type, "image/unknown")

    # Get raw image data
    try:
        data = image_obj.get_data()
    except (KeyError, ValueError, TypeError, NotImplementedError) as e:
        logger.warning(
            "Failed to extract PDF image data", extra={"error_type": type(e).__name__}
        )
        data = image_obj._data if hasattr(image_obj, "_data") else b""

    resolved_caption = caption or _extract_image_alt_text(image_obj)

    return ImageAsset(
        number=index,
        filename=str(name),
        caption=resolved_caption or None,
        width=int(width),
        height=int(height),
        data=data or None,
        media_type=content_type,
        properties={
            "pdf.color_space": color_space,
            "pdf.bits_per_component": int(bits),
            "pdf.filter": filter_type,
            "pdf.format": img_format,
            "pdf.unit_number": page_num,
        },
    )


# =============================================================================
# MCID (Marked Content ID) Extraction
# =============================================================================
# MCID is used in Tagged PDFs to associate content with structure elements.
# This enables features like accessibility (alt text) and logical ordering.


def _extract_page_mcid_data(
    stream: ContentStream,
) -> tuple[list[tuple[Any, int | None]], dict[int, str]]:
    """Associate image draws with the same or following marked caption in one pass."""
    occurrences: list[tuple[Any, int | None]] = []
    chunks: dict[int, list[str]] = {}
    stack: list[tuple[int | None, Any]] = [(None, None)]
    for operands, operator in stream.operations:
        marked_id, actual = stack[-1]
        if operator in (b"BDC", b"BMC"):
            props = operands[1] if operator == b"BDC" and len(operands) >= 2 else None
            props = props if isinstance(props, dict) else {}
            marked_id = props.get("/MCID", marked_id)
            stack.append((marked_id, props.get("/ActualText")))
            if marked_id is not None:
                chunks.setdefault(marked_id, [])
        elif operator == b"EMC" and len(stack) > 1:
            stack.pop()
        elif operator == b"Do" and operands:
            occurrences.append((operands[0], marked_id))
        elif marked_id is not None and operator in (b"Tj", b"TJ", b"'", b'"'):
            if actual:
                chunks[marked_id].append(str(_pdf_string(actual)))
                stack[-1] = (marked_id, None)
            else:
                chunks[marked_id].append(
                    _extract_text_from_operands(operator, operands)
                )
    return occurrences, _captions(chunks)


def _captions(chunks: dict[int, list[str]]) -> dict[int, str]:
    """Propagate the next nonempty caption backwards in first-seen MCID order."""
    captions = {}
    following = ""
    for marked_id in reversed(chunks):
        following = "".join(chunks[marked_id]).strip() or following
        captions[marked_id] = following
    return captions


def _pdf_string(value: Any) -> Any:
    """Restore pypdf's default PDFDocEncoding and Unicode detection for captions."""
    return create_string_object(value) if isinstance(value, bytes) else value


def _extract_text_from_operands(operator: bytes, operands: list[Any]) -> str:
    """Extract text string from PDF text operator operands."""
    if not operands:
        return ""
    if operator == b"TJ":
        # TJ operator: array of strings and positioning values
        parts = []
        for item in operands[0]:
            if isinstance(item, (str, bytes)):
                parts.append(_normalize_text(item))
        return "".join(parts)
    if isinstance(operands[0], (str, bytes)):
        return _normalize_text(operands[0])
    return ""


def _normalize_text(value: Any) -> str:
    """Convert PDF text value to Python string."""
    value = _pdf_string(value)
    if isinstance(value, bytes):
        return value.decode("utf-8", errors="ignore")
    return str(value)


def _extract_image_alt_text(image_obj: Any) -> str:
    """
    Extract alt text or title from a PDF image XObject.

    Checks standard accessibility attributes in order of preference:
        - /Alt: Alternative text (most common)
        - /Title: Image title
        - /Caption: Caption text
        - /TU: Tool tip (user-facing description)
    """
    caption_keys = ("/Alt", "/Title", "/Caption", "/TU")
    for key in caption_keys:
        value = image_obj.get(key)
        if isinstance(value, str):
            if value.strip():
                return value
        elif value is not None:
            text = str(value).strip()
            if text:
                return text
    return ""
