"""Stable, format-neutral extraction data model."""

from __future__ import annotations

from abc import ABC, abstractmethod
from collections.abc import Iterable, Sequence
from dataclasses import dataclass, field
from math import isfinite
from typing import Iterator, Literal, overload

from sharepoint2text.parsing.exceptions import InvalidConfigurationError
from sharepoint2text.parsing.extractors.util.zip_bomb import ZipBombLimits
from sharepoint2text.parsing.options import (
    _UNSET,
    ExtractionOptions,
    _resolve_options,
    _Unset,
)

_DEFAULT_ATTACHMENT_DEPTH = 5  # Bound automatic extraction of nested messages.

JsonScalar = str | int | float | bool | None
JsonValue = JsonScalar | list["JsonValue"] | dict[str, "JsonValue"]
CellValue = str | int | float | bool | None
BinaryMode = Literal["omit", "base64"]
UnitKind = Literal[
    "document",
    "section",
    "page",
    "slide",
    "sheet",
    "chapter",
    "message",
]


@dataclass(slots=True)
class SourceMetadata:
    """Identify the input from which content was extracted.

    Attributes:
        filename: Basename of the source, when known.
        extension: File extension, including its leading dot when available.
        path: Source path supplied to the extractor.
        folder: Folder containing the source.
        media_type: MIME media type of the source.
        encoding: Detected character encoding.
    """

    filename: str | None = None
    extension: str | None = None
    path: str | None = None
    folder: str | None = None
    media_type: str | None = None
    encoding: str | None = None


@dataclass(slots=True)
class DocumentMetadata:
    """Store common descriptive metadata and namespaced format properties.

    Attributes:
        title: Human-readable document title.
        author: Primary author or creator.
        subject: Subject or summary text.
        keywords: Ordered descriptive keywords.
        language: Document language identifier.
        created: Source-provided creation timestamp.
        modified: Source-provided modification timestamp.
        properties: Small format-specific JSON values under namespaced keys.
    """

    title: str | None = None
    author: str | None = None
    subject: str | None = None
    keywords: list[str] = field(default_factory=list)
    language: str | None = None
    created: str | None = None
    modified: str | None = None
    properties: dict[str, JsonValue] = field(default_factory=dict)


@dataclass(slots=True)
class ImageAsset:
    """Represent one extracted image and its human-readable description.

    Attributes:
        number: One-based image number in source order.
        data: Immutable image bytes.
        media_type: MIME media type of the image.
        filename: Source-provided image filename.
        caption: Human-readable image caption.
        description: Accessibility or alternative text.
        width: Width in pixels, when known.
        height: Height in pixels, when known.
        ratio: Width-to-height aspect ratio, when both dimensions are known.
        properties: Small format-specific JSON values under namespaced keys.
    """

    number: int
    data: bytes | None = None
    media_type: str | None = None
    filename: str | None = None
    caption: str | None = None
    description: str | None = None
    width: int | None = None
    height: int | None = None
    properties: dict[str, JsonValue] = field(default_factory=dict)
    ratio: float | None = None

    def __post_init__(self) -> None:
        """Reject invalid image values and derive the aspect ratio when possible.

        Raises:
            ValueError: If ``number`` is less than one.
            ValueError: If an explicit ``ratio`` is not positive.
        """
        if self.number < 1:
            raise ValueError("Image numbers must start at 1")
        if self.ratio is not None and (not isfinite(self.ratio) or self.ratio <= 0):
            raise ValueError("Image ratios must be positive")
        if (
            self.ratio is None
            and self.width is not None
            and self.width > 0
            and self.height is not None
            and self.height > 0
        ):
            self.ratio = self.width / self.height


def _column_names(header: Sequence[CellValue], width: int) -> list[str]:
    """Reserve literal labels before naming blank and repeated columns."""
    labels = [str(cell) if cell is not None else "" for cell in header]
    reserved = set(labels)
    used: set[str] = set()
    next_suffix: dict[str, int] = {}
    names = []
    for index in range(width):
        label = labels[index] if index < len(labels) else ""
        if label.strip() and label not in used:
            name = label
        else:
            base = label if label.strip() else f"column_{index + 1}"
            name = base
            suffix = next_suffix.get(base, 2)
            while name in used or name in reserved:
                name = f"{base}_{suffix}"
                suffix += 1
            next_suffix[base] = suffix
        used.add(name)
        names.append(name)
    return names


@dataclass(slots=True)
class Table:
    """Represent one rectangular or ragged table in source row order.

    Attributes:
        rows: Rows containing JSON-compatible scalar cell values.
        name: Source-provided table or sheet name.
        caption: Human-readable table caption.
        properties: Small format-specific JSON values under namespaced keys.
    """

    rows: list[list[CellValue]] = field(default_factory=list)
    name: str | None = None
    caption: str | None = None
    properties: dict[str, JsonValue] = field(default_factory=dict)

    @property
    def dimensions(self) -> tuple[int, int]:
        """Return row and maximum column counts.

        Returns:
            A ``(rows, columns)`` tuple that supports ragged tables.

        Example:
            >>> Table(rows=[[1], [2, 3]]).dimensions
            (2, 2)
        """
        return len(self.rows), max((len(row) for row in self.rows), default=0)

    @property
    def headers(self) -> list[str]:
        """Return unique column names derived from the first row.

        Returns:
            A fresh list as wide as the longest row. Blank or missing labels
            become column_N (one-based). Numeric suffixes resolve collisions
            without taking names supplied by other columns.

        Example:
            >>> Table([["Name", "Name", None]]).headers
            ['Name', 'Name_2', 'column_3']
        """
        return _column_names(self.rows[0] if self.rows else [], self.dimensions[1])

    def iter_rows(self, *, include_header: bool = True) -> Iterator[list[CellValue]]:
        """Iterate over the original rows in source order.

        Args:
            include_header: Include the first row, even if it is empty.

        Returns:
            An iterator over the stored rows without padding or copying.
        """
        rows = iter(self.rows)
        if not include_header:
            next(rows, None)
        return rows

    def to_dicts(self, *, has_header: bool = True) -> list[dict[str, CellValue]]:
        """Convert each data row to a dictionary without losing duplicate columns.

        Args:
            has_header: Use the first row for keys. Set to False to keep all
                rows as data and generate one-based column_N keys.

        Returns:
            New dictionaries with original scalar values and None for missing cells.

        Example:
            >>> Table([["Item", "Count"], ["Pens"]]).to_dicts()
            [{'Item': 'Pens', 'Count': None}]
        """
        names = self.headers if has_header else _column_names([], self.dimensions[1])
        return [
            {
                name: row[index] if index < len(row) else None
                for index, name in enumerate(names)
            }
            for row in self.iter_rows(include_header=not has_header)
        ]

    def to_csv(self, *, delimiter: str = ",", include_header: bool = True) -> str:
        """Serialize the original rows as delimited text.

        Args:
            delimiter: Single character separating cells.
            include_header: Include the original first row.

        Returns:
            CSV text with CRLF row endings, quoted special characters and
            empty fields for None. Short rows retain their original widths.

        Raises:
            TypeError: If the delimiter is not a single character.

        Example:
            >>> Table([["A", "B"], [1, 2]]).to_csv().splitlines()
            ['A,B', '1,2']
        """
        import csv
        from io import StringIO

        output = StringIO(newline="")
        writer = csv.writer(output, delimiter=delimiter)
        writer.writerows(self.iter_rows(include_header=include_header))
        return output.getvalue()

    def to_markdown(self) -> str:
        """Render this table using the document Markdown renderer.

        Returns:
            A labeled pipe table, or an empty string when there are no columns.
        """
        from sharepoint2text.parsing.models.render import _table_markdown

        return _table_markdown(self)


@dataclass(slots=True)
class Annotation:
    """Represent supplemental content attached to a document location.

    Attributes:
        kind: Stable lowercase annotation kind.
        text: Human-readable annotation text.
        author: Annotation author or creator.
        target: Link, bookmark, or source target.
        properties: Small format-specific JSON values under namespaced keys.
    """

    kind: str
    text: str = ""
    author: str | None = None
    target: str | None = None
    properties: dict[str, JsonValue] = field(default_factory=dict)


class _AnnotationAccess(ABC):
    """Provide the same annotation queries for a single unit and a document."""

    __slots__ = ()

    @abstractmethod
    def _annotation_units(self) -> Iterable[ContentUnit]:
        """Return the units whose annotations belong to this query."""

    def iter_annotations(
        self, *, kind: str | None = None, unit_kind: UnitKind | None = None
    ) -> Iterator[Annotation]:
        """Yield matching annotations in unit order and then in stored record order.

        Args:
            kind: Exact annotation kind to select, or None for all kinds.
            unit_kind: Restrict the owning units to this kind, or None for all.

        Yields:
            Original records, including those with empty text.

        Example:
            >>> unit = ContentUnit(number=1, kind="sheet")
            >>> unit.annotations.append(Annotation("comment", "Check", target="A2"))
            >>> [item.target for item in unit.iter_annotations(kind="comment")]
            ['A2']
        """
        for unit in self._annotation_units():
            if unit_kind is not None and unit.kind != unit_kind:
                continue
            for annotation in unit.annotations:
                if kind is None or annotation.kind == kind:
                    yield annotation

    def annotations_by_kind(
        self, *, unit_kind: UnitKind | None = None
    ) -> dict[str, list[Annotation]]:
        """Group the original annotation records by their exact kind.

        Args:
            unit_kind: Restrict the owning units to this kind, or None for all.

        Returns:
            A fresh dictionary of lists in first-seen order, empty if no records
            match. Editing a list leaves the stored annotation order intact.

        Example:
            >>> unit = ContentUnit(number=1, kind="slide")
            >>> unit.annotations.append(Annotation("note", "Pause"))
            >>> unit.annotations_by_kind()["note"][0].text
            'Pause'
        """
        groups: dict[str, list[Annotation]] = {}
        for annotation in self.iter_annotations(unit_kind=unit_kind):
            groups.setdefault(annotation.kind, []).append(annotation)
        return groups

    def annotation_text(
        self, *, kind: str | None = None, unit_kind: UnitKind | None = None
    ) -> str | None:
        """Join nonblank annotation texts in their original order.

        Args:
            kind: Exact annotation kind to select, or None for all kinds.
            unit_kind: Restrict the owning units to this kind, or None for all.

        Returns:
            Texts separated by a newline with original whitespace preserved,
            or None when no matching record has nonblank text.

        Example:
            >>> slide = ContentUnit(number=1, kind="slide")
            >>> slide.annotations.append(Annotation("note", "Pause for questions."))
            >>> slide.annotation_text(kind="note")
            'Pause for questions.'
        """
        records = self.iter_annotations(kind=kind, unit_kind=unit_kind)
        return (
            "\n".join(record.text for record in records if record.text.strip()) or None
        )


@dataclass(slots=True)
class ContentUnit(_AnnotationAccess):
    """Represent an ordered, independently consumable part of a document.

    Attributes:
        number: One-based unit number in source order.
        kind: Format-neutral structural unit kind.
        text: Text of this unit. Section headings may appear separately in
            ``title`` and ``heading_path``. See ``ExtractedDocument.full_text``
            for how edits affect the document as a whole.
        title: Human-readable unit title.
        heading_path: Hierarchical headings containing this unit.
        images: Images canonically owned by this unit.
        tables: Tables canonically owned by this unit.
        annotations: Supplemental records owned by this unit.
        properties: Small format-specific JSON values under namespaced keys.
    """

    number: int
    kind: UnitKind
    text: str = ""
    title: str | None = None
    heading_path: list[str] = field(default_factory=list)
    images: list[ImageAsset] = field(default_factory=list)
    tables: list[Table] = field(default_factory=list)
    annotations: list[Annotation] = field(default_factory=list)
    properties: dict[str, JsonValue] = field(default_factory=dict)

    def __post_init__(self) -> None:
        """Reject invalid one-based unit numbers.

        Raises:
            ValueError: If ``number`` is less than one.
        """
        if self.number < 1:
            raise ValueError("Unit numbers must start at 1")

    def _annotation_units(self) -> Iterable[ContentUnit]:
        """Limit annotation queries to this unit."""
        return (self,)


@dataclass(slots=True)
class Attachment:
    """Represent an attached file and its optional extracted content.

    Attributes:
        filename: Attachment filename.
        media_type: MIME media type of the attachment.
        data: Immutable attachment bytes.
        extracted_document: Recursively normalized attachment content.
        properties: Small format-specific JSON values under namespaced keys.
    """

    filename: str
    media_type: str | None = None
    data: bytes | None = None
    extracted_document: ExtractedDocument | None = None
    properties: dict[str, JsonValue] = field(default_factory=dict)


@dataclass(slots=True)
class TocEntry:
    """Represent one entry in a document's table of contents.

    Attributes:
        name: Displayed title without numbering or page label.
        level: Displayed section number or an empty string when unnumbered.
        start_page: Starting page label, or an empty string when omitted. Word
            supplies the cached label from the last TOC refresh.
        sections: Nested entries in document order.
        text: Heading and section body, including subsections.
        footnote: Tagged notes in reading order, including subsection notes.
    """

    name: str
    level: str = ""
    start_page: str = ""
    sections: list[TocEntry] = field(default_factory=list)
    text: str = ""
    footnote: list[str] = field(default_factory=list)


@dataclass(slots=True)
class TableOfContents(Sequence[TocEntry]):
    """Expose the top-level entries of one table of contents as a sequence.

    Follow each entry's ``sections`` to visit its children. Changes to ``entries``
    are reflected in the sequence.

    Attributes:
        name: Displayed title, or an empty string when unavailable.
        entries: Top-level entries in reading order.
    """

    name: str = ""
    entries: list[TocEntry] = field(default_factory=list)

    def __len__(self) -> int:
        """Return the number of top-level entries."""
        return len(self.entries)

    def __iter__(self) -> Iterator[TocEntry]:
        """Iterate over top-level entries in reading order."""
        return iter(self.entries)

    @overload
    def __getitem__(self, index: int) -> TocEntry: ...

    @overload
    def __getitem__(self, index: slice) -> list[TocEntry]: ...

    def __getitem__(self, index: int | slice) -> TocEntry | list[TocEntry]:
        """Return a top-level entry or a slice of the table.

        Args:
            index: Zero-based position, negative position from the end, or slice.

        Returns:
            The selected entry or a new list referencing the selected entries.

        Raises:
            IndexError: If an integer position is outside the table.
            ValueError: If the slice step is zero.

        Example:
            >>> toc = TableOfContents(entries=[TocEntry("Overview"), TocEntry("Index")])
            >>> toc[-1].name
            'Index'
            >>> [chapter.name for chapter in toc[:1]]
            ['Overview']
        """
        return self.entries[index]


def _walk_toc(table: TableOfContents) -> Iterator[TocEntry]:
    """Traverse one outline lazily, ignoring cycles only on the active path."""
    pending = [iter(table)]
    ancestors: set[int] = set()
    parents: list[TocEntry] = []
    while pending:
        entry = next(pending[-1], None)
        if entry is None:
            pending.pop()
            if parents:
                ancestors.remove(id(parents.pop()))
        elif id(entry) not in ancestors:
            yield entry
            if entry.sections:
                ancestors.add(id(entry))
                parents.append(entry)
                pending.append(iter(entry.sections))


@dataclass(slots=True)
class ExtractedDocument(_AnnotationAccess):
    """Provide the normalized extraction result returned to consumers.

    Collection properties return fresh lists of the original records.
    Edit the owning units to add or remove content.

    Attributes:
        format: Lowercase source format identifier.
        source: Common source identity and decoding metadata.
        metadata: Common descriptive metadata.
        units: Structural content units in source order.
        attachments: Attached files in source order.
        tables_of_contents: Independent tables of contents in document order.
        properties: Namespaced JSON values, including the optional stored
            text used by ``full_text``.
    """

    format: str
    source: SourceMetadata = field(default_factory=SourceMetadata)
    metadata: DocumentMetadata = field(default_factory=DocumentMetadata)
    units: list[ContentUnit] = field(default_factory=list)
    attachments: list[Attachment] = field(default_factory=list)
    properties: dict[str, JsonValue] = field(default_factory=dict)
    tables_of_contents: list[TableOfContents] = field(default_factory=list)

    def __post_init__(self) -> None:
        """Create a fallback unit for documents without structural units."""
        if not self.units:
            self.units.append(ContentUnit(number=1, kind="document"))

    @property
    def full_text(self) -> str:
        """Return stored document text when available, otherwise join unit text.

        Extractors such as DOCX preserve headings and introductory text that
        may be absent from section bodies. Editing or reordering units leaves
        stored text unchanged. Removing the stored value switches subsequent
        reads to the current unit texts.

        Returns:
            The string at ``properties["document.full_text"]``, including an empty
            string. If absent or not a string, return non-empty unit texts joined
            in list order with newlines, with outer whitespace stripped.

        Example:
            >>> document = ExtractedDocument(
            ...     format="txt",
            ...     units=[ContentUnit(number=1, kind="document", text="Hello")],
            ... )
            >>> document.full_text
            'Hello'
            >>> document.properties["document.full_text"] = "Original"
            >>> document.units[0].text = "Edited"
            >>> document.full_text
            'Original'
            >>> del document.properties["document.full_text"]
            >>> document.full_text
            'Edited'
        """
        rendered_text = self.properties.get("document.full_text")
        if isinstance(rendered_text, str):
            return rendered_text
        return "\n".join(unit.text for unit in self.units if unit.text).strip()

    def to_dict(self, *, binary: BinaryMode = "omit") -> dict[str, JsonValue]:
        """Encode this document with the same schema as document_to_dict.

        Args:
            binary: Omit binary payloads or include them as base64 strings.

        Returns:
            A versioned, JSON-compatible document envelope.

        Raises:
            TypeError: If binary is not a string.
            InvalidConfigurationError: If binary is not "omit" or "base64".
            ValueError: If the document contains invalid JSON values or properties.

        Example:
            >>> ExtractedDocument("txt").to_dict()["version"]
            2
        """
        from sharepoint2text.parsing.models.codec import document_to_dict

        return document_to_dict(self, binary=binary)

    def to_json(self, *, binary: BinaryMode = "omit") -> str:
        """Serialize this document with the same schema as document_to_json.

        Args:
            binary: Omit binary payloads or include them as base64 strings.

        Returns:
            A compact JSON envelope with recursively sorted keys.

        Raises:
            TypeError: If binary is not a string.
            InvalidConfigurationError: If binary is not "omit" or "base64".
            ValueError: If the document contains invalid JSON values or properties.

        Example:
            >>> import json
            >>> json.loads(ExtractedDocument("pdf").to_json())["document"]["format"]
            'pdf'
        """
        from sharepoint2text.parsing.models.codec import document_to_json

        return document_to_json(self, binary=binary)

    def to_markdown(self) -> str:
        """Render this document with the shared Markdown renderer.

        Returns:
            Markdown containing unit text and tables.
        """
        from sharepoint2text.parsing.models.render import render_markdown

        return render_markdown(self)

    @property
    def images(self) -> list[ImageAsset]:
        """Collect images across all units.

        Returns:
            A fresh list of the original images in document order.
        """
        return list(self.iter_images())

    @property
    def tables(self) -> list[Table]:
        """Collect tables across all units.

        Returns:
            A fresh list of the original tables in document order.
        """
        return list(self.iter_tables())

    @property
    def annotations(self) -> list[Annotation]:
        """Collect annotations across all units.

        Returns:
            A fresh list of the original annotations in document order.
        """
        return list(self.iter_annotations())

    @property
    def has_images(self) -> bool:
        """Check for extracted images.

        Returns:
            True if any unit contains an image record, even without image bytes.
        """
        return any(unit.images for unit in self.units)

    @property
    def has_tables(self) -> bool:
        """Check for extracted tables.

        Returns:
            True if any unit contains a table record.
        """
        return any(unit.tables for unit in self.units)

    @property
    def has_annotations(self) -> bool:
        """Check for supplemental content.

        Returns:
            True if any unit contains an annotation.
        """
        return any(unit.annotations for unit in self.units)

    @property
    def has_attachments(self) -> bool:
        """Check for direct attachments.

        Returns:
            True if attachment records exist, even without payloads.
        """
        return bool(self.attachments)

    @property
    def is_empty(self) -> bool:
        """Check for extracted content independently of descriptive metadata.

        Returns:
            True when there is no nonblank stored or unit text, heading, title,
            image, table, annotation, attachment or table of contents entry.

        Example:
            >>> ExtractedDocument("txt").is_empty
            True
        """
        stored = self.properties.get("document.full_text")
        if isinstance(stored, str) and stored.strip():
            return False
        if self.attachments or any(self.tables_of_contents):
            return False
        return not any(
            unit.text.strip()
            or (unit.title or "").strip()
            or any(label.strip() for label in unit.heading_path)
            or unit.images
            or unit.tables
            or unit.annotations
            for unit in self.units
        )

    def iter_units(self, kind: UnitKind | None = None) -> Iterator[ContentUnit]:
        """Iterate over matching content units in document order.

        Args:
            kind: Exact unit kind, or None to include every unit.

        Yields:
            Original units with their stored numbering.

        Example:
            >>> doc = ExtractedDocument("pdf", units=[ContentUnit(3, "page")])
            >>> [page.number for page in doc.iter_units(kind="page")]
            [3]
        """
        for unit in self.units:
            if kind is None or unit.kind == kind:
                yield unit

    @property
    def pages(self) -> list[ContentUnit]:
        """Collect page units.

        Returns:
            A fresh list of the original pages in document order.
        """
        return list(self.iter_units("page"))

    @property
    def slides(self) -> list[ContentUnit]:
        """Collect slide units.

        Returns:
            A fresh list of the original slides in document order.
        """
        return list(self.iter_units("slide"))

    @property
    def sheets(self) -> list[ContentUnit]:
        """Collect worksheet units.

        Returns:
            A fresh list of worksheets in document order, including hidden sheets.
        """
        return list(self.iter_units("sheet"))

    @property
    def sections(self) -> list[ContentUnit]:
        """Collect section units.

        Returns:
            A fresh list of the original sections in document order.
        """
        return list(self.iter_sections())

    def get_page(self, number: int) -> ContentUnit | None:
        """Find a page by its stored number.

        Args:
            number: One-based source page number.

        Returns:
            The first matching page, or None if absent.
        """
        return next(
            (page for page in self.iter_units("page") if page.number == number), None
        )

    def get_slide(self, number: int) -> ContentUnit | None:
        """Find a slide by its stored number.

        Args:
            number: One-based source slide number.

        Returns:
            The first matching slide, or None if absent.
        """
        return next(
            (slide for slide in self.iter_units("slide") if slide.number == number),
            None,
        )

    def get_sheet(self, name: str) -> ContentUnit | None:
        """Find a worksheet by its title.

        Args:
            name: Exact, case-sensitive worksheet name.

        Returns:
            The first matching sheet, or None if absent.
        """
        return next(
            (sheet for sheet in self.iter_units("sheet") if sheet.title == name), None
        )

    def iter_sections(self) -> Iterator[ContentUnit]:
        """Iterate over document sections.

        Returns:
            An iterator over the original section units in document order.
        """
        return self.iter_units("section")

    def iter_headings(self) -> Iterator[str]:
        """Read headings in order, including parents without a body unit.

        Yields:
            Nonblank path labels, skipping ancestors shared with the previous
            path. For sections and chapters without a path, use the unit title.

        Example:
            >>> doc = ExtractedDocument("docx", units=[
            ...     ContentUnit(1, "section", heading_path=["A", "B"]),
            ...     ContentUnit(2, "section", heading_path=["A", "C"]),
            ... ])
            >>> list(doc.iter_headings())
            ['A', 'B', 'C']
        """
        previous: list[str] = []
        for unit in self.units:
            path = [label for label in unit.heading_path if label.strip()]
            title = unit.title or ""
            if not path and unit.kind in ("section", "chapter") and title.strip():
                path = [title]
            shared = 0
            for ancestor, label in zip(previous, path[:-1]):
                if ancestor != label:
                    break
                shared += 1
            yield from path[shared:]
            previous = path

    def iter_links(self) -> Iterator[Annotation]:
        """Iterate over hyperlinks in document order.

        Returns:
            An iterator over original hyperlink annotations with text and targets.
        """
        return self.iter_annotations(kind="hyperlink")

    def iter_toc_entries(self, *, recursive: bool = False) -> Iterator[TocEntry]:
        """Visit entries across every table of contents in source order.

        Args:
            recursive: Include nested sections in depth-first order, skipping
                references back to an ancestor.

        Yields:
            Original entries, starting with the first table's top-level entries.

        Example:
            >>> toc = TableOfContents(entries=[TocEntry("A", sections=[TocEntry("B")])])
            >>> doc = ExtractedDocument("pdf", tables_of_contents=[toc])
            >>> [entry.name for entry in doc.iter_toc_entries(recursive=True)]
            ['A', 'B']
        """
        for table in self.tables_of_contents:
            if recursive:
                yield from _walk_toc(table)
            else:
                yield from table

    def iter_images(self) -> Iterator[ImageAsset]:
        """Yield all document images without copying their records.

        Yields:
            Unit-owned images in canonical document order.
        """
        for unit in self.units:
            yield from unit.images

    def iter_tables(self) -> Iterator[Table]:
        """Yield all document tables without copying their records.

        Yields:
            Unit-owned tables in canonical document order.
        """
        for unit in self.units:
            yield from unit.tables

    def _annotation_units(self) -> Iterable[ContentUnit]:
        """Visit the document's units in their stored order."""
        return self.units

    def iter_attachments(
        self,
        *,
        recursive: bool = False,
        max_depth: int = _DEFAULT_ATTACHMENT_DEPTH,
        options: ExtractionOptions | None = None,
        max_file_size: int | _Unset = _UNSET,
        ignore_images: bool | _Unset = _UNSET,
        force_plain_text: bool | _Unset = _UNSET,
        include_attachments: bool | _Unset = _UNSET,
        extract_annotations: bool | _Unset = _UNSET,
        zip_bomb_limits: ZipBombLimits | None | _Unset = _UNSET,
    ) -> Iterator[Attachment]:
        """Yield attachment records in source order, optionally visiting children.

        Args:
            recursive: Set to True to visit nested records. Defaults to direct
                attachments only.
            max_depth: Maximum attachment levels, with direct records at level one.
            options: Settings for parsing raw attachments at every depth. Explicit
                keywords override individual settings. Defaults match read_bytes.
            max_file_size: Per-attachment byte limit. Zero disables it.
            ignore_images: Skip image extraction.
            force_plain_text: Treat payloads as plain text regardless of format.
            include_attachments: Keep nested attachments when parsing messages.
            extract_annotations: Include supported annotations in text.
            zip_bomb_limits: ZIP limits for each payload, or None for defaults.

        Yields:
            Original attachment records, including unsupported or missing payloads.

        Raises:
            InvalidConfigurationError: If max_depth or max_file_size is negative.
            TypeError: If options or zip_bomb_limits has an invalid type.
            ExtractionError: If a supported payload cannot be extracted.

        Example:
            >>> list(ExtractedDocument(format="eml").iter_attachments(recursive=True))
            []
        """
        options = _resolve_options(
            options,
            max_file_size=max_file_size,
            ignore_images=ignore_images,
            force_plain_text=force_plain_text,
            include_attachments=include_attachments,
            extract_annotations=extract_annotations,
            zip_bomb_limits=zip_bomb_limits,
        )
        for item in _walk_attachments(self, max_depth, recursive, False, options):
            if isinstance(item, Attachment):
                yield item

    def iter_attachment_documents(
        self,
        *,
        recursive: bool = False,
        max_depth: int = _DEFAULT_ATTACHMENT_DEPTH,
        options: ExtractionOptions | None = None,
        max_file_size: int | _Unset = _UNSET,
        ignore_images: bool | _Unset = _UNSET,
        force_plain_text: bool | _Unset = _UNSET,
        include_attachments: bool | _Unset = _UNSET,
        extract_annotations: bool | _Unset = _UNSET,
        zip_bomb_limits: ZipBombLimits | None | _Unset = _UNSET,
    ) -> Iterator[ExtractedDocument]:
        """Extract attached documents lazily in depth-first order without caching them.

        Args:
            recursive: Set to True to visit nested attachments after each parent
                document. Defaults to direct attachments only.
            max_depth: Maximum attachment levels, with direct records at level one.
            options: Settings for parsing raw attachments at every depth. Explicit
                keywords override individual settings. Defaults match read_bytes.
            max_file_size: Per-attachment byte limit. Zero disables it.
            ignore_images: Skip image extraction.
            force_plain_text: Treat payloads as plain text regardless of format.
            include_attachments: Keep nested attachments when parsing messages.
            extract_annotations: Include supported annotations in text.
            zip_bomb_limits: ZIP limits for each payload, or None for defaults.

        Yields:
            Already extracted documents or all documents from each supported payload.
            Missing data and unsupported types are skipped.

        Raises:
            InvalidConfigurationError: If max_depth or max_file_size is negative.
            TypeError: If options or zip_bomb_limits has an invalid type.
            ExtractionError: If a supported payload cannot be extracted.

        Example:
            >>> mail = ExtractedDocument(format="eml", attachments=[Attachment("a.txt", data=b"Hello")])
            >>> [child.full_text for child in mail.iter_attachment_documents()]
            ['Hello']
        """
        options = _resolve_options(
            options,
            max_file_size=max_file_size,
            ignore_images=ignore_images,
            force_plain_text=force_plain_text,
            include_attachments=include_attachments,
            extract_annotations=extract_annotations,
            zip_bomb_limits=zip_bomb_limits,
        )
        for item in _walk_attachments(self, max_depth, recursive, True, options):
            if isinstance(item, ExtractedDocument):
                yield item


def _attachment_children(
    attachment: Attachment, options: ExtractionOptions
) -> Iterator[ExtractedDocument]:
    """Reuse decoded content or route one attachment through normal byte extraction."""
    from sharepoint2text._api import is_supported_file, read_bytes
    from sharepoint2text.parsing.exceptions import ExtractionFileFormatNotSupportedError

    if attachment.extracted_document is not None:
        yield attachment.extracted_document
    elif attachment.data is not None:
        name = attachment.filename or "attachment"
        if (
            not options.force_plain_text
            and not (attachment.media_type or "").strip()
            and not is_supported_file(name)
        ):
            return
        try:
            children = read_bytes(
                attachment.data,
                filename=name,
                mime_type=attachment.media_type,
                options=options,
            )
        except ExtractionFileFormatNotSupportedError:
            return
        yield from children


def _walk_attachments(
    document: ExtractedDocument,
    depth: int,
    recursive: bool,
    extract: bool,
    options: ExtractionOptions,
    ancestors: frozenset[int] = frozenset(),
) -> Iterator[Attachment | ExtractedDocument]:
    """Walk only the active ancestry, allowing a shared child in separate branches."""
    if depth < 0:
        raise InvalidConfigurationError("max_depth must be non-negative")
    if depth == 0:
        return
    ancestors = ancestors | {id(document)}
    descend = recursive and depth > 1
    for attachment in document.attachments:
        if not extract:
            yield attachment
            if not descend:
                continue
        for child in _attachment_children(attachment, options):
            if id(child) in ancestors:
                continue
            if extract:
                yield child
            if descend:
                yield from _walk_attachments(
                    child, depth - 1, recursive, extract, options, ancestors
                )
