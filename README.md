# sharepoint-to-text

`sharepoint-to-text` is a typed, pure-Python library for extracting text and
structured content from formats commonly found in SharePoint and document
management systems.

Every supported format returns the same `ExtractedDocument` model. The public
API does not expose format-specific result classes or direct extractor
functions.

**Upgrading from 3.0.0?** The [3.1.0 migration guide](MIGRATION__3.0.0_to_3.1.0.md)
covers the required move to `options=` and changes to CLI unit output.

## Installation

Supports Python 3.11–3.15.

```bash
uv add sharepoint-to-text
```

With `pip`:

```bash
pip install sharepoint-to-text
```

For development:

```bash
git clone https://github.com/Horsmann/sharepoint-to-text.git
cd sharepoint-to-text
uv sync --all-groups
```

## Quick Start

### Read from disk

```python
import sharepoint2text

document = next(sharepoint2text.read_file("document.docx"))
print(document.full_text)
print(document.source.path)
```

### Read from bytes

```python
import sharepoint2text

document = next(
    sharepoint2text.read_bytes(b"hello from memory", filename="Documents/Report.TXT")
)
print(document.full_text)
```

`filename` preserves the original name and path in source metadata without
opening the file. An explicit `extension` overrides the filename suffix.
If the selected suffix is unknown or missing, supply `mime_type` as a
fallback. MIME matching ignores case and
parameters, so `Text/Plain; charset=UTF-8` routes like `text/plain`.

### Read a folder

```python
import sharepoint2text

for document in sharepoint2text.read_folder("docs"):
    print(document.source.path, len(document.full_text))
```

By default, `read_folder` visits subfolders and reads all supported files.
Use `recursive=False` to stay in the top folder. To select specific formats,
pass `extensions=["docx", ".pdf", "tar.gz"]`. Matching ignores case and
accepts extensions with or without a leading dot. With `force_plain_text=True`,
omitting the filter selects every regular file, including unknown formats.

`read_folder()` skips symbolic links to files and directories, including broken
links, and logs a warning with the link path. If the file passed to
`read_file()` or the root folder passed to `read_folder()` is itself a symbolic
link, the iterator yields no documents.

### Process structural units

```python
import sharepoint2text

document = next(sharepoint2text.read_file("report.pdf"))

for unit in document.units:
    print(unit.kind, unit.number, unit.title)
    print(unit.text)
```

Typical units are pages, slides, sheets, chapters, messages, sections, or a
single document unit.

### Access tables, images, and annotations on a unit

Loop over `document.units` when you need to know which page, slide, or sheet
contains a record. Each `ContentUnit` has three lists alongside `unit.text`.
If the extractor finds no records of a given kind, that list is empty.
Check the lists even when `unit.text` is empty, as a page can contain only images.

```python
import sharepoint2text

document = next(sharepoint2text.read_file("slides.pptx"))
for unit in document.units:
    print(unit.kind, unit.number, unit.title)

    for table in unit.tables:
        print(table.name, table.caption, table.dimensions)
        for row in table.rows:
            print(row)

    for image in unit.images:
        print(image.filename, image.media_type, image.description)
        if image.data is not None:
            print(len(image.data), "bytes")

    for annotation in unit.annotations:
        print(annotation.kind, annotation.author, annotation.text)
```

For a single unit, use `document.units[0]` for the first one (`unit.number`
starts at 1). For example, `document.units[0].tables[0].rows` gives you the
rows of its first table if it has one. To select only speaker notes on a
slide, use `unit.iter_annotations(kind="note")`.

If you don't need the owning unit, use `document.iter_tables()`,
`document.iter_images()`, or `document.iter_annotations()` to read records
across all units in order. [Email attachments](#attachments) belong to
`document.attachments`.

### Extract tables from a PDF

PDF table detection runs automatically on each page. Use `page.tables` to
keep the page number, or `document.iter_tables()` to read all tables in
document order.

**The extractor does not perform OCR.** Try copying a few cell values from
your PDF viewer. If you can select only the whole image, the extractor
cannot read those cells. A searchable caption or page heading alone is
insufficient. For a scan, run OCR separately and save a searchable PDF with
the text positioned over the corresponding cells.

```python
import sharepoint2text

document = next(sharepoint2text.read_file("report.pdf"))
for page in document.units:
    for table in page.tables:
        label = table.caption or table.name or "Untitled"
        print(f"Page {page.number} — {label}")
        for row in table.rows:
            print(row)
```

With [sample.pdf](sharepoint2text/tests/resources/pdf/sample.pdf) as the
input, the example prints one table from the first page.

```text
Page 1 — Untitled
['C1', 'C2']
['R1', 'V1']
['R2', 'V2']
```

In [multi_image.pdf](sharepoint2text/tests/resources/pdf/multi_image.pdf),
the two tables are screenshots. Their captions appear in `page.text`, but
`page.tables` is empty. The screenshots are available in `page.images`
unless you skip image extraction.

#### Which layouts work?

The extractor uses the positions of words and lines drawn on the page to
infer cell boundaries. Selectable text is a useful first check, but the
layout also matters.

| Page layout | What to expect |
| --- | --- |
| Grid with horizontal or vertical lines | Straight borders and consistent spacing help separate cells. A complete grid is optional. |
| Borderless table | At least three rows must line up in two or more columns with clear gaps between them. An aligned header counts as one row. |
| Sparse or irregular layout | The extractor can skip a table, split it, or put text in the wrong column. Check merged cells, wrapped labels and multi-level headers against the page. |
| Multi-column prose | Repeated alignment can make ordinary text look like a table. |
| Very large grid | The extractor skips candidate grids with more than 100,000 cells. |
| Text drawn as outlines or stored with broken font mappings | Characters may be missing or garbled even when the page looks correct. |
| Table continued on another page | Each page must qualify independently. The extractor does not join fragments or remove repeated headers across pages. |

An empty `page.tables` means no table was detected. You can still inspect
`page.text` for readable values. Table detection leaves the page text
intact, so counting both representations can double-count values. See the
[CLI example](doc/cli.md#pdf-tables) for structured JSON output.

### Navigate by table of contents

If you're looking for a particular chapter in a long report, you can browse
`document.tables_of_contents` and read the section you need without working
out which pages it spans.

**A manually typed contents list does not create a navigable table of contents.**
Even if the titles, dotted leaders, and page numbers look identical to an
automatic table, the extractor needs the structure saved by the authoring tool.
It won't build a table from headings alone.

| Format | How to prepare the document |
| --- | --- |
| DOCX (Word) | Apply heading styles, insert an automatic table of contents, then update the entire table and save. The extractor reads the saved Word `TOC` field, including its last saved page labels. |
| ODT (LibreOffice Writer) | Apply heading styles and insert a table of contents using Writer's index tools. Keep the links to bookmarked headings so the extractor can determine nesting and find section text. Update the index and save. |
| PDF | Export headings as PDF bookmarks (the document outline). Check that chapters appear in the PDF viewer's bookmarks pane. A visible contents page alone is insufficient. |
| EPUB | Include an EPUB 3 navigation document or an EPUB 2 NCX file. Link entries to spine chapters or to anchors within them. |

For example, list the chapters and their immediate subsections, then read
the first subsection of a chapter called “Methods” if it has one:

```python
import sharepoint2text

document = next(sharepoint2text.read_file("report.pdf"))
for toc in document.tables_of_contents:
    print(toc.name, len(toc))
    for chapter in toc:
        print(chapter.name, chapter.start_page)
        for section in chapter.sections:
            print("  ", section.name, section.start_page)
        if chapter.name == "Methods" and chapter.sections:
            print(chapter.sections[0].text)
```

Each `TableOfContents` is a sequence of **top-level entries**. Use
`len(toc)` to count chapters, `if toc:` to check for entries, and `toc[-1]`
to read the last chapter of a non-empty table. You can also use
`reversed(toc)`, `toc.index(entry)`, and `toc.count(entry)`.

A slice such as `toc[:3]` returns a new list containing the original entries.
Editing that list's order leaves the table unchanged. To change the table's
order, edit `toc.entries` directly. Follow each `TocEntry.sections` list to go
deeper. Use `level` for the displayed section
number (such as `"2.1"`) and `start_page` for the page label (such as `"iv"`).
Both are strings and can be empty. If there is no supported structure,
`document.tables_of_contents` is empty and you can still use `document.units`
or `document.full_text`.

In DOCX and PDF, a chapter's `text` can include its subsections, so joining
parent and child text can duplicate passages. In ODT, each entry contains
only its own body text. An entry can have empty `text` if its heading or
destination cannot be matched. The `footnote` list can include notes from
subsections in ODT and tagged notes in PDF.

EPUB entries include text from the linked destination up to the next
linked destination in the same chapter or the end of that chapter.
Unlinked group headings and unresolved targets have empty text. The flat
list of titles and links remains available in `document.properties["epub.toc"]`
when the book has navigation links. You can import `TableOfContents` and
`TocEntry` directly from `sharepoint2text`.

### Read images or skip their extraction

Image extraction is enabled by default. `iter_images()` yields all images owned by
structural units in document order:

```python
import sharepoint2text

document = next(sharepoint2text.read_file("illustrated.docx"))

for image in document.iter_images():
    print(image.filename, image.media_type, len(image.data or b""))

options = sharepoint2text.ExtractionOptions(include_images=False)
document_without_images = next(
    sharepoint2text.read_file("illustrated.docx", options=options)
)
assert list(document_without_images.iter_images()) == []
```

`include_images=False` skips image extraction, so image records, dimensions, and
binary data are unavailable. Pass the same options to `read_bytes` or `read_folder`.

## Public Data Model

All three extraction entry points yield `ExtractedDocument`:

```text
ExtractedDocument
├── source: SourceMetadata
├── metadata: DocumentMetadata
├── units: list[ContentUnit]
│   ├── images: list[ImageAsset]
│   ├── tables: list[Table]
│   └── annotations: list[Annotation]
├── tables_of_contents: list[TableOfContents]
│   └── entries: list[TocEntry]
│       └── sections: list[TocEntry]
└── attachments: list[Attachment]
```

The normalized document records are:

- `ExtractedDocument`
- `ContentUnit`
- `SourceMetadata`
- `DocumentMetadata`
- `ImageAsset`
- `Table`
- `TableOfContents`
- `TocEntry`
- `Annotation`
- `Attachment`

`BatchFileResult` is a separate operational record used by the optional
`read_folder(..., on_file_result=...)` callback described below.

Fields are accessed directly. For example, use `unit.text`, `unit.images`, and
`document.metadata.author`. Binary payloads are immutable `bytes`.

`document.iter_images()`, `document.iter_tables()`, and `document.iter_annotations()`
iterate over all records across all units in document order. A document without a
structural unit receives one default unit with `kind="document"`.

Format-specific details live in namespaced `properties` dictionaries.
Excel sheets retain their names in `unit.title` and `table.name`. Hidden
and very hidden sheets remain in the output. Check `unit.properties["xlsx.hidden"]`
for XLSX and XLSM, `"xlsb.hidden"` for XLSB, or `"xls.hidden"` for XLS.
The workbook subject is in `metadata.subject`. A separate description, when
present, is in `metadata.properties["xlsx.description"]` or `"xlsb.description"`.

### Choosing between `document.full_text` and `unit.text`

Use `document.full_text` to read the document as a whole. Use `document.units`
to process individual sections, pages, slides, or sheets. For example, a DOCX
section can store its heading in `unit.title` and its body in `unit.text`.
Joining the bodies alone can lose headings and text before the first section.

How edits affect `full_text` depends on what the extractor stored.

- **Stored text.** If `document.properties["document.full_text"]` is a string,
  even an empty one, `full_text` returns it unchanged. Editing or reordering
  units leaves this text intact. DOCX uses this approach.
- **Text from units.** Otherwise, each access joins the current non-empty
  `unit.text` values in list order with newlines and strips whitespace from
  the two ends of the result. It does not insert titles or heading paths.

This example shows how an edit affects a document with stored text.

```python
from sharepoint2text import ContentUnit, ExtractedDocument

section = ContentUnit(number=1, kind="section", title="Results", text="Draft")
document = ExtractedDocument(
    format="docx",
    units=[section],
    properties={"document.full_text": "Results\nDraft"},
)

section.text = "Final"
assert document.full_text == "Results\nDraft"
edited_body = "\n".join(unit.text for unit in document.units if unit.text).strip()
assert edited_body == "Final"
```

Keep the stored text if you need the original extraction. Removing
`"document.full_text"` from `document.properties` switches subsequent reads
to the unit-based result and can discard text that only the stored version contains.

### Annotations, speaker notes and comments

Read `unit.annotations` to get the ordered `Annotation` records, even with
the default `annotations_in_text=False`. Set `annotations_in_text=True` to
also include supported comments and presenter notes in the extracted text.
If you index both text and annotations, leave the option off to avoid
counting those comments and notes twice.

Each record has a `kind`, `text`, optional `author` and `target`, and a
`properties` dictionary for details such as `odp.date`. Use the iterator
when you need records with empty text, such as a bookmark with only a target.

Both `ContentUnit` and `ExtractedDocument` support the same three methods.

| Method | Result |
|---|---|
| `iter_annotations(kind="comment")` | Original matching records in order, including author, target and properties when present |
| `annotations_by_kind()` | A fresh `dict[str, list[Annotation]]` keyed by kind in first-seen order, or `{}` when empty |
| `annotation_text(kind="note")` | Nonblank texts joined with newlines in order, or `None` if none match |

Omit `kind` from the iterator or text method to include all kinds. Matching
is exact. All three methods accept `unit_kind` to restrict the owning units.
Document queries visit units in order. Grouping keeps the original records
in fresh lists, so reordering a group leaves the source list intact. Text
queries preserve whitespace in each nonblank record and keep duplicates.

```python
import sharepoint2text as sp

deck = next(sp.read_file("presentation.odp"))
groups = deck.annotations_by_kind()
for comment in groups.get("comment", []):
    print(comment.author, comment.text)

for slide in deck.units:
    print(slide.number, slide.annotation_text(kind="note"))

presenter_text = deck.annotation_text(kind="note", unit_kind="slide")
```

**Migrating from the preview API.** Replace `slide.speaker_notes` or
`sp.speaker_notes(slide)` with `slide.annotation_text(kind="note")`. When
the unit might be a page, sheet or other non-slide, use
`unit.annotation_text(kind="note", unit_kind="slide")` to retain the old
slide-only behavior. Existing annotation lists, unfiltered iterators and
saved JSON need no changes.

#### Which annotations appear in text?

The [CLI option `--extract-annotations`](doc/cli.md#annotations) and the Python
option `annotations_in_text=True` also apply to supported archive members.

| Format | Where to find the records | What the option adds to text |
|---|---|---|
| DOCX, DOCM | `comment` records on the first unit | Comments at the end of the last unit |
| PPTX, PPTM, ODP | `comment` and `note` on each slide | Review comments and presenter notes |
| Keynote (`.key`) | `note` on each slide | Presenter notes |
| Legacy PPT | `note` on each slide | Nothing. Read the notes from the records |
| XLS, XLSX, XLSM, XLSB, ODS | `comment` on each sheet | Cell comments in sheet text. Table values stay unchanged |

Excel stores traditional cell notes as `comment`. Threaded discussions are
unsupported. Iterate by sheet to keep the sheet name alongside the A1
address in `target`, even for comments on empty cells.

```python
import sharepoint2text as sp

workbook = next(sp.read_file("sales.xlsx"))
for sheet in workbook.units:
    for comment in sheet.iter_annotations(kind="comment"):
        print(sheet.title, comment.target, comment.author, comment.text)
```

Other annotation kinds follow their own format rules. For example, DOCX and
ODT store hyperlinks, headers, footers, footnotes and endnotes on the first
unit. Use `kind="footnote"` or `kind="endnote"` to select those notes.
ODT also stores comments and bookmarks there. The option does not append
these records to ODT text.

### Extracted tables

For [PDF tables](#extract-tables-from-a-pdf), `table.rows` includes any
header rows. Values such as `"001"` and `"1,234"` remain strings. Empty
body cells can be `None` and blank header labels can be `""`. Some forms
have rows of different lengths. `table.dimensions` gives the row count and
the maximum column count.

The PDF extractor looks for a caption above the grid first. If it finds
none, it checks the line immediately below for an explicit label such as
`Table 1` or `Tabelle 2`. A title spanning the grid or a reporting period
can appear in `table.name`. Both fields are optional.

HTML and EPUB tables retain their own captions. Nested tables follow their parent in
document order, with their contents excluded from the parent cells.

`sharepoint2text.render_markdown(document)` appends a `## Tables` section
after the document text and uses the first row of each table as its header.
A caption becomes a heading and a distinct name appears beneath it in
italics. A name alone becomes the heading. The renderer escapes backslashes
and pipes and converts cell line breaks to `<br>` without changing `table.rows`.

## API Reference

Configure extraction through [`ExtractionOptions`](#sharing-extraction-options).
The readers take source, selection, and traversal arguments directly.
Pass `options` by keyword or omit it for the defaults.

```python
import sharepoint2text

options = sharepoint2text.ExtractionOptions(include_images=False)
sharepoint2text.read_file(path, options=options)
sharepoint2text.read_bytes(data, filename="report.pdf", options=options)
sharepoint2text.read_folder(
    folder_path,
    extensions=None,
    recursive=True,
    errors="continue",
    on_file_result=None,
    options=options,
)

sharepoint2text.is_supported_file(path)
sharepoint2text.supported_extensions()  # sorted tuple, including .dotx and .tar.gz
sharepoint2text.supported_mime_types()  # sorted tuple of registered MIME types
```

### Sharing extraction options

Pass an immutable `ExtractionOptions` object to `read_file`, `read_bytes`,
`read_folder`, `iter_attachments`, or `iter_attachment_documents`. Each call
uses its own settings. To apply the same settings to an email and its
attachments, pass the object to both calls.

```python
import sharepoint2text as sp

options = sp.ExtractionOptions(
    include_images=False,
    annotations_in_text=True,
    max_file_size=10 * 1024 * 1024,
)

message = next(sp.read_file("message.eml", options=options))
for child in message.iter_attachment_documents(recursive=True, options=options):
    print(child.source.path, child.full_text)
```

Individual extraction keywords and the positional size limit raise `TypeError`.
Use `dataclasses.replace` to change settings for one call while keeping the
original object intact.

```python
from dataclasses import replace

with_images = replace(options, include_images=True)
for child in message.iter_attachment_documents(options=with_images):
    print(child.source.path, child.has_images)
```

| Setting | Default | Effect |
|---|---|---|
| `max_file_size` | 100 MiB | Limit each input in bytes. Zero disables the limit. |
| `pdf_decompression_limit` | `None` | Preserve active pypdf stream limits. A positive integer sets a per-stream byte limit. Zero disables these limits. |
| `include_images` | `True` | Set to `False` to skip image extraction. |
| `force_plain_text` | `False` | Treat each payload as text, bypassing format detection. |
| `include_attachments` | `True` | Set to `False` to omit attachments from newly parsed messages, stopping further descent through them. |
| `annotations_in_text` | `False` | Include supported annotations in text when enabled. |
| `zip_bomb_limits` | `None` | Use library ZIP limits unless custom `ZipBombLimits` are supplied. |
| `archive_errors` | `"warn"` | Log failed members and continue. Use `"raise"` to stop immediately or `"raise_after"` to raise after yielding successful documents. See [batch behavior](#batch-error-policy). |

Omitting `options`, passing `None`, and passing `ExtractionOptions()` all use
the same defaults. Documents do not store these settings. Choose traversal
with `recursive` and `max_depth` on each attachment iterator separately.

#### Complete configuration with raised ZIP limits

This example sets all eight `ExtractionOptions` fields and doubles all five
`ZipBombLimits` defaults for a trusted export. In practice, raise only the
limit your files exceed. `max_file_size` controls the input size in bytes.
ZIP limits separately control entry counts, expanded sizes, and the ratio
of uncompressed to compressed bytes.

```python
import sharepoint2text as sp

MiB = 1024**2
GiB = 1024**3

options = sp.ExtractionOptions(
    max_file_size=250 * MiB,
    pdf_decompression_limit=None,  # Keep the active pypdf limits.
    include_images=True,
    force_plain_text=False,  # Detect each format, including ZIP and email.
    include_attachments=True,
    annotations_in_text=True,
    archive_errors="raise_after",
    zip_bomb_limits=sp.ZipBombLimits(
        max_entries=100_000,                    # Default 50,000
        max_total_uncompressed_bytes=8 * GiB,   # Default 4 GiB per archive
        max_single_uncompressed_bytes=2 * GiB,  # Default 1 GiB per entry
        max_total_compression_ratio=400.0,      # Default 200:1 overall
        max_entry_compression_ratio=1_000.0,    # Default 500:1 per entry
    ),
)


def report_file(result: sp.BatchFileResult) -> None:
    """Report each top-level file and any recoverable batch error."""
    print(result.path, result.documents_extracted, result.error)


for document in sp.read_folder(
    "trusted-export",
    recursive=True,  # Visit subfolders.
    on_file_result=report_file,
    options=options,
):
    print(document.source.path, document.full_text)
    for child in document.iter_attachment_documents(
        recursive=True,  # Visit nested email attachments.
        max_depth=3,
        options=options,
    ):
        print(child.source.path, child.full_text)
```

For a single archive, use `sp.read_file("export.zip", options=options)`.
To restrict the folder example to selected formats, pass
`extensions=[".zip", ".eml", ".msg"]` to `sp.read_folder`.
The batch callback covers top-level files. Errors raised while iterating
attachments propagate directly to the caller.

### Handling configuration errors

Catch `sharepoint2text.InvalidConfigurationError` for invalid option values
or combinations. It subclasses `ValueError`, so existing `except ValueError`
handlers still catch it. For example, `read_folder` rejects an empty `extensions`
list or a blank extension. Pass `None` or omit the filter for the default selection.

| Exception | Example |
|---|---|
| `InvalidConfigurationError` | Negative size or depth limit, missing format hint, or unsupported `binary` mode |
| `TypeError` | Passing a dictionary as `options`, a single string as `extensions`, or a non-string `binary` mode |
| `ExtractionFileFormatNotSupportedError` | Supplying an extension with no supported extractor or fallback |
| `ExtractionFileTooLargeError` | Reading a file larger than a valid positive `max_file_size` |
| `ValueError` | Decoding malformed JSON or a payload that exceeds `max_binary_bytes` |

`ExtractionOptions` validates settings at construction. Flags require booleans.
Byte limits require integers. ZIP entry counts and sizes must be positive
integers, and compression ratios must be finite positive numbers.
Readers check the options object when called. Attachment iterators check
the object and traversal depth when iteration starts.
Catch `InvalidConfigurationError` before a broader
`ValueError` handler if you want to report configuration and data errors separately.

### File-size limits

`read_file`, `read_bytes`, and `read_folder` default to a 100 MiB input-size
limit (`100 * 1024 * 1024`, or 104,857,600 bytes). For `read_folder`, the limit
is applied independently to each selected file; it is not a cumulative limit
for the folder.

Pass a larger `max_file_size` value when processing trusted files that exceed
the default. The value is always expressed in bytes:

```python
from pathlib import Path

import sharepoint2text

options = sharepoint2text.ExtractionOptions(max_file_size=500 * 1024**2)  # 500 MiB
file_data = Path("large-report.pdf").read_bytes()

file_documents = sharepoint2text.read_file(
    "large-report.pdf",
    options=options,
)
memory_documents = sharepoint2text.read_bytes(
    file_data,
    extension="pdf",
    options=options,
)
folder_documents = sharepoint2text.read_folder(
    "large-documents",
    options=options,
)
```

`read_file` and `read_bytes` check the input size when called and again
when opening a file or starting to read a mutable `BytesIO` buffer. Keep the input stable during parsing.

Set `max_file_size=0` to disable the input-size check. For archives, this
setting limits the top-level archive file or byte buffer; decompressed ZIP
members remain subject to the separate [ZIP-bomb limits](#zip-bomb-limits).

PDF stream limits are independent of input size, including for PDFs inside
archives. For example, to accept a 200 MiB file and limit individual PDF
streams to 32 MiB, use the following settings.

```python
import sharepoint2text

options = sharepoint2text.ExtractionOptions(
    max_file_size=200 * 1024**2,
    pdf_decompression_limit=32 * 1024**2,
)
```

Omit `pdf_decompression_limit` to keep pypdf's active limits. Use
`pdf_decompression_limit=0` only for trusted inputs. These limits apply to
declared stream lengths and supported decompression filters, with no
aggregate memory cap.

### Iterator semantics

The extraction functions return lazy, synchronous, single-pass
`Iterator[ExtractedDocument]` values. Archives and `.mbox` files can produce
multiple documents, so even `read_file` and `read_bytes` return iterators.

- Consume each returned iterator only once. An exhausted iterator stays
  exhausted; call the API again to repeat extraction.
- Documents are produced on demand. Advancing the iterator can perform file
  I/O, decompression, parsing, and normalization.
- `read_folder` traverses lazily and processes one top-level file at a time. All
  documents from one source are adjacent, but filesystem traversal order is
  not a portable sorting guarantee.
- A yielded `ExtractedDocument` is fully materialized. Calling
  `list(read_folder(...))` retains every result and removes the iterator's
  result-memory benefit.

Static validation happens when the public function is called, while source
processing remains deferred:

| API | Validated when called | Deferred until iteration |
|---|---|---|
| `read_file` | Path, source size, routing, and ZIP-bomb configuration | Opening, reading, parsing, and normalization |
| `read_bytes` | Input type and size, routing hints, and ZIP-bomb configuration | Stream positioning, parsing, and normalization |
| `read_folder` | Folder, selection, error policy, callback, and ZIP-bomb configuration | Traversal and each selected file's validation and extraction |

For a source that may yield any number of documents, iterate to exhaustion:

```python
for document in sharepoint2text.read_file("mailbox.mbox"):
    consume(document)
```

When exactly one result is an application invariant, iterable unpacking checks
that invariant and exhausts the iterator:

```python
document, = sharepoint2text.read_file("report.pdf")
```

This raises `ValueError` for zero or multiple documents. By comparison,
`next(...)` returns only the first document and does not verify that the source
is exhausted.

`read_file` and `read_bytes` propagate lazy extraction failures. For `read_folder`,
choose a [batch error policy](#batch-error-policy).

Fully exhausting an iterator releases its open file, archive, and parser
resources. Breaking early can retain those resources until the concrete
iterator is closed or finalized. The current implementation uses generators
with `close()` at runtime, but the stable public contract currently promises
only `Iterator`; deterministic context-managed cleanup after partial
consumption is not yet part of the API.

See [Iterator Semantics](ITERATOR_SEMANTIC.md) for the detailed contract,
including ordering, partial-result, memory, and non-goal definitions.

### Batch error policy

The `errors` argument on `read_folder` controls how iteration handles
`ExtractionError` and `OSError` from each selected file.

| Policy | Log level | After logging and calling `on_file_result` if supplied |
|---|---|---|
| `errors="continue"` (default) | Warning | Move on to the next file |
| `errors="raise"` | Error | Stop and re-raise the original exception |

For archives, the default batch policy groups member failures in one
`ArchiveExtractionError` per file, including when `archive_errors="warn"`.
Setting `archive_errors="raise"` stops the current archive on its first
failure and allows the next file to run. Setting `errors="raise"` on
`read_folder` stops the entire batch on the first failure regardless of
the archive setting.

To stop at the first failed file, put the loop inside the exception handler's
`try` block. Extraction happens as you advance the iterator.

```python
import sharepoint2text as sp

try:
    for document in sp.read_folder("documents", [".pdf", ".docx"], errors="raise"):
        print(document.source.path, len(document.full_text))
except (sp.ExtractionError, OSError) as error:
    print(f"Batch stopped: {error}")
```

Both policies log the file path and failure reason through
`sharepoint2text._api`, including the immediate cause when available.
Configure your logging handlers to retain these diagnostics. Documents
already yielded remain valid, including partial results from an archive.
Callback exceptions and unexpected errors stop iteration under either policy.
The CLI's `--strict` still processes the entire batch before reporting failure.

### Per-file batch reporting

Pass `on_file_result` to receive one structured `BatchFileResult` after each
selected top-level file completes or encounters a recoverable extraction or
I/O error. Reporting is callback-based so `read_folder` does not need to retain
an arbitrarily large result collection:

```python
import sharepoint2text
from sharepoint2text import BatchFileResult


def report_file(result: BatchFileResult) -> None:
    """Report one completed batch file."""
    if result.succeeded:
        print(result.path, result.documents_extracted)
    else:
        print(result.path, type(result.error).__name__, result.error)


for document in sharepoint2text.read_folder(
    "documents",
    on_file_result=report_file,
):
    index_document(document)
```

Each result contains the selected top-level `path`, the number of
`documents_extracted` before completion or failure, the recoverable `error`
(`None` on success), and the convenience property `succeeded`.

The callback runs only after a selected file finishes. It does not run for
filtered files or for the current file when iteration is abandoned early. If
the callback raises an exception, that exception stops batch iteration. An
application may collect callback values when its own memory bounds permit.

## JSON and Markdown

Serialization is centralized and independent of Python class names. Use
`document_to_dict` with the standard library's `json.dump` to write a readable
file:

```python
import json
from pathlib import Path

import sharepoint2text
from sharepoint2text import (
    document_from_json,
    document_to_dict,
    document_to_json,
    render_markdown,
)

document = next(sharepoint2text.read_file("report.pdf"))

mapping = document_to_dict(document)
with Path("report.json").open("w", encoding="utf-8") as output_file:
    json.dump(mapping, output_file, ensure_ascii=False, indent=2)

payload = document_to_json(document)
payload_with_binary = document_to_json(document, binary="base64")
restored = document_from_json(payload_with_binary)
markdown = render_markdown(document)
```

The following version-2 envelope shows a slide with a speaker note.
JSON keeps annotations in `document.units[].annotations` with either setting
of `annotations_in_text`. Optional fields such as `author` and `target` are
omitted when their value is `None`.

```json
{
  "schema": "sharepoint2text.extraction",
  "version": 2,
  "document": {
    "format": "pptx",
    "tables_of_contents": [],
    "source": {},
    "metadata": {"keywords": [], "properties": {}},
    "units": [{
      "number": 1,
      "kind": "slide",
      "text": "Results",
      "heading_path": [],
      "images": [],
      "tables": [],
      "annotations": [{"kind": "note", "text": "Pause for questions.", "properties": {}}],
      "properties": {}
    }],
    "attachments": [],
    "properties": {}
  }
}
```

The outer `schema` and `version` fields identify the wire format. `document`
contains source and descriptive metadata, ordered content units, images,
tables, annotations, tables of contents, attachments, and namespaced
format-specific properties. Older version 2 documents without
`tables_of_contents` load with an empty list.
An attachment's `extracted_document`, when present, is serialized recursively
using the same document shape.

Binary image and attachment data is omitted by default. Pass
`binary="base64"` to `document_to_dict` or `document_to_json` to include it as
base64 text. `document_to_json` returns compact JSON directly; use
`document_to_dict` with `json.dump`, as above, when indentation or a file-like
object is needed. For archives and `.mbox` inputs, serialize each yielded
`ExtractedDocument` as its own envelope or put those envelopes in a JSON list.

Decoding rejects unknown schema versions, malformed input, and invalid base64.
Binary payload size is unlimited by default so complete serialized extraction
results can be restored. When decoding untrusted input, pass `max_binary_bytes`
to impose a cumulative allocation boundary.

## Email bodies and attachments

Email text uses the plain-text alternative when available. For HTML-only
messages the extractor renders readable text and retains the original
HTML in `document.properties` under `eml.body_html`, `msg.body_html` or
`mbox.body_html`.

### Attachments

Email attachment records and their immutable byte payloads are available
through `document.attachments`:

```python
import sharepoint2text

document = next(sharepoint2text.read_file("message.eml"))

if document.attachments:
    for attachment in document.attachments:
        print(
            attachment.filename,
            attachment.media_type,
            len(attachment.data or b""),
        )

options = sharepoint2text.ExtractionOptions(include_attachments=False)
document_without_attachments = next(
    sharepoint2text.read_file("message.eml", options=options)
)
assert not document_without_attachments.attachments
```

Pass the same options to `read_bytes` and `read_folder` to skip attachments.

### Recursively read mail attachments

Both iterators default to direct attachments. Use `iter_attachments()` for
attachment records and `iter_attachment_documents()` for extracted content,
including every document in an attached mailbox or archive. Pass
`recursive=True` to either iterator to visit nested attachments depth first.

```python
import sharepoint2text

for message in sharepoint2text.read_file("mailbox.mbox"):
    for child in message.iter_attachment_documents(recursive=True, max_depth=3):
        print(child.source.path, child.full_text)
```

Both iterators count direct attachments as level one and limit traversal
to five levels by default. Setting `max_depth` alone does not enable recursion.
Both iterators apply [extraction options](#sharing-extraction-options) at
every depth when parsing raw bytes. Direct record iteration requires no
parsing. Existing `extracted_document` objects are reused unchanged, so new
settings apply only to payloads that still need parsing. Missing
payloads and unsupported types produce no child documents. Other extraction
errors propagate to the caller.

## Supported Formats

| Family | Formats |
|---|---|
| Modern Office | `.docx`, `.docm`, `.xlsx`, `.xlsm`, `.xlsb`, `.pptx`, `.pptm` and template/show aliases |
| Legacy Office | `.doc`, `.dot`, `.xls`, `.xlt`, `.ppt`, `.pot`, `.pps`, `.rtf` |
| OpenDocument | `.odt`, `.ods`, `.odp`, `.odg`, `.odf`, `.ott`, `.ots`, `.otp` |
| Apple Pages | `.pages` (modern zipped IWA documents) |
| Apple Numbers | `.numbers` (zipped IWA spreadsheets with version 5 cells) |
| Apple Keynote | `.key` (zipped IWA and legacy APXL presentations) |
| Email | `.eml`, `.msg`, `.mbox` |
| Plain/data | `.txt`, `.md`, `.csv`, `.tsv`, `.json`, `.yaml`, `.yml`, `.xml`, `.log`, `.ini`, `.cfg`, `.conf`, `.properties` |
| Web/ebook | `.html`, `.htm`, `.mhtml`, `.mht`, `.epub` |
| Vector graphics | `.svg` |
| PDF | `.pdf` |
| Archives | `.zip`, `.tar`, `.7z`, `.tar.gz`, `.tgz`, `.tar.bz2`, `.tbz2`, `.tar.xz`, `.txz` |

See [doc/format-matrix.md](doc/format-matrix.md) for result cardinality and
unit behavior.

We tested Apple Numbers and Keynote extraction on macOS 26.x. Earlier
versions of macOS are untested and may not be supported.

### Numbers spreadsheets

Each sheet becomes a `sheet` unit with its name in `unit.title`. Sheet text
includes table names and tab-separated cell values. Each named table in
`unit.tables` preserves blank cells as `None`, dates as ISO strings, and
formula results as cached by Numbers. Error cells appear as `#ERROR!`.
The reader accepts up to 10 million cells per table.

For sheets with charts, `unit.properties["numbers.charts"]` contains cached
categories and named series with their values. Embedded images appear in
`unit.images` unless you pass `include_images=False`.

### Keynote presentations

For modern presentations, `metadata.language` records Keynote's creation
language, which can differ from the language of the slides. Look in
`metadata.properties` for the locale, theme, slide dimensions, document
identifiers, revision and build history under `key.*` names. Legacy APXL
files can also supply a title, author, subject and keywords. The extractor
leaves missing fields empty and keeps metadata when images are skipped.

Each slide contains visible text in stored object order, including grouped
shapes. Read `slide.annotation_text(kind="note")` for the presenter commentary
or `None` when the slide has no notes. Set `annotations_in_text=True` to append the
notes to `slide.text` and include them in `document.full_text`. Images inherited
from the layout have `image.properties["key.layout"]` set to `True`.
Use `include_images=False` to skip both slide and layout images. Keynote
tables and charts are outside the current extraction scope.

### SVG drawings

Read a standalone SVG with `read_file("drawing.svg")` or
`read_bytes(data, mime_type="image/svg+xml")`. Each drawing yields one document.
`full_text` lists labels in XML order, including inline spans, text on paths
and XHTML labels in `foreignObject`. The root `title`, `desc` and language
populate `metadata.title`, `metadata.subject` and `metadata.language`.

The extractor reads text directly from the markup. It skips unused definitions
and does not render CSS, expand `use` references, or recognize lettering drawn
as outlines or pixels. See the [sample drawings](sharepoint2text/tests/resources/svg).

## CLI

```bash
# List built-in file extensions and registered MIME types
sharepoint2text --list-formats

# Plain text
sharepoint2text --file document.docx

# Version-2 JSON; binary payloads omitted
sharepoint2text --file document.docx --json

# Group pages under one document envelope
sharepoint2text --file report.pdf --json-unit

# Only tables of contents, one JSON object per line
sharepoint2text --file report.pdf --toc --output contents.jsonl

# Render Markdown
sharepoint2text --file report.pdf --markdown --output report.md

# Retain successful documents and exit 1 if any selected file fails
sharepoint2text --folder ./docs --json --strict --output documents.json

# Include image and attachment payloads as base64
sharepoint2text --file report.pdf --json --include-binary

# Keep attachment bytes while skipping image extraction
sharepoint2text --folder ./docs --json --include-binary --no-images

# Folder extraction
sharepoint2text --folder ./docs --suffixes .docx,.pdf --output ./extracted/
```

With [`--json-unit`](doc/cli.md#unit-json), iterate over `document.units`
in each array item and read each page's `text`. Metadata, attachments and
tables of contents appear once per document. Unit mode omits the document
text override and flat EPUB navigation links. Use `--json` for all document
properties or [`--toc`](doc/cli.md#tables-of-contents) for the contents tree alone.

Choose an output directory outside the input folder. Mirrored output keeps
messages from one mailbox together and numbers colliding filenames such as
`report.txt` and `report.2.txt` in traversal order.

See [doc/cli.md](doc/cli.md) for the complete option reference.

## ZIP-Bomb Limits

See the [complete configuration example](#complete-configuration-with-raised-zip-limits)
for all five thresholds and how to reuse them for email attachments.

ZIP-based Office/OpenDocument files and archives are guarded by configurable
limits. Raise them only for a trusted input and only on that extraction call:

```python
from sharepoint2text import ExtractionOptions, ZipBombLimits, read_file

options = ExtractionOptions(
    zip_bomb_limits=ZipBombLimits(
        max_total_uncompressed_bytes=16 * 1024 * 1024 * 1024,
        max_single_uncompressed_bytes=4 * 1024 * 1024 * 1024,
        max_entry_compression_ratio=1500.0,
    ),
)

for document in read_file("large_trusted_export.zip", options=options):
    print(document.full_text)
```

The override applies only while that generator is actively extracting. It is
automatically reset before a result is yielded and after completion, failure,
or early generator closure, so later and concurrent calls keep the defaults.
Pass the same options to `read_bytes` or `read_folder`. Each selected file
gets an independent limit.

## SharePoint Integration

The extraction API works independently of SharePoint. The optional
`sharepoint_io` helper can download Microsoft Graph content and pass its bytes
to the same normalized API:

```python
import os

import sharepoint2text
from sharepoint2text.sharepoint_io import (
    EntraIDAppCredentials,
    SharePointRestClient,
)

credentials = EntraIDAppCredentials(
    tenant_id=os.environ["sp_tenant_id"],
    client_id=os.environ["sp_client_id"],
    client_secret=os.environ["sp_client_secret"],
)
client = SharePointRestClient(
    site_url=os.environ["sp_site_url"],
    credentials=credentials,
)

file_path = "Documents/report.pdf"
data = client.download_file_by_path(file_path)
for document in sharepoint2text.read_bytes(data, filename=file_path):
    print(document.full_text)
```

The client itself uses the Python standard library. The optional `.env` setup
helper additionally requires `python-dotenv`; it is included by the repository's
development dependency group but not by a normal package installation. See
[sharepoint2text/sharepoint_io/SETUP.md](sharepoint2text/sharepoint_io/SETUP.md)
for permission setup, environment configuration, and installation options.

## Operational Constraints

- Without OCR, scans can yield sparse or empty text and image-only pages
  yield no [structured tables](#extract-tables-from-a-pdf).
- Word-like formats generally cannot provide reliable page boundaries.
- Output is extraction-oriented, not layout-preserving rendering.
- Nested archives are skipped.
- Encrypted inputs raise extraction errors.
- Size and decompression safety limits remain enabled by default.

Set `include_images=False` when image content is unnecessary. Process
`document.units` incrementally when structure matters.

## Development Validation

Python 3.11 or newer is required for the library and development toolchain.

```bash
uv run pytest
uv run mypy .
uv run pre-commit run --all-files
```

## Manual Dependency Updates

Once the workflow is on the default branch, open **Actions → Update uv lock
dependencies → Run workflow** and select the default branch. The workflow upgrades
all packages in `uv.lock` within the constraints in `pyproject.toml`, validates the
result on Python 3.12, and opens or refreshes a single pull request against the
default branch. If there are no changes, no new pull request is created.

Enable **Settings → Actions → General → Workflow permissions → Allow GitHub
Actions to create and approve pull requests**. No additional secret is required.
Validation runs inside the update workflow because pull requests created with
`GITHUB_TOKEN` may not automatically trigger the usual CI workflows.

This manual workflow complements the scheduled Dependabot updates. To run
Dependabot itself immediately, use **Insights → Dependency graph → Dependabot →
Check for updates** for the uv ecosystem.

## Additional Documentation

- [doc/cli.md](doc/cli.md): CLI reference and JSON shape
- [doc/format-matrix.md](doc/format-matrix.md): behavior by format family
- [CONTRIBUTING.md](CONTRIBUTING.md): contributor workflow
- [CHANGELOG.md](CHANGELOG.md): release history

## License

Apache 2.0. See [LICENSE](LICENSE).

This project is not affiliated with, endorsed by, or sponsored by Microsoft.
