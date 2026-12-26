# Format Matrix

Every row below produces `ExtractedDocument`; differences are represented by
`format`, unit `kind`, metadata, annotations, and namespaced properties.

| Format family | Example extensions | Typical documents yielded | Unit shape | Notes |
|---|---|---:|---|---|
| Word-like documents | `.docx`, `.docm`, `.doc`, `.odt`, `.rtf`, `.txt`, `.md`, `.json` | 1 | Document or section units | Macro-enabled Word documents report `format="docm"` |
| Spreadsheets | `.xlsx`, `.xls`, `.xlsb`, `.xlsm`, `.ods` | 1 | One `sheet` unit per sheet | Sheet names use `unit.title`. Cell comments use A1 targets |
| Apple Pages | `.pages` | 1 | One `document` unit | Titles, outline, tables of contents, version 5 tables, cached charts and embedded images |
| Apple Numbers | `.numbers` | 1 | One `sheet` unit per sheet | Named tables, cached chart data and embedded images |
| Presentations | `.pptx`, `.ppt`, `.pptm`, `.odp`, `.key` | 1 | One `slide` unit per slide | Speaker notes use `kind="note"` in slide annotations |
| PDF | `.pdf` | 1 | One `page` unit per page | [Ruled and borderless tables](../README.md#extract-tables-from-a-pdf) from positioned text, no OCR |
| Email | `.eml`, `.msg` | 1 | One `message` unit | Attachment records use `document.attachments` |
| Mailbox | `.mbox` | Many | One `message` unit per yielded document | Iterate the result generator |
| HTML-like | `.html`, `.htm`, `.mhtml`, `.mht` | 1 | Usually one document unit | HTML [tables](../README.md#extracted-tables) retain captions and nested tables appear separately |
| [SVG](../README.md#svg-drawings) | `.svg` | 1 | One `document` unit | Labels in XML order. Drawings without labels yield empty text |
| Ebook | `.epub` | 1 | `chapter` units | Reading order follows the spine. EPUB 3 navigation and EPUB 2 NCX populate `tables_of_contents`. Nested tables retain their own captions |
| Archives | `.zip`, `.tar`, `.7z`, `.tgz`, `.tbz2`, `.txz` | Many | Depends on member format | Nested archives are skipped |

## Common Operations

To keep each record with its page, slide, or sheet, see
[Access tables, images, and annotations on a unit](../README.md#access-tables-images-and-annotations-on-a-unit).

```python
document.full_text
document.source.filename
document.metadata.title

for unit in document.units:
    print(unit.kind, unit.number, unit.text)

for image in document.iter_images():
    consume(image.data or b"")

for table in document.iter_tables():
    print(table.rows)
```

All images, tables, and annotations belong to units. Use the iterator methods
`document.iter_images()`, `document.iter_tables()`, and `document.iter_annotations()`
to traverse all records across all units in document order.

Use [annotation queries](../README.md#annotations-speaker-notes-and-comments)
on a unit or document. `annotations_by_kind()` groups records,
`iter_annotations(kind="comment")` yields individual comments, and
`annotation_text(kind="note", unit_kind="slide")` joins presenter notes.

## Tables of Contents

DOCX and ODT expose generated tables of contents, PDF exposes its bookmark
outline and EPUB exposes authored navigation through
[`document.tables_of_contents`](../README.md#navigate-by-table-of-contents).
Manually typed contents lists alone produce no entries. Use `document.iter_tables()`
for tables of rows and cells.

## Attachments and Archives

- Email attachment records are in `document.attachments`.
- `include_attachments=False` omits attachment records and payloads.
- `.mbox` yields one normalized document per message.
- Archives yield one normalized document per supported member.
- Archive member paths are retained in `document.source.path`.
- Zip-bomb and path-traversal protections apply.

## Caveats

- Image-only PDFs often have little or no text because OCR is not included.
- Password-protected PDFs raise `ExtractionFileEncryptedError`.
- Binary legacy Office files are less predictable than OOXML and may raise
  `ExtractionLegacyMicrosoftParsingError`.
- `force_plain_text=True` can route unknown text-based extensions through the
  plain-text extractor.
