# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [4.0.0] - 2026-12-26
### Breaking changes
- Replace `read_many` with `read_folder`. Omit the filter to read all
  supported files. Pass `extensions` instead of `suffixes` to narrow the
  selection. The `extract_all_supported` argument has been removed.
- Replace `ignore_images` with `include_images` and invert the value. Rename
  `extract_annotations` to `annotations_in_text`. Both behaviors keep their
  previous defaults.
- Input size limits no longer change PDF decompression limits. Use
  `ExtractionOptions(pdf_decompression_limit=...)` to set a per-stream byte
  limit. The default preserves the active pypdf settings.
- Extraction flags require booleans, and file and PDF limits require integer
  byte counts. ZIP thresholds must be positive and finite.
- Move extraction settings into `ExtractionOptions` and pass them through
  `options=`. Individual reader keywords and the positional file-size limit
  now raise `TypeError`. See the [3.0.0 to 4.0.0 migration guide](MIGRATION__3.0.0_to_4.0.0.md)
  for Python and CLI examples.
- [`--json-unit`](doc/cli.md#unit-json) now returns one envelope per document
  instead of one per unit. Iterate over all of `document.units` to read every
  page, slide or sheet. Metadata, attachments and tables of contents appear
  once per document. Unit mode omits `document.full_text` and `epub.toc`.

### Added
- Read modern Apple Pages documents from zipped `.pages` files (IWA) or
  `application/vnd.apple.pages` input. Extract body text, titles, the heading
  hierarchy, generated tables of contents, tables, cached chart data and
  embedded images. With `include_images=False`, image markers keep their
  positions in the text.
- Extract modern Apple Numbers (`.numbers`) workbooks with named tables,
  cached chart data and embedded images.
- Set `archive_errors` on `ExtractionOptions` for ZIP, TAR and 7z
  members. `"warn"` (default) logs and continues, `"raise"` stops at the first
  failure and `"raise_after"` raises after yielding all successful documents.
  All three modes raise if the archive itself is unreadable.
- Inspect `ArchiveExtractionError.failures` for an ordered sequence of
  `ArchiveMemberFailure` records with the member path, error type and message.
- Choose [`read_folder` batch error handling](README.md#batch-error-policy) with
  `errors="continue"` (default) or `errors="raise"`. Both log the file path
  and reason before invoking the result callback, at warning or error level
  respectively.
- Browse an `ExtractedDocument` through `pages`, `slides`, `sheets` and
  `sections`. Look up pages and slides by number with `get_page()` and
  `get_slide()`, or sheets by exact name with `get_sheet()`.
- Filter content with `iter_units(kind=...)` or follow the document structure
  with `iter_sections()`, `iter_headings()` and `iter_links()`.
- Access `document.images`, `document.tables` and `document.annotations` in
  document order. Check for content with `is_empty`, `has_images`, `has_tables`,
  `has_annotations` and `has_attachments`.
- Export an `ExtractedDocument` directly with `to_dict()`, `to_json()` or
  `to_markdown()`. Dictionary and JSON exports use the existing version 2
  schema and omit binary data unless you pass `binary="base64"`.
- Iterate over table rows with `Table.iter_rows()` or export them with
  `to_csv()`, `to_markdown()` or `to_dicts()`. `Table.headers` generates unique
  names for blank or duplicate headers. `to_dicts()` fills missing cells
  with `None` and supports headerless tables with `has_header=False`.
- Use [tables of contents](README.md#navigate-by-table-of-contents) as sequences
  of top-level entries with `len(toc)`, iteration, typed slices and reverse
  traversal. Empty tables now evaluate to false. Use
  `document.iter_toc_entries(recursive=True)` to visit nested entries across
  all tables of contents in reading order.
- Share [`ExtractionOptions`](README.md#sharing-extraction-options) across
  file, byte, folder and attachment reads. Both attachment iterators accept
  per-call settings for parsing raw payloads at every nesting level.
- Read [Apple Keynote presentations](README.md#keynote-presentations) from
  zipped `.key` files (IWA and legacy APXL) or `application/vnd.apple.keynote`
  input. Read presentation metadata, slide text, presenter notes and images
  from slides and their layouts. Use `annotations_in_text=True` to include
  notes in slide text.
- [Group annotations and read their text](README.md#annotations-speaker-notes-and-comments)
  on units and documents with `annotations_by_kind()` and `annotation_text()`.
  Filter `iter_annotations()` by annotation kind or owning unit kind.
- Extract [SVG labels and drawing metadata](README.md#svg-drawings) from
  `.svg` files and `image/svg+xml` input. Labels remain available with
  `include_images=False`, including inside archives.
- List built-in extensions and MIME types with
  [`sharepoint2text --list-formats`](doc/cli.md#supported-formats) or the
  Python functions `supported_extensions()` and `supported_mime_types()`.
- Export Markdown with `--markdown`.
- Export only [tables of contents](doc/cli.md#tables-of-contents) with
  `--toc`. Each table occupies one JSON line by default. Add `--json`
  to write an array.
- Folder exports report failed files and archive members on stderr and keep
  successful results. Use [`--strict`](doc/cli.md#batch-errors) to exit with
  status 1 after processing if any selected file or archive member failed.
- Pass `filename` to [`read_bytes()`](README.md#read-from-bytes) to preserve
  source paths, including archive member paths. An explicit `extension`
  overrides the filename suffix. An unknown suffix falls back to `mime_type`.
- Traverse [nested attachments](README.md#recursively-read-mail-attachments) with
  `iter_attachments(recursive=True)` or lazily extract supported documents
  with `iter_attachment_documents(recursive=True)`. Both iterators default
  to direct attachments and accept `max_depth` to limit recursive traversal
  to five levels by default.
- [Navigate by chapter and section](README.md#navigate-by-table-of-contents)
  through `ExtractedDocument.tables_of_contents`. Read generated tables of
  contents in DOCX, ODT and Pages, PDF bookmarks, and EPUB 3 navigation or EPUB 2
  NCX links. Manually typed contents lists alone do not create entries.
- Import `TableOfContents` and `TocEntry` from `sharepoint2text` to work with
  nested sections, page labels, section text and footnotes where available.
  EPUB also retains the flat `epub.toc` links.
- Version 2 JSON preserves tables of contents. Older version 2 documents
  without the field load with an empty list.
- [Extract tables from PDF pages](README.md#extract-tables-from-a-pdf)
  automatically using drawn borders or aligned text. Read rows, names and
  captions where available through `page.tables`, `document.iter_tables()` or
  [CLI JSON](doc/cli.md#pdf-tables). Detection works one page at a time
  and does not perform OCR on scans or screenshots.
- Read PPTX and PPTM speaker notes as slide annotations and traditional
  Excel and ODS comments as sheet annotations with A1 cell addresses.
  Use `annotations_in_text=True` or `--extract-annotations` to include
  notes and comments in extracted text.
- Report whether Excel sheets are hidden and read XLSB core metadata.

### Changed
- `read_folder()` now reports a partially extracted archive as one failed
  `BatchFileResult` with an `ArchiveExtractionError` in `error`. The default
  `errors="continue"` keeps successful documents and reports all member
  failures together. `errors="raise"` stops at the first failed member.
- Combine [`--include-binary` and `--no-images`](doc/cli.md#binary-payloads)
  to keep email attachment bytes while skipping image extraction in JSON output.
- Catch [`InvalidConfigurationError`](README.md#handling-configuration-errors)
  for invalid reader, attachment traversal and serialization settings. It
  remains a `ValueError` subclass. Non-string `binary` modes now raise `TypeError`.
- `ExtractionOptions` rejects negative
  [`max_file_size` values](README.md#file-size-limits) at construction with
  `InvalidConfigurationError`. Use `0` to disable the input-size check.
- Callers using the unreleased `slide.speaker_notes` property or
  `sharepoint2text.speaker_notes(unit)` helper should switch to
  `unit.annotation_text(kind="note", unit_kind="slide")`. The ordered annotation
  list and JSON schema are unchanged.
- ODP keeps comments out of slide text, table cells and presenter notes.
  Use `annotations_in_text=True` to append comments and notes to slide text.
- Mirrored CLI exports stream messages from each mailbox into one file
  without buffering the entire mailbox.
- [HTML and EPUB tables](README.md#extracted-tables) retain their own captions.
  Nested tables follow their parent without duplicating their contents
  in the parent cells.
- Markdown renders table captions and names, escapes backslashes and pipes
  in cells, and converts cell line breaks to `<br>`.
- PDF text, tables, image captions and tagged footnotes share a single
  parse of each page's content stream. The extractor reuses glyph
  measurements within a page and layout fonts across pages.
- DOCX and PPTX extraction uses less CPU and memory by skipping unused
  formatting and drawing geometry when building XML trees. `defusedxml`
  still checks the entire input.
- DOCX reuses table text when assembling sections for the table of contents.
  PPTX releases each slide's XML after processing unless the presentation
  references that slide more than once.
- XLSX and XLSM extraction pads rows only after finding the last populated
  column. Formatting far beyond the data no longer widens every row.
- XLS image extraction searches for image signatures before reading record
  headers, reducing CPU time on workbooks with few or no images.
- Extraction and SharePoint logs use structured fields for counts, request
  status and error types. Routine log messages omit file paths and SharePoint
  identifiers. Recoverable parsing failures and fallbacks now emit warnings.

### Fixed
- Preserve introductory text, section headings and single-slide titles in
  Markdown output. Tables still follow the document text.
- Wrap parser failures for corrupt Office, OpenDocument and EPUB packages in
  `ExtractionError` subclasses, preserving the original exception in `__cause__`.
  By default, `read_folder()` continues with the next file. The CLI reports
  the error without a traceback.
- Read each independent 7z stream at its own offset so later members return
  their own content even when earlier members are skipped.
- Preserve introductory text and headings in DOCX and DOCM `full_text` with
  `annotations_in_text=True`. Comments follow the complete document body
  and also appear at the end of the last unit.
- Protect input files from accidental overwrites through CLI `--output`,
  including symbolic links and hard links. [Folder exports](doc/cli.md#file-and-folder-destinations)
  require a destination outside the input folder. Recursive exports also
  reject destinations reachable through directory links in the input tree.
- Preserve existing CLI output when the input is missing or extraction
  produces no results.
- Preserve subdirectories for relative input paths and number colliding
  filenames in mirrored exports, such as `report.txt` and `report.2.txt`.
- Treat folder names such as `report[1]` literally in `read_folder` and the CLI.
- Remove `--jsonl` and `--jsonl-unit`. Use `--json` and `--json-unit` to
  read arrays of document envelopes.
- Read each SharePoint folder page once and follow drive pagination.
  Preserve drive-relative paths and correctly encode nested folder names
  containing spaces or special characters.
- Compare fractional seconds when filtering SharePoint files by creation
  or modification time.
- Match MIME hints case-insensitively and ignore parameters, including for
  DOCM, PPTM, XLSM and XLSB. Both `.docm` and `.dotm` files report `docm`.
- Keep Excel subjects separate from descriptions, use XLS sheet names as
  table names and leave missing author and date fields empty.
- Recover populated cells outside the declared range of XLSX and XLSM
  worksheets when the saved dimensions are out of date.
- Keep ODS comments separate from cell values and account for merged
  cells when determining column positions.
- Honor `annotations_in_text` for documents inside ZIP, TAR and 7z archives.
- Render HTML email bodies as readable text when no visible plain-text
  alternative exists. Preserve the original HTML in EML, MSG and MBOX.
- Preserve word boundaries across hard line breaks in HTML and EPUB tables.
- Restrict CSV and TSV delimiter detection to commas, semicolons, tabs and
  pipes so repeated letters and spaces no longer split single-column values.

### Security
- Recheck file and mutable buffer sizes when lazy extraction starts to catch
  inputs that grew beyond the configured size limit.
- `read_file()`, `read_folder()` and the CLI now skip symbolic links to files
  and directories, including broken links. Each skip logs the link path at
  `WARNING` level. Folder extraction continues with the remaining files.
  If the input itself is a symbolic link, the Python API returns an empty
  iterator and the CLI exits with status 1.

### Maintenance
- Add `fonttools>=4.69.1` as a runtime dependency for PDF font handling
  in `pypdf`.
- Consolidate PDF footnote and table-of-contents handling in `pdf_extractor.py`.
- Exclude `.agents/` and `.claude/` from package builds and correct the
  project version in `uv.lock` to match 3.0.0.
- Update GitHub Actions to `astral-sh/setup-uv` 10.4.2 and
  `peter-evans/create-pull-request` 8.1.4.

## [3.0.0] - 2026-12-13
For upgrade instructions, see
[Migrating from 2.0.0 to 3.0.0](MIGRATION__2.0.0_to_3.0.0.md).

### Changed
- Major release - requiring now at least Python 3.11 or newer.

### Security
- Update locked filelock to a patched release.
- Remove Semgrep from development dependencies: it is not used by repository
  automation and pins vulnerable MCP and wcmatch releases. Resolve dependencies
  normally without overrides.

### Added
- Python 3.15 support, including package metadata and GitHub
  Actions test and type-check matrices.

## [Released]

## [2.0.2] - 2026-12-13
- Added compatibility (and require) PyPdf 7+, <8 now
- Updated dependencies

## [2.0.1] - 2026-10-03
Updated package dependencies to latest and greatest

## [2.0.0] - 2026-08-23
For upgrade instructions, see
[Migrating from 1.2 to 2.0](MIGRATION__1.2_to_2.0.md).

### Changed
- Replace all format-specific public extraction records with eight slotted,
  format-neutral dataclasses headed by `ExtractedDocument`.
- Make `read_file`, `read_bytes`, and `read_many` return normalized documents
  for every supported format.
- Make CLI JSON output use the deterministic, explicitly versioned v2 schema.
- Preserve all yielded documents in mirrored folder output and all parent-level
  records in self-contained `--json-unit` envelopes.
- Report extraction failures as concise CLI errors instead of tracebacks.

### Added
- Add optional structured per-file success/error reporting to `read_many`
  through `BatchFileResult` and the streaming `on_file_result` callback.
- Add centralized dict/JSON codecs with opt-in base64 payloads, bounded binary
  decoding, and schema validation.
- Add Markdown rendering for normalized documents.
- Add isolated per-call `zip_bomb_limits` configuration to `read_file`,
  `read_bytes`, and `read_many`.
- Add `--zip-bomb-limit-multiplier` to uniformly relax or disable CLI ZIP-bomb
  limits for trusted input.
- Add `--include-binary` as the CLI option for image and attachment payloads.

### Removed
- Remove the former `--include-images` CLI option.
- Remove the format-specific result types, direct format-reader exports,
  conversion adapters, class-name-based serialization, and their module paths.
- Remove the process-wide `get_zip_bomb_limits`, `set_zip_bomb_limits`, and
  `reset_zip_bomb_limits` helpers.

## [1.2.1] - 2026-08-22
- Dependencies updated to latest version
- Require `pyxlsb` for row-accurate `.xlsb` extraction instead of silently
  falling back to an incomplete shared-string representation
- Remove the unimplemented `enable_parallel` archive extraction option
- Allow `read_many(..., extract_all_supported=True, force_plain_text=True)` to
  process files with unknown extensions as plain text
- Remove README links to documentation files that do not exist
- Document the minimal `EmailContent` attachment check and extraction iterator
- Extract and recursively expose MIME attachments from `.mbox` messages

## [1.2.0] - 2026-07-15
### Added
- Expose zip bomb limit configuration
- Updated Readme
### Bugfix
- Fixed dropping paragraph separators - First contribution by @manishkhanal1989 (https://github.com/Horsmann/sharepoint-to-text/pull/58)

## [1.1.11] - 2026-04-15
### Bugfix
- Removed timeout functionality which requires a main thread

## [1.1.1] - 2026-04-04
### Added
- The heading / chapter / section are now extracted for .docx/.doc files
- A heuristic attempts to capture slide titles for open/legacy-ms formats

## [1.1.0] - 2026-04-04
### Added
- **Enhanced CLI JSON output with metadata**
  - `--json-unit` output now includes `unit_metadata` and `file_metadata` for each unit
  - Unit metadata contains unit-specific information (page/slide number, heading path, etc.)
  - File metadata contains file-level information (filename, author, creation date, etc.)

- CSV reader added to treat csv like tables
- Allow a `get_full_markdown()` export
- `pycryptodome` is no longer optional
- **New `read_many()` API** for batch extraction from folders
  - Extract files by suffix filter (e.g., `[".docx", ".pdf"]`)
  - Extract all supported formats with `extract_all_supported=True`
  - Recursive or non-recursive folder traversal
  - Continues processing on errors with warning logs
- **CLI folder extraction** with new `--folder` / `-d` switch
  - Extract all supported files from a folder recursively
  - Filter by file type with `--suffixes` / `-s` (e.g., `--suffixes .docx,.pdf`)
  - Control recursion with `--no-recursive`
  - **Folder output support**: `--output /folder/` writes each file separately, mirroring input structure
- **Comprehensive CLI documentation** in `doc/cli.md`
- **`InvalidConfigurationError`** exception for conflicting API options
- **`ExtractionPathTraversalError`** exception for archive security
- **Enhanced path traversal protection** in archive extraction
  - Cross-platform detection (Unix and Windows paths)
  - Comprehensive test coverage for ZIP, TAR, and 7z archives


### Improvements
- Prevent XML External Entity attacks for .xml-based formats
- Archive extraction respects ignore_images flag now
- Minor speed-tweaks

### Security
- Improved archive path traversal detection to handle Windows-style paths on Unix systems
- Added unit tests for path traversal attack vectors

## [1.0.0] - 2026-02-21
### Added
- **Support for .xlsb files**

### Improvements
- **Export the exceptions under parsing package**
- **Removed generic Exception handling**
- **Fixed typing annotations**
- **CLI: Export email attachments**
- **CLI: Added shorthand commands**

## [0.9.0] - 2026-02-02
### Added
- **Image extraction support** (opt-in via `--extract-images` flag) for extracting embedded images from documents.
- **PDF table removal option** (`--no-tables`) to exclude tables from PDF extraction.
- **Support for additional plain text file types**: `.xml`, `.yaml`, `.yml`, `.ini`, `.cfg`, `.conf`, `.log`, `.properties`.
- **CLI `--output` parameter** to specify output file path instead of stdout.

### Changed
- Image extraction is now an **opt-in feature** (disabled by default) rather than enabled by default.
- Harmonized variable names across data types for consistency.

## [0.8.1] - 2026-01-10
### Fixed
- **Pinned the PDF extraction dependency to `>=6.5,<6.6`** to avoid a regression introduced in a recent upstream release.

### Added
- **Support for OpenOffice formats**:
  - `.odg` (Drawings)
  - `.odf` (Formulas)
- **Support for additional template/version variants** of already supported file formats that were previously rejected.
- **Support for 7-Zip archives** (`.7z`).

## [0.8.0] - 2026-01-04
- Added sharepoint connector to read files from a Sharepoint via MS Graph API
- Added instructions how to configure/add needed permissions for this to work
- Added support for .zip/.tar archives for supported file types

## [0.7.0] - 2026-01-03
- New `sharepoint2text` CLI entry point with JSON (`--json`) and unit-level JSON (`--json-unit`) output, plus optional base64 binary payloads via `--binary`.
- Standardized unit processing across formats (including heading-based units for DOCX) to support chunked extraction and per-unit metadata workflows.
- Extractor refactors for modern/legacy Office and OpenDocument formats improve text/table/image consistency and shared image handling utilities.
- PDF decryption enhancements add AES fallback support, optional `pdf-crypto` acceleration, and clearer encryption errors for protected files.
- ZIP bomb mitigation for ZIP-based formats (OOXML/ODF) introduces `ExtractionZipBombError` safeguards.
- File routing now prefers extensions before MIME types for more deterministic extractor selection.
- Packaging/dev workflow updates: version sourced from `pyproject.toml`, `py.typed` restored, uv/pre-commit adoption, and refreshed docs/tests.

PRs
- Allow calling the tool from the CLI (#17)
- added --json switch to cli tool (#18)
- Feature/extractor refactoring (#19)
- use file-ending as primary routing mechanism and fallback to mime type (#20)
- Feature/cli extension (#21)
- Feature/zip bomb mitigation (#22)
- Feature/docx iteration (#23)
- Feature/refined iterate unit (#24)
- Feature/unit processing (#25)
- Feature/pdf decryption (#26)

## [0.6.0] - 2026-01-01
- 0.6.0 focuses on reliability and richer extraction coverage: core data types and interfaces now capture tables, images, and formula output more consistently across formats, and extractor behavior has been tightened with broader fixtures and tests to validate real-world edge cases.
- Email handling expands beyond bodies to include binary attachment extraction and downstream processing; attachments now carry MIME metadata, support checks, and can be iterated through the same extractor pipeline when supported.
- A dedicated encryption detection layer now prevents unsupported protected files from being partially parsed, with a consistent exception raised across PDF, modern OOXML, ODF, and legacy Office formats.
- Parser internals for document formats (PDF, DOCX, PPTX, XLSX, ODT/ODS/ODP, legacy DOC) received upgrades to improve table/image handling, formula parsing (OMML-to-LaTeX), and metadata consistency.
- XML handling is hardened to avoid unsafe entity expansion in supported formats.
- PPTX extraction now includes table parsing, and legacy Office formats gained image extraction across PPT/XLS/DOC.
- JSON (de)serialization was added for structured extractor outputs, with image metadata included and test coverage for serialization/deserialization.
- Refactoring and typing fixes improved interface consistency, and email body extraction now strips HTML more reliably.
- Documentation refreshes (README + docstrings) capture the updated behavior and usage.
- Tests now cover JSON conversion paths and image metadata serialization to guard regression risk.

PRs
- Feature/separated formula parser (#5)
- Feature/image context (#6)
- Feature/table interface (#7)
- Feature/interface polishing (#8)
- Feature/msg support attachment extraction (#9)
- Feature/encryption detection (#10)
- Feature/refactoring (#11)
- Added a serialization to json (#12)
- Added a deserialization (#13)
- Feature/legacy image extraction (#14)
- Feature/pptx tables (#15)
- Feature/security xml (#16)

## [0.5.0] - 2025-12-29
- Added support for open office file formats
- Reduced dependency footprint
- Re-implemented modern .docx and .pptx extraction

## [0.4.1] - 2025-12-28
- Added support for .html files

## [0.4.0] - 2025-12-28
- Dropped Pandas/Numpy dependencies for reading Excel documents
- legacy .xls is read directly via `xlrd`
- modern .xlsx is now read via `openpyxl`
- Cut dependency foot-print in half

## [0.3.0] - 2025-12-28
- Added support for .rtf files
- Added support for .md files
- throw custom exception when not supported files are encounted instead of RunTimException
- .docx and .pptx have no formula parsing capabilities which aims at re-constructing latex-styled formulas from found formulas

## [0.2.0] - 2025-12-27

### Added
- Added support for email file formats
- All extractors are now generators
- Some email formats may contain multiple email entries


## [0.1.1] - 2025-12-25

### Added

- Initial public release
- Text extraction support for modern Office formats:
  - Word documents (.docx)
  - Excel spreadsheets (.xlsx)
  - PowerPoint presentations (.pptx)
- Text extraction support for legacy Office formats:
  - Word 97-2003 documents (.doc)
  - Excel 97-2003 spreadsheets (.xls)
  - PowerPoint 97-2003 presentations (.ppt)
- PDF document text extraction (.pdf)
- Plain text file support (.txt, .json, .csv, .tsv)
- Router module for automatic file type detection
- Comprehensive metadata extraction for all supported formats
- Image extraction from PDFs and PowerPoint presentations
