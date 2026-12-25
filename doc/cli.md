# Command Line Interface

The `sharepoint2text` command extracts one file or a folder as plain text
by default. It also writes Markdown, JSON arrays, and JSON Lines. Document
and unit exports use the version-2 schema. Use `--toc` to export just the
tables of contents.

## Quick Start

```bash
sharepoint2text --file document.docx
sharepoint2text --file document.docx --json
sharepoint2text --file report.pdf --json-unit
sharepoint2text --file report.pdf --toc
sharepoint2text --folder ./docs --suffixes .docx,.pdf
```

## Supported formats

Run `sharepoint2text --list-formats` without a file or folder to print the
built-in extensions to stdout. Each line groups equivalent extensions, with
registered MIME types indented below them. For example, `.doc` and `.dot`
share the `application/msword` mapping. The list includes compound suffixes
such as `.tar.gz` and excludes platform-specific MIME guesses.

## Input

Extraction requires exactly one input source.

```bash
# Single file
sharepoint2text --file /path/to/document.pdf
sharepoint2text -f /path/to/document.pdf

# Recursive folder extraction
sharepoint2text --folder /path/to/documents

# Top-level folder only
sharepoint2text --folder /path/to/documents --no-recursive

# Filter folder input
sharepoint2text --folder /path/to/documents --suffixes .docx,.pdf,.txt
```

Suffixes can be written with or without a leading dot.

The CLI skips symbolic links, including broken links, and logs a warning
with the link path. Folder extraction continues with the remaining files.
If the path supplied to `--file` or `--folder` is itself a symbolic link,
the command exits with status 1.

## Output

### Plain text

```bash
sharepoint2text --file document.docx
sharepoint2text --folder ./docs --output combined.txt
```

Multiple documents are separated by a blank line.

### Markdown

```bash
sharepoint2text --file report.docx --markdown --output report.md
```

This uses the Python `render_markdown` renderer. Each document includes
its unit text followed by its tables. A blank line separates documents.

### Annotations

Use `--extract-annotations` (`-a`) to include supported comments and presenter
notes in plain text and Markdown. The option also applies inside archives.

```bash
sharepoint2text --file presentation.odp --extract-annotations
sharepoint2text --file presentation.odp -a --markdown
sharepoint2text --file presentation.odp --json-unit
```

The last command keeps comments and notes separate from slide text. All JSON
and JSON Lines modes include the records in `document.units[].annotations`
by default. Adding `-a` also puts supported comments and notes in the unit's
`text`. **Omitting `-a` does not remove private notes from JSON.** See
[annotation handling by format](../README.md#which-annotations-appear-in-text)
for exceptions such as legacy PPT and for spreadsheet cell addresses.

### Document JSON

```bash
sharepoint2text --file document.docx --json
sharepoint2text -f document.docx -j
```

The output is always an array. Each item is a version-2 envelope:

```json
[
  {
    "schema": "sharepoint2text.extraction",
    "version": 2,
    "document": {
      "format": "docx",
      "tables_of_contents": [],
      "source": {
        "filename": "document.docx",
        "extension": ".docx",
        "path": "/path/to/document.docx"
      },
      "metadata": {"keywords": [], "properties": {}},
      "units": [],
      "attachments": [],
      "properties": {}
    }
  }
]
```

### Unit JSON

```bash
sharepoint2text --file presentation.pptx --json-unit
sharepoint2text -f spreadsheet.xlsx -u
```

Each version-2 envelope contains exactly one item in `document.units`.
After decoding an envelope, `document.full_text` comes from that unit alone,
even for formats that normally store the whole document's text separately.
The unit retains its images, tables and annotations. Each envelope also
keeps the source, document metadata and attachments. Both unit modes leave
`document.tables_of_contents` empty and omit the flat `epub.toc` links.
This avoids repeating entire chapters in every unit. A printed contents
page still has its own page text.

### JSON Lines

```bash
sharepoint2text --folder ./docs --jsonl --output documents.jsonl
sharepoint2text --file slides.pptx --jsonl-unit --output slides.jsonl
```

`--jsonl` writes one compact document envelope per line. `--jsonl-unit`
writes one envelope per content unit with the same unit-local text as
`--json-unit`. Each line is a complete JSON object, so a reader can decode
it immediately with `sharepoint2text.document_from_json(line)`.

For a PDF, each line of `--jsonl-unit` contains one page. To keep only
the page number and text, pipe the output through [jq](https://jqlang.org/).

```bash
sharepoint2text --file report.pdf --no-images --jsonl-unit |
  jq -c '.document.units[0] | {page: .number, text}'
```

### Tables of contents

```bash
sharepoint2text --file report.pdf --toc --output contents.jsonl
sharepoint2text --file report.pdf --toc --json --output contents.json
```

`--toc` writes one JSON object per [table of contents](../README.md#navigate-by-table-of-contents)
in document order. Each line contains only the table's `name` and `entries`.
Entries retain nested `sections`, page labels, section text and footnotes.
Chapter text can include its subsections. For the text of each PDF page
exactly once, use `--jsonl-unit`.

The default is JSON Lines, equivalent to `--toc --jsonl`. A document without
a table produces no lines. With `--toc --json`, the result is an array,
empty (`[]`) when there are no tables. Use `--json` or `--jsonl` alone to
keep tables of contents alongside the full document and its source metadata.

### PDF tables

Use `--json` for the whole PDF or `--json-unit` for one envelope per page.
Both include detected tables in `document.units[].tables`. Plain text
doesn't preserve cell boundaries.

Pipe the output through [jq](https://jqlang.org/) to print one JSON object
per table with its page number.

```bash
sharepoint2text --file report.pdf --json-unit |
  jq -c '.[].document.units[] | {page: .number, table: .tables[]}'
```

For [sample.pdf](../sharepoint2text/tests/resources/pdf/sample.pdf), the
second page has no tables, so the command prints only the first page's table.

```json
{"page":1,"table":{"rows":[["C1","C2"],["R1","V1"],["R2","V2"]],"properties":{}}}
```

Table detection works with `--no-images` too. Including image data does
not enable OCR. See [PDF table detection and its limits](../README.md#extract-tables-from-a-pdf).

### Binary payloads

Binary data is omitted by default. Use `--include-binary` to encode extracted
images and email attachments as base64.

```bash
sharepoint2text --file report.pdf --json --include-binary
sharepoint2text -f report.pdf -u -i
```

`--include-binary` requires `--json`, `--json-unit`, `--jsonl`, or `--jsonl-unit`.

Combine it with `--no-images` to skip image extraction while retaining
attachment bytes. This removes image records from the output. Files attached
to emails keep their original bytes, even when the attachment is an image.

```bash
sharepoint2text --folder ./docs --jsonl --include-binary --no-images
```

### File and folder destinations

```bash
# One output file
sharepoint2text --file document.docx --output result.txt
sharepoint2text --folder ./docs --json --output results.json

# Mirror input paths below an output folder
sharepoint2text --folder /input/docs --output /output/extracted/
```

With `--file`, choose an output file distinct from the input. With `--folder`,
put both combined files and mirrored directories outside the input folder,
even with `--no-recursive` or `--suffixes`. For example, use
`--folder ./docs --output ./extracted`.

The CLI checks symbolic links and hard links to input files. Recursive
exports also reject destinations reachable through directory links in the
input tree, even though extraction skips those links. A conflict
prints an error to stderr and exits with code 1. Mirrored files are checked
individually, so earlier exports can remain if a later path conflicts.
Existing output files unrelated to the inputs can still be replaced.

For folder input:

- an existing output directory produces one file per input;
- a new extensionless output path is created as a directory;
- an output path with an extension combines all results in one file.

Per-file output uses `.txt` for plain text, `.md` for Markdown, `.json` for JSON
arrays, and `.jsonl` for both JSON Lines modes.
When several sources map to the same output in one run, the CLI numbers
later files in traversal order. For example, `report.md` and `report.txt`
produce `report.txt` and `report.2.txt`. Check the paths printed to stderr
to see which source produced each file. Traversal order can vary between runs.
All messages from an `.mbox` mailbox stay together in one file.

## Batch errors

```bash
sharepoint2text --folder ./docs --strict --jsonl --output documents.jsonl
```

If a selected file fails, the CLI prints its path and the error to stderr
and continues processing other files. By default, a batch with successful
results exits with code 0. With `--strict`, any selected file failure makes
the exit code 1 after the output is written. Successful results remain
available in either mode. Files excluded by the selection criteria do
not count as failures. A batch that produces no results exits with code 1.

## Attachments

Image metadata, including available width, height, and width-to-height ratio, is
included by default even though image byte payloads are omitted unless
`--include-binary` is set. Email attachment records follow the same payload
rule. Omit attachment records entirely
with:

```bash
sharepoint2text --file message.eml --no-attachments
sharepoint2text -f message.msg -n
```

## Size Limits

The default maximum input size is 100 MiB:

```bash
sharepoint2text --file large.pdf --max-file-size-mb 50
sharepoint2text -f large.pdf -m 200
sharepoint2text --file trusted.pdf --max-file-size-mb 0
```

Zero disables the file-size check. Archive decompression protections remain
separate.

## ZIP-Bomb Limits

For a trusted ZIP, Office, or OpenDocument file that exceeds the default
ZIP-bomb thresholds, multiply every default threshold by the same whole number:

```bash
sharepoint2text --file trusted-export.zip --zip-bomb-limit-multiplier 2
```

The multiplier must be an integer from `2` through `10`. To disable ZIP-bomb
checks entirely for trusted input, use the literal value `none`:

```bash
sharepoint2text --file trusted-export.zip --zip-bomb-limit-multiplier none
```

Omitting the option preserves the default protections. Disabling them can allow
a malicious archive to exhaust memory or disk resources.

## Option Reference

| Option | Short | Description |
|---|---|---|
| `--list-formats` | | List built-in extensions and MIME mappings and exit |
| `--file FILE` | `-f` | Extract one file |
| `--folder FOLDER` | `-d` | Extract a folder recursively |
| `--suffixes LIST` | `-s` | Filter folder input with comma-separated suffixes |
| `--strict` | | Exit 1 after a batch if a selected file failed |
| `--no-recursive` | | Inspect only the folder's top level |
| `--output PATH` | `-o` | Write combined output or mirror into a directory |
| `--markdown` | | Render Markdown with tables |
| `--jsonl` | | Emit one document envelope per line |
| `--jsonl-unit` | | Emit one content unit envelope per line |
| `--json` | `-j` | Emit version-2 document envelopes |
| `--json-unit` | `-u` | Emit one version-2 envelope per unit |
| `--toc` | | Emit only tables of contents, one per line by default |
| `--include-binary` | `-i` | Encode image and attachment payloads as base64 |
| `--no-images` | | Skip image extraction entirely |
| `--no-attachments` | `-n` | Omit email attachment records and payloads |
| `--extract-annotations` | `-a` | Include supported comments, speaker notes and spreadsheet notes in text, including inside archives |
| `--force-plain-text` | | Treat input as plain text regardless of detection |
| `--max-file-size-mb N` | `-m` | Maximum input size; default 100, zero disables |
| `--zip-bomb-limit-multiplier N` | `--zblm` | Multiply all ZIP-bomb limits by 2..10; `none` disables |
| `--version` | `-v` | Print the installed version |
| `--help` | `-h` | Show command help |

`--suffixes`, `--strict`, and `--no-recursive` require folder input. Choose
at most one of `--markdown`, `--json`, `--json-unit`, `--jsonl`, and `--jsonl-unit`.
`--toc` conflicts with `--json-unit` (`-u`), `--jsonl-unit`, and `--markdown`.

## Exit Codes

| Code | Meaning |
|---:|---|
| `0` | Extraction succeeded |
| `1` | Arguments, validation, I/O, extraction, or serialization failed |
| `2` | Command syntax could not be parsed by `argparse` |

Errors are written to stderr. Folder extraction logs individual skipped files
and continues when possible. File extraction errors are reported without a
Python traceback.

## Related Documentation

- [README.md](../README.md) — normalized Python API
- [format-matrix.md](format-matrix.md) — format behavior and caveats
