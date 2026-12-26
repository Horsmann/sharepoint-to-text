# Migrating from 3.0.0 to 3.1.0

**3.1.0 is a breaking release.** If you use Python, check how you pass
extraction settings and replace every `read_many` call with `read_folder`.
If you consume CLI output, check any code that assumes one `--json-unit`
result per page, slide, or sheet. These changes can affect
applications that normally accept any 3.x release.

Pin `sharepoint-to-text==3.0.0` until you can update and test your integration.
When 3.1.0 is available, upgrade the dependency and regenerate your lockfile.

```bash
uv add "sharepoint-to-text==3.1.0"
```

The Python import remains `import sharepoint2text as sp`. Readers still return
lazy iterators of `ExtractedDocument`. Single-file calls that use default
settings, such as `sp.read_file("report.pdf")`, need no syntax changes.

## Replace `read_many` with `read_folder`

Update imports as well as calls. There is no `read_many` alias, and
`read_folder` rejects both old selection keywords with `TypeError`.

| 3.0.0 | 3.1.0 |
|---|---|
| `sp.read_many("docs", extract_all_supported=True)` | `sp.read_folder("docs")` |
| `sp.read_many("docs", suffixes=[".pdf"])` | `sp.read_folder("docs", extensions=[".pdf"])` |

The default is recursive and selects all supported files. With
`force_plain_text=True` it selects every regular file. To restrict either
mode, pass a nonempty list such as `extensions=["PDF", ".docx", "tar.gz"]`.
Matching ignores case and the leading dot. A bare string raises `TypeError`.
An empty list or a blank extension raises `InvalidConfigurationError`.

The CLI keeps `--suffixes` (`-s`) for comma-separated filters. Omit the flag
to use the default selection. An empty value is an error.

## Move extraction settings into one object

In 3.0.0 the second argument to `read_file` set the input size limit in bytes.
The same settings could be repeated on other readers. In both examples,
`data` contains the bytes of a PDF.

```python
# 3.0.0
import sharepoint2text as sp

limit = 20 * 1024**2
files = sp.read_file("report.pdf", limit, ignore_images=True)
memory = sp.read_bytes(data, extension="pdf", max_file_size=limit, ignore_images=True)
folder = sp.read_many(
    "reports", [".pdf"], recursive=False, max_file_size=limit, ignore_images=True
)
```

In 3.1.0, the old positional size limit and individual extraction keywords
raise `TypeError`, even when you also pass `options=`. There is no compatibility
mode. Construct `ExtractionOptions` once and pass it by keyword. Keep
source hints and folder selection on the reader.

```python
# 3.1.0
import sharepoint2text as sp

options = sp.ExtractionOptions(max_file_size=20 * 1024**2, include_images=False)
files = sp.read_file("report.pdf", options=options)
memory = sp.read_bytes(data, extension="pdf", options=options)
folder = sp.read_folder("reports", extensions=[".pdf"], recursive=False, options=options)
```

| Where to pass the argument | Names |
|---|---|
| `ExtractionOptions(...)` | `max_file_size`, `include_images`, `force_plain_text`, `include_attachments`, `annotations_in_text`, `zip_bomb_limits`, and the new `archive_errors` and `pdf_decompression_limit` |
| `read_file(...)` | `path`, `options` |
| `read_bytes(...)` | `data`, `extension`, `mime_type`, optional new `filename`, `options` |
| `read_folder(...)` | `folder_path`, optional `extensions`, `recursive`, `on_file_result`, new `errors`, `options` |
| Attachment iterators | `recursive`, `max_depth`, `options` |

Rename these two keys before constructing the options object. The old
names raise `TypeError`.

| 3.0.0 reader argument | 3.1.0 option | Default behavior |
|---|---|---|
| `ignore_images=skip` | `include_images=not skip` | Extract images (`True`). |
| `extract_annotations=enabled` | `annotations_in_text=enabled` | Keep annotations out of text (`False`). |

For example, `ignore_images=True` becomes `include_images=False`. Structured
annotation records remain available with either setting. The CLI flags
`--no-images` and `--extract-annotations` are unchanged.

If a wrapper forwards `**kwargs`, split the extraction fields from the
reader arguments. For a dictionary containing only extraction settings, use
`sp.read_file(path, options=sp.ExtractionOptions(**settings))`. Keep output
choices such as `binary="base64"` on the serializer.

### Configure ZIP bomb limits

Move the former `zip_bomb_limits=` reader argument into `ExtractionOptions`.
This example allows up to 1,000 entries and 250 MiB of uncompressed data
per ZIP archive. Other ZIP checks keep their defaults.

```python
import sharepoint2text as sp

options = sp.ExtractionOptions(
    zip_bomb_limits=sp.ZipBombLimits(
        max_entries=1_000,
        max_total_uncompressed_bytes=250 * 1024**2,
    ),
)
for document in sp.read_file("export.zip", options=options):
    print(document.source.path)
```

Exceeding either limit raises `sp.ExtractionZipBombError`. To limit the
size of the input file itself, set `max_file_size` on `ExtractionOptions`.

### Change one setting or parse attachments

Options are immutable. Derive a configuration when one operation needs a
different setting. Explicit `False`, `0`, and `zip_bomb_limits=None` replace
the corresponding values. Other fields carry over.

```python
from dataclasses import replace

import sharepoint2text as sp

options = sp.ExtractionOptions(include_images=False, annotations_in_text=True)
with_images = replace(options, include_images=True)
message, = sp.read_file("message.eml", options=options)
for child in message.iter_attachment_documents(recursive=True, options=with_images):
    print(child.source.path, child.full_text)
```

Existing code that reads `message.attachments` still works. The new iterators
can parse raw attachments recursively. Pass options again when traversing
attachments because documents do not store the settings used to read them.
Keep `include_attachments=True` on the parent if you need the payloads.

### Separate input size from PDF decompression

In 3.0.0, increasing or disabling the input limit could also relax pypdf's
stream limits. In 3.1.0, `max_file_size=0` only disables the input check.
Leave `pdf_decompression_limit` unset to preserve the active pypdf limits.
If a trusted PDF requires a larger stream limit, set it separately in bytes.

```python
import sharepoint2text as sp

options = sp.ExtractionOptions(
    max_file_size=0,
    pdf_decompression_limit=128 * 1024**2,
)
documents = sp.read_file("report.pdf", options=options)
```

Only `pdf_decompression_limit=0` disables the PDF stream limits. Reserve
that setting for trusted inputs. The CLI's `-m 0` keeps PDF limits active.

### Check limits and failures

- Convert strings from environment variables or configuration files before
  constructing options. Flags require booleans and byte limits require
  integers. ZIP counts and sizes must be positive integers, and ratios
  must be finite positive numbers.
- If a file or `BytesIO` buffer grows after the reader call, the first
  iteration can now raise `sp.ExtractionFileTooLargeError`. Keep the input
  stable while reading.
- Replace a negative size limit with `0` if you intended to disable the input
  size check. A negative value now raises `sp.InvalidConfigurationError` when you
  construct the options. The default remains 100 MiB per input. ZIP limits
  are separate.
- Catch `sp.InvalidConfigurationError` for invalid configuration values.
  It remains a subclass of `ValueError`. Passing a non-string `binary` mode
  to a serializer now raises `TypeError`.
- For a single archive, `archive_errors="warn"` logs member failures and keeps
  going. Choose `"raise"` to stop immediately or `"raise_after"` to receive
  successful documents before the exception. Put the loop inside the
  `try` block to catch deferred errors.
- With `read_folder`, the `on_file_result` callback now receives a failed
  `BatchFileResult` for a partial archive even if `documents_extracted` is positive. Keep successful
  documents and inspect `result.error.failures` when `result.error` is an
  `sp.ArchiveExtractionError`. The default `errors="continue"` processes
  later files. With `archive_errors="raise"`, it stops just the damaged
  archive early. Use `errors="raise"` on `read_folder` to stop the entire batch
  on the first failure regardless of archive policy.

## Update CLI and JSON consumers

The CLI still accepts extraction flags such as `--no-images` and
`--max-file-size-mb`. Keep your existing shell flags.

**Change loops that consume `--json-unit`.** In 3.0.0 a three-page PDF yielded
three array elements, each containing a single unit. In 3.1.0 it yields one
element containing all three units. Code that only reads `units[0]` would
silently drop the other pages.

```bash
sharepoint2text --file report.pdf --json-unit --output units.json
```

```python
import json
from pathlib import Path
import sharepoint2text as sp

for envelope in json.loads(Path("units.json").read_text(encoding="utf-8")):
    document = sp.document_from_dict(envelope)
    for unit in document.units:
        print(document.source.path, unit.number, unit.text)
```

- Use `--json` if you need the stored whole-document text. Unit output omits
  the `document.full_text` and `epub.toc` properties and keeps metadata,
  attachments, and tables of contents once per document.
- Both output modes still use version 2 envelopes. Allow the new
  `tables_of_contents` field in strict JSON validators. The 3.1.0 decoder
  accepts older envelopes without it.
- Put folder output outside the input tree. Use a distinct output file for
  single-file reads. Mirrored exports can add numeric suffixes to avoid
  filename collisions.
- Both Python and CLI readers now skip symbolic links. If your input is
  itself a link, pass the target path explicitly. A linked root yields no
  documents in Python and exit status 1 in the CLI.
- For automated folder jobs, use `--strict` to return exit status 1 after
  writing successful results when any selected file or archive member fails.

## Check Markdown snapshots

Python and CLI Markdown exports now keep introductory text, section headings
and single-slide titles. Document titles at level zero render as `#` headings.
Remove any workaround that prepends these titles or introductions. Tables
still appear under `## Tables` after the text.

## Verify the upgrade

1. Run your type checker over readers and wrapper functions. Test an input
   just above your configured size limit.
2. Process an archive containing both a good and a broken document. Check
   the yielded documents and the callback error independently.
3. Compare unit counts on a multi-page document, including the final page.
   Refresh snapshots if your application relies on exact text or Markdown.
4. Check input links and export paths before running a full folder job.

See the [options reference](README.md#sharing-extraction-options), the
[CLI guide](doc/cli.md), and the [changelog](CHANGELOG.md) for details.
