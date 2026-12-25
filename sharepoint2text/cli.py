from __future__ import annotations

import argparse
import itertools
import json
import logging
import os
import sys
from contextlib import nullcontext
from dataclasses import dataclass, replace
from functools import cached_property
from pathlib import Path
from typing import Iterator, Sequence, TextIO

import sharepoint2text
from sharepoint2text._api import _iter_folder_files, _skip_symbolic_link
from sharepoint2text._api import logger as _api_logger
from sharepoint2text.parsing.extractors.util.zip_bomb import (
    _ZIP_BOMB_CHECKS_DISABLED,
    DEFAULT_ZIP_BOMB_LIMITS,
    ZipBombLimits,
)
from sharepoint2text.parsing.mime_types import MIME_TYPE_MAPPING
from sharepoint2text.parsing.models import (
    BinaryMode,
    ContentUnit,
    ExtractedDocument,
    JsonValue,
    document_to_dict,
)
from sharepoint2text.parsing.models.codec import _toc_to_dict
from sharepoint2text.parsing.router import (
    _COMPOUND_EXTENSIONS,
    _EXTENSION_ALIASES,
    _EXTRACTOR_REGISTRY,
)

logger = logging.getLogger(__name__)
# Keep the default CLI diagnostic on stderr when no application handler exists.
logger.addHandler(logging.NullHandler())

_MIN_ZIP_BOMB_LIMIT_MULTIPLIER = 2
_MAX_ZIP_BOMB_LIMIT_MULTIPLIER = 10
_DEFAULT_ZIP_BOMB_LIMIT_MULTIPLIER = 1
_DISABLED_ZIP_BOMB_LIMIT_VALUE = "none"

_CLI_DESCRIPTION = """\
Extract normalized text and structure from supported files.

Choose one input source or use --list-formats. Plain text is written by
default. Choose Markdown, JSON or JSON Lines. Use --toc to write only
tables of contents."""

_CLI_EPILOG = """\
examples:
  sharepoint2text --list-formats
  sharepoint2text --file report.pdf
  sharepoint2text --file report.pdf --toc --output contents.jsonl
  sharepoint2text --file report.pdf --json --include-binary
  sharepoint2text --folder ./documents --suffixes .docx,.pdf
  sharepoint2text --folder ./documents --output ./extracted

Use --output with a file path to combine results, or with a directory path to
write .txt, .md, .json or .jsonl files while preserving subdirectories."""


def _parse_zip_bomb_limit_multiplier(value: str) -> int | None:
    """Parse a ZIP-bomb limit multiplier supplied on the command line.

    Args:
        value: Integer text from 2 through 10, or ``none`` to disable checks.

    Returns:
        The validated multiplier, or ``None`` when checks should be disabled.

    Raises:
        argparse.ArgumentTypeError: If the value is outside the accepted forms.
    """
    if value.casefold() == _DISABLED_ZIP_BOMB_LIMIT_VALUE:
        return None

    try:
        multiplier = int(value)
    except ValueError as exc:
        raise argparse.ArgumentTypeError(
            "must be a whole integer from 2 through 10, or 'none'"
        ) from exc

    if not (
        _MIN_ZIP_BOMB_LIMIT_MULTIPLIER <= multiplier <= _MAX_ZIP_BOMB_LIMIT_MULTIPLIER
    ):
        raise argparse.ArgumentTypeError(
            "must be a whole integer from 2 through 10, or 'none'"
        )
    return multiplier


def _build_zip_bomb_limits(multiplier: int | None) -> ZipBombLimits:
    """Build the CLI's uniformly scaled ZIP-bomb limits.

    Args:
        multiplier: Scale factor, or ``None`` to disable ZIP-bomb checks.

    Returns:
        Default limits with every threshold multiplied, or the internal
        disabled-checks marker.
    """
    if multiplier is None:
        return _ZIP_BOMB_CHECKS_DISABLED

    defaults = DEFAULT_ZIP_BOMB_LIMITS
    return ZipBombLimits(
        max_entries=defaults.max_entries * multiplier,
        max_total_uncompressed_bytes=(
            defaults.max_total_uncompressed_bytes * multiplier
        ),
        max_single_uncompressed_bytes=(
            defaults.max_single_uncompressed_bytes * multiplier
        ),
        max_total_compression_ratio=(defaults.max_total_compression_ratio * multiplier),
        max_entry_compression_ratio=(defaults.max_entry_compression_ratio * multiplier),
    )


def _build_parser() -> argparse.ArgumentParser:
    """Build the command-line argument parser.

    Returns:
        Parser containing every supported CLI option and its help text.
    """
    parser = argparse.ArgumentParser(
        prog="sharepoint2text",
        description=_CLI_DESCRIPTION,
        epilog=_CLI_EPILOG,
        formatter_class=argparse.RawDescriptionHelpFormatter,
        add_help=False,
    )
    _add_general_arguments(parser)
    _add_input_arguments(parser)
    _add_output_arguments(parser)
    _add_extraction_arguments(parser)
    _add_safety_arguments(parser)
    return parser


def _add_general_arguments(parser: argparse.ArgumentParser) -> None:
    """Add help and version options to a CLI parser.

    Args:
        parser: Parser that receives the general options.
    """
    group = parser.add_argument_group("general options")
    group.add_argument(
        "-h",
        "--help",
        action="help",
        help="Show this help information and exit.",
    )
    group.add_argument(
        "-v",
        "--version",
        action="version",
        version=f"%(prog)s {sharepoint2text.__version__}",
        help="Show the installed sharepoint2text version and exit.",
    )


def _add_input_arguments(parser: argparse.ArgumentParser) -> None:
    """Add input selection and folder traversal options to a CLI parser.

    Args:
        parser: Parser that receives the input options.
    """
    group = parser.add_argument_group("input selection")
    _add_input_source_arguments(group)
    _add_folder_filter_arguments(group)


def _list_formats() -> str:
    """Group built-in extensions and MIME mappings by their routing key."""
    extensions = {key: [f".{key}"] for key in _EXTRACTOR_REGISTRY}
    for alias, key in _EXTENSION_ALIASES.items():
        extensions[key].append(f".{alias}")
    for suffix, key in _COMPOUND_EXTENSIONS.items():
        extensions[key].append(suffix)

    mime_types: dict[str, list[str]] = {key: [] for key in extensions}
    for mime_type, key in sorted(MIME_TYPE_MAPPING.items()):
        mime_types[key].append(mime_type)

    lines = ["Supported extensions and registered MIME types"]
    for key in sorted(extensions, key=lambda name: min(extensions[name])):
        lines.append(", ".join(sorted(extensions[key])))
        lines.extend(f"  {mime_type}" for mime_type in mime_types[key])
    return "\n".join(lines)


def _add_input_source_arguments(group: argparse._ArgumentGroup) -> None:
    """Add mutually exclusive extraction and format discovery arguments.

    Args:
        group: Argument group that receives the input-source options.
    """
    input_group = group.add_mutually_exclusive_group(required=True)
    input_group.add_argument(
        "--list-formats",
        action="store_true",
        help="List built-in extensions and registered MIME types and exit.",
    )
    input_group.add_argument(
        "-f",
        "--file",
        type=Path,
        metavar="FILE",
        help="Extract one existing supported file. Symbolic links are skipped.",
    )
    input_group.add_argument(
        "-d",
        "--folder",
        type=Path,
        metavar="FOLDER",
        help=(
            "Extract supported files from a directory. Descends into "
            "subdirectories by default and skips symbolic links."
        ),
    )


def _add_folder_filter_arguments(group: argparse._ArgumentGroup) -> None:
    """Add options that control folder traversal.

    Args:
        group: Argument group that receives the folder-only options.
    """
    group.add_argument(
        "-s",
        "--suffixes",
        type=str,
        metavar="SUFFIX[,...]",
        help=(
            "Folder input only. Limit extraction to comma-separated suffixes "
            "such as .docx,.pdf,txt; leading dots are optional. When omitted, "
            "all supported file types are considered."
        ),
    )
    group.add_argument(
        "--no-recursive",
        dest="no_recursive",
        action="store_true",
        help=(
            "Folder input only. Inspect the selected directory without "
            "descending into subdirectories."
        ),
    )
    group.add_argument(
        "--strict",
        action="store_true",
        help="Folder input only. Finish writing results and exit 1 if any selected file or archive member fails.",
    )


def _add_output_arguments(parser: argparse.ArgumentParser) -> None:
    """Add output format and destination options to a CLI parser.

    Args:
        parser: Parser that receives the output options.
    """
    group = parser.add_argument_group("output format and destination")
    _add_format_arguments(group)
    group.add_argument(
        "--toc",
        action="store_true",
        help=(
            "Write only tables of contents, one JSON object per line by default. "
            "Use --json for an array. Incompatible with --json-unit, "
            "--jsonl-unit and --markdown."
        ),
    )
    _add_output_destination_argument(group)


def _add_json_array_arguments(output_group: argparse._MutuallyExclusiveGroup) -> None:
    """Add the document and unit JSON array formats."""
    output_group.add_argument(
        "-j",
        "--json",
        action="store_true",
        help=(
            "Write a JSON array with one version-2 extraction envelope per "
            "document. Binary payloads are omitted unless --include-binary is set."
        ),
    )
    output_group.add_argument(
        "-u",
        "--json-unit",
        dest="json_unit",
        action="store_true",
        help=(
            "Write a JSON array with one version-2 extraction envelope per "
            "content unit, excluding tables of contents. Binary payloads are "
            "omitted unless --include-binary is set."
        ),
    )


def _add_format_arguments(group: argparse._ArgumentGroup) -> None:
    """Add mutually exclusive output formats.

    Args:
        group: Argument group that receives the format options.
    """
    output_group = group.add_mutually_exclusive_group()
    _add_json_array_arguments(output_group)
    output_group.add_argument(
        "--markdown",
        action="store_true",
        help="Render documents and tables as Markdown.",
    )
    output_group.add_argument(
        "--jsonl",
        action="store_true",
        help="Write one version-2 JSON envelope per document per line.",
    )
    output_group.add_argument(
        "--jsonl-unit",
        action="store_true",
        help=(
            "Write one version-2 JSON envelope per content unit per line, "
            "excluding tables of contents."
        ),
    )


def _add_output_destination_argument(group: argparse._ArgumentGroup) -> None:
    """Add the output destination option.

    Args:
        group: Argument group that receives the destination option.
    """
    group.add_argument(
        "-o",
        "--output",
        type=Path,
        metavar="PATH",
        help=(
            "Write to PATH instead of stdout. For folder input, a file path "
            "combines results; an existing directory or new extensionless path "
            "receives one file per input and preserves subdirectories. "
            "Choose a different file for --file and a destination outside the "
            "input folder for --folder."
        ),
    )


def _add_extraction_arguments(parser: argparse.ArgumentParser) -> None:
    """Add content-selection options to a CLI parser.

    Args:
        parser: Parser that receives the extraction options.
    """
    group = parser.add_argument_group("extraction options")
    _add_binary_extraction_argument(group)
    _add_image_extraction_argument(group)
    _add_attachment_extraction_argument(group)
    _add_annotation_extraction_argument(group)
    _add_force_plain_text_argument(group)


def _add_binary_extraction_argument(group: argparse._ArgumentGroup) -> None:
    """Add the binary-payload extraction option.

    Args:
        group: Argument group that receives the binary-payload option.
    """
    group.add_argument(
        "-i",
        "--include-binary",
        dest="include_binary",
        action="store_true",
        help=(
            "Encode image and attachment payloads as base64. Combine with "
            "--no-images to keep attachment bytes and skip image extraction. "
            "Requires --json or --json-unit, or their JSON Lines equivalents. Increases "
            "output size."
        ),
    )


def _add_image_extraction_argument(group: argparse._ArgumentGroup) -> None:
    """Add the image extraction suppression option.

    Args:
        group: Argument group that receives the image option.
    """
    group.add_argument(
        "--no-images",
        dest="no_images",
        action="store_true",
        help=(
            "Skip image extraction entirely to reduce processing time. "
            "No image records will be included in the output."
        ),
    )


def _add_attachment_extraction_argument(group: argparse._ArgumentGroup) -> None:
    """Add the email-attachment suppression option.

    Args:
        group: Argument group that receives the attachment option.
    """
    group.add_argument(
        "-n",
        "--no-attachments",
        dest="no_attachments",
        action="store_true",
        help=(
            "Do not extract supported email attachments or include their "
            "records in the output."
        ),
    )


def _add_annotation_extraction_argument(group: argparse._ArgumentGroup) -> None:
    """Add the annotation extraction option.

    Args:
        group: Argument group that receives the annotation option.
    """
    group.add_argument(
        "-a",
        "--extract-annotations",
        dest="extract_annotations",
        action="store_true",
        help=(
            "Include supported comments, speaker notes and cell comments in text, "
            "including documents inside archives."
        ),
    )


def _add_force_plain_text_argument(group: argparse._ArgumentGroup) -> None:
    """Add the force plain text extraction option.

    Args:
        group: Argument group that receives the plain text option.
    """
    group.add_argument(
        "--force-plain-text",
        dest="force_plain_text",
        action="store_true",
        help=(
            "Treat the input as plain text regardless of extension or MIME "
            "type detection. Useful for unknown or custom plain-text formats."
        ),
    )


def _add_safety_arguments(parser: argparse.ArgumentParser) -> None:
    """Add resource-limit options to a CLI parser.

    Args:
        parser: Parser that receives the safety options.
    """
    group = parser.add_argument_group("resource limits")
    _add_file_size_limit_argument(group)
    _add_zip_bomb_limit_argument(group)


def _add_file_size_limit_argument(group: argparse._ArgumentGroup) -> None:
    """Add the input file-size limit option.

    Args:
        group: Argument group that receives the file-size option.
    """
    group.add_argument(
        "-m",
        "--max-file-size-mb",
        type=float,
        default=100.0,
        metavar="MIB",
        help=(
            "Reject each input larger than this many MiB (default: 100). Use 0 "
            "to disable only the input file-size check."
        ),
    )


def _add_zip_bomb_limit_argument(group: argparse._ArgumentGroup) -> None:
    """Add the ZIP-bomb threshold scaling option.

    Args:
        group: Argument group that receives the archive safety option.
    """
    group.add_argument(
        "--zip-bomb-limit-multiplier",
        "--zblm",
        type=_parse_zip_bomb_limit_multiplier,
        default=_DEFAULT_ZIP_BOMB_LIMIT_MULTIPLIER,
        metavar="2..10|none",
        help=(
            "Scale every default ZIP-bomb threshold by a whole number from 2 "
            "through 10. Omit this option to keep the defaults, or use 'none' "
            "to disable the checks for trusted input only."
        ),
    )


def _serialize_results(
    results: list[ExtractedDocument], *, include_binary: bool
) -> list[dict[str, JsonValue]]:
    """Serialize documents for ``--json`` output.

    Args:
        results: Normalized documents to encode.
        include_binary: Encode binary payloads as base64 when true.

    Returns:
        Version-2 schema envelopes in source order.
    """
    return list(_iter_serialized_results(iter(results), include_binary=include_binary))


def _serialize_unit_results(
    results: list[ExtractedDocument], *, include_binary: bool
) -> list[dict[str, JsonValue]]:
    """Serialize one version-2 document envelope per content unit.

    Args:
        results: Normalized documents whose units should be emitted.
        include_binary: Encode binary payloads as base64 when true.

    Returns:
        Version-2 schema envelopes containing exactly one unit each.
    """
    return list(
        _iter_serialized_unit_results(iter(results), include_binary=include_binary)
    )


def _document_for_unit(
    document: ExtractedDocument, unit: ContentUnit
) -> ExtractedDocument:
    """Keep the selected unit without copying document-wide text or navigation.

    Args:
        document: Parent document supplying metadata, source and attachments.
        unit: Single content unit to place in the returned document.

    Returns:
        A shallow copy containing only ``unit`` in its unit collection.
    """
    properties = document.properties.copy()
    properties.pop("document.full_text", None)
    properties.pop("epub.toc", None)
    return replace(document, units=[unit], tables_of_contents=[], properties=properties)


def _iter_serialized_results(
    results: Iterator[ExtractedDocument], *, include_binary: bool
) -> Iterator[dict[str, JsonValue]]:
    """Yield version-2 document envelopes.

    Args:
        results: Normalized documents to encode.
        include_binary: Encode binary payloads as base64 when true.

    Yields:
        Version-2 schema envelopes in source order.
    """
    binary: BinaryMode = "base64" if include_binary else "omit"
    for result in results:
        yield document_to_dict(result, binary=binary)


def _iter_serialized_unit_results(
    results: Iterator[ExtractedDocument], *, include_binary: bool
) -> Iterator[dict[str, JsonValue]]:
    """Yield one version-2 document envelope per content unit.

    Args:
        results: Normalized documents whose units should be emitted.
        include_binary: Encode binary payloads as base64 when true.

    Yields:
        Version-2 schema envelopes containing exactly one unit each.
    """
    binary: BinaryMode = "base64" if include_binary else "omit"
    for result in results:
        for unit in result.units:
            unit_document = _document_for_unit(result, unit)
            yield document_to_dict(unit_document, binary=binary)


def _write_json_array(
    items: Iterator[dict[str, JsonValue]], output_stream: TextIO
) -> None:
    """Write JSON objects as one streaming array.

    Args:
        items: JSON-compatible objects to write.
        output_stream: Text stream receiving the array.
    """
    output_stream.write("[")
    first = True
    for item in items:
        if not first:
            output_stream.write(",")
        output_stream.write("\n")
        output_stream.write(json.dumps(item, indent=4))
        first = False
    if not first:
        output_stream.write("\n")
    output_stream.write("]\n")


def _write_full_text(
    results: Iterator[ExtractedDocument],
    output_stream: TextIO,
    *,
    markdown: bool = False,
) -> None:
    """Write normalized document text with blank-line separators.

    Args:
        results: Normalized documents to render.
        output_stream: Text stream receiving the output.
        markdown: Render formatted Markdown when true.
    """
    first = True
    for result in results:
        if not first:
            output_stream.write("\n\n")
        text = sharepoint2text.render_markdown(result) if markdown else result.full_text
        output_stream.write(text.rstrip())
        first = False
    output_stream.write("\n")


def _uses_json_lines(args: argparse.Namespace) -> bool:
    """Default to JSON Lines for tables of contents unless an array was requested."""
    return bool(args.jsonl or args.jsonl_unit or (args.toc and not args.json))


def _is_json_output(args: argparse.Namespace) -> bool:
    """Identify JSON arrays and JSON Lines, including TOC-only output."""
    return bool(args.json or args.json_unit or _uses_json_lines(args))


def _get_output_extension(args: argparse.Namespace) -> str:
    """Determine the output file extension based on output format."""
    if _uses_json_lines(args):
        return ".jsonl"
    if args.markdown:
        return ".md"
    if args.json or args.json_unit:
        return ".json"
    return ".txt"


def _compute_output_path(
    source_path: Path,
    input_folder: Path,
    output_folder: Path,
    extension: str,
) -> Path:
    """Compute the output path for a file, mirroring the input folder structure.

    Args:
        source_path: The original source file path.
        input_folder: The input folder being extracted.
        output_folder: The output folder to write to.
        extension: The output file extension chosen for the selected format.

    Returns:
        The computed output path within the output folder.
    """
    # Archive members may retain a relative path while disk files are absolute.
    if not source_path.is_absolute():
        source_path = source_path.resolve()
    try:
        relative_path = source_path.relative_to(input_folder)
    except ValueError as exc:
        logger.warning(
            "Using filename outside input directory",
            extra={"error_type": type(exc).__name__},
        )
        # If source_path is not relative to input_folder, use just the filename
        relative_path = Path(source_path.name)

    # Change the extension
    output_name = relative_path.with_suffix(extension)

    return output_folder / output_name


def _write_results_to_file(
    results: Iterator[ExtractedDocument],
    output_path: Path,
    args: argparse.Namespace,
) -> None:
    """Write every document from one source to a single output file.

    Args:
        results: Documents yielded from one source, in source order.
        output_path: The path to write to.
        args: CLI arguments for formatting options.

    Raises:
        ValueError: If ``results`` is empty.
    """
    first = next(results, None)
    if first is None:
        raise ValueError("Cannot write an empty extraction result group")

    # Ensure parent directories exist
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with open(output_path, "w", encoding="utf-8") as stream:
        _write_stream(itertools.chain([first], results), stream, args)


def _group_results_by_source(
    results: Iterator[ExtractedDocument],
) -> Iterator[tuple[Path, Iterator[ExtractedDocument]]]:
    """Group adjacent extraction documents that came from the same source.

    Args:
        results: Documents yielded in source order by ``read_many``.

    Yields:
        Source paths paired with lazy groups. Consume each group before advancing.
    """

    def source_path(document: ExtractedDocument) -> Path:
        value = document.source.path or document.source.filename or "unknown"
        return Path(value)

    yield from itertools.groupby(results, key=source_path)


def _file_id(path: Path) -> tuple[int, int]:
    """Identify a file across symbolic links, hard links and case aliases."""
    info = path.stat()
    return info.st_dev, info.st_ino


def _unused_output_path(output: Path, written: set[tuple[int, int]]) -> Path:
    """Number later exports when an earlier write already occupies this file."""
    candidate = output
    number = 1
    while candidate.is_file() and _file_id(candidate) in written:
        number += 1
        candidate = output.with_name(f"{output.stem}.{number}{output.suffix}")
    return candidate


@dataclass
class _FolderOutputGuard:
    """Protect the input folder and its files throughout one CLI run."""

    folder: Path
    recursive: bool

    @cached_property
    def resolved_folder(self) -> Path:
        """Return the input root with symbolic links resolved."""
        return self.folder.resolve()

    @cached_property
    def _linked_targets(self) -> set[Path]:
        """Find reachable link targets, including paths created by this export."""
        targets: set[Path] = set()
        pending = [self.resolved_folder]
        while pending:
            try:
                entries = os.scandir(pending.pop())
            except (FileNotFoundError, PermissionError):
                # Glob skips directories it cannot enumerate.
                continue
            with entries:
                for entry in entries:
                    if entry.name.startswith("."):
                        continue
                    if entry.is_symlink():
                        # A cyclic link has no reachable output to protect.
                        target = Path(os.path.realpath(entry.path))
                        if target.is_symlink():
                            continue
                        if target in targets or target == self.resolved_folder:
                            continue
                        if self.recursive or not entry.is_dir():
                            targets.add(target)
                    if self.recursive and entry.is_dir():
                        pending.append(Path(entry.path))
        return targets

    @cached_property
    def _input_file_ids(self) -> set[tuple[int, int]]:
        """Index file identities once, only when replacing an existing output."""
        identities = set()
        for path in _iter_folder_files(
            self.folder, recursive=self.recursive, warn_links=False
        ):
            try:
                identities.add(_file_id(path))
            except FileNotFoundError:
                # A dangling link or a vanished input has no file identity.
                continue
        return identities

    def check(self, output: Path) -> None:
        """Reject destinations inside the input tree or linked to an input file.

        Args:
            output: Requested destination or a computed mirrored path.

        Raises:
            ValueError: If writing here could replace an input.
        """
        # Check both the requested path and the target of any symbolic links.
        target = output.resolve()
        requested = Path(os.path.abspath(output))
        if (
            requested.is_relative_to(os.path.abspath(self.folder))
            or target.is_relative_to(self.resolved_folder)
            or target in self._linked_targets
            or any(parent in self._linked_targets for parent in target.parents)
        ):
            raise ValueError(f"--output must be outside the input folder: {output}")
        if output.is_file() and _file_id(output) in self._input_file_ids:
            raise ValueError(f"--output refers to an input file: {output}")


def _process_folder_to_folder(
    args: argparse.Namespace,
    results: Iterator[ExtractedDocument],
    guard: _FolderOutputGuard,
) -> None:
    """Validate each mirrored destination before creating directories or files."""
    extension = _get_output_extension(args)
    written: set[tuple[int, int]] = set()
    for source_path, source_results in _group_results_by_source(results):
        preferred = _compute_output_path(
            source_path, guard.resolved_folder, args.output, extension
        )
        output_path = _unused_output_path(preferred, written)
        guard.check(output_path)
        _write_results_to_file(source_results, output_path, args)
        written.add(_file_id(output_path))
        print(f"Extracted: {source_path} -> {output_path}", file=sys.stderr)

    files_written = len(written)
    if not files_written:
        raise RuntimeError(f"No extraction results for folder: {args.folder}")
    logger.debug(
        "Finished folder output",
        extra={"output_destination": "folder", "files_written": files_written},
    )
    print(
        f"Successfully extracted {files_written} file(s) to {args.output}",
        file=sys.stderr,
    )


def _parse_suffixes(suffixes_str: str) -> list[str]:
    """Parse comma-separated suffixes string into a list of normalized suffixes."""
    suffixes = []
    for suffix in suffixes_str.split(","):
        suffix = suffix.strip().lower()
        if suffix:
            if not suffix.startswith("."):
                suffix = f".{suffix}"
            suffixes.append(suffix)
    return suffixes


def _get_file_results(
    args: argparse.Namespace, max_file_size_bytes: int
) -> Iterator[ExtractedDocument]:
    """Get extraction results for a single file."""
    file_path = Path(args.file)
    if not file_path.exists():
        raise FileNotFoundError(f"File not found: {args.file}")

    file_size = file_path.stat().st_size
    if max_file_size_bytes > 0 and file_size > max_file_size_bytes:
        raise ValueError(
            "File size "
            f"{file_size} bytes exceeds CLI maximum of {max_file_size_bytes} bytes"
        )

    return iter(
        sharepoint2text.read_file(
            args.file,
            max_file_size=max_file_size_bytes,
            ignore_images=args.no_images,
            force_plain_text=args.force_plain_text,
            include_attachments=not args.no_attachments,
            extract_annotations=args.extract_annotations,
            zip_bomb_limits=_build_zip_bomb_limits(args.zip_bomb_limit_multiplier),
        )
    )


@dataclass
class _BatchReport:
    """Print actionable per-file diagnostics without retaining failed documents."""

    failures: int = 0

    def __call__(self, result: sharepoint2text.BatchFileResult) -> None:
        """Report a failed file on stderr, leaving stdout for extracted content.

        Args:
            result: Completed batch file and any recoverable error.

        Returns:
            None.
        """
        if result.error is not None:
            self.failures += 1
            # With no handlers, the API warning already reached stderr via lastResort.
            if _api_logger.hasHandlers() or not _api_logger.isEnabledFor(
                logging.WARNING
            ):
                print(
                    f"sharepoint2text: {result.path}: {result.error}", file=sys.stderr
                )


def _get_folder_results(
    args: argparse.Namespace, max_file_size_bytes: int, report: _BatchReport
) -> Iterator[ExtractedDocument]:
    """Get extraction results for a folder."""
    folder_path = Path(args.folder)
    if not folder_path.exists():
        raise FileNotFoundError(f"Folder not found: {args.folder}")
    if not folder_path.is_dir():
        raise NotADirectoryError(f"Path is not a directory: {args.folder}")

    # Parse suffixes if provided
    suffixes: list[str] | None = None
    extract_all_supported = True
    if args.suffixes:
        suffixes = _parse_suffixes(args.suffixes)
        if not suffixes:
            raise ValueError("--suffixes must contain at least one valid suffix")
        extract_all_supported = False

    return iter(
        sharepoint2text.read_many(
            folder_path,
            suffixes=suffixes,
            extract_all_supported=extract_all_supported,
            max_file_size=max_file_size_bytes,
            ignore_images=args.no_images,
            force_plain_text=args.force_plain_text,
            include_attachments=not args.no_attachments,
            extract_annotations=args.extract_annotations,
            on_file_result=report,
            recursive=not args.no_recursive,
            zip_bomb_limits=_build_zip_bomb_limits(args.zip_bomb_limit_multiplier),
        )
    )


def _write_stream(
    results: Iterator[ExtractedDocument], output: TextIO, args: argparse.Namespace
) -> None:
    """Write all output formats incrementally to stdout or a file."""
    if not _is_json_output(args):
        _write_full_text(results, output, markdown=args.markdown)
        return
    items: Iterator[dict[str, JsonValue]]
    if args.toc:
        items = (
            _toc_to_dict(table)
            for document in results
            for table in document.tables_of_contents
        )
    elif args.json_unit or args.jsonl_unit:
        items = _iter_serialized_unit_results(
            results, include_binary=args.include_binary
        )
    else:
        items = _iter_serialized_results(results, include_binary=args.include_binary)
    if _uses_json_lines(args):
        for item in items:
            output.write(json.dumps(item, separators=(",", ":")) + "\n")
    else:
        _write_json_array(items, output)


def _run_extraction(
    args: argparse.Namespace, max_file_size_bytes: int, report: _BatchReport
) -> None:
    """Validate output paths before writing and wait for input before truncation."""
    output: Path | None = args.output
    if args.folder:
        results = _get_folder_results(args, max_file_size_bytes, report)
        if output is not None:
            guard = _FolderOutputGuard(args.folder, recursive=not args.no_recursive)
            guard.check(output)
            if output.is_dir() or (not output.exists() and not output.suffix):
                _process_folder_to_folder(args, results, guard)
                return
    else:
        results = _get_file_results(args, max_file_size_bytes)
        if output is not None and output.exists() and output.samefile(args.file):
            raise ValueError(f"--output must differ from the input file: {output}")

    first_result = next(results, None)
    if first_result is None:
        source = f"folder: {args.folder}" if args.folder else str(args.file)
        raise RuntimeError(f"No extraction results for {source}")

    destination = (
        output.open("w", encoding="utf-8") if output else nullcontext(sys.stdout)
    )
    with destination as stream:
        _write_stream(itertools.chain([first_result], results), stream, args)
    logger.debug(
        "Finished writing extraction results",
        extra={"output_destination": "file" if output else "stdout"},
    )


def _parse_arguments(argv: Sequence[str] | None) -> argparse.Namespace:
    """Reject unknown options and conflicting output modes before opening files."""
    parser = _build_parser()
    args, unknown = parser.parse_known_args(argv)
    if unknown:
        unknown_str = " ".join(unknown)
        parser.exit(
            1, f"sharepoint2text: warning: unsupported arguments: {unknown_str}\n"
        )
    if args.toc and (args.json_unit or args.jsonl_unit or args.markdown):
        parser.error(
            "--toc cannot be combined with --json-unit, --jsonl-unit or --markdown"
        )
    return args


def _validate_extraction_arguments(args: argparse.Namespace) -> None:
    """Check extraction settings after handling commands that require no input."""
    if args.include_binary and not _is_json_output(args):
        raise ValueError(
            "--include-binary requires --json, --json-unit, --jsonl or --jsonl-unit"
        )
    if args.max_file_size_mb < 0:
        raise ValueError("--max-file-size-mb must be >= 0")
    if args.suffixes and not args.folder:
        raise ValueError("--suffixes can only be used with --folder")
    if args.no_recursive and not args.folder:
        raise ValueError("--no-recursive can only be used with --folder")


def _run_command(args: argparse.Namespace) -> int:
    """List supported formats or run the requested extraction and report its status."""
    if args.strict and not args.folder:
        raise ValueError("--strict can only be used with --folder")
    if args.list_formats:
        print(_list_formats())
        return 0
    _validate_extraction_arguments(args)
    max_file_size_bytes = int(args.max_file_size_mb * 1024 * 1024)
    logger.debug(
        "Starting CLI extraction",
        extra={
            "folder_input": args.folder is not None,
            "json_output": args.json or args.jsonl or args.toc,
            "unit_output": args.json_unit or args.jsonl_unit,
        },
    )
    if _skip_symbolic_link(args.folder or args.file):
        return 1
    report = _BatchReport()
    _run_extraction(args, max_file_size_bytes, report)
    return 1 if args.strict and report.failures else 0


def main(argv: Sequence[str] | None = None) -> int:
    """Run the CLI and return a process-style exit code.

    Args:
        argv: Argument strings, or ``None`` to use ``sys.argv``.

    Returns:
        Zero on success, one on validation or extraction failure, or two
        on invalid command syntax.

    Example:
        >>> main(["--file", "report.pdf", "--toc"])  # doctest: +SKIP
    """
    try:
        args = _parse_arguments(argv)
    except SystemExit as exc:
        return exc.code if isinstance(exc.code, int) else 1

    try:
        return _run_command(args)
    except (
        ValueError,
        RuntimeError,
        OSError,
        TypeError,
        sharepoint2text.ExtractionError,
    ) as exc:
        logger.error("CLI extraction failed", extra={"error_type": type(exc).__name__})
        print(f"sharepoint2text: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
