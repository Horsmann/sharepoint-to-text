"""Verify CLI options, output formats, batch processing, and file safety."""

from __future__ import annotations

import json
from email.message import EmailMessage
from io import StringIO
from pathlib import Path
from typing import Any
from unittest import TestCase
from zipfile import ZipFile

import pytest

import sharepoint2text as sp
from sharepoint2text.cli import (
    _build_parser,
    _build_zip_bomb_limits,
    _parse_zip_bomb_limit_multiplier,
    _serialize_results,
    _serialize_unit_results,
    _write_stream,
    main,
)
from sharepoint2text.parsing.extractors.util.zip_bomb import (
    DEFAULT_ZIP_BOMB_LIMITS,
)
from sharepoint2text.parsing.models import (
    Annotation,
    Attachment,
    ContentUnit,
    ExtractedDocument,
    ImageAsset,
    Table,
    document_to_dict,
)
from sharepoint2text.tests.extractors.test_web_formats_extractions import _book

PLAIN_PATH = Path("sharepoint2text/tests/resources/plain_text/plain.txt").resolve()
MISLABELED_DOCX_PATH = Path(
    "sharepoint2text/tests/resources/legacy_ms/ECE-TRANS-2021-24e.DOC"
).resolve()
IMAGE_PDF_PATH = Path("sharepoint2text/tests/resources/pdf/multi_image.pdf").resolve()
EMAIL_PATH = Path(
    "sharepoint2text/tests/resources/mails/msg_with_attachment.eml"
).resolve()
ENCRYPTED_PDF_PATH = Path(
    "sharepoint2text/tests/resources/legacy_ms/password_protected/"
    "pdf-password-protected-pw123.pdf"
).resolve()
MAILBOX_FOLDER = Path("sharepoint2text/tests/resources/mails").resolve()

EXPECTED_CLI_OPTIONS = {
    "-h",
    "--help",
    "-v",
    "--version",
    "--list-formats",
    "-f",
    "--file",
    "-d",
    "--folder",
    "-s",
    "--suffixes",
    "--no-recursive",
    "--strict",
    "-j",
    "--json",
    "-u",
    "--json-unit",
    "--markdown",
    "--toc",
    "-o",
    "--output",
    "-i",
    "--include-binary",
    "--no-images",
    "-n",
    "--no-attachments",
    "-a",
    "--extract-annotations",
    "--force-plain-text",
    "-m",
    "--max-file-size-mb",
    "--zip-bomb-limit-multiplier",
    "--zblm",
}

tc = TestCase()


def _body(envelope: dict[str, Any]) -> dict[str, Any]:
    """Return the document body from one version-2 envelope."""
    body = envelope["document"]
    assert isinstance(body, dict)
    return body


def test_cli_help_lists_every_current_option() -> None:
    """Verify rendered help contains the complete current option set."""
    parser = _build_parser()
    help_text = parser.format_help()
    actual_options = {
        option for action in parser._actions for option in action.option_strings
    }

    assert actual_options == EXPECTED_CLI_OPTIONS
    assert all(option in help_text for option in EXPECTED_CLI_OPTIONS)


def test_cli_help_explains_modes_constraints_and_defaults() -> None:
    """Verify help gives actionable details for non-obvious CLI behavior."""
    help_text = " ".join(_build_parser().format_help().split())

    assert "input selection:" in help_text
    assert "output format and destination:" in help_text
    assert "extraction options:" in help_text
    assert "resource limits:" in help_text
    assert "Requires --json or --json-unit" in help_text
    assert "image and attachment payloads" in help_text
    assert "new extensionless path" in help_text
    assert "preserves subdirectories" in help_text
    assert "default: 100" in help_text
    assert "Omit this option to keep the defaults" in help_text
    assert "examples:" in help_text


def test_cli_outputs_full_text_by_default(capsys: Any) -> None:
    """Verify the default output is normalized full text."""
    expected = next(sp.read_file(PLAIN_PATH)).full_text

    exit_code = main(["--file", str(PLAIN_PATH)])
    captured = capsys.readouterr()

    assert exit_code == 0
    assert captured.out == (expected if expected.endswith("\n") else f"{expected}\n")


def test_cli_extracts_docx_package_with_doc_extension(capsys: Any) -> None:
    """Verify content detection handles a DOCX package named with .DOC."""
    exit_code = main(["--file", str(MISLABELED_DOCX_PATH)])
    captured = capsys.readouterr()

    assert exit_code == 0
    assert captured.out.startswith("United Nations\nECE/TRANS/2021/24")
    assert captured.err == ""


def test_cli_outputs_version_two_json(capsys: Any) -> None:
    """Verify JSON output is the public version-2 wire schema."""
    document = next(sp.read_file(PLAIN_PATH))

    exit_code = main(["--json", "--file", str(PLAIN_PATH)])
    captured = capsys.readouterr()

    assert exit_code == 0
    assert json.loads(captured.out) == [document_to_dict(document)]


def test_cli_short_json_flag_uses_version_two(capsys: Any) -> None:
    """Verify the short JSON flags produce the same stable schema."""
    exit_code = main(["-j", "-f", str(PLAIN_PATH)])
    captured = capsys.readouterr()
    payload = json.loads(captured.out)

    assert exit_code == 0
    assert payload[0]["schema"] == "sharepoint2text.extraction"
    assert payload[0]["version"] == 2


def test_serialize_results_keeps_stable_list_shape() -> None:
    """Verify helper output remains a list for multiple documents."""
    document = next(sp.read_file(PLAIN_PATH))

    payload = _serialize_results([document, document], include_binary=False)

    assert len(payload) == 2
    assert all(item["version"] == 2 for item in payload)


def test_cli_json_unit_emits_one_v2_envelope_per_document(capsys: Any) -> None:
    """Verify unit mode keeps schema and document metadata intact."""
    document = next(sp.read_file(PLAIN_PATH))

    exit_code = main(["-u", "-f", str(PLAIN_PATH)])
    captured = capsys.readouterr()
    payload = json.loads(captured.out)

    assert exit_code == 0
    assert len(payload) == 1
    assert all(item["version"] == 2 for item in payload)
    tc.assertEqual(document.units, sp.document_from_dict(payload[0]).units)
    assert all(_body(item)["source"]["filename"] == "plain.txt" for item in payload)


def test_json_unit_drops_parent_text_without_mutating_document() -> None:
    """Keep each unit's text while preserving other properties."""
    document = ExtractedDocument(
        format="docx",
        units=[
            ContentUnit(number=1, kind="section", text="First"),
            ContentUnit(number=2, kind="section", text=""),
        ],
        properties={"document.full_text": "Whole book", "docx.paragraph_count": 1},
    )

    payload = _serialize_unit_results([document], include_binary=False)

    (record,) = payload
    decoded = sp.document_from_dict(record)
    first, second = decoded.units
    tc.assertEqual("First", first.text)
    tc.assertEqual("", second.text)
    tc.assertEqual({"docx.paragraph_count": 1}, decoded.properties)
    tc.assertEqual("Whole book", document.full_text)
    tc.assertEqual(2, len(document.units))


def test_cli_json_unit_round_trips_individual_sections(
    capsys: pytest.CaptureFixture[str],
) -> None:
    """Decode all DOCX sections from one shared envelope."""
    path = "sharepoint2text/tests/resources/modern_ms/word/word_structure.docx"
    status = main(["--file", path, "--json-unit"])
    payload = json.loads(capsys.readouterr().out)

    tc.assertEqual(0, status)
    (record,) = payload
    tc.assertEqual(
        [
            "blabla",
            "This is chapter 1",
            "A subsection",
            "This is chapter 2",
            "This is chapter 3",
        ],
        [unit.text for unit in sp.document_from_dict(record).units],
    )


def test_json_unit_preserves_document_level_content() -> None:
    """Verify the shared unit envelope retains parent-level records."""
    document = ExtractedDocument(
        format="test",
        units=[
            ContentUnit(
                number=1,
                kind="document",
                text="body",
                images=[ImageAsset(number=1, filename="image.png")],
                tables=[Table(rows=[["cell"]])],
                annotations=[Annotation(kind="note", text="context")],
            )
        ],
        attachments=[Attachment(filename="attachment.txt")],
    )

    payload = _serialize_unit_results([document], include_binary=False)
    body = _body(payload[0])
    unit = body["units"][0]

    assert unit["images"]
    assert unit["tables"]
    assert unit["annotations"]
    assert body["attachments"]


def test_cli_json_unit_retains_email_attachments(capsys: Any) -> None:
    """Verify streaming unit output retains parent email attachment records."""
    exit_code = main(["--json-unit", "--file", str(EMAIL_PATH)])
    captured = capsys.readouterr()
    payload = json.loads(captured.out)

    assert exit_code == 0
    assert payload
    assert all(_body(envelope)["attachments"] for envelope in payload)


def test_cli_omits_binary_payloads_by_default(capsys: Any) -> None:
    """Verify default JSON retains image dimensions but omits image bytes."""
    exit_code = main(["--json", "--file", str(IMAGE_PDF_PATH)])
    captured = capsys.readouterr()
    body = _body(json.loads(captured.out)[0])
    images = [image for unit in body["units"] for image in unit["images"]]

    assert exit_code == 0
    assert images
    assert all("data" not in image for image in images)
    assert all(image["width"] > 0 for image in images)
    assert all(image["height"] > 0 for image in images)
    assert all(image["ratio"] == image["width"] / image["height"] for image in images)


def test_cli_encodes_binary_payloads_when_requested(capsys: Any) -> None:
    """Verify requested images use plain base64 strings in v2 JSON."""
    exit_code = main(["--json", "--include-binary", "--file", str(IMAGE_PDF_PATH)])
    captured = capsys.readouterr()
    body = _body(json.loads(captured.out)[0])
    images = [image for unit in body["units"] for image in unit["images"]]

    assert exit_code == 0
    assert images
    assert all(isinstance(image["data"], str) for image in images)


def test_cli_include_binary_encodes_attachment_payloads(capsys: Any) -> None:
    """Verify the accurately named binary option includes attachment bytes."""
    exit_code = main(["--json", "--include-binary", "--file", str(EMAIL_PATH)])
    captured = capsys.readouterr()
    attachments = _body(json.loads(captured.out)[0])["attachments"]

    assert exit_code == 0
    assert attachments
    assert all(isinstance(attachment["data"], str) for attachment in attachments)


def test_cli_no_attachments_removes_attachment_records(capsys: Any) -> None:
    """Verify attachment suppression reaches normalized JSON output."""
    exit_code = main(["--json", "--no-attachments", "--file", str(EMAIL_PATH)])
    captured = capsys.readouterr()
    body = _body(json.loads(captured.out)[0])

    assert exit_code == 0
    assert body["attachments"] == []


def test_cli_rejects_removed_include_images_option(capsys: Any) -> None:
    """Verify the removed version 1 binary option is no longer accepted."""
    exit_code = main(["--include-images", "--file", str(PLAIN_PATH)])
    captured = capsys.readouterr()

    assert exit_code == 1
    assert "unsupported arguments" in captured.err


def test_cli_rejects_unknown_arguments(capsys: Any) -> None:
    """Verify removed or misspelled flags fail explicitly."""
    exit_code = main(["--no-binary", "--json", "--file", str(PLAIN_PATH)])
    captured = capsys.readouterr()

    assert exit_code == 1
    assert "warning: unsupported arguments" in captured.err


def test_cli_reports_extraction_errors_without_tracebacks(capsys: Any) -> None:
    """Verify library extraction errors become concise CLI failures."""
    exit_code = main(["--file", str(ENCRYPTED_PDF_PATH)])
    captured = capsys.readouterr()

    assert exit_code == 1
    assert "encrypted or password-protected" in captured.err
    assert "Traceback" not in captured.err


def test_cli_respects_max_file_size_override(capsys: Any, tmp_path: Path) -> None:
    """Verify CLI byte limits can be enforced and disabled."""
    path = tmp_path / "small.txt"
    path.write_text("hello", encoding="utf-8")

    exit_code = main(["--file", str(path), "--max-file-size-mb", "0.000001"])
    captured = capsys.readouterr()
    assert exit_code == 1
    assert "exceeds CLI maximum" in captured.err

    exit_code = main(["--file", str(path), "--max-file-size-mb", "0"])
    captured = capsys.readouterr()
    assert exit_code == 0
    assert captured.out == "hello\n"


def test_cli_zip_bomb_multiplier_scales_every_default() -> None:
    """Verify one multiplier is blindly applied to every ZIP-bomb threshold."""
    multiplier = 3

    limits = _build_zip_bomb_limits(multiplier)

    assert limits.max_entries == DEFAULT_ZIP_BOMB_LIMITS.max_entries * multiplier
    assert (
        limits.max_total_uncompressed_bytes
        == DEFAULT_ZIP_BOMB_LIMITS.max_total_uncompressed_bytes * multiplier
    )
    assert (
        limits.max_single_uncompressed_bytes
        == DEFAULT_ZIP_BOMB_LIMITS.max_single_uncompressed_bytes * multiplier
    )
    assert (
        limits.max_total_compression_ratio
        == DEFAULT_ZIP_BOMB_LIMITS.max_total_compression_ratio * multiplier
    )
    assert (
        limits.max_entry_compression_ratio
        == DEFAULT_ZIP_BOMB_LIMITS.max_entry_compression_ratio * multiplier
    )


def test_cli_zip_bomb_multiplier_default_preserves_limits() -> None:
    """Verify an omitted option keeps every default threshold unchanged."""
    assert _build_zip_bomb_limits(1) == DEFAULT_ZIP_BOMB_LIMITS


def test_cli_zip_bomb_multiplier_accepts_none_case_insensitively() -> None:
    """Verify the literal disable value maps to the disabled-check marker."""
    assert _parse_zip_bomb_limit_multiplier("None") is None


@pytest.mark.parametrize(("value", "expected"), [("2", 2), ("10", 10)])
def test_cli_accepts_zip_bomb_multiplier_boundaries(
    value: str,
    expected: int,
) -> None:
    """Verify both inclusive multiplier boundaries are accepted."""
    assert _parse_zip_bomb_limit_multiplier(value) == expected


@pytest.mark.parametrize("value", ["1", "11", "2.5", "disabled"])
def test_cli_rejects_invalid_zip_bomb_multipliers(
    value: str,
    capsys: Any,
) -> None:
    """Verify only whole multipliers from 2 through 10 or none are accepted."""
    exit_code = main(
        [
            "--file",
            str(PLAIN_PATH),
            "--zip-bomb-limit-multiplier",
            value,
        ]
    )
    captured = capsys.readouterr()

    assert exit_code == 2
    assert "whole integer from 2 through 10, or 'none'" in captured.err


@pytest.mark.parametrize(
    ("option_name", "cli_value", "expected_multiplier"),
    [
        ("--zip-bomb-limit-multiplier", "3", 3),
        ("--zip-bomb-limit-multiplier", "None", None),
        ("--zblm", "4", 4),
    ],
)
def test_cli_forwards_zip_bomb_setting_to_single_file(
    option_name: str,
    cli_value: str,
    expected_multiplier: int | None,
    capsys: Any,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Verify the CLI passes scaled or disabled limits into file extraction."""
    received_limits: list[sp.ZipBombLimits | None] = []
    original_read_file = sp.read_file

    def recording_read_file(path: Any, **kwargs: Any) -> Any:
        received_limits.append(kwargs["options"].zip_bomb_limits)
        return original_read_file(path, **kwargs)

    monkeypatch.setattr(sp, "read_file", recording_read_file)

    exit_code = main(
        [
            "--file",
            str(PLAIN_PATH),
            option_name,
            cli_value,
        ]
    )
    capsys.readouterr()

    assert exit_code == 0
    assert received_limits == [_build_zip_bomb_limits(expected_multiplier)]


@pytest.mark.parametrize("mirror_output", [False, True])
def test_cli_forwards_zip_bomb_multiplier_to_folder_modes(
    mirror_output: bool,
    capsys: Any,
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    """Verify combined and mirrored folder modes pass the same scaled limits."""
    input_folder = tmp_path / "input"
    input_folder.mkdir()
    (input_folder / "sample.txt").write_text("hello", encoding="utf-8")
    received_limits: list[sp.ZipBombLimits | None] = []
    original_read_folder = sp.read_folder

    def recording_read_folder(path: Any, **kwargs: Any) -> Any:
        received_limits.append(kwargs["options"].zip_bomb_limits)
        return original_read_folder(path, **kwargs)

    monkeypatch.setattr(sp, "read_folder", recording_read_folder)
    argv = [
        "--folder",
        str(input_folder),
        "--zip-bomb-limit-multiplier",
        "4",
    ]
    if mirror_output:
        output_folder = tmp_path / "output"
        output_folder.mkdir()
        argv.extend(["--output", str(output_folder)])

    exit_code = main(argv)
    capsys.readouterr()

    assert exit_code == 0
    assert received_limits == [_build_zip_bomb_limits(4)]


def test_cli_empty_folder_filter(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    """Reject an empty filter before reading any supported files.

    Args:
        tmp_path: Temporary directory containing a supported file.
        capsys: Captured command output and errors.
    """
    (tmp_path / "report.txt").write_bytes(b"Report")
    tc.assertEqual(1, main(["--folder", str(tmp_path), "--suffixes", ""]))
    output = capsys.readouterr()
    tc.assertEqual("", output.out)
    tc.assertEqual(
        "sharepoint2text: --suffixes must contain at least one valid suffix\n",
        output.err,
    )


def test_cli_folder_json_is_a_streamed_v2_array(capsys: Any) -> None:
    """Verify combined folder output contains only version-2 envelopes."""
    folder = Path("sharepoint2text/tests/resources/plain_text").resolve()

    exit_code = main(["--folder", str(folder), "--json", "--suffixes", ".txt"])
    captured = capsys.readouterr()
    payload = json.loads(captured.out)

    assert exit_code == 0
    assert payload
    assert all(item["schema"] == "sharepoint2text.extraction" for item in payload)


def test_cli_folder_to_folder_writes_version_two_json(tmp_path: Path) -> None:
    """Verify per-file folder output also uses the version-2 schema."""
    input_folder = tmp_path / "input"
    output_folder = tmp_path / "output"
    input_folder.mkdir()
    output_folder.mkdir()
    (input_folder / "sample.txt").write_text("hello", encoding="utf-8")

    exit_code = main(
        ["--folder", str(input_folder), "--output", str(output_folder), "--json"]
    )
    payload = json.loads((output_folder / "sample.json").read_text())

    assert exit_code == 0
    assert payload[0]["version"] == 2


def test_cli_folder_output_preserves_every_mailbox_message(tmp_path: Path) -> None:
    """Verify mirrored output aggregates all documents yielded by one source."""
    output_folder = tmp_path / "output"
    output_folder.mkdir()

    exit_code = main(
        [
            "--folder",
            str(MAILBOX_FOLDER),
            "--suffixes",
            ".mbox",
            "--output",
            str(output_folder),
            "--json",
        ]
    )
    payload = json.loads((output_folder / "basic_email.json").read_text())

    assert exit_code == 0
    assert len(payload) == 2


EXPECTED_FORMATS = """Supported extensions and registered MIME types
.7z
.cfg
.conf
.csv
  application/csv
  text/csv
.doc, .dot
  application/msword
.docm, .dotm
  application/vnd.ms-word.document.macroEnabled.12
.docx, .dotx
  application/vnd.openxmlformats-officedocument.wordprocessingml.document
.eml
  message/rfc822
.epub
  application/epub+zip
.htm, .html
  application/xhtml+xml
  text/html
.ini
.json
  application/json
  text/json
.key
  application/vnd.apple.keynote
.log
.mbox
  application/mbox
.md
  text/markdown
.mht, .mhtml
.msg
  application/vnd.ms-outlook
.numbers
  application/vnd.apple.numbers
.odf
  application/vnd.oasis.opendocument.formula
.odg
  application/vnd.oasis.opendocument.graphics
.odp, .otp
  application/vnd.oasis.opendocument.presentation
.ods, .ots
  application/vnd.oasis.opendocument.spreadsheet
.odt, .ott
  application/vnd.oasis.opendocument.text
.pages
  application/vnd.apple.pages
.pdf
  application/pdf
.pot, .pps, .ppt
  application/vnd.ms-powerpoint
.potm, .ppsm, .pptm
  application/vnd.ms-powerpoint.presentation.macroEnabled.12
.potx, .ppsx, .pptx
  application/vnd.openxmlformats-officedocument.presentationml.presentation
.properties
.rtf
  application/rtf
  text/rtf
.svg
  image/svg+xml
.tar
  application/x-tar
.tar.bz2, .tbz2
.tar.gz, .tgz
.tar.xz, .txz
.tsv
  application/tab-separated-values
  text/tab-separated-values
.txt
  text/plain
.xls, .xlt
  application/vnd.ms-excel
.xlsb
  application/vnd.ms-excel.sheet.binary.macroEnabled.12
.xlsm, .xltm
  application/vnd.ms-excel.sheet.macroEnabled.12
.xlsx, .xltx
  application/vnd.openxmlformats-officedocument.spreadsheetml.sheet
.xml
.yaml
.yml
.zip
  application/x-zip-compressed
  application/zip
"""


def test_list_formats_without_input(capsys: pytest.CaptureFixture[str]) -> None:
    """Verify every built-in extension and MIME mapping in display order.

    Args:
        capsys: Pytest capture fixture for the command's output streams.

    Returns:
        None.
    """
    exit_code = main(["--list-formats"])
    captured = capsys.readouterr()

    tc.assertEqual(0, exit_code)
    tc.assertEqual(EXPECTED_FORMATS, captured.out)
    tc.assertEqual("", captured.err)


@pytest.mark.parametrize("source", ["--file", "--folder"])
def test_list_formats_rejects_input(source: str) -> None:
    """Reject simultaneous extraction and format discovery.

    Args:
        source: CLI input flag to combine with the listing request.

    Returns:
        None.
    """
    tc.assertEqual(2, main(["--list-formats", source, "unused"]))


def test_unit_output_groups_units_and_keeps_empty_documents() -> None:
    """Keep shared records once per source, including sources without units."""
    pages = [ContentUnit(1, "page", "First"), ContentUnit(2, "page", "Second")]
    report = ExtractedDocument(
        "pdf",
        units=pages,
        attachments=[Attachment(filename="notes.txt")],
        tables_of_contents=[sp.TableOfContents("Contents")],
    )
    empty = ExtractedDocument("txt")

    records = _serialize_unit_results([report, empty], include_binary=False)

    tc.assertEqual([document_to_dict(report), document_to_dict(empty)], records)


@pytest.mark.parametrize("flag", ["--jsonl", "--jsonl-unit"])
def test_removed_json_lines_flags(
    flag: str, capsys: pytest.CaptureFixture[str]
) -> None:
    """Reject obsolete JSON Lines options before extraction.

    Args:
        flag: Removed CLI option.
        capsys: Captured command output.
    """
    tc.assertEqual(1, main(["-f", str(PLAIN_PATH), flag]))
    output = capsys.readouterr()
    tc.assertEqual("", output.out)
    tc.assertEqual(
        f"sharepoint2text: warning: unsupported arguments: {flag}\n", output.err
    )


# Output file safety


@pytest.mark.parametrize("alias", ["same", "relative", "symlink", "hardlink"])
def test_file_output_cannot_replace_input(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    alias: str,
) -> None:
    """Reject alternate names for the input before opening a text or JSON file."""
    monkeypatch.chdir(tmp_path)
    source = tmp_path / "source.txt"
    source.write_bytes(b"original")
    output = source
    if alias == "relative":
        output = Path("source.txt")
    elif alias == "symlink":
        output = tmp_path / "link.txt"
        output.symlink_to(source)
    elif alias == "hardlink":
        output = tmp_path / "alias.txt"
        output.hardlink_to(source)

    status = main(["--file", str(source), "--output", str(output), "--json"])

    tc.assertEqual(b"original", source.read_bytes())
    tc.assertEqual(1, status)
    tc.assertEqual(
        f"sharepoint2text: --output must differ from the input file: {output}\n",
        capsys.readouterr().err,
    )


@pytest.mark.parametrize("destination", [".", "existing.txt", "new.json", "sub/out"])
def test_folder_output_must_be_outside_input(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], destination: str
) -> None:
    """Protect the entire input tree before creating directories or opening files."""
    folder = tmp_path / "docs"
    folder.mkdir()
    source = folder / "existing.txt"
    source.write_bytes(b"original")
    output = folder / destination

    status = main(["--folder", str(folder), "--output", str(output), "--no-recursive"])

    tc.assertEqual(b"original", source.read_bytes())
    tc.assertEqual([source], list(folder.iterdir()))
    tc.assertEqual(1, status)
    tc.assertEqual(
        f"sharepoint2text: --output must be outside the input folder: {output}\n",
        capsys.readouterr().err,
    )


@pytest.mark.parametrize("mirror", [False, True])
@pytest.mark.parametrize("alias", ["symlink", "hardlink", "input-symlink"])
def test_folder_output_cannot_replace_linked_input(
    tmp_path: Path, mirror: bool, alias: str
) -> None:
    """Protect linked inputs for combined output and individual mirrored files."""
    folder = tmp_path / "docs"
    folder.mkdir()
    source = folder / "report.txt"
    output = tmp_path / "export"
    output.mkdir()
    target = output / "report.txt"
    if alias == "input-symlink":
        source.symlink_to(target)
    elif alias == "symlink":
        target.symlink_to(source)
    else:
        source.touch()
        target.hardlink_to(source)
    source.write_bytes(b"original")

    status = main(["-d", str(folder), "-o", str(output if mirror else target)])

    tc.assertEqual(b"original", source.read_bytes())
    tc.assertEqual(1, status)


def test_mirrored_subdirectory_link_cannot_write_into_input(tmp_path: Path) -> None:
    """Check each mirrored path for redirects into the source tree."""
    folder = tmp_path / "docs"
    nested = folder / "chapter"
    nested.mkdir(parents=True)
    source = nested / "part.md"
    source.write_bytes(b"original")
    output = tmp_path / "export"
    output.mkdir()
    (output / "chapter").symlink_to(nested, target_is_directory=True)

    status = main(["-d", str(folder), "-o", str(output)])

    tc.assertEqual([source], list(nested.iterdir()))
    tc.assertEqual(1, status)


def test_output_folder_link_inside_input_is_rejected(tmp_path: Path) -> None:
    """Reject a destination that folder traversal could follow into the export."""
    folder = tmp_path / "docs"
    folder.mkdir()
    (folder / "report.md").write_bytes(b"original")
    export = tmp_path / "export"
    export.mkdir()
    link = folder / "out"
    link.symlink_to(export, target_is_directory=True)

    status = main(["-d", str(folder), "-o", str(link), "-s", "md"])

    tc.assertEqual([], list(export.iterdir()))
    tc.assertEqual(1, status)


def test_relative_folder_keeps_mirrored_paths(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Preserve subdirectories for both ordinary files and archive members."""
    monkeypatch.chdir(tmp_path)
    nested = Path("docs/chapter")
    nested.mkdir(parents=True)
    (nested / "part.md").write_bytes(b"original")
    with ZipFile(nested / "book.zip", "w") as archive:
        archive.writestr("page.md", "page")

    status = main(["-d", "docs", "-o", "export"])

    tc.assertEqual(0, status)
    output = Path("export/chapter")
    tc.assertEqual("original\n", (output / "part.txt").read_text(encoding="utf-8"))
    tc.assertEqual(
        "page\n", (output / "book.zip!/page.txt").read_text(encoding="utf-8")
    )


@pytest.mark.parametrize("option", ["", "--json", "--json-unit"])
def test_mirrored_files_with_same_stem_survive_reruns(
    tmp_path: Path, option: str
) -> None:
    """Distinguish same-stem exports without multiplying files on repeated runs."""
    folder = tmp_path / "input"
    folder.mkdir()
    (folder / "report.txt").write_bytes(b"plain")
    (folder / "report.md").write_bytes(b"markdown")
    (folder / "report.log").write_bytes(b"log")
    output = tmp_path / "export"
    args = ["-d", str(folder), "-o", str(output)]
    if option:
        args.append(option)
    extension = ".json" if option else ".txt"

    tc.assertEqual(0, main(args))
    tc.assertEqual(0, main(args))

    tc.assertCountEqual(
        ["report" + extension, "report.2" + extension, "report.3" + extension],
        [file.name for file in output.iterdir()],
    )
    contents = [file.read_text(encoding="utf-8") for file in output.iterdir()]
    if option:
        tc.assertCountEqual(
            ["plain", "markdown", "log"],
            [json.loads(data)[0]["document"]["units"][0]["text"] for data in contents],
        )
    else:
        tc.assertCountEqual(["plain\n", "markdown\n", "log\n"], contents)


def test_linked_output_names_cannot_overwrite_an_earlier_export(tmp_path: Path) -> None:
    """Recognize collisions even when distinct output names share a file."""
    folder = tmp_path / "input"
    folder.mkdir()
    (folder / "first.md").write_bytes(b"first")
    (folder / "second.md").write_bytes(b"second")
    output = tmp_path / "export"
    output.mkdir()
    (output / "first.txt").touch()
    (output / "second.txt").hardlink_to(output / "first.txt")

    status = main(["-d", str(folder), "-o", str(output)])

    tc.assertEqual(0, status)
    tc.assertEqual(
        {"first\n", "second\n"},
        {file.read_text(encoding="utf-8") for file in output.iterdir()},
    )


@pytest.mark.parametrize("mirror", [True, False])
@pytest.mark.parametrize("nested", [False, True])
def test_reject_output_reachable_through_input_directory_link(
    tmp_path: Path, mirror: bool, nested: bool
) -> None:
    """Prevent folder traversal from reading the CLI's own exports through a link."""
    folder = tmp_path / "input"
    folder.mkdir()
    (folder / "report.md").write_bytes(b"original")
    export = tmp_path / "export"
    export.mkdir()
    target = export
    if nested:
        target = tmp_path / "intermediate"
        target.mkdir()
        (target / "second-link").symlink_to(export, target_is_directory=True)
    (folder / "alias").symlink_to(target, target_is_directory=True)
    output = export if mirror else export / "combined.txt"

    status = main(["-d", str(folder), "-o", str(output)])

    tc.assertEqual(1, status)
    tc.assertEqual([], list(export.iterdir()))


@pytest.mark.parametrize("mirror", [True, False])
def test_new_output_cannot_activate_a_dangling_input_link(
    tmp_path: Path, mirror: bool
) -> None:
    """Keep new output from turning a broken input link into generated content."""
    folder = tmp_path / "input"
    folder.mkdir()
    (folder / "report.md").write_bytes(b"original")
    destination = tmp_path / ("export" if mirror else "export.txt")
    (folder / "alias.txt").symlink_to(destination, target_is_directory=mirror)

    status = main(["-d", str(folder), "-o", str(destination)])

    tc.assertEqual(1, status)
    tc.assertFalse(destination.exists())


@pytest.mark.parametrize("option", ["--file", "--folder"])
def test_missing_input_preserves_previous_output(tmp_path: Path, option: str) -> None:
    """Keep the previous output intact when the input is missing."""
    output = tmp_path / "previous.txt"
    output.write_bytes(b"previous")

    status = main([option, str(tmp_path / "missing"), "-o", str(output)])

    tc.assertEqual(b"previous", output.read_bytes())
    tc.assertEqual(1, status)


@pytest.mark.parametrize("mode", ["file", "combined", "mirrored"])
def test_unrelated_output_can_be_updated(tmp_path: Path, mode: str) -> None:
    """Allow repeated extraction into a separate destination with a shared prefix."""
    folder = tmp_path / "docs"
    folder.mkdir()
    source = folder / "file.txt"
    source.write_bytes(b"original")
    output = tmp_path / "docs-export"
    output.mkdir()
    target = output / "file.txt"
    target.write_bytes(b"previous")
    args = ["-f", str(source)] if mode == "file" else ["-d", str(folder)]

    status = main([*args, "-o", str(output if mode == "mirrored" else target)])

    tc.assertEqual(0, status)
    tc.assertEqual(b"original", source.read_bytes())
    tc.assertEqual("original\n", target.read_text(encoding="utf-8"))


# Output streams and batch failures

RESOURCES = Path(__file__).parent / "resources"


def test_markdown_table(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    """Use the Markdown renderer for tables and keep stdout clean."""
    path = tmp_path / "table.csv"
    path.write_bytes(b"A,B\n1,2\n")
    tc.assertEqual(0, main(["--file", str(path), "--markdown"]))
    output = capsys.readouterr()
    tc.assertEqual(
        "A,B\n1,2\n\n## Tables\n\n| A   | B   |\n|-----|-----|\n| 1   | 2   |\n",
        output.out,
    )
    tc.assertEqual("", output.err)


def test_json_mailbox(capsys: pytest.CaptureFixture[str]) -> None:
    """Produce one independently decodable envelope per message with escaped newlines."""
    path = RESOURCES / "mails/basic_email.mbox"
    tc.assertEqual(0, main(["--file", str(path), "--json"]))
    output = capsys.readouterr()
    first, second = json.loads(output.out)
    tc.assertEqual("\n", output.out[-1])
    tc.assertEqual("", output.err)
    tc.assertEqual(
        "This is the body of the first test email.\nIt has multiple lines.\n\nBest regards,\nJohn",
        sp.document_from_dict(first).full_text,
    )
    tc.assertEqual(
        "Plain text version of the email.", sp.document_from_dict(second).full_text
    )


def test_json_unit_uses_local_text(tmp_path: Path) -> None:
    """Keep each section's text without the parent text override."""
    path = RESOURCES / "modern_ms/word/headings.docx"
    output = tmp_path / "units.json"
    tc.assertEqual(
        0, main(["--file", str(path), "--json-unit", "--output", str(output)])
    )
    (record,) = json.loads(output.read_text())
    document = sp.document_from_dict(record)
    tc.assertEqual(8, len(document.units))
    tc.assertEqual(list(range(1, 9)), [unit.number for unit in document.units])
    original = next(sp.read_file(path))
    tc.assertEqual(
        [unit.text for unit in original.units],
        [unit.text for unit in document.units],
    )
    tc.assertIsNone(document.units[4].images[0].data)
    tc.assertNotIn("document.full_text", document.properties)


@pytest.mark.parametrize("flag", ["--json", "--json-unit"])
def test_json_binary(flag: str, capsys: pytest.CaptureFixture[str]) -> None:
    """Preserve attachment bytes when requested in either JSON mode."""
    path = RESOURCES / "mails/msg_with_attachment.eml"
    tc.assertEqual(0, main(["--file", str(path), flag, "--include-binary"]))
    (record,) = json.loads(capsys.readouterr().out)
    doc = sp.document_from_dict(record)
    tc.assertEqual([249095, 1566612], [len(a.data or b"") for a in doc.attachments])


@pytest.mark.parametrize("flag", ["--json", "--json-unit", "-j", "-u"])
def test_binary_attachments_without_extracted_images(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], flag: str
) -> None:
    """Keep attachment bytes while suppressing extracted images in the same batch.

    Args:
        tmp_path: Folder containing a message and an image-bearing document.
        capsys: Captured CLI output.
        flag: Document or unit JSON output mode.
    """
    message = EmailMessage()
    message.set_content("Body")
    message.add_attachment(
        b"\x00\xff", maintype="application", subtype="octet-stream", filename="data.bin"
    )
    (tmp_path / "mail.eml").write_bytes(message.as_bytes())
    source = RESOURCES / "modern_ms/word/document_with_image.docx"
    (tmp_path / "report.docx").write_bytes(source.read_bytes())

    args = ["--folder", str(tmp_path), flag, "--include-binary", "--no-images"]
    tc.assertEqual(0, main(args))
    output = capsys.readouterr()
    tc.assertEqual("", output.err)
    records = json.loads(output.out)
    tc.assertEqual(2, len(records))
    documents = {
        record["document"]["format"]: sp.document_from_dict(record)
        for record in records
    }
    mail = documents["eml"]
    tc.assertEqual(1, len(mail.attachments))
    tc.assertEqual("data.bin", mail.attachments[0].filename)
    tc.assertEqual(b"\x00\xff", mail.attachments[0].data)
    tc.assertEqual([], list(documents["docx"].iter_images()))


@pytest.mark.parametrize(
    ("flag", "suffix"),
    [("--json", ".json"), ("--json-unit", ".json"), ("--markdown", ".md")],
)
def test_mirrored_output_formats(tmp_path: Path, flag: str, suffix: str) -> None:
    """Choose the format-specific extension and preserve nested folders."""
    folder = tmp_path / "in"
    (folder / "nested").mkdir(parents=True)
    (folder / "nested/Report.txt").write_text("First\nSecond")
    output = tmp_path / "out"
    tc.assertEqual(
        0, main(["--folder", str(folder), flag, "--strict", "--output", str(output)])
    )
    data = (output / "nested" / ("Report" + suffix)).read_text()
    if suffix == ".md":
        tc.assertEqual("First\nSecond\n", data)
    else:
        (record,) = json.loads(data)
        tc.assertEqual("First\nSecond", sp.document_from_dict(record).full_text)


@pytest.mark.parametrize("strict", [False, True])
def test_batch_failure_keeps_successes(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], strict: bool
) -> None:
    """Report each selected failure and finish a valid stream before exiting."""
    bad = tmp_path / "Large.txt"
    bad.write_bytes(b"12345")
    (tmp_path / "ok.txt").write_bytes(b"ok")
    (tmp_path / "ignored.zzzzz").write_bytes(b"skipped")
    args = ["--folder", str(tmp_path), "--max-file-size-mb", str(4 / 1024**2), "--json"]
    status = main(args + (["--strict"] if strict else []))
    output = capsys.readouterr()
    tc.assertEqual(1 if strict else 0, status)
    (record,) = json.loads(output.out)
    tc.assertEqual("ok", sp.document_from_dict(record).full_text)
    tc.assertEqual(
        f"sharepoint2text: {bad}: File size 5 bytes exceeds maximum allowed size of 4 bytes\n",
        output.err,
    )


def test_strict_requires_folder(capsys: pytest.CaptureFixture[str]) -> None:
    """Reject the batch-only flag for a single source."""
    tc.assertEqual(1, main(["--file", "unused", "--strict"]))
    tc.assertEqual(
        "sharepoint2text: --strict can only be used with --folder\n",
        capsys.readouterr().err,
    )


@pytest.mark.parametrize(
    "flags",
    [
        ["--markdown", "--json"],
        ["--json-unit", "--json"],
        ["--markdown", "--json-unit"],
    ],
)
def test_output_modes_are_exclusive(flags: list[str]) -> None:
    """Reject conflicting output modes during argument parsing."""
    tc.assertEqual(2, main(["--file", "unused", *flags]))


def test_command_reports_failed_file_once(tmp_path: Path) -> None:
    """Check stderr without pytest logging handlers installed in the process."""
    import subprocess
    import sys

    bad = tmp_path / "large.txt"
    bad.write_bytes(b"12345")
    (tmp_path / "ok.txt").write_bytes(b"ok")
    result = subprocess.run(
        [
            sys.executable,
            "-m",
            "sharepoint2text.cli",
            "--folder",
            str(tmp_path),
            "--strict",
            "--max-file-size-mb",
            str(4 / 1024**2),
        ],
        capture_output=True,
        text=True,
        check=False,
    )
    tc.assertEqual(1, result.returncode)
    tc.assertEqual("ok\n", result.stdout)
    tc.assertEqual(
        f"sharepoint2text: {bad}: File size 5 bytes exceeds maximum allowed size of 4 bytes\n",
        result.stderr,
    )


def test_strict_mirrored_failure_preserves_success(tmp_path: Path) -> None:
    """Complete successful files even when strict mode fails the batch."""
    folder = tmp_path / "in"
    folder.mkdir()
    (folder / "ok.txt").write_bytes(b"ok")
    (folder / "bad.txt").write_bytes(b"12345")
    output = tmp_path / "out"
    status = main(
        [
            "--folder",
            str(folder),
            "--output",
            str(output),
            "--strict",
            "--json",
            "--max-file-size-mb",
            str(4 / 1024**2),
        ]
    )
    tc.assertEqual(1, status)
    tc.assertEqual([output / "ok.json"], list(output.iterdir()))
    (record,) = json.loads((output / "ok.json").read_text())
    tc.assertEqual("ok", sp.document_from_dict(record).full_text)


def test_mirrored_groups_are_lazy() -> None:
    """Start writing a mailbox without reading ahead to later messages."""
    from collections.abc import Iterator

    from sharepoint2text.cli import _group_results_by_source

    consumed: list[str] = []

    def messages() -> Iterator[sp.ExtractedDocument]:
        """Record when the input iterator advances."""
        for name in ("first", "second"):
            consumed.append(name)
            yield sp.ExtractedDocument(
                format="mbox", source=sp.SourceMetadata(path="mail.mbox")
            )

    groups = _group_results_by_source(messages())
    path, records = next(groups)
    tc.assertEqual(Path("mail.mbox"), path)
    tc.assertEqual(["first"], consumed)
    tc.assertEqual(2, len(list(records)))
    tc.assertEqual(["first", "second"], consumed)
    tc.assertEqual([], list(groups))


# Tables of contents

NAVIGATION = """<html><body><nav role="doc-toc"><h2>Contents</h2><ol>
<li><a href="../Text/part%201.xhtml#one">Start</a><ol>
<li><a href="../Text/part%201.xhtml#two">Topic</a></li></ol></li>
</ol></nav></body></html>"""
CONTENTS = {
    "name": "Contents",
    "entries": [
        {
            "name": "Start",
            "text": "Intro\n\nFirst.",
            "footnote": [],
            "level": "",
            "start_page": "",
            "sections": [
                {
                    "name": "Topic",
                    "text": "Detail\n\nSecond.",
                    "footnote": [],
                    "level": "",
                    "start_page": "",
                    "sections": [],
                }
            ],
        }
    ],
}


@pytest.mark.parametrize("flag", ["--json-unit", "-u"])
def test_unit_output_keeps_bookmark_text_once(flag: str) -> None:
    """Keep distinct page texts without copying the chapter into either page.

    Args:
        flag: Unit output format to exercise.
    """
    chapter = sp.TocEntry("Chapter", text="First\nSecond")
    document = sp.ExtractedDocument(
        "pdf",
        units=[sp.ContentUnit(1, "page", "First"), sp.ContentUnit(2, "page", "Second")],
        tables_of_contents=[sp.TableOfContents(entries=[chapter])],
    )
    args = _build_parser().parse_args(["-f", "report.pdf", flag])
    output = StringIO()

    _write_stream(iter([document]), output, args)

    (record,) = json.loads(output.getvalue())
    decoded = sp.document_from_dict(record)
    tc.assertEqual([sp.TableOfContents(entries=[chapter])], decoded.tables_of_contents)
    first, second = decoded.units
    tc.assertEqual(sp.ContentUnit(1, "page", "First"), first)
    tc.assertEqual(sp.ContentUnit(2, "page", "Second"), second)
    tc.assertEqual([sp.TableOfContents(entries=[chapter])], document.tables_of_contents)


def test_epub_unit_excludes_flat_navigation(tmp_path: Path) -> None:
    """Keep the chapter and its location without duplicating EPUB navigation.

    Args:
        tmp_path: Temporary directory for the book and its unit output.
    """
    path = tmp_path / "book.epub"
    path.write_bytes(_book(NAVIGATION))
    output = tmp_path / "chapter.json"

    tc.assertEqual(0, main(["-f", str(path), "--json-unit", "-o", str(output)]))
    (record,) = json.loads(output.read_text(encoding="utf-8"))
    tc.assertEqual([CONTENTS], record["document"]["tables_of_contents"])
    document = sp.document_from_dict(record)
    tc.assertEqual({}, document.properties)
    (chapter,) = document.units
    tc.assertEqual("Intro\n\nFirst.\n\nDetail\n\nSecond.", chapter.text)
    tc.assertEqual({"epub.href": "Book/Text/part 1.xhtml"}, chapter.properties)


@pytest.mark.parametrize("flags", [[], ["-j"], ["--json"]])
def test_toc_only_output(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], flags: list[str]
) -> None:
    """Write only the original table with its nested entries and section text.

    Args:
        tmp_path: Temporary directory for the test book.
        capsys: Captured CLI output.
        flags: Optional JSON format override.
    """
    path = tmp_path / "book.epub"
    path.write_bytes(_book(NAVIGATION))

    tc.assertEqual(0, main(["-f", str(path), "--toc", *flags]))
    output = capsys.readouterr()
    tc.assertEqual("", output.err)
    if flags:
        tc.assertEqual([CONTENTS], json.loads(output.out))
    else:
        tc.assertEqual(json.dumps(CONTENTS, separators=(",", ":")) + "\n", output.out)


def test_toc_stream_keeps_table_order_across_documents() -> None:
    """Write one line per table and skip documents with no table."""
    first = sp.ExtractedDocument(
        "docx",
        tables_of_contents=[sp.TableOfContents("One"), sp.TableOfContents("Two")],
    )
    second = sp.ExtractedDocument("txt", units=[sp.ContentUnit(1, "document", "Body")])
    third = sp.ExtractedDocument(
        "odt", tables_of_contents=[sp.TableOfContents("Three")]
    )
    args = _build_parser().parse_args(["-d", "books", "--toc"])
    output = StringIO()

    _write_stream(iter([first, second, third]), output, args)

    tc.assertEqual(
        '{"name":"One","entries":[]}\n'
        '{"name":"Two","entries":[]}\n'
        '{"name":"Three","entries":[]}\n',
        output.getvalue(),
    )


@pytest.mark.parametrize(
    ("flags", "suffix", "expected"), [([], ".jsonl", ""), (["--json"], ".json", "[]\n")]
)
def test_toc_mirrors_files_without_navigation(
    tmp_path: Path, flags: list[str], suffix: str, expected: str
) -> None:
    """Mirror sources without a table as an empty result in the chosen format.

    Args:
        tmp_path: Temporary directory for the input and mirrored output.
        flags: Optional JSON format override.
        suffix: Expected output file extension.
        expected: Exact contents of the empty output.
    """
    source = tmp_path / "in"
    source.mkdir()
    (source / "plain.txt").write_text("Body", encoding="utf-8")
    output = tmp_path / "out"

    tc.assertEqual(0, main(["-d", str(source), "--toc", *flags, "-o", str(output)]))
    tc.assertEqual(expected, (output / ("plain" + suffix)).read_text(encoding="utf-8"))


@pytest.mark.parametrize("flag", ["-u", "--json-unit", "--markdown"])
def test_toc_rejects_conflicting_modes(
    flag: str, capsys: pytest.CaptureFixture[str]
) -> None:
    """Reject conflicting output selections before opening the input.

    Args:
        flag: Output option incompatible with the table of contents.
        capsys: Captured CLI output.
    """
    tc.assertEqual(2, main(["-f", "unused.pdf", "--toc", flag]))
    tc.assertEqual("", capsys.readouterr().out)
