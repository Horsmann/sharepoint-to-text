"""Verify Markdown, newline-delimited envelopes and partial batch failures."""

import json
from email.message import EmailMessage
from pathlib import Path
from unittest import TestCase

import pytest

import sharepoint2text as sp
from sharepoint2text.cli import main

tc = TestCase()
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


def test_jsonl_mailbox(capsys: pytest.CaptureFixture[str]) -> None:
    """Produce one independently decodable envelope per message with escaped newlines."""
    path = RESOURCES / "mails/basic_email.mbox"
    tc.assertEqual(0, main(["--file", str(path), "--jsonl"]))
    output = capsys.readouterr()
    first, second, trailing = output.out.split("\n")
    tc.assertEqual("", trailing)
    tc.assertEqual("", output.err)
    tc.assertEqual(
        "This is the body of the first test email.\nIt has multiple lines.\n\nBest regards,\nJohn",
        sp.document_from_json(first).full_text,
    )
    tc.assertEqual(
        "Plain text version of the email.", sp.document_from_json(second).full_text
    )


def test_jsonl_unit_uses_local_text(tmp_path: Path) -> None:
    """Emit individual units to a combined output without the parent's text override."""
    path = RESOURCES / "modern_ms/word/headings.docx"
    output = tmp_path / "units.jsonl"
    tc.assertEqual(
        0, main(["--file", str(path), "--jsonl-unit", "--output", str(output)])
    )
    records = [sp.document_from_json(line) for line in output.read_text().splitlines()]
    tc.assertEqual(8, len(records))
    tc.assertEqual(list(range(1, 9)), [item.units[0].number for item in records])
    for item in records:
        tc.assertEqual(1, len(item.units))
        tc.assertEqual(item.units[0].text, item.full_text)
        tc.assertNotIn("document.full_text", item.properties)


@pytest.mark.parametrize("flag", ["--jsonl", "--jsonl-unit"])
def test_jsonl_binary(flag: str, capsys: pytest.CaptureFixture[str]) -> None:
    """Preserve attachment bytes when requested in either JSON Lines mode."""
    path = RESOURCES / "mails/msg_with_attachment.eml"
    tc.assertEqual(0, main(["--file", str(path), flag, "--include-binary"]))
    (line,) = capsys.readouterr().out.splitlines()
    doc = sp.document_from_json(line)
    tc.assertEqual([249095, 1566612], [len(a.data or b"") for a in doc.attachments])


@pytest.mark.parametrize("flag", ["--json", "--json-unit", "--jsonl", "--jsonl-unit"])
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
    if flag in ("--jsonl", "--jsonl-unit"):
        records = [json.loads(line) for line in output.out.splitlines()]
    else:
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
    [("--jsonl", ".jsonl"), ("--jsonl-unit", ".jsonl"), ("--markdown", ".md")],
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
        tc.assertEqual("First\nSecond", sp.document_from_json(data).full_text)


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
    [["--jsonl", "--json"], ["--jsonl-unit", "--jsonl"], ["--markdown", "--json-unit"]],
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
            "--jsonl",
            "--max-file-size-mb",
            str(4 / 1024**2),
        ]
    )
    tc.assertEqual(1, status)
    tc.assertEqual([output / "ok.jsonl"], list(output.iterdir()))
    tc.assertEqual(
        "ok", sp.document_from_json((output / "ok.jsonl").read_text()).full_text
    )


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
