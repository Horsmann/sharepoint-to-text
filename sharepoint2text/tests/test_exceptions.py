"""Verify extraction, batch, archive, symbolic link, and SharePoint error handling."""

import io
import json
import logging
import tarfile
import zipfile
from pathlib import Path
from typing import Any, Iterator, Literal, cast
from unittest import TestCase
from unittest.mock import Mock, patch

import pytest

import sharepoint2text as sp
from sharepoint2text import BatchFileResult, read_file, read_many
from sharepoint2text.cli import main
from sharepoint2text.sharepoint_io.exceptions import (
    SharePointAuthError,
    SharePointError,
    SharePointRequestError,
)

tc = TestCase()


def test_extraction_error_defaults() -> None:
    """Check default diagnostics and the absence of an implicit cause."""
    cases = (
        (sp.ExtractionFailedError(), "Extraction failed"),
        (sp.ExtractionFileEncryptedError(), "File is encrypted or password-protected"),
        (
            sp.ExtractionLegacyMicrosoftParsingError(),
            "Error when processing legacy Microsoft Office file",
        ),
        (sp.ExtractionZipBombError(), "ZIP container rejected (possible ZIP bomb)"),
        (
            sp.ExtractionPathTraversalError(unsafe_path="../secret"),
            "Archive entry contains path traversal attempt",
        ),
    )
    for error, message in cases:
        with tc.subTest(error=type(error)):
            tc.assertIsInstance(error, sp.ExtractionError)
            tc.assertEqual(message, str(error))
            tc.assertIsNone(error.__cause__)


def test_custom_extraction_messages_and_causes() -> None:
    """Preserve explicit messages, including empty strings, and the original cause."""
    cause = OSError("read interrupted")
    for message in ("custom diagnostic", "", "  "):
        errors = (
            sp.ExtractionFailedError(message, cause=cause),
            sp.ExtractionFileEncryptedError(message, cause=cause),
            sp.ExtractionFileFormatNotSupportedError(message, cause=cause),
            sp.ExtractionLegacyMicrosoftParsingError(message, cause=cause),
            sp.ExtractionZipBombError(message, cause=cause),
            sp.ExtractionPathTraversalError(
                message, unsafe_path="../secret", cause=cause
            ),
            sp.ExtractionFileTooLargeError(
                message, max_size=2, actual_size=3, cause=cause
            ),
        )
        for error in errors:
            with tc.subTest(error=type(error), message=message):
                tc.assertIsInstance(error, sp.ExtractionError)
                tc.assertEqual(message, str(error))
                tc.assertIs(cause, error.__cause__)


def test_missing_format_is_a_configuration_error() -> None:
    """Reject missing format hints before iteration as a configuration error."""
    with tc.assertRaises(sp.InvalidConfigurationError) as raised:
        sp.read_bytes(b"")
    tc.assertIsInstance(raised.exception, ValueError)
    tc.assertNotIsInstance(raised.exception, sp.ExtractionError)
    tc.assertEqual(
        "Either mime_type or extension must be provided", str(raised.exception)
    )


def test_oversized_input_reports_both_sizes() -> None:
    """Report the configured limit and actual byte count one byte over the limit."""
    with tc.assertRaises(sp.ExtractionFileTooLargeError) as raised:
        sp.read_bytes(
            b"abc", extension="txt", options=sp.ExtractionOptions(max_file_size=2)
        )
    tc.assertEqual(
        "File size 3 bytes exceeds maximum allowed size of 2 bytes",
        str(raised.exception),
    )
    tc.assertEqual(2, raised.exception.max_size)
    tc.assertEqual(3, raised.exception.actual_size)
    tc.assertIsNone(raised.exception.__cause__)


def test_archive_error_quotes_member_names_in_encounter_order() -> None:
    """Preserve the virtual archive path and escape newlines in member diagnostics."""
    first = sp.ArchiveMemberFailure("z\n.txt", "OSError", "read failed")
    second = sp.ArchiveMemberFailure("a.pdf", "ValueError", "invalid PDF")
    error = sp.ArchiveExtractionError("outer.zip/inner.zip", (first, second))

    tc.assertIsInstance(error, sp.ExtractionFailedError)
    tc.assertEqual("outer.zip/inner.zip", error.archive_path)
    tc.assertEqual((first, second), error.failures)
    tc.assertEqual(
        "Archive member 'z\\n.txt' failed: read failed; Archive member 'a.pdf' failed: invalid PDF",
        str(error),
    )


@pytest.mark.parametrize(
    "cause",
    [OSError("read failed"), ValueError("invalid input"), TypeError("bad type")],
)
def test_readers_wrap_extractor_failures_on_iteration(
    tmp_path: Path, cause: Exception
) -> None:
    """Keep the original extractor failure and identify the source.

    Args:
        tmp_path: Temporary directory for the file reader.
        cause: Failure raised by the selected extractor.
    """
    path = tmp_path / "input.txt"
    path.write_bytes(b"text")
    extractor = Mock(side_effect=cause)
    with patch("sharepoint2text._api._get_extractor", return_value=extractor):
        file_documents = sp.read_file(path)
        memory_documents = sp.read_bytes(b"text", extension="txt")

    for documents, message in (
        (file_documents, f"Failed to extract file: {path}"),
        (memory_documents, "Failed to extract in-memory data: in_memory.txt"),
    ):
        with tc.assertRaises(sp.ExtractionFailedError) as raised:
            next(documents)
        tc.assertIs(type(raised.exception), sp.ExtractionFailedError)
        tc.assertEqual(message, str(raised.exception))
        tc.assertIs(cause, raised.exception.__cause__)


def test_readers_propagate_extraction_errors_unchanged(tmp_path: Path) -> None:
    """Preserve the exact typed exception and unsafe archive path.

    Args:
        tmp_path: Temporary directory for the file reader.
    """
    path = tmp_path / "input.txt"
    path.write_bytes(b"text")
    error = sp.ExtractionPathTraversalError(unsafe_path="../secret")
    with patch(
        "sharepoint2text._api._get_extractor", return_value=Mock(side_effect=error)
    ):
        for documents in (sp.read_file(path), sp.read_bytes(b"text", extension="txt")):
            with tc.assertRaises(sp.ExtractionPathTraversalError) as raised:
                next(documents)
            tc.assertIs(error, raised.exception)
            tc.assertEqual("../secret", raised.exception.unsafe_path)


# Batch failure policies, diagnostic logs and partial results


def test_default_warns_without_logging_handlers(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], monkeypatch: pytest.MonkeyPatch
) -> None:
    """Keep the default warning visible even with a result callback.

    Args:
        tmp_path: Directory for the oversized file.
        capsys: Capture the logging fallback on stderr.
        monkeypatch: Isolate the API logger from pytest's root handlers.
    """
    path = tmp_path / "large.txt"
    path.write_bytes(b"123")
    reports: list[sp.BatchFileResult] = []
    monkeypatch.setattr(logging.getLogger("sharepoint2text._api"), "propagate", False)

    documents = sp.read_many(
        tmp_path,
        ["txt"],
        options=sp.ExtractionOptions(max_file_size=2),
        on_file_result=reports.append,
    )
    tc.assertEqual([], list(documents))
    tc.assertEqual(1, len(reports))
    tc.assertEqual(
        f"sharepoint2text: {path}: File size 3 bytes exceeds maximum allowed size of 2 bytes\n",
        capsys.readouterr().err,
    )


@pytest.mark.parametrize("errors", ["continue", "raise"])
def test_batch_failure_logs_and_reports_before_policy_action(
    tmp_path: Path,
    caplog: pytest.LogCaptureFixture,
    errors: Literal["continue", "raise"],
) -> None:
    """Visit both failed files or stop at the first and preserve its exception.

    Args:
        tmp_path: Folder containing two oversized files.
        caplog: Log records emitted while reading files.
        errors: Requested batch policy.
    """
    for name in ("first.txt", "second.txt"):
        (tmp_path / name).write_bytes(b"123")
    reports: list[sp.BatchFileResult] = []
    documents = sp.read_many(
        tmp_path,
        ["txt"],
        errors=errors,
        options=sp.ExtractionOptions(max_file_size=2),
        on_file_result=reports.append,
    )
    tc.assertEqual([], reports)
    if errors == "raise":
        with tc.assertRaises(sp.ExtractionFileTooLargeError) as raised:
            next(documents)
        tc.assertEqual(1, len(reports))
        tc.assertIs(raised.exception, reports[0].error)
        tc.assertEqual([], list(documents))
    else:
        tc.assertEqual([], list(documents))
        tc.assertEqual(2, len(reports))

    level = logging.ERROR if errors == "raise" else logging.WARNING
    reason = "File size 3 bytes exceeds maximum allowed size of 2 bytes"
    tc.assertEqual(
        [
            ("sharepoint2text._api", level, f"sharepoint2text: {report.path}: {reason}")
            for report in reports
        ],
        [record for record in caplog.record_tuples if record[1] >= logging.WARNING],
    )


def test_raise_preserves_partial_documents_and_io_failure(
    tmp_path: Path, caplog: pytest.LogCaptureFixture, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Log the reason and propagate the original I/O error after a partial result.

    Args:
        tmp_path: Directory containing the selected file.
        caplog: Capture the error and its document count.
        monkeypatch: Simulate an interrupted input stream.
    """
    path = tmp_path / "partial.txt"
    path.touch()
    failure = OSError("read interrupted")
    first = sp.ExtractedDocument(format="txt")
    reports: list[sp.BatchFileResult] = []

    def interrupted_read(path: Path, **kwargs: Any) -> Iterator[sp.ExtractedDocument]:
        """Simulate a read error after the first document."""
        yield first
        raise failure

    monkeypatch.setattr("sharepoint2text._api.read_file", interrupted_read)
    documents = sp.read_many(
        tmp_path, ["txt"], errors="raise", on_file_result=reports.append
    )
    tc.assertIs(first, next(documents))
    with tc.assertRaises(OSError) as raised:
        next(documents)
    tc.assertIs(failure, raised.exception)
    tc.assertEqual([sp.BatchFileResult(path, 1, failure)], reports)
    (record,) = [item for item in caplog.records if item.levelno >= logging.WARNING]
    tc.assertEqual(logging.ERROR, record.levelno)
    tc.assertEqual(f"sharepoint2text: {path}: read interrupted", record.getMessage())
    tc.assertEqual(1, record.__dict__["documents_extracted"])
    tc.assertEqual("OSError", record.__dict__["error_type"])


def test_invalid_batch_policy_is_rejected_immediately(tmp_path: Path) -> None:
    """Validate the error policy before returning an iterator over an empty folder.

    Args:
        tmp_path: Empty input folder.
    """
    with tc.assertRaises(sp.InvalidConfigurationError) as invalid:
        sp.read_many(tmp_path, ["txt"], errors=cast(Any, "ignore"))
    tc.assertEqual("errors must be 'continue' or 'raise'", str(invalid.exception))
    with tc.assertRaises(TypeError) as wrong_type:
        sp.read_many(tmp_path, ["txt"], errors=cast(Any, None))
    tc.assertEqual("errors must be a string", str(wrong_type.exception))


@pytest.mark.parametrize("errors", ["continue", "raise"])
def test_failed_callback_cannot_hide_batch_log(
    tmp_path: Path,
    caplog: pytest.LogCaptureFixture,
    monkeypatch: pytest.MonkeyPatch,
    errors: Literal["continue", "raise"],
) -> None:
    """Preserve file and cause evidence even when the result callback fails.

    Args:
        tmp_path: Directory containing the selected file.
        caplog: Capture the diagnostic produced before the callback.
        monkeypatch: Simulate an extractor wrapping a parser error.
        errors: Requested batch policy.
    """
    path = tmp_path / "broken.txt"
    path.touch()

    def failed_read(path: Path, **kwargs: Any) -> Iterator[sp.ExtractedDocument]:
        """Simulate an extractor reporting a parser failure."""
        raise sp.ExtractionFailedError("parse failed") from ValueError("invalid header")

    def failed_callback(result: sp.BatchFileResult) -> None:
        """Fail after the batch reader has logged the original problem."""
        raise RuntimeError("callback failed")

    monkeypatch.setattr("sharepoint2text._api.read_file", failed_read)
    documents = sp.read_many(
        tmp_path, ["txt"], errors=errors, on_file_result=failed_callback
    )
    with tc.assertRaises(RuntimeError) as raised:
        next(documents)
    tc.assertEqual("callback failed", str(raised.exception))
    (record,) = [item for item in caplog.records if item.levelno >= logging.WARNING]
    tc.assertEqual(
        logging.ERROR if errors == "raise" else logging.WARNING, record.levelno
    )
    tc.assertEqual(str(path), record.__dict__["file_path"])
    reason = "parse failed (ValueError: invalid header)"
    tc.assertEqual(reason, record.__dict__["error_message"])
    tc.assertEqual(f"sharepoint2text: {path}: {reason}", record.getMessage())


# Archive failures and batch recovery

_MIXED = {
    "first.txt": b"First",
    "drafts/broken.docx": b"bad",
    "ignored.unknown": b"ignored",
    "second.txt": b"Second",
    "empty.pdf": b"",
    "last.txt": b"Last",
}


def _archive(extension: str, entries: dict[str, bytes]) -> bytes:
    """Pack ordered members using the requested container."""
    buffer = io.BytesIO()
    if extension == "zip":
        with zipfile.ZipFile(buffer, "w") as bundle:
            for name, payload in entries.items():
                bundle.writestr(name, payload)
    else:
        with tarfile.open(fileobj=buffer, mode="w:gz") as tar:
            for name, payload in entries.items():
                member = tarfile.TarInfo(name)
                member.size = len(payload)
                tar.addfile(member, io.BytesIO(payload))
    return buffer.getvalue()


@pytest.mark.parametrize(
    "extension", ["docx", "pptx", "odt", "odp", "ods", "odg", "odf", "epub", "xlsx"]
)
def test_malformed_packages_keep_original_cause(tmp_path: Path, extension: str) -> None:
    """Normalize malformed containers for both public readers.

    Args:
        tmp_path: Temporary input directory.
        extension: ZIP-based document format to exercise.
    """
    path = tmp_path / f"bad.{extension}"
    path.write_bytes(b"bad")
    for reader in (sp.read_file(path), sp.read_bytes(b"bad", filename=path.name)):
        with tc.assertRaises(sp.ExtractionFailedError) as raised:
            next(reader)
        tc.assertEqual(
            f"Failed to extract {extension.upper()} file", str(raised.exception)
        )
        tc.assertIsInstance(raised.exception.__cause__, zipfile.BadZipFile)


def test_malformed_file_does_not_stop_batch(tmp_path: Path) -> None:
    """Continue into a subdirectory after reporting a corrupt document.

    Args:
        tmp_path: Temporary input directory.
    """
    bad = tmp_path / "bad.docx"
    bad.write_bytes(b"bad")
    child = tmp_path / "child"
    child.mkdir()
    good = child / "good.txt"
    good.write_bytes(b"Hello")
    reports: list[sp.BatchFileResult] = []
    docs = sp.read_many(
        tmp_path, extract_all_supported=True, on_file_result=reports.append
    )
    tc.assertEqual(["Hello"], [doc.full_text for doc in docs])
    tc.assertEqual(2, len(reports))
    tc.assertEqual(bad, reports[0].path)
    tc.assertEqual(0, reports[0].documents_extracted)
    tc.assertIsInstance(reports[0].error, sp.ExtractionFailedError)
    tc.assertEqual(sp.BatchFileResult(good, 1), reports[1])


@pytest.mark.parametrize("extension", ["zip", "tar.gz"])
def test_partial_archive_reports_all_failed_members(
    tmp_path: Path, extension: str
) -> None:
    """Report one failed file with ordered member details and all successes.

    Args:
        tmp_path: Temporary input directory.
        extension: Archive format to exercise.
    """
    path = tmp_path / f"mixed.{extension}"
    path.write_bytes(_archive(extension, _MIXED))
    reports: list[sp.BatchFileResult] = []
    docs = sp.read_many(
        tmp_path, extract_all_supported=True, on_file_result=reports.append
    )
    tc.assertEqual(["First", "Second", "Last"], [doc.full_text for doc in docs])
    (report,) = reports
    tc.assertEqual(path, report.path)
    tc.assertEqual(3, report.documents_extracted)
    tc.assertFalse(report.succeeded)
    tc.assertIsInstance(report.error, sp.ArchiveExtractionError)
    tc.assertEqual(
        (
            sp.ArchiveMemberFailure(
                "drafts/broken.docx",
                "ExtractionFailedError",
                "Failed to extract DOCX file",
            ),
            sp.ArchiveMemberFailure(
                "empty.pdf", "ExtractionFailedError", "Failed to extract PDF file"
            ),
        ),
        report.error.failures,
    )


@pytest.mark.parametrize("extension", ["zip", "tar.gz"])
def test_raise_stops_at_first_member_failure(tmp_path: Path, extension: str) -> None:
    """Report partial progress before raising the same error to the caller.

    Args:
        tmp_path: Temporary input directory.
        extension: Archive format to exercise.
    """
    path = tmp_path / f"mixed.{extension}"
    path.write_bytes(_archive(extension, _MIXED))
    reports: list[sp.BatchFileResult] = []
    docs = sp.read_many(
        tmp_path,
        extract_all_supported=True,
        errors="raise",
        on_file_result=reports.append,
    )
    tc.assertEqual("First", next(docs).full_text)
    tc.assertEqual([], reports)
    with tc.assertRaises(sp.ArchiveExtractionError) as raised:
        next(docs)
    tc.assertEqual([sp.BatchFileResult(path, 1, raised.exception)], reports)
    tc.assertIsInstance(raised.exception.__cause__, sp.ExtractionFailedError)
    tc.assertIsInstance(raised.exception.__cause__.__cause__, zipfile.BadZipFile)
    tc.assertEqual("drafts/broken.docx", raised.exception.failures[0].member)
    tc.assertEqual([], list(docs))


@pytest.mark.parametrize("strict", [False, True])
def test_cli_keeps_valid_json_and_reports_member(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], strict: bool
) -> None:
    """Diagnose a failed PDF exactly once and finish writing later members.

    Args:
        tmp_path: Temporary input directory.
        capsys: Captured CLI streams.
        strict: Whether partial success should exit with an error.
    """
    path = tmp_path / "bundle.zip"
    path.write_bytes(_archive("zip", {"a.txt": b"A", "bad.pdf": b"", "b.txt": b"B"}))
    args = ["--folder", str(tmp_path), "--json"]
    status = main(args + (["--strict"] if strict else []))
    output = capsys.readouterr()
    tc.assertEqual(1 if strict else 0, status)
    tc.assertEqual(
        ["A", "B"],
        [sp.document_from_dict(obj).full_text for obj in json.loads(output.out)],
    )
    tc.assertEqual(
        f"sharepoint2text: {path}: Archive member 'bad.pdf' failed: Failed to extract PDF file\n",
        output.err,
    )


def test_cli_handles_bad_docx(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    """Return a controlled error instead of a traceback for a malformed file.

    Args:
        tmp_path: Temporary input directory.
        capsys: Captured CLI streams.
    """
    path = tmp_path / "bad.docx"
    path.write_bytes(b"bad")
    tc.assertEqual(1, main(["--file", str(path)]))
    output = capsys.readouterr()
    tc.assertEqual("", output.out)
    tc.assertEqual("sharepoint2text: Failed to extract DOCX file\n", output.err)


def test_memory_archive_warns_with_real_name(caplog: pytest.LogCaptureFixture) -> None:
    """Keep best-effort extraction and identify the original source in warnings.

    Args:
        caplog: Log records emitted during extraction.
    """
    data = _archive("zip", {"bad.docx": b"bad", "ok.txt": b"OK"})
    (doc,) = sp.read_bytes(data, filename="Team/Bundle.zip")
    tc.assertEqual("OK", doc.full_text)
    tc.assertEqual(
        [
            "Team/Bundle.zip: Archive member 'bad.docx' failed: Failed to extract DOCX file"
        ],
        [
            record.getMessage()
            for record in caplog.records
            if record.levelno >= logging.WARNING
        ],
    )


def test_memory_archive_deferred_error() -> None:
    """Raise after successful members without retaining failed parser tracebacks."""
    data = _archive("zip", _MIXED)
    docs = sp.read_bytes(
        data,
        filename="Team/Bundle.zip",
        options=sp.ExtractionOptions(archive_errors="raise_after"),
    )
    tc.assertEqual("First", next(docs).full_text)
    tc.assertEqual("Second", next(docs).full_text)
    tc.assertEqual("Last", next(docs).full_text)
    with tc.assertRaises(sp.ArchiveExtractionError) as raised:
        next(docs)
    tc.assertEqual("Team/Bundle.zip", raised.exception.archive_path)
    tc.assertEqual(2, len(raised.exception.failures))
    tc.assertIsNone(raised.exception.__cause__)


def test_invalid_archive_policy_is_rejected_immediately(tmp_path: Path) -> None:
    """Validate the policy before opening a file or consuming bytes.

    Args:
        tmp_path: Temporary input directory.
    """
    for invalid in ("ignore", "", None):
        with tc.subTest(invalid=invalid):
            expected = TypeError if invalid is None else sp.InvalidConfigurationError
            with tc.assertRaises(expected):
                sp.read_file(
                    tmp_path / "missing.zip",
                    options=sp.ExtractionOptions(archive_errors=cast(Any, invalid)),
                )
            with tc.assertRaises(expected):
                sp.read_bytes(
                    b"",
                    extension="zip",
                    options=sp.ExtractionOptions(archive_errors=cast(Any, invalid)),
                )


def test_malformed_workbook_xml_keeps_cause() -> None:
    """Catch the XML parse error raised by the workbook reader."""
    from xml.etree.ElementTree import ParseError

    data = _archive("zip", {"[Content_Types].xml": b"<"})
    with tc.assertRaises(sp.ExtractionFailedError) as raised:
        next(sp.read_bytes(data, filename="bad.xlsx"))
    tc.assertEqual("Failed to extract XLSX file", str(raised.exception))
    tc.assertIsInstance(raised.exception.__cause__, (ParseError, SyntaxError))


def _stored_7z() -> bytes:
    """Return a real archive with one stored stream per file."""
    from base64 import b64decode

    # Stored 7z containing a.txt ("A"), b.docx ("bad") and c.txt ("C").
    return b64decode(
        "N3q8ryccAAQWFrH/XAAAAAAAAAAgAAAAAAAAAHawDl9BYmFkQwAAgTMHrk+eMHeX"
        "bJmmRKYDF8PVN6tbWm8tOKzi4wKxozT0S2vuYF2JEIgnou6KgM2PVgb3w5ZDM7Sc"
        "j4W91bL4nNUTaEJXe7TRt1rpi4B/bW9k5sAAABcGBQEJVwAHCwEAASMDAQEFXQAQ"
        "AAAMegoBB7jDogAA"
    )


@pytest.mark.parametrize("all_files", [False, True])
def test_7z_read_independent_streams(tmp_path: Path, all_files: bool) -> None:
    """Read each member at its own offset even when earlier streams are skipped.

    Args:
        tmp_path: Temporary output directory.
        all_files: Whether to read the entire archive or only the last member.
    """
    from sharepoint2text.parsing.extractors.util.sevenzip import SevenZipFile

    with SevenZipFile(io.BytesIO(_stored_7z())) as archive:
        if all_files:
            archive.extractall(str(tmp_path))
            tc.assertEqual(b"A", (tmp_path / "a.txt").read_bytes())
            tc.assertEqual(b"bad", (tmp_path / "b.docx").read_bytes())
        else:
            archive.extract(str(tmp_path), ["c.txt"])
            tc.assertFalse((tmp_path / "a.txt").exists())
            tc.assertFalse((tmp_path / "b.docx").exists())
        tc.assertEqual(b"C", (tmp_path / "c.txt").read_bytes())


def test_7z_member_recovery(tmp_path: Path) -> None:
    """Keep reading a real 7z archive after an invalid DOCX.

    Args:
        tmp_path: Temporary input directory.
    """
    path = tmp_path / "bundle.7z"
    path.write_bytes(_stored_7z())
    reports: list[sp.BatchFileResult] = []
    docs = sp.read_many(tmp_path, ["7z"], on_file_result=reports.append)
    tc.assertEqual(["A", "C"], [doc.full_text for doc in docs])
    (report,) = reports
    tc.assertEqual(2, report.documents_extracted)
    tc.assertIsInstance(report.error, sp.ArchiveExtractionError)
    tc.assertEqual("b.docx", report.error.failures[0].member)


def test_failed_member_read_preserves_following_members(tmp_path: Path) -> None:
    """Attribute a bad ZIP checksum to the damaged entry.

    Args:
        tmp_path: Temporary input directory.
    """
    data = _archive("zip", {"bad.txt": b"ORIGINAL", "ok.txt": b"OK"})
    (tmp_path / "bundle.zip").write_bytes(data.replace(b"ORIGINAL", b"MODIFIED"))
    reports: list[sp.BatchFileResult] = []
    docs = sp.read_many(tmp_path, ["zip"], on_file_result=reports.append)
    tc.assertEqual(["OK"], [doc.full_text for doc in docs])
    (report,) = reports
    tc.assertEqual(1, report.documents_extracted)
    tc.assertIsInstance(report.error, sp.ArchiveExtractionError)
    tc.assertEqual("bad.txt", report.error.failures[0].member)


def test_all_failed_and_all_skipped_archives_are_distinct(tmp_path: Path) -> None:
    """Distinguish unreadable selected members from intentionally ignored ones.

    Args:
        tmp_path: Temporary input directory.
    """
    bad = tmp_path / "failed.zip"
    bad.write_bytes(_archive("zip", {"bad.pdf": b""}))
    skipped = tmp_path / "skipped.zip"
    skipped.write_bytes(
        _archive("zip", {"nested.zip": b"", ".hidden.pdf": b"", "x.unknown": b""})
    )
    reports: list[sp.BatchFileResult] = []
    docs = sp.read_many(tmp_path, ["zip"], on_file_result=reports.append)
    tc.assertEqual([], list(docs))
    tc.assertEqual(2, len(reports))
    by_path = {report.path: report for report in reports}
    tc.assertEqual(sp.BatchFileResult(skipped, 0), by_path[skipped])
    tc.assertEqual(0, by_path[bad].documents_extracted)
    tc.assertIsInstance(by_path[bad].error, sp.ArchiveExtractionError)


@pytest.mark.parametrize("extension", ["xls", "xlt"])
def test_mislabeled_truncated_excel_package(extension: str) -> None:
    """Preserve the legacy error type when xlrd detects a truncated ZIP.

    Args:
        extension: Legacy Excel document or template.
    """
    with tc.assertRaises(sp.ExtractionLegacyMicrosoftParsingError) as raised:
        next(sp.read_bytes(b"PK\x03\x04", extension=extension))
    tc.assertEqual("Failed to extract XLS file", str(raised.exception))
    tc.assertIsInstance(raised.exception.__cause__, zipfile.BadZipFile)


def test_batch_log_includes_underlying_member_cause(
    tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    """Log the underlying format error once with its member and archive.

    Args:
        tmp_path: Temporary input directory.
        caplog: Records emitted by the batch reader.
    """
    path = tmp_path / "bundle.zip"
    path.write_bytes(_archive("zip", {"bad.docx": b"bad"}))
    with tc.assertRaises(sp.ArchiveExtractionError):
        next(sp.read_many(tmp_path, ["zip"], errors="raise"))
    tc.assertEqual(
        [
            f"sharepoint2text: {path}: Archive member 'bad.docx' failed: "
            "Failed to extract DOCX file (BadZipFile: File is not a zip file)"
        ],
        [
            record.getMessage()
            for record in caplog.records
            if record.levelno >= logging.WARNING
        ],
    )


# Symbolic links in filesystem inputs


def _warnings(caplog: pytest.LogCaptureFixture) -> list[str]:
    """Collect complete warning messages independently of the configured log level."""
    return [
        record.getMessage()
        for record in caplog.records
        if record.levelno == logging.WARNING
    ]


@pytest.mark.parametrize("recursive", [False, True])
def test_batch_skips_links(
    tmp_path: Path, caplog: pytest.LogCaptureFixture, recursive: bool
) -> None:
    """Skip linked files, directories and dangling links before selecting inputs.

    Args:
        tmp_path: Isolated test directory.
        caplog: Captured log records.
        recursive: Whether to descend into real directories.

    Returns:
        None.
    """
    folder = tmp_path / "input"
    folder.mkdir()
    regular = folder / "regular.txt"
    regular.write_bytes(b"regular")
    outside = tmp_path / "outside"
    outside.mkdir()
    target = outside / "private.txt"
    target.write_bytes(b"private")
    links = [folder / "file.txt", folder / "directory", folder / "broken.txt"]
    links[0].symlink_to(target)
    links[1].symlink_to(outside, target_is_directory=True)
    links[2].symlink_to(tmp_path / "missing")
    reports: list[BatchFileResult] = []
    documents = read_many(
        folder, ["txt"], recursive=recursive, on_file_result=reports.append
    )
    tc.assertEqual(["regular"], [document.full_text for document in documents])
    tc.assertEqual([regular], [report.path for report in reports])
    tc.assertCountEqual(
        [f"Skipping symbolic link {str(link)!r}" for link in links], _warnings(caplog)
    )


@pytest.mark.parametrize("directory", [False, True])
@pytest.mark.parametrize("dangling", [False, True])
def test_explicit_input_link(
    tmp_path: Path, caplog: pytest.LogCaptureFixture, directory: bool, dangling: bool
) -> None:
    """Skip explicitly requested links before checking the target or routing the file.

    Args:
        tmp_path: Isolated test directory.
        caplog: Captured log records.
        directory: Whether the input is a folder.
        dangling: Whether the link has no target.

    Returns:
        None.
    """
    target = tmp_path / "target"
    if not dangling:
        if directory:
            target.mkdir()
            (target / "nested.txt").write_bytes(b"nested")
        else:
            target.write_bytes(b"content")
    link = tmp_path / "link.txt"
    link.symlink_to(target, target_is_directory=directory)
    documents = read_many(link, ["txt"]) if directory else read_file(link)
    tc.assertEqual([], list(documents))
    tc.assertEqual([f"Skipping symbolic link {str(link)!r}"], _warnings(caplog))


@pytest.mark.parametrize("directory", [False, True])
def test_input_replaced_before_iteration(
    tmp_path: Path, caplog: pytest.LogCaptureFixture, directory: bool
) -> None:
    """Recheck a lazy input if it becomes a link before iteration.

    Args:
        tmp_path: Isolated test directory.
        caplog: Captured log records.
        directory: Whether to replace a folder or a file.

    Returns:
        None.
    """
    source = tmp_path / "source.txt"
    if directory:
        source.mkdir()
        (source / "file.txt").write_bytes(b"content")
        documents = read_many(source, ["txt"])
    else:
        source.write_bytes(b"content")
        documents = read_file(source)
    target = source.rename(tmp_path / "target")
    source.symlink_to(target, target_is_directory=directory)
    tc.assertEqual([], list(documents))
    tc.assertEqual([f"Skipping symbolic link {str(source)!r}"], _warnings(caplog))


@pytest.mark.parametrize("option", ["--file", "--folder"])
def test_cli_skips_dangling_input(
    tmp_path: Path, caplog: pytest.LogCaptureFixture, option: str
) -> None:
    """Warn about a dangling CLI input without touching previous output.

    Args:
        tmp_path: Isolated test directory.
        caplog: Captured log records.
        option: CLI input selection flag.

    Returns:
        None.
    """
    link = tmp_path / "link.txt"
    link.symlink_to(tmp_path / "missing", target_is_directory=option == "--folder")
    output = tmp_path / "export.txt"
    output.write_bytes(b"previous")
    tc.assertEqual(1, main([option, str(link), "-o", str(output)]))
    tc.assertEqual(b"previous", output.read_bytes())
    tc.assertEqual([f"Skipping symbolic link {str(link)!r}"], _warnings(caplog))


@pytest.mark.parametrize("cycle", [False, True])
def test_cli_warns_once_when_replacing_output(
    tmp_path: Path, caplog: pytest.LogCaptureFixture, cycle: bool
) -> None:
    """Keep warnings unique during CLI output safety checks.

    Args:
        tmp_path: Isolated test directory.
        caplog: Captured log records.
        cycle: Whether the symbolic link points to itself.

    Returns:
        None.
    """
    folder = tmp_path / "input"
    folder.mkdir()
    regular = folder / "regular.txt"
    regular.write_bytes(b"regular")
    link = folder / "alias.txt"
    link.symlink_to(link if cycle else regular)
    output = tmp_path / "export.txt"
    output.write_bytes(b"previous")
    tc.assertEqual(0, main(["-d", str(folder), "-o", str(output), "--strict"]))
    tc.assertEqual(b"regular\n", output.read_bytes())
    tc.assertEqual([f"Skipping symbolic link {str(link)!r}"], _warnings(caplog))


# SharePoint errors


def test_sharepoint_auth_error() -> None:
    """Allow authentication failures to be caught as SharePoint errors."""
    error = SharePointAuthError("Invalid token")
    tc.assertIsInstance(error, SharePointError)
    tc.assertEqual("Invalid token", str(error))


def test_sharepoint_request_error_preserves_response_details() -> None:
    """Distinguish a missing response from an empty or populated response."""
    url = "https://example.test/files"
    for status, body in ((None, None), (503, ""), (403, "Forbidden")):
        with tc.subTest(status=status, body=body):
            error = SharePointRequestError(
                "Request failed", status_code=status, body=body, url=url
            )
            tc.assertIsInstance(error, SharePointError)
            tc.assertEqual("Request failed", str(error))
            tc.assertEqual(status, error.status_code)
            tc.assertEqual(body, error.body)
            tc.assertEqual(url, error.url)
