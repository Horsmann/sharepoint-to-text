"""Verify extraction, batch processing, and SharePoint exception contracts."""

import logging
from pathlib import Path
from typing import Any, Iterator, Literal, cast
from unittest import TestCase
from unittest.mock import Mock, patch

import pytest

import sharepoint2text as sp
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
        sp.read_bytes(b"abc", extension="txt", max_file_size=2)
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
        tmp_path, ["txt"], max_file_size=2, on_file_result=reports.append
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
        tmp_path, ["txt"], errors=errors, max_file_size=2, on_file_result=reports.append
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
