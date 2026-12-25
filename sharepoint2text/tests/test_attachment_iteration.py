"""Verify lazy traversal of raw and already extracted mail attachments."""

import io
from email.message import EmailMessage
from unittest import TestCase
from zipfile import ZipFile

import sharepoint2text as sp

tc = TestCase()


def _message() -> sp.ExtractedDocument:
    """Build nested raw mail containing a plain-text attachment."""
    child = EmailMessage()
    child.set_content("Body")
    child.add_attachment(
        b"Details",
        maintype="application",
        subtype="octet-stream",
        filename="Detail.TXT",
    )
    return sp.ExtractedDocument(
        format="eml",
        attachments=[
            sp.Attachment("Unknown.xyzzy", data=b"unknown"),
            sp.Attachment("Missing.txt"),
            sp.Attachment("Child.EML", data=child.as_bytes()),
            sp.Attachment("Readme", media_type="text/plain", data=b"Done"),
        ],
    )


def test_attachment_iterators_default_to_direct_children() -> None:
    """Keep nested attachments opt-in even when the depth limit allows them."""
    mail = _message()

    tc.assertEqual(mail.attachments, list(mail.iter_attachments()))
    tc.assertEqual(
        ["Child.EML", "Readme"],
        [doc.source.filename for doc in mail.iter_attachment_documents()],
    )
    tc.assertEqual(
        ["Child.EML", "Readme"],
        [doc.source.filename for doc in mail.iter_attachment_documents(max_depth=2)],
    )


def test_attachment_order_and_depth() -> None:
    """Preserve direct records, traverse supported children and skip absent payloads."""
    mail = _message()
    tc.assertEqual(mail.attachments, list(mail.iter_attachments()))
    tc.assertEqual(
        ["Unknown.xyzzy", "Missing.txt", "Child.EML", "Detail.TXT", "Readme"],
        [item.filename for item in mail.iter_attachments(recursive=True)],
    )
    tc.assertEqual(
        mail.attachments, list(mail.iter_attachments(recursive=True, max_depth=1))
    )
    tc.assertEqual(
        ["Child.EML", "Readme"],
        [
            doc.source.filename
            for doc in mail.iter_attachment_documents(recursive=False)
        ],
    )
    tc.assertEqual(
        ["Body", "Details", "Done"],
        [doc.full_text for doc in mail.iter_attachment_documents(recursive=True)],
    )
    tc.assertEqual(
        ["Body", "Done"],
        [doc.full_text for doc in mail.iter_attachment_documents(max_depth=1)],
    )
    tc.assertIsNone(mail.attachments[2].extracted_document)


def test_preparsed_documents_and_cycles() -> None:
    """Reuse existing documents, even without payloads, and terminate cycles."""
    parent = sp.ExtractedDocument(format="msg")
    child = sp.ExtractedDocument(format="eml")
    parent.attachments.append(sp.Attachment("child.eml", extracted_document=child))
    child.attachments.append(sp.Attachment("parent.msg", extracted_document=parent))
    tc.assertEqual([child], list(parent.iter_attachment_documents(recursive=True)))
    tc.assertEqual(
        ["child.eml", "parent.msg"],
        [item.filename for item in parent.iter_attachments(recursive=True)],
    )


def test_multiple_documents_in_one_attachment() -> None:
    """Yield every archive member in order."""
    data = io.BytesIO()
    with ZipFile(data, "w") as archive:
        archive.writestr("a.txt", b"First")
        archive.writestr("b.txt", b"Second")
    mail = sp.ExtractedDocument(
        format="msg", attachments=[sp.Attachment("Bundle.zip", data=data.getvalue())]
    )
    tc.assertEqual(
        ["First", "Second"], [doc.full_text for doc in mail.iter_attachment_documents()]
    )


def test_traversal_limits_and_errors() -> None:
    """Stop at a zero depth and propagate real extraction errors lazily."""
    mail = _message()
    tc.assertEqual([], list(mail.iter_attachments(recursive=True, max_depth=0)))
    tc.assertEqual([], list(mail.iter_attachment_documents(max_depth=0)))
    with tc.assertRaises(ValueError) as raised:
        list(mail.iter_attachment_documents(max_depth=-1))
    tc.assertEqual("max_depth must be non-negative", str(raised.exception))
    mail.attachments = [sp.Attachment("Broken.pdf", data=b"invalid")]
    with tc.assertRaises(sp.ExtractionFailedError):
        list(mail.iter_attachment_documents())


def test_extensionless_attachments_do_not_stop_traversal() -> None:
    """Skip unknown dotfiles and extensionless names, including under dotted folders."""
    mail = sp.ExtractedDocument(
        format="eml",
        attachments=[
            sp.Attachment(".DS_Store", data=b"unknown"),
            sp.Attachment("a.b/README", data=b"unknown"),
            sp.Attachment("README", media_type="  ", data=b"unknown"),
            sp.Attachment("notes.txt", data=b"After"),
        ],
    )
    tc.assertEqual(
        ["After"], [doc.full_text for doc in mail.iter_attachment_documents()]
    )
