"""Construct canonical documents from parsed email values."""

from __future__ import annotations

import logging

from sharepoint2text.parsing.extractors._model import source_metadata
from sharepoint2text.parsing.extractors.html_extractor import (
    _HtmlTextExtractor,
    _HtmlTreeBuilder,
)
from sharepoint2text.parsing.models import (
    Attachment,
    ContentUnit,
    DocumentMetadata,
    ExtractedDocument,
    JsonValue,
)

logger = logging.getLogger(__name__)
Address = tuple[str, str]


def _visible_text(text: str) -> str:
    """Remove zero-width spaces and byte-order marks from rendered mail bodies."""
    return text.replace("\u200b", "").replace("\ufeff", "").strip()


def _html_to_text(html_text: str) -> str:
    """Render already decoded HTML without reinterpreting its declared charset."""
    if not html_text:
        return ""
    try:
        parser = _HtmlTreeBuilder()
        parser.feed(html_text)
        parser.close()
        root = parser.get_tree()
        extractor = _HtmlTextExtractor(root)
        return _visible_text(extractor.extract())
    except (ValueError, RecursionError) as exc:
        logger.warning(
            "Unable to render HTML message body",
            extra={"error_type": type(exc).__name__},
        )
        return ""


def address_value(address: Address) -> dict[str, JsonValue]:
    """Convert an internal address pair to JSON-compatible properties.

    Args:
        address: Display-name and mailbox pair.

    Returns:
        Address fields suitable for a namespaced document property.
    """
    return {"name": address[0], "address": address[1]}


def build_email_document(
    *,
    source_format: str,
    path: str | None,
    sender: Address,
    subject: str,
    body_plain: str,
    body_html: str,
    date: str,
    message_id: str,
    in_reply_to: str,
    reply_to: list[Address],
    recipients: list[Address],
    cc: list[Address],
    bcc: list[Address],
    attachments: list[Attachment],
) -> ExtractedDocument:
    """Build one normalized email document from parsed header and body values.

    Args:
        source_format: Lowercase email container format.
        path: Optional source path.
        sender: Sender display-name and mailbox pair.
        subject: Message subject.
        body_plain: Plain-text body.
        body_html: HTML body fallback.
        date: Source-provided message timestamp.
        message_id: Message identifier header.
        in_reply_to: Parent-message identifier.
        reply_to: Reply-to recipients.
        recipients: Primary recipients.
        cc: Carbon-copy recipients.
        bcc: Blind-carbon-copy recipients.
        attachments: Canonical attachment records.

    Returns:
        Canonical message document.
    """
    properties: dict[str, JsonValue] = {
        f"{source_format}.from_email": address_value(sender),
    }
    scalar_values = {"in_reply_to": in_reply_to}
    for name, value in scalar_values.items():
        if value:
            properties[f"{source_format}.{name}"] = value
    for name, values in (
        ("reply_to", reply_to),
        ("to_emails", recipients),
        ("to_cc", cc),
        ("to_bcc", bcc),
    ):
        if values:
            properties[f"{source_format}.{name}"] = [
                address_value(value) for value in values
            ]

    if body_plain:
        properties[f"{source_format}.body_plain"] = body_plain.strip()
    if body_html:
        properties[f"{source_format}.body_html"] = body_html

    plain = _visible_text(body_plain)
    body = plain or _html_to_text(body_html)
    body_type = "plain" if plain else "html" if body_html else "empty"
    author = sender[1] or sender[0] or None
    return ExtractedDocument(
        format=source_format,
        source=source_metadata(path),
        metadata=DocumentMetadata(
            title=subject.strip() or None,
            author=author,
            created=date or None,
            properties=(
                {f"{source_format}.message_id": message_id} if message_id else {}
            ),
        ),
        units=[
            ContentUnit(
                number=1,
                kind="message",
                text=body,
                properties={f"{source_format}.body_type": body_type},
            )
        ],
        attachments=attachments,
        properties=properties,
    )
