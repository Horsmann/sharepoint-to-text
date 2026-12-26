MIME_TYPE_MAPPING = {
    # Legacy MS Office
    "application/vnd.ms-powerpoint": "ppt",
    "application/vnd.ms-excel": "xls",
    "application/msword": "doc",
    "application/rtf": "rtf",
    "text/rtf": "rtf",
    # Modern MS Office
    "application/vnd.openxmlformats-officedocument.presentationml.presentation": "pptx",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": "docx",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": "xlsx",
    "application/vnd.ms-excel.sheet.binary.macroEnabled.12": "xlsb",
    # Macro-enabled variants
    "application/vnd.ms-powerpoint.presentation.macroEnabled.12": "pptm",
    "application/vnd.ms-word.document.macroEnabled.12": "docm",
    "application/vnd.ms-excel.sheet.macroEnabled.12": "xlsm",
    # OpenDocument formats
    "application/vnd.oasis.opendocument.text": "odt",
    "application/vnd.oasis.opendocument.presentation": "odp",
    "application/vnd.oasis.opendocument.spreadsheet": "ods",
    "application/vnd.oasis.opendocument.graphics": "odg",
    "application/vnd.oasis.opendocument.formula": "odf",
    # Apple iWork
    "application/vnd.apple.keynote": "key",
    "application/vnd.apple.pages": "pages",
    "application/vnd.apple.numbers": "numbers",
    # Plain text variants
    "text/csv": "csv",
    "application/csv": "csv",
    "application/json": "json",
    "text/json": "json",
    "text/plain": "txt",
    "text/markdown": "md",
    "text/tab-separated-values": "tsv",
    "application/tab-separated-values": "tsv",
    # Email formats
    "application/vnd.ms-outlook": "msg",
    "message/rfc822": "eml",
    "application/mbox": "mbox",
    # Other formats
    "text/html": "html",
    "application/xhtml+xml": "html",
    "application/pdf": "pdf",
    "image/svg+xml": "svg",
    "application/epub+zip": "epub",
    # MHTML detection is extension-based (.mhtml, .mht) since MIME overlaps with EML
    # Archive formats
    "application/zip": "zip",
    "application/x-zip-compressed": "zip",
    "application/x-tar": "tar",
}


# Keep the registered spelling for --list-formats while matching case-insensitively.
_MIME_LOOKUP = {key.lower(): value for key, value in MIME_TYPE_MAPPING.items()}


def _file_type_from_mime(mime_type: str | None) -> str | None:
    """Resolve the media type independently of optional Content-Type parameters."""
    if not mime_type:
        return None
    return _MIME_LOOKUP.get(mime_type.partition(";")[0].strip().lower())


def is_supported_mime_type(mime_type: str | None) -> bool:
    """Return whether a MIME type maps to a registered extractor.

    Args:
        mime_type: MIME type to check. ``None`` and empty strings are unsupported.

    Returns:
        True when the normalized media type is supported.
    """
    return _file_type_from_mime(mime_type) is not None


def supported_mime_types() -> tuple[str, ...]:
    """List built-in media types using their registered spelling.

    Returns:
        Sorted MIME types accepted as routing hints.

    Example:
        >>> "application/pdf" in supported_mime_types()
        True
    """
    return tuple(sorted(MIME_TYPE_MAPPING))
