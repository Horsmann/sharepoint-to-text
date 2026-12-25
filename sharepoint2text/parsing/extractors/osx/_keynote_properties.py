"""Read optional Keynote package metadata independently of embedded media."""

import logging
import plistlib
from xml.parsers.expat import ExpatError
from zipfile import ZipFile

from sharepoint2text.parsing.models import JsonValue

logger = logging.getLogger(__name__)

_IDENTIFIER = "Metadata/DocumentIdentifier"
_PROPERTIES = "Metadata/Properties.plist"
_HISTORY = "Metadata/BuildVersionHistory.plist"
_STRING_PROPERTIES = {
    "documentUUID": "key.document_uuid",
    "versionUUID": "key.version_uuid",
    "privateUUID": "key.private_uuid",
    "stableDocumentUUID": "key.stable_document_uuid",
    "shareUUID": "key.share_uuid",
    "revision": "key.revision",
    "fileFormatVersion": "key.file_format_version",
}


def _plist(package: ZipFile, name: str) -> object:
    """Read an optional binary or XML property list without losing valid slides."""
    try:
        data = package.read(name)
    except KeyError:
        return None
    try:
        return plistlib.loads(data)
    except (plistlib.InvalidFileException, ExpatError, ValueError, TypeError):
        logger.warning("Ignoring malformed Keynote property list %s", name)
        return None


def _package_properties(package: ZipFile) -> dict[str, JsonValue]:
    """Keep recognized package fields with JSON-compatible values."""
    properties: dict[str, JsonValue] = {}
    if _IDENTIFIER in package.namelist():
        try:
            identifier = package.read(_IDENTIFIER).decode("utf-8").strip()
        except UnicodeDecodeError:
            logger.warning("Ignoring invalid Keynote document identifier")
        else:
            if identifier:
                properties["key.document_identifier"] = identifier

    values = _plist(package, _PROPERTIES)
    if isinstance(values, dict):
        for field, key in _STRING_PROPERTIES.items():
            value = values.get(field)
            if isinstance(value, str) and value.strip():
                properties[key] = value
        if isinstance(values.get("isMultiPage"), bool):
            properties["key.is_multi_page"] = values["isMultiPage"]

    history = _plist(package, _HISTORY)
    if isinstance(history, list) and all(isinstance(item, str) for item in history):
        properties["key.build_version_history"] = history
    return properties
