"""Extract SVG labels in XML order without rendering the drawing or loading links."""

import re
from typing import BinaryIO, Iterator

from sharepoint2text.parsing import _defused_xml as ET
from sharepoint2text.parsing.exceptions import ExtractionFailedError
from sharepoint2text.parsing.extractors._model import source_metadata
from sharepoint2text.parsing.models import (
    ContentUnit,
    DocumentMetadata,
    ExtractedDocument,
)

_SVG = "{http://www.w3.org/2000/svg}"
_XHTML = "{http://www.w3.org/1999/xhtml}"
_XML = "{http://www.w3.org/XML/1998/namespace}"
_SVG_CONTAINERS = {"svg", "g", "a"}
_SVG_INLINE = {"tspan", "textPath", "a"}
_HTML_BLOCKS = {"div", "p", "br", "li", "tr", "h1", "h2", "h3", "h4", "h5", "h6"}
_HTML_SKIP = {"script", "style", "head"}
_XML_WHITESPACE = re.compile(r"[ \t\r\n]+")


def _hidden(element: ET.Element) -> bool:
    """Check presentation attributes and inline overrides without evaluating CSS."""
    display = element.get("display")
    visibility = element.get("visibility")
    for declaration in element.get("style", "").lower().split(";"):
        name, _, value = declaration.partition(":")
        if name.strip() == "display":
            display = value.strip()
        elif name.strip() == "visibility":
            visibility = value.strip()
    return display == "none" or visibility in {"hidden", "collapse"}


def _metadata(root: ET.Element) -> DocumentMetadata:
    """Map the drawing's own descriptions, excluding individual shape tooltips."""
    descriptions: dict[str, str] = {}
    for child in root:
        name = child.tag.removeprefix(_SVG)
        if name in {"title", "desc"} and name not in descriptions:
            value = " ".join("".join(child.itertext()).split())
            if value:
                descriptions[name] = value
    return DocumentMetadata(
        title=descriptions.get("title"),
        subject=descriptions.get("desc"),
        language=root.get(_XML + "lang") or root.get("lang") or None,
    )


def _inline_parts(
    element: ET.Element, space: str, *, html: bool
) -> Iterator[tuple[str, str] | None]:
    """Yield text with its spacing mode, or None for a structural line break."""
    if element.text:
        yield element.text, space
    for child in element:
        name = child.tag.removeprefix(_XHTML if html else _SVG)
        if html:
            include = not name.startswith("{") and name not in _HTML_SKIP
            block = name in _HTML_BLOCKS
        else:
            include = name in _SVG_INLINE
            block = (
                name == "tspan"
                and "x" in child.attrib
                and ("y" in child.attrib or "dy" in child.attrib)
            )
        if include and not _hidden(child):
            if block:
                yield None
            child_space = child.get(_XML + "space", space)
            yield from _inline_parts(child, child_space, html=html)
            if html and block:
                yield None
        if child.tail:
            yield child.tail, space


def _label_lines(element: ET.Element, space: str, *, html: bool) -> Iterator[str]:
    """Collapse XML whitespace across span boundaries unless explicitly preserved."""
    parts: list[str] = []
    for part in _inline_parts(element, space, html=html):
        if part is None:
            parts.append("\n")
            continue
        text, mode = part
        if mode == "preserve":
            text = text.replace("\n", " ").replace("\t", " ").replace("\r", " ")
        else:
            text = _XML_WHITESPACE.sub(" ", text)
            if parts and parts[-1].endswith(" "):
                text = text.lstrip(" ")
        if text:
            parts.append(text)
    for line in "".join(parts).split("\n"):
        if line.strip():
            yield line.strip()


def _labels(element: ET.Element, space: str = "default") -> Iterator[str]:
    """Read text-bearing branches only, skipping definitions and switch fallbacks."""
    if _hidden(element):
        return
    name = element.tag.removeprefix(_SVG)
    space = element.get(_XML + "space", space)
    if name in _SVG_CONTAINERS:
        for child in element:
            yield from _labels(child, space)
    elif name == "switch":
        for child in element:
            labels = _labels(child, space)
            first = next(labels, None)
            if first:
                yield first
                yield from labels
                break
    elif name in {"text", "foreignObject"}:
        yield from _label_lines(element, space, html=name == "foreignObject")


def read_svg(
    file_like: BinaryIO, path: str | None = None, *, ignore_images: bool = False
) -> Iterator[ExtractedDocument]:
    """Extract one document from a standalone SVG drawing.

    Args:
        file_like: Seekable binary stream containing SVG XML.
        path: Optional source path for document identity.
        ignore_images: Accepted for router compatibility. Only text is extracted.

    Yields:
        One SVG document with a single unit, empty for an unlabelled drawing.

    Raises:
        ExtractionFailedError: If the input cannot be read as an SVG document.

    Example:
        >>> from io import BytesIO
        >>> next(read_svg(BytesIO(b"<svg><text>North</text></svg>"))).full_text
        'North'
    """
    try:
        file_like.seek(0)
        root = ET.parse(file_like).getroot()
        if root.tag not in {"svg", _SVG + "svg"}:
            raise ValueError("Expected an SVG root element")
        text = "\n".join(_labels(root))
        yield ExtractedDocument(
            format="svg",
            source=source_metadata(path, media_type="image/svg+xml"),
            metadata=_metadata(root),
            units=[ContentUnit(number=1, kind="document", text=text)],
        )
    except (ET.ParseError, ValueError, LookupError, OSError, RecursionError) as exc:
        raise ExtractionFailedError("Failed to extract SVG file", cause=exc) from exc
