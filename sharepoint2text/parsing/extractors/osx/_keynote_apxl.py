"""Read legacy Keynote XML indexes, including gzip-compressed APXL."""

import gzip
import io
from collections.abc import Iterator

from sharepoint2text.parsing import _defused_xml as ET

from ._slide import _Slide

_KEY = "{http://developer.apple.com/namespaces/keynote2}"
_SF = "{http://developer.apple.com/namespaces/sf}"
_SFA = "{http://developer.apple.com/namespaces/sfa}"
_ID = _SFA + "ID"
_REF = _SFA + "IDREF"
_SEPARATORS = {_SF + "br": "\n", _SF + "lnbr": "\n", _SF + "tab": "\t"}
_IMAGE_TAGS = {
    _SF + tag for tag in ("image-media", "image-media-ref", "image", "image-ref")
}


def _inline(node: ET.Element) -> Iterator[str]:
    """Preserve inline span and link text, tails, breaks and tabs."""
    yield node.text or ""
    for child in node:
        if child.tag in _SEPARATORS:
            yield _SEPARATORS[child.tag]
        else:
            yield from _inline(child)
        yield child.tail or ""


def _text(element: ET.Element) -> str:
    """Join paragraphs without duplicating their final line breaks."""
    return "\n".join(
        "".join(_inline(paragraph)).removesuffix("\n")
        for body in element.iter(_SF + "text-body")
        for paragraph in body.iter(_SF + "p")
    ).strip("\n")


def _image_path(node: ET.Element, objects: dict[str, ET.Element]) -> str | None:
    """Follow image data references without revisiting cyclic references."""
    pending = [node]
    seen: set[ET.Element] = set()
    while pending:
        part = pending.pop()
        if part in seen:
            continue
        seen.add(part)
        if part.tag == _SF + "data" and (path := part.get(_SF + "path")):
            return path
        target = objects.get(part.get(_REF, ""))
        if target is not None:
            pending.append(target)
        pending.extend(reversed(list(part)))
    return None


def _images(page: ET.Element | None, objects: dict[str, ET.Element]) -> Iterator[str]:
    """Resolve images on a page or master slide."""
    if page is not None:
        for node in page.iter():
            if node.tag in _IMAGE_TAGS and (path := _image_path(node, objects)):
                yield path


def _content(slide: ET.Element, include_hidden: bool) -> _Slide:
    """Include placeholders referenced from the page's drawing layers."""
    result = _Slide(
        notes="\n".join(_text(note) for note in slide.findall(_KEY + "notes"))
    )
    page = slide.find(_KEY + "page")
    if page is None:
        return result
    active = {
        node.get(_REF)
        for node in page.iter()
        if node.tag.endswith("-placeholder-ref") and _REF in node.attrib
    }
    blocks = []
    for node in slide:
        if node.tag.endswith("-placeholder") and (
            include_hidden or node.get(_ID) in active
        ):
            text = _text(node)
            if text.strip():
                blocks.append(text)
                if node.tag == _KEY + "title-placeholder":
                    result.title = text
    if (text := _text(page)).strip():
        blocks.append(text)
    result.text = "\n".join(blocks)
    return result


def _apxl_slides(
    data: bytes, include_hidden: bool, with_images: bool
) -> Iterator[_Slide]:
    """Read slides and resolve master images only when requested."""
    root: ET.Element
    if data.startswith(b"\x1f\x8b"):
        with gzip.GzipFile(fileobj=io.BytesIO(data)) as stream:
            root = ET.parse(stream).getroot()
    else:
        root = ET.fromstring(data)
    slide_list = root.find(_KEY + "slide-list")
    if slide_list is None:
        raise ValueError("Missing slide list in Keynote XML index")

    if with_images:
        objects = {node.attrib[_ID]: node for node in root.iter() if _ID in node.attrib}
    for slide in slide_list.iter(_KEY + "slide"):
        result = _content(slide, include_hidden)
        if with_images:
            result.images = list(_images(slide.find(_KEY + "page"), objects))
            for ref in slide.findall(_KEY + "master-ref"):
                master = objects.get(ref.get(_REF, ""))
                if master is not None:
                    result.layout_images.extend(
                        _images(master.find(_KEY + "page"), objects)
                    )
        yield result
