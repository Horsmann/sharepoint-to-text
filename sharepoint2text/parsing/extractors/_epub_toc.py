"""Read EPUB navigation and associate authored links with spine content."""

from __future__ import annotations

import logging
import posixpath
from dataclasses import dataclass, field
from typing import TYPE_CHECKING
from urllib.parse import unquote, urlsplit

from sharepoint2text.parsing import _defused_xml as ET
from sharepoint2text.parsing.models import TableOfContents, TocEntry

if TYPE_CHECKING:
    from sharepoint2text.parsing.extractors.epub_extractor import _EpubContext

logger = logging.getLogger(__name__)

_EPUB_TYPE = "{http://www.idpf.org/2007/ops}type"
_NCX_TYPE = "application/x-dtbncx+xml"


def _member_path(base: str, href: str) -> str:
    """Resolve URI escapes and relative segments within the ZIP member namespace."""
    return posixpath.normpath(posixpath.join(base, unquote(href))).lstrip("/")


@dataclass
class _Navigation:
    """Keep the canonical tree, legacy flat links and chapter targets in sync."""

    path: str
    table: TableOfContents = field(default_factory=TableOfContents)
    links: list[dict[str, str]] = field(default_factory=list)
    targets: dict[str, list[tuple[str, TocEntry]]] = field(default_factory=dict)

    def _add(self, entries: list[TocEntry], title: str, href: str) -> list[TocEntry]:
        """Append a labeled entry and return the destination for its children."""
        if not title:
            return entries
        entry = TocEntry(name=title)
        entries.append(entry)
        if not href:
            return entry.sections
        self.links.append({"title": title, "href": href})
        try:
            link = urlsplit(href)
        except ValueError:
            return entry.sections
        if not link.scheme and not link.netloc:
            base = posixpath.dirname(self.path)
            member = _member_path(base, link.path) if link.path else self.path
            self.targets.setdefault(member, []).append((unquote(link.fragment), entry))
        return entry.sections


def _label(element: ET.Element | None) -> str:
    """Read a navigation label including its inline markup."""
    return " ".join("".join(element.itertext()).split()) if element is not None else ""


def _read_ncx_points(
    parent: ET.Element, navigation: _Navigation, entries: list[TocEntry]
) -> None:
    """Retain the nesting of EPUB 2 navPoint elements."""
    for point in parent.findall("{*}navPoint"):
        label = _label(point.find("{*}navLabel/{*}text"))
        content = point.find("{*}content")
        href = content.get("src", "") if content is not None else ""
        children = navigation._add(entries, label, href)
        _read_ncx_points(point, navigation, children)


def _read_nav_list(
    listing: ET.Element, navigation: _Navigation, entries: list[TocEntry]
) -> None:
    """Read EPUB 3 linked items and unlinked grouping labels in authored order."""
    for item in listing.findall("{*}li"):
        label = item.find("{*}a")
        if label is None:
            label = item.find("{*}span")
        href = label.get("href", "") if label is not None else ""
        children = navigation._add(entries, _label(label), href)
        for nested in item.findall("{*}ol"):
            _read_nav_list(nested, navigation, children)


def _toc_container(root: ET.Element) -> ET.Element | None:
    """Prefer the explicit table of contents over landmarks or page lists."""
    containers = list(root.iterfind(".//{*}nav"))
    if root.tag.rsplit("}", 1)[-1] == "nav":
        containers.insert(0, root)
    for nav in containers:
        if "toc" in nav.get(_EPUB_TYPE, "").split() or nav.get("role") == "doc-toc":
            return nav
    if len(containers) == 1 and not containers[0].get(_EPUB_TYPE):
        return containers[0]
    return None


def _read_nav_document(root: ET.Element, navigation: _Navigation) -> None:
    """Read the selected navigation list or its flat link equivalent."""
    nav = _toc_container(root)
    if nav is None:
        return
    heading = next(
        (
            child
            for child in nav
            if child.tag.rsplit("}", 1)[-1] in {"h1", "h2", "h3", "h4", "h5", "h6"}
        ),
        None,
    )
    navigation.table.name = _label(heading) or nav.get("aria-label", "")
    for listing in nav.findall("{*}ol"):
        _read_nav_list(listing, navigation, navigation.table.entries)
    if not navigation.table.entries:
        for link in nav.findall(".//{*}a[@href]"):
            navigation._add(navigation.table.entries, _label(link), link.attrib["href"])


def _navigation_sources(ctx: _EpubContext) -> list[tuple[str, bool]]:
    """Prefer declared navigation, then conventional names, then EPUB 2 NCX."""
    declared: list[tuple[str, bool]] = []
    inferred: list[tuple[str, bool]] = []
    ncx: list[tuple[str, bool]] = []
    for item in ctx.manifest.values():
        path = ctx.resolve_href(item["href"])
        if item["media-type"] == _NCX_TYPE:
            ncx.append((path, True))
        elif "nav" in item["properties"].split():
            declared.append((path, False))
        elif item["media-type"] == "application/xhtml+xml" and (
            "nav" in path.lower() or "toc" in path.lower()
        ):
            inferred.append((path, False))
    return declared + inferred + ncx


def _extract_toc(ctx: _EpubContext) -> _Navigation:
    """Load the first usable navigation tree without losing readable chapters."""
    for path, is_ncx in _navigation_sources(ctx):
        if not ctx.exists(path):
            continue
        navigation = _Navigation(path)
        try:
            root = ctx.read_xml_root(path)
            if is_ncx:
                nav_map = root.find("{*}navMap")
                if nav_map is not None:
                    _read_ncx_points(nav_map, navigation, navigation.table.entries)
            else:
                _read_nav_document(root, navigation)
        except (ET.ParseError, OSError, ValueError, RecursionError) as error:
            logger.warning(
                "Ignoring malformed EPUB navigation",
                extra={"error_type": type(error).__name__},
            )
            continue
        if navigation.table.entries:
            return navigation
    return _Navigation("")
