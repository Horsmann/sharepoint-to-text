"""Follow Keynote's object graph from the show to slide content."""

from collections.abc import Iterable, Iterator

from ._iwa import _Fields, _records
from ._slide import _Slide

# Archive type numbers in Keynote's object registry.
_DOCUMENT, _SHOW, _SLIDE_NODE, _SLIDE, _PLACEHOLDER, _NOTE = 1, 2, 4, 5, 7, 15
_STORAGE, _SHAPE, _IMAGE, _GROUP, _PACKAGE_METADATA = 2001, 2011, 3005, 3008, 11006
# The document object is the root of the show and its ordered slide tree.
_ROOT_ID = 1
_DOCUMENT_SHOW, _SHOW_TREE, _TREE_NODES = 2, 3, 2
_NODE_CHILDREN, _NODE_SLIDES = 1, 2
# Field numbers are local to the corresponding protobuf message.
_METADATA_ASSETS, _ASSET_ID, _ASSET_PATH = 4, 1, 4
_GROUP_CHILDREN, _PLACEHOLDER_SHAPE = 2, 1
_SHAPE_STORAGE, _ALTERNATE_STORAGE = 2, 4
_STORAGE_TEXT, _NOTE_STORAGE = 3, 1
# SlideArchive reference fields.
_TITLE, _BODY, _DRAWABLES, _LAYOUT, _NOTES = 5, 6, 7, 17, 27
# Prefer placed image data, falling back to original or adjusted data.
# Field 12 is just a thumbnail.
_IMAGE_DATA_FIELDS = (11, 13, 15, 17)


class _Presentation:
    """Index the main archive for each object and the optional asset catalog."""

    def __init__(self, indexes: Iterable[bytes]) -> None:
        """Keep the first message for each object, skipping extension records."""
        self.objects: dict[int, tuple[int, bytes]] = {}
        self.assets: dict[int, str] = {}
        for data in indexes:
            for identifier, kind, body in _records(data):
                if kind == _PACKAGE_METADATA:
                    self._load_assets(_Fields(body))
                else:
                    self.objects.setdefault(identifier, (kind, body))

    def _load_assets(self, metadata: _Fields) -> None:
        """Map data IDs to stored paths, ignoring pre-import names in field 3."""
        for entry in metadata.blocks.get(_METADATA_ASSETS, ()):
            asset = _Fields(entry)
            name = asset.blocks.get(_ASSET_PATH, [b""])[0].decode("utf-8")
            if name:
                self.assets[asset.numbers[_ASSET_ID]] = "Data/" + name

    def _get(self, identifier: int, expected: int) -> _Fields:
        """Read an object only if its archive type matches the reference."""
        kind, body = self.objects[identifier]
        if kind != expected:
            raise ValueError(
                f"Object {identifier} has type {kind}, expected {expected}"
            )
        return _Fields(body)

    def _slides(self) -> Iterator[_Fields]:
        """Traverse the show's inline slide tree in presentation order."""
        document = self._get(_ROOT_ID, _DOCUMENT)
        show = self._get(document._references(_DOCUMENT_SHOW)[0], _SHOW)
        tree = _Fields(show.blocks[_SHOW_TREE][0])
        pending = tree._references(_TREE_NODES)[::-1]
        seen: set[int] = set()
        while pending:
            identifier = pending.pop()
            if identifier in seen:
                continue
            seen.add(identifier)
            node = self._get(identifier, _SLIDE_NODE)
            for slide_id in node._references(_NODE_SLIDES):
                yield self._get(slide_id, _SLIDE)
            pending.extend(reversed(node._references(_NODE_CHILDREN)))

    def _storage_text(self, identifier: int) -> str:
        """Join UTF-8 runs and convert paragraph and line separators."""
        storage = self._get(identifier, _STORAGE)
        text = b"".join(storage.blocks.get(_STORAGE_TEXT, ())).decode("utf-8")
        return (
            text.replace("\ufffc", "").replace("\u2028", "\n").replace("\u2029", "\n")
        )

    def _drawables(
        self, slide: _Fields, include_hidden: bool = False
    ) -> Iterator[tuple[int, int, bytes]]:
        """Expand groups in stored order, visiting each object at most once."""
        owned = slide._references(_DRAWABLES)
        if include_hidden:
            owned.extend(slide._references(_TITLE) + slide._references(_BODY))
        pending = owned[::-1]
        seen: set[int] = set()
        while pending:
            identifier = pending.pop()
            if identifier in seen:
                continue
            seen.add(identifier)
            kind, body = self.objects[identifier]
            if kind == _GROUP:
                pending.extend(reversed(_Fields(body)._references(_GROUP_CHILDREN)))
            else:
                yield identifier, kind, body

    def _image_path(self, image: _Fields) -> str | None:
        """Resolve the preferred asset for a placed image."""
        for number in _IMAGE_DATA_FIELDS:
            ids = image._references(number)
            if ids and ids[0] in self.assets:
                return self.assets[ids[0]]
        return None

    def _layout_images(self, slide: _Fields) -> Iterator[str]:
        """Find images inherited from the slide layout."""
        for layout_id in slide._references(_LAYOUT):
            if layout_id not in self.objects:
                continue
            for _, kind, body in self._drawables(self._get(layout_id, _SLIDE)):
                if kind == _IMAGE and (path := self._image_path(_Fields(body))):
                    yield path

    def _shape_text(self, shape: _Fields, seen: set[int]) -> Iterator[str]:
        """Read each storage once even if multiple shapes reference it."""
        for storage_id in shape._references(_SHAPE_STORAGE) or shape._references(
            _ALTERNATE_STORAGE
        ):
            if storage_id not in seen:
                seen.add(storage_id)
                text = self._storage_text(storage_id)
                if text.strip():
                    yield text

    def _content(
        self, slide: _Fields, include_hidden: bool, with_images: bool
    ) -> _Slide:
        """Collect visible text, optional image paths and separate notes."""
        result = _Slide()
        lines: list[str] = []
        seen: set[int] = set()
        titles = slide._references(_TITLE)
        for identifier, kind, body in self._drawables(slide, include_hidden):
            if kind == _IMAGE and with_images:
                if path := self._image_path(_Fields(body)):
                    result.images.append(path)
            elif kind in (_PLACEHOLDER, _SHAPE):
                shape = _Fields(body)
                if kind == _PLACEHOLDER:
                    shape = _Fields(shape.blocks[_PLACEHOLDER_SHAPE][0])
                text = "\n".join(self._shape_text(shape, seen))
                if text:
                    lines.append(text)
                    if identifier in titles:
                        result.title = text
        result.text = "\n".join(lines)
        result.notes = "\n".join(
            self._storage_text(storage_id)
            for note_id in slide._references(_NOTES)
            for storage_id in self._get(note_id, _NOTE)._references(_NOTE_STORAGE)
        )
        if with_images:
            result.layout_images = list(self._layout_images(slide))
        return result


def _iwa_slides(
    indexes: Iterable[bytes], include_hidden: bool, with_images: bool
) -> Iterator[_Slide]:
    """Read slides from modern Keynote index members."""
    deck = _Presentation(indexes)
    for slide in deck._slides():
        yield deck._content(slide, include_hidden, with_images)
