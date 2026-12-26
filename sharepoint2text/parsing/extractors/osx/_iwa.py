"""Decode Snappy chunks and protobuf records in an iWork Archive (IWA).

Format references:
https://github.com/SheetJS/notes/blob/main/iwa/README.md
https://docs.rs/crate/iwork/0.4.0/source/FORMAT.md
"""

from collections.abc import Iterator

# Field numbers within TSP.ArchiveInfo, TSP.MessageInfo and TSP.Reference.
_ARCHIVE_ID, _MESSAGE_INFOS = 1, 2
_MESSAGE_TYPE, _MESSAGE_LENGTH = 1, 3
_REFERENCE_ID = 1
# Protobuf wire types and byte widths for non-delimited values.
_VARINT = 0
_LENGTH_DELIMITED = 2
_FIXED64, _FIXED32 = 1, 5
_FIXED_WIDTH = {_FIXED64: 8, _FIXED32: 4}
_VARINT_BITS = 7
_MAX_BITS = 64
# The low two bits of a Snappy tag select a literal or a copy encoding.
_LITERAL, _SHORT_COPY, _COPY_16, _COPY_32 = range(4)
_LONG_LITERAL = 60
_COPY_WIDTH = {_COPY_16: 2, _COPY_32: 4}


class _Reader:
    """Read little-endian lengths and varints with bounds checks."""

    def __init__(self, data: bytes) -> None:
        """Start at the first byte."""
        self.data = data
        self.pos = 0

    def __bool__(self) -> bool:
        """Return whether unread bytes remain."""
        return self.pos < len(self.data)

    def _take(self, size: int) -> bytes:
        """Consume exactly the requested number of bytes."""
        end = self.pos + size
        if end > len(self.data):
            raise ValueError("Truncated IWA data")
        block = self.data[self.pos : end]
        self.pos = end
        return block

    def _uint(self, size: int) -> int:
        """Decode an unsigned little-endian integer."""
        return int.from_bytes(self._take(size), "little")

    def _varint(self) -> int:
        """Read a base-128 unsigned protobuf integer."""
        value = 0
        for shift in range(0, _MAX_BITS, _VARINT_BITS):
            byte = self._uint(1)
            value |= (byte & 0x7F) << shift
            if byte < 0x80:
                return value
        raise ValueError("Invalid varint")


def _copy(source: _Reader, output: bytearray, tag: int) -> None:
    """Expand a Snappy back reference, including overlapping copies."""
    kind = tag & 3
    if kind == _SHORT_COPY:
        # The upper three tag bits extend the one-byte offset.
        offset = ((tag & 0xE0) << 3) | source._uint(1)
        length = 4 + ((tag >> 2) & 7)
    else:
        offset = source._uint(_COPY_WIDTH[kind])
        length = (tag >> 2) + 1
    if not 0 < offset <= len(output):
        raise ValueError("Invalid Snappy copy offset")
    start = len(output) - offset
    pattern = output[start : start + length]
    repeats = (length + offset - 1) // offset
    output.extend((pattern * repeats)[:length])


def _snappy_block(data: bytes) -> bytes:
    """Decode a raw Snappy block and check its declared output length."""
    source = _Reader(data)
    expected = source._varint()
    output = bytearray()
    while source:
        tag = source._uint(1)
        if tag & 3 == _LITERAL:
            length = tag >> 2
            if length >= _LONG_LITERAL:
                length = source._uint(length - _LONG_LITERAL + 1)
            output.extend(source._take(length + 1))
        else:
            _copy(source, output, tag)
        if len(output) > expected:
            raise ValueError("Invalid Snappy block length")
    if len(output) != expected:
        raise ValueError("Invalid Snappy block length")
    return bytes(output)


class _Fields:
    """Collect repeated wire fields in source order without a protobuf runtime."""

    def __init__(self, data: bytes) -> None:
        """Separate byte fields and integer fields by their field numbers."""
        self.blocks: dict[int, list[bytes]] = {}
        self.numbers: dict[int, int] = {}
        self.fixed64: dict[int, bytes] = {}
        self.fixed32: dict[int, bytes] = {}
        source = _Reader(data)
        while source:
            number, wire = divmod(source._varint(), 8)
            if not number:
                raise ValueError("Invalid protobuf field number")
            if wire == _VARINT:
                self.numbers.setdefault(number, source._varint())
            elif wire == _LENGTH_DELIMITED:
                self.blocks.setdefault(number, []).append(
                    source._take(source._varint())
                )
            elif wire in _FIXED_WIDTH:
                value = source._take(_FIXED_WIDTH[wire])
                if wire == _FIXED32:
                    self.fixed32[number] = value
                else:
                    self.fixed64[number] = value
            else:
                raise ValueError(f"Unsupported protobuf wire type {wire}")

    def _first(self, field: int) -> bytes:
        """Return the first optional length-delimited value or empty bytes."""
        return self.blocks.get(field, [b""])[0]

    def _references(self, field: int) -> list[int]:
        """Resolve the object IDs in repeated TSP.Reference messages."""
        return [
            _Fields(ref).numbers[_REFERENCE_ID] for ref in self.blocks.get(field, ())
        ]


def _records(data: bytes) -> Iterator[tuple[int, int, bytes]]:
    """Join chunks before reading records that can cross chunk boundaries."""
    chunks = _Reader(data)
    stream = bytearray()
    while chunks:
        if chunks._uint(1) != 0:
            raise ValueError("Unsupported IWA compression or encrypted document")
        stream.extend(_snappy_block(chunks._take(chunks._uint(3))))

    source = _Reader(bytes(stream))
    while source:
        archive = _Fields(source._take(source._varint()))
        # ArchiveInfo stores the ID and repeated MessageInfo entries.
        for message in archive.blocks[_MESSAGE_INFOS]:
            info = _Fields(message)
            yield archive.numbers[_ARCHIVE_ID], info.numbers[
                _MESSAGE_TYPE
            ], source._take(info.numbers[_MESSAGE_LENGTH])
