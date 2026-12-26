"""Decode Numbers table stores, tile rows and version 5 cell results."""

import math
import struct
import sys
from datetime import datetime, timedelta
from decimal import Decimal

from sharepoint2text.parsing.models import CellValue, Table

from ._iwa import _Fields

_Objects = dict[int, tuple[int, _Fields]]
# TST.TableModel, DataStore and TileStorage protobuf fields.
_STORE, _HEIGHT, _WIDTH, _NAME = 4, 6, 7, 8
_TILES, _STRINGS = 3, 4
_TILE_ENTRIES, _TILE_HEIGHT = 1, 2
_TILE_INDEX, _TILE_REFERENCE, _TILE_ROWS = 1, 2, 5
_STRING_ENTRIES, _STRING_ID, _STRING_VALUE = 3, 1, 3
_DEFAULT_TILE_HEIGHT = 256
# Limit dense allocations even for tiny archives claiming enormous tables.
_MAX_CELLS = 10_000_000
_ROW_INDEX, _DATA, _OFFSETS, _WIDE = 1, 6, 7, 8
_WORD_BYTES = 4
_EMPTY_OFFSET = 0xFFFF
_HEADER = struct.Struct("<BB6xI")
_VERSION = 5
_EMPTY, _NUMBER, _TEXT, _DATE, _BOOL, _DURATION, _ERROR, _CURRENCY = (
    0,
    2,
    3,
    5,
    6,
    7,
    8,
    10,
)
_STRING_FLAG = 8
_EPOCH = datetime(2001, 1, 1)
_COEFFICIENT_BITS, _EXPONENT_MASK, _EXPONENT_BIAS = 113, 0x3FFF, 6176


def _decimal(data: bytes, position: int) -> int | float:
    """Convert a little-endian Decimal128 result to a JSON number."""
    low, high = struct.unpack_from("<QQ", data, position)
    bits = low | (high << 64)
    exponent = ((bits >> _COEFFICIENT_BITS) & _EXPONENT_MASK) - _EXPONENT_BIAS
    coefficient = bits & ((1 << _COEFFICIENT_BITS) - 1)
    number = Decimal(f"{'-' if bits >> 127 else ''}{coefficient}e{exponent}")
    if (
        number == number.to_integral_value()
        and number.adjusted() <= sys.float_info.max_10_exp
    ):
        return int(number)
    return _finite(float(number))


def _finite(value: float) -> float:
    """Reject non-finite results that cannot be represented in JSON."""
    if not math.isfinite(value):
        raise ValueError("Non-finite Numbers value")
    return value


def _cell(data: bytes, position: int, strings: dict[int, str]) -> CellValue:
    """Read the stored result, including the cached value of a formula."""
    version, kind, flags = _HEADER.unpack_from(data, position)
    if version != _VERSION:
        raise ValueError(f"Unsupported cell version {version}")
    position += _HEADER.size
    if kind == _EMPTY:
        return None
    if kind in (_NUMBER, _CURRENCY):
        return _decimal(data, position)
    if kind == _TEXT and flags & _STRING_FLAG:
        return strings[struct.unpack_from("<I", data, position)[0]]
    if kind in (_DATE, _BOOL, _DURATION):
        value = _finite(struct.unpack_from("<d", data, position)[0])
        if kind == _DATE:
            return (_EPOCH + timedelta(seconds=value)).isoformat()
        return bool(value) if kind == _BOOL else value
    if kind == _ERROR:
        return "#ERROR!"
    raise ValueError(f"Unsupported cell type {kind}, flags {flags:#x}")


def _strings(store: _Fields, objects: _Objects) -> dict[int, str]:
    """Look up shared strings by their table-local identifiers."""
    result = {}
    for reference in store._references(_STRINGS):
        for entry in objects[reference][1].blocks.get(_STRING_ENTRIES, ()):
            item = _Fields(entry)
            result[item.numbers[_STRING_ID]] = item._first(_STRING_VALUE).decode()
    return result


def _fill_row(target: list[CellValue], row: _Fields, strings: dict[int, str]) -> None:
    """Resolve sparse column offsets in bytes or four-byte words."""
    data = row._first(_DATA)
    scale = _WORD_BYTES if row.numbers.get(_WIDE) else 1
    for column, (offset,) in enumerate(struct.iter_unpack("<H", row._first(_OFFSETS))):
        if offset != _EMPTY_OFFSET:
            target[column] = _cell(data, offset * scale, strings)


def _table(model: _Fields, objects: _Objects) -> Table:
    """Reassemble tiles while retaining blank rows and columns."""
    height, width = model.numbers[_HEIGHT], model.numbers[_WIDTH]
    if height * max(1, width) > _MAX_CELLS:
        raise ValueError("Numbers table exceeds cell limit")
    rows: list[list[CellValue]] = [[None] * width for _ in range(height)]
    store = _Fields(model._first(_STORE))
    strings = _strings(store, objects)
    tiles = _Fields(store._first(_TILES))
    for entry in tiles.blocks.get(_TILE_ENTRIES, ()):
        info = _Fields(entry)
        start = info.numbers[_TILE_INDEX] * tiles.numbers.get(
            _TILE_HEIGHT, _DEFAULT_TILE_HEIGHT
        )
        tile = objects[info._references(_TILE_REFERENCE)[0]][1]
        for encoded in tile.blocks.get(_TILE_ROWS, ()):
            row = _Fields(encoded)
            _fill_row(rows[start + row.numbers[_ROW_INDEX]], row, strings)
    return Table(name=model._first(_NAME).decode() or None, rows=rows)
