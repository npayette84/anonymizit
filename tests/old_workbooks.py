"""Changes .xls files the way old programs wrote them: records in the workbook stream, and other streams beside it."""

from __future__ import annotations

import struct
from pathlib import Path

from anonymizit.engines.ole import Container

SHEET, EOF, FORMULA, BOF = 0x85, 0x0A, 0x06, 0x809


def streams(path: Path) -> dict[str, bytes]:
    return streams_of(path.read_bytes())


def streams_of(data: bytes) -> dict[str, bytes]:
    held = Container(data)
    return {name: held.read(name) for name in held.names if name in held._streams}


def container(held: dict[str, bytes], left_over: bytes = b"") -> bytes:
    """An OLE file with these streams. A name with / in it stands in a folder. left_over fills sectors nobody uses."""
    paths = sorted({"/".join(name.split("/")[: n + 1]) for name in held for n in range(name.count("/") + 1)})
    body, table, starts = b"", [], {}

    def add(data: bytes) -> int:
        nonlocal body
        first, count = len(table), max(1, -(-len(data) // 512))
        body += data.ljust(count * 512, b"\0")
        table.extend([*range(first + 1, first + count), 0xFFFFFFFE])
        return first

    for name, data in held.items():
        # Short ones would belong into a second, smaller table. Long enough, they need none.
        starts[name] = (add(data.ljust(4096, b"\0")), max(len(data), 4096))
    if left_over:
        first = add(left_over)
        table[first:] = [0xFFFFFFFF] * (len(table) - first)

    def row(name: str, kind: int, before: int, after: int, inside: int, start: int = 0, size: int = 0) -> bytes:
        text = name.encode("utf-16-le")
        return text.ljust(64, b"\0") + struct.pack("<HBBIII36xIQ", len(text) + 2, kind, 1, before, after, inside, start, size)

    none = 0xFFFFFFFF
    children = {folder: [n for n, p in enumerate(paths, 1) if p.rpartition("/")[0] == folder] for folder in ["", *paths]}
    follows = {a: b for group in children.values() for a, b in zip(group, group[1:])}
    rows = [row("Root Entry", 5, none, none, children[""][0])]
    for n, path in enumerate(paths, 1):
        inside = children[path][0] if children[path] else none
        rows.append(row(path.rpartition("/")[2], 2 if path in held else 1, none, follows.get(n, none), inside, *starts.get(path, (0, 0))))
    folder = add(b"".join(rows))
    first = len(table)
    count = 1
    while (first + count) * 4 > count * 512:
        count += 1
    table += [0xFFFFFFFD] * count
    head = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(16) + struct.pack("<HHHHH6xIIIIIIIII", 0x3E, 3, 0xFFFE, 9, 6, 0, count, folder, 0, 4096, 0xFFFFFFFE, 0, 0xFFFFFFFE, 0)
    head += struct.pack("<109I", *range(first, first + count), *[none] * (109 - count))
    return head + body + struct.pack(f"<{len(table)}I", *table).ljust(count * 512, b"\xff")


def records(stream: bytes) -> list[tuple[int, bytes]]:
    out, at = [], 0
    while at + 4 <= len(stream):
        kind, size = struct.unpack_from("<HH", stream, at)
        if not kind and not size:
            break
        out.append((kind, stream[at + 4 : at + 4 + size]))
        at += 4 + size
    return out


def stream(rows: list[tuple[int, bytes]]) -> bytes:
    """The records in one piece. The list of sheets gets the places where each one begins now."""
    starts, at, depth = [], 0, 0
    for kind, data in rows:
        if kind == BOF:
            if not depth and at:
                starts.append(at)
            depth += 1
        depth -= kind == EOF
        at += 4 + len(data)
    out = []
    for kind, data in rows:
        if kind == SHEET:
            data = struct.pack("<I", starts.pop(0)) + data[4:]
        out.append(struct.pack("<HH", kind, len(data)) + data)
    return b"".join(out)


def change(path: Path, edit=None, add: dict[str, bytes] | None = None, left_over: bytes = b"") -> Path:
    """edit gets the list of records and may change it."""
    held = streams(path)
    rows = records(held.pop("workbook"))
    if edit:
        edit(rows)
    path.write_bytes(container({"Workbook": stream(rows), **held, **(add or {})}, left_over))
    return path


def formula(rows: list, row: int, column: int, tokens: bytes | None = None, shown: float | bytes | None = None, sheet: int = 0) -> None:
    """Writes other tokens, or another saved result, into a formula that is already there."""
    number = -1
    depth = 0
    for at, (kind, data) in enumerate(rows):
        if kind == BOF:
            number += not depth
            depth += 1
        depth -= kind == EOF
        if kind == FORMULA and depth == 1 and number == sheet + 1 and struct.unpack_from("<HH", data) == (row, column):
            saved = data[6:14] if shown is None else shown if isinstance(shown, bytes) else struct.pack("<d", shown)
            code = data[20:] if tokens is None else struct.pack("<H", len(tokens)) + tokens
            rows[at] = (kind, data[:6] + saved + data[14:20] + code)
            return
    raise AssertionError("no such formula")


def by_hand(value: float = 5100, version: int = 0x600, kind: int = 0, before_sheet: list | None = None, name: str = "Workbook", rows: list | None = None) -> bytes:
    """The smallest workbook there is: one sheet with one number. No other program is needed to make it."""
    return container({name: stream_by_hand(value, version, kind, before_sheet, rows)})


def stream_by_hand(value: float = 5100, version: int = 0x600, kind: int = 0, before_sheet: list | None = None, rows: list | None = None) -> bytes:
    begin = lambda shape: (BOF, struct.pack("<HHHHII", version, shape, 0x0DBB, 0x07CC, 0, 6))  # noqa: E731
    sheet = [begin(0x10), (0x203, struct.pack("<HHHd", 0, 0, 0, value)), *(rows or []), (EOF, b"")]
    return stream([begin(5), *(before_sheet or []), (SHEET, struct.pack("<IBBBB", 0, 0, kind, 5, 0) + b"Sheet"), (EOF, b""), *sheet])
