"""The file format of a VBA project (MS-OVBA): what is read from it, and a new one written from scratch.

A project keeps its code several times: as compressed text, as compiled code in front of that text, and as copies of the
compiled code in other streams. Only the text is read. The new project holds the text alone, and Excel compiles it again.
"""

from __future__ import annotations

import re
import struct
from dataclasses import dataclass, field

from ..errors import Unsupported
from . import cfb

MAX_TEXT = 4_000_000  # all modules together. A large project has a quarter of this
_CHUNK = 4096
_TRIED = 24  # earlier places that are compared. More only makes the file a little smaller

MODULE, CLASS, DOCUMENT, FORM = "Module", "Class", "Document", "BaseClass"
DOCUMENTS = {  # what the module of a workbook, a sheet and a chart sheet is based on
    "0{00020819-0000-0000-C000-000000000046}",
    "0{00020820-0000-0000-C000-000000000046}",
    "0{00020821-0000-0000-C000-000000000046}",
}
CLASS_BASE = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"

_COMPILED = bytes.fromhex("cc61ffff000000")  # "there is no compiled code here"
_PROJECT_ID = "{5D1C7A60-3E0B-4B52-9C41-6A2F0E8D7B13}"  # the same in every result


def _damaged() -> Unsupported:
    return Unsupported("the macros in this file cannot be read. They may be damaged")


# --- compressed text ----------------------------------------------------------------------------------------


def _sizes(done: int) -> tuple[int, int]:
    """How many bits of a copy say where it starts, and how long it can be."""
    bits = max((done - 1).bit_length(), 4)
    return bits, (0xFFFF >> bits) + 3


def decompress(data: bytes, limit: int = MAX_TEXT) -> bytes:
    if data[:1] != b"\x01":
        raise _damaged()
    out = bytearray()
    at = 1
    while at < len(data):
        if at + 2 > len(data):
            raise _damaged()
        head = struct.unpack_from("<H", data, at)[0]
        end = at + (head & 0xFFF) + 3
        if head >> 12 & 7 != 3 or end > len(data):
            raise _damaged()
        out += _open_chunk(data[at + 2 : end]) if head >> 15 else data[at + 2 : end]
        if len(out) > limit:
            raise Unsupported("the macros in this file hold too much text")
        at = end
    return bytes(out)


def _open_chunk(data: bytes) -> bytes:
    out = bytearray()
    at = 0
    while at < len(data):
        flags = data[at]
        at += 1
        for bit in range(8):
            if at >= len(data):
                break
            if not flags >> bit & 1:
                out.append(data[at])
                at += 1
                continue
            if at + 2 > len(data) or not out:
                raise _damaged()
            token = struct.unpack_from("<H", data, at)[0]
            at += 2
            bits, _ = _sizes(len(out))
            back, length = (token >> 16 - bits) + 1, (token & 0xFFFF >> bits) + 3
            if back > len(out) or len(out) + length > _CHUNK:
                raise _damaged()
            start = len(out) - back
            if back >= length:
                out += out[start : start + length]
            else:  # a copy can read what it is just writing
                out += (out[start:] * (length // back + 1))[:length]
        if len(out) > _CHUNK:
            raise _damaged()
    if not out:
        raise _damaged()  # millions of empty pieces would only cost time
    return bytes(out)


def compress(data: bytes) -> bytes:
    out = [b"\x01"]
    for start in range(0, len(data), _CHUNK):
        chunk = data[start : start + _CHUNK]
        packed = _pack_chunk(chunk)
        if len(packed) <= _CHUNK:
            out.append(struct.pack("<H", 0xB000 | len(packed) - 1) + packed)
        else:  # it only gets longer, so it is stored as it is. Such a piece is always full
            out.append(struct.pack("<H", 0x3FFF) + chunk.ljust(_CHUNK, b"\n"))
    return b"".join(out)


def _pack_chunk(data: bytes) -> bytes:
    out = bytearray()
    seen: dict[bytes, list[int]] = {}
    at, noted = 0, 0
    while at < len(data):
        flags, group = 0, bytearray()
        for bit in range(8):
            if at >= len(data):
                break
            bits, longest = _sizes(at) if at else (4, 0)
            start, length = _copy(data, at, min(longest, len(data) - at), seen)
            if length >= 3:
                flags |= 1 << bit
                group += struct.pack("<H", at - start - 1 << 16 - bits | length - 3)
            else:
                group.append(data[at])
                length = 1
            at += length
            while noted < at:
                seen.setdefault(data[noted : noted + 3], []).append(noted)
                noted += 1
        out.append(flags)
        out += group
    return bytes(out)


def _copy(data: bytes, at: int, longest: int, seen: dict[bytes, list[int]]) -> tuple[int, int]:
    """The longest earlier piece that reads the same as what comes next."""
    best, length = 0, 0
    if longest < 3:
        return best, length
    for start in reversed(seen.get(data[at : at + 3], [])[-_TRIED:]):
        same = 3
        while same < longest and data[start + same] == data[at + same]:
            same += 1
        if same > length:
            best, length = start, same
            if same == longest:
                break
    return best, length


# --- a project ------------------------------------------------------------------------------------------------


@dataclass
class Module:
    name: str
    kind: str
    code: str


@dataclass
class Project:
    page: int  # the code page of all its texts
    system: int  # Windows with 32 or 64 bits, or a Mac
    name: str
    constants: str
    references: list[str]  # libraries, by their registered address
    modules: list[Module]
    others: list[str] = field(default_factory=list)  # references of another kind: other workbooks, and controls

    @property
    def codec(self) -> str:
        return codec_of(self.page)


def codec_of(page: int) -> str:
    name = {10000: "mac_roman", 65001: "utf-8", 20127: "ascii", 28591: "latin-1"}.get(page, f"cp{page}")
    try:
        " ".encode(name)
    except LookupError:
        raise Unsupported("the macros in this file are written in an alphabet that is not known here") from None
    return name


def _records(data: bytes) -> list[tuple[int, bytes]]:
    """The list of short records that describes a project: a number, a length and the content."""
    out = []
    at = 0
    while at < len(data):
        if at + 6 > len(data):
            raise _damaged()
        kind, size = struct.unpack_from("<HI", data, at)
        size = 6 if kind == 0x0009 else size  # the version says 4 and holds 6
        if at + 6 + size > len(data):
            raise _damaged()
        out.append((kind, data[at + 6 : at + 6 + size]))
        at += 6 + size
        if kind == 0x0010:  # the end
            break
    return out


def _number(data: bytes, size: int) -> int:
    if len(data) < size:
        raise _damaged()
    return int.from_bytes(data[:size], "little")


def _inner(data: bytes) -> bytes:
    """An address of a library stands behind its own length."""
    return data[4 : 4 + _number(data, 4)]


def _folder(tree: cfb.Tree, name: str) -> object:
    return next((held for key, held in tree.items() if key.casefold() == name.casefold()), None)


def read(data: bytes) -> Project:
    """What a person wrote: the text of each module, and what the project is called and uses."""
    tree = cfb.read(data)
    while isinstance(tree, dict) and not isinstance(_folder(tree, "VBA"), dict) and isinstance(_folder(tree, "_VBA_PROJECT_CUR"), dict):
        tree = _folder(tree, "_VBA_PROJECT_CUR")  # where an old workbook keeps it
    folder = _folder(tree, "VBA")
    listed = _folder(folder, "dir") if isinstance(folder, dict) else None
    if not isinstance(listed, bytes):
        raise _damaged()
    records = _records(decompress(listed))
    page = next((_number(held, 2) for kind, held in records if kind == 0x0003), 1252)
    codec = codec_of(page)

    def text(held: bytes) -> str:
        return held.decode(codec, "replace").replace("\ufffd", "?")

    project = Project(page, 1, "VBAProject", "", [], [])
    kinds = _kinds(_folder(tree, "PROJECT"), text)
    modules: list[dict] = []
    for kind, held in records:
        if kind == 0x0001:
            project.system = _number(held, 4) if _number(held, 4) in {1, 2, 3} else 1
        elif kind == 0x0004:
            project.name = text(held)
        elif kind == 0x000C:
            project.constants = text(held)
        elif kind == 0x000D:
            project.references.append(text(_inner(held)))
        elif kind == 0x0030:  # a library of controls. In front of it stands a copy in a folder of the user
            project.references.append(text(_inner(held)))
        elif kind == 0x000E:
            project.others.append(text(_inner(held)))
        elif kind == 0x0019:
            modules.append({"name": text(held), "stream": text(held), "offset": 0, "plain": False})
        elif not modules:
            continue
        elif kind == 0x0047:
            modules[-1]["name"] = held.decode("utf-16-le", "replace")
        elif kind == 0x001A:
            modules[-1]["stream"] = text(held)
        elif kind == 0x0032:
            modules[-1]["stream"] = held.decode("utf-16-le", "replace")
        elif kind == 0x0031:
            modules[-1]["offset"] = _number(held, 4)
        elif kind == 0x0021:
            modules[-1]["plain"] = True
    left = MAX_TEXT
    streams = {name.casefold(): held for name, held in folder.items()}
    for module in modules:
        held = streams.get(module["stream"].casefold())
        if not isinstance(held, bytes) or module["offset"] >= len(held):
            raise _damaged()
        code = decompress(held[module["offset"] :], left)
        left -= len(code)
        lines = re.sub(r"\r\n?", "\n", text(code)).replace("\0", "")
        kind = kinds.get(module["name"].casefold()) or (MODULE if module["plain"] else CLASS)
        project.modules.append(Module(module["name"], kind, lines))
    if len({module.name.casefold() for module in project.modules}) < len(project.modules) or not all(re.fullmatch(r"[^\W\d]\w{0,254}", module.name) for module in project.modules):
        raise _damaged()
    if any(not _can_write(module.name, codec) for module in project.modules):
        raise Unsupported("a module of the macros has a name in letters that the rest of the macros cannot be written in")
    return project


def _can_write(text: str, codec: str) -> bool:
    try:
        text.encode(codec)
    except UnicodeEncodeError:
        return False
    return True


def _kinds(listed: object, text) -> dict[str, str]:
    """Which module belongs to a sheet, a class or a form. Only this stream says so."""
    out = {}
    if isinstance(listed, bytes):
        for line in text(listed).splitlines():
            kind, _, name = line.partition("=")
            if kind in {MODULE, CLASS, DOCUMENT, FORM}:
                out[name.partition("/")[0].casefold()] = kind
    return out


# --- a new project -----------------------------------------------------------------------------------------------


def _hidden(data: bytes, seed: int) -> str:
    """The format scrambles three settings. Here they always say the same: not protected, no password, not hidden."""
    key = sum(_PROJECT_ID.encode()) & 0xFF
    out = [seed, seed ^ 2, seed ^ key]
    plain, last, before = key, out[2], out[1]
    for byte in [*bytes((seed & 6) // 2), *struct.pack("<I", len(data)), *data]:
        now = byte ^ (before + plain) & 0xFF
        out.append(now)
        plain, last, before = byte, now, last
    return bytes(out).hex().upper()


def _record(kind: int, data: bytes) -> bytes:
    return struct.pack("<HI", kind, len(data)) + data


def _directory(project: Project, streams: list[str]) -> bytes:
    codec = project.codec

    def both(first: int, second: int, text: str) -> bytes:
        return _record(first, text.encode(codec)) + _record(second, text.encode("utf-16-le"))

    out = [
        _record(0x0001, struct.pack("<I", project.system)),
        _record(0x0002, struct.pack("<I", 0x409)),
        _record(0x0014, struct.pack("<I", 0x409)),
        _record(0x0003, struct.pack("<H", project.page)),
        _record(0x0004, project.name.encode(codec)),
        both(0x0005, 0x0040, ""),  # what a person wrote about it
        _record(0x0006, b"") + _record(0x003D, b""),  # the path of a help file
        _record(0x0007, bytes(4)),
        _record(0x0008, bytes(4)),
        struct.pack("<HIIH", 0x0009, 4, 1, 0),
        both(0x000C, 0x003C, project.constants),
    ]
    for address in project.references:
        held = address.encode(codec)
        out.append(both(0x0016, 0x003E, LIBRARIES[_guid(address)][0]))
        out.append(_record(0x000D, struct.pack("<I", len(held)) + held + bytes(6)))
    out += [_record(0x000F, struct.pack("<H", len(project.modules))), _record(0x0013, b"\xff\xff")]
    for module, stream in zip(project.modules, streams):
        out += [
            both(0x0019, 0x0047, module.name),
            both(0x001A, 0x0032, stream),
            both(0x001C, 0x0048, ""),
            _record(0x0031, bytes(4)),  # the text starts at once, with no compiled code in front of it
            _record(0x001E, bytes(4)),
            _record(0x002C, b"\xff\xff"),
            _record(0x0021 if module.kind == MODULE else 0x0022, b""),
            _record(0x002B, b""),
        ]
    out.append(_record(0x0010, b""))
    return b"".join(out)


def _listing(project: Project) -> bytes:
    lines = [f'ID="{_PROJECT_ID}"']
    lines += [f"Document={m.name}/&H00000000" if m.kind == DOCUMENT else f"{m.kind}={m.name}" for m in project.modules]
    lines += [f'Name="{project.name}"', 'HelpContextID="0"', 'VersionCompatible32="393222000"']
    lines += [f'{key}="{_hidden(data, seed)}"' for key, data, seed in (("CMG", bytes(4), 0x07), ("DPB", bytes(1), 0x0E), ("GC", b"\xff", 0x15))]
    lines += ["", "[Host Extender Info]", "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000", ""]
    return "\r\n".join(lines).encode(project.codec)


def write(project: Project) -> bytes:
    """A new project with the text of its modules. It is not one byte of the old one."""
    streams = [m.name if len(m.name) <= 31 and m.name.casefold() not in {"dir", "_vba_project"} else f"M{i}" for i, m in enumerate(project.modules, 1)]
    folder: cfb.Tree = {"_VBA_PROJECT": _COMPILED, "dir": compress(_directory(project, streams))}
    names = b""
    for module, stream in zip(project.modules, streams):
        folder[stream] = compress(module.code.replace("\n", "\r\n").encode(project.codec))
        names += module.name.encode(project.codec) + b"\0" + module.name.encode("utf-16-le") + b"\0\0"
    return cfb.write({"VBA": folder, "PROJECT": _listing(project), "PROJECTwm": names + b"\0\0"})


# --- libraries --------------------------------------------------------------------------------------------------------

# The libraries that stay. Each address is written anew, because the path in it can hold the name of a person or of a company.
_OFFICE = "C:\\Program Files\\Microsoft Office\\root\\Office16\\"
_SHARED = "C:\\Program Files\\Common Files\\"
_SYSTEM = "C:\\Windows\\System32\\"
LIBRARIES = {
    "000204EF-0000-0000-C000-000000000046": ("VBA", _SHARED + "Microsoft Shared\\VBA\\VBA7.1\\VBE7.DLL", "Visual Basic For Applications"),
    "00020813-0000-0000-C000-000000000046": ("Excel", _OFFICE + "EXCEL.EXE", "Microsoft Excel 16.0 Object Library"),
    "00020430-0000-0000-C000-000000000046": ("stdole", _SYSTEM + "stdole2.tlb", "OLE Automation"),
    "2DF8D04C-5BFA-101B-BDE5-00AA0044DE52": ("Office", _SHARED + "Microsoft Shared\\OFFICE16\\MSO.DLL", "Microsoft Office 16.0 Object Library"),
    "0D452EE1-E08F-101A-852E-02608C4D0BB4": ("MSForms", _SYSTEM + "FM20.DLL", "Microsoft Forms 2.0 Object Library"),
    "420B2830-E718-11CF-893D-00A0C9054228": ("Scripting", _SYSTEM + "scrrun.dll", "Microsoft Scripting Runtime"),
    "3F4DACA7-160D-11D2-A8E9-00104B365C9F": ("VBScript_RegExp_55", _SYSTEM + "vbscript.dll", "Microsoft VBScript Regular Expressions 5.5"),
    "F935DC20-1CF0-11D0-ADB9-00C04FD58A0B": ("IWshRuntimeLibrary", _SYSTEM + "wshom.ocx", "Windows Script Host Object Model"),
    "50A7E9B0-70EF-11D1-B75A-00A0C90564FE": ("Shell32", _SYSTEM + "shell32.dll", "Microsoft Shell Controls And Automation"),
    "EAB22AC0-30C1-11CF-A7EB-0000C05BAE0B": ("SHDocVw", _SYSTEM + "ieframe.dll", "Microsoft Internet Controls"),
    "3050F1C5-98B5-11CF-BB82-00AA00BDCE0B": ("MSHTML", _SYSTEM + "mshtml.tlb", "Microsoft HTML Object Library"),
    "F5078F18-C551-11D3-89B9-0000F81FE221": ("MSXML2", _SYSTEM + "msxml6.dll", "Microsoft XML, v6.0"),
    "662901FC-6951-4854-9EB2-D9A2570F2B2E": ("WinHttp", _SYSTEM + "winhttpcom.dll", "Microsoft WinHTTP Services, version 5.1"),
    "2A75196C-D9EB-4129-B803-931327F72D5C": ("ADODB", _SHARED + "System\\ado\\msado28.tlb", "Microsoft ActiveX Data Objects 2.8 Library"),
    "B691E011-1797-432E-907A-4D8C69339129": ("ADODB", _SHARED + "System\\ado\\msado15.dll", "Microsoft ActiveX Data Objects 6.1 Library"),
    "00025E01-0000-0000-C000-000000000046": ("DAO", _SHARED + "Microsoft Shared\\DAO\\dao360.dll", "Microsoft DAO 3.6 Object Library"),
    "4AC9E1DA-5BAD-4AC7-86E3-24F4CDCECA28": ("DAO", _SHARED + "Microsoft Shared\\OFFICE16\\ACEDAO.DLL", "Microsoft Office 16.0 Access database engine Object Library"),
    "00020905-0000-0000-C000-000000000046": ("Word", _OFFICE + "MSWORD.OLB", "Microsoft Word 16.0 Object Library"),
    "91493440-5A91-11CF-8700-00AA0060263B": ("PowerPoint", _OFFICE + "MSPPT.OLB", "Microsoft PowerPoint 16.0 Object Library"),
    "00062FFF-0000-0000-C000-000000000046": ("Outlook", _OFFICE + "MSOUTL.OLB", "Microsoft Outlook 16.0 Object Library"),
    "4AFFC9A0-5F99-101B-AF4E-00AA003F0F07": ("Access", _OFFICE + "MSACC.OLB", "Microsoft Access 16.0 Object Library"),
    "0002E157-0000-0000-C000-000000000046": ("VBIDE", _SHARED + "Microsoft Shared\\VBA\\VBA6\\VBE6EXT.OLB", "Microsoft Visual Basic for Applications Extensibility 5.3"),
}
_ADDRESS = re.compile(r"\*\\[GH]\{([0-9A-F-]{36})\}#([0-9A-F]{1,4}\.[0-9A-F]{1,4})#([0-9A-F]{1,4})#", re.I)


def _guid(address: str) -> str:
    return _ADDRESS.match(address)[1].upper()


def neutral_library(address: str) -> str | None:
    """The same library and version, with the path it has on every computer. None for a library that is not on the list."""
    found = _ADDRESS.match(address)
    known = LIBRARIES.get(found[1].upper()) if found else None
    return f"*\\G{{{found[1].upper()}}}#{found[2]}#{found[3]}#{known[1]}#{known[2]}" if known else None
