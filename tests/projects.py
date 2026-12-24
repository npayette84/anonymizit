"""Builds the macros of invented workbooks, with everything that Excel leaves behind in them.

It shares no code with anonymizit on purpose: the file system, the compression and the records are written once more here, in the
simplest way. All names, firms and numbers are made up, and no macro of a real file is used.
"""

import datetime
import io
import struct
import zipfile

import olefile
import xlsxwriter

END, FREE = 0xFFFFFFFE, 0xFFFFFFFF
VBA_LIBRARY = "*\\G{000204EF-0000-0000-C000-000000000046}#4.2#9#C:\\PROGRA~2\\COMMON~1\\MICROS~1\\VBA\\VBA7.1\\VBE7.DLL#Visual Basic For Applications"
SETTINGS = "Attribute VB_GlobalNameSpace = False\nAttribute VB_Creatable = False\nAttribute VB_PredeclaredId = True\nAttribute VB_Exposed = True\n"
BASES = {"ThisWorkbook": "0{00020819-0000-0000-C000-000000000046}", "Sheet": "0{00020820-0000-0000-C000-000000000046}"}


def compound(tree, slack=b"\0"):
    """A compound file. The folders are not balanced: each name points to the next one. slack fills the room behind each stream."""
    entries = [["Root Entry", 5, b"", FREE, FREE]]

    def add(folder):
        first = FREE
        for name in sorted(folder, key=lambda n: (len(n), n.upper()), reverse=True):
            held = folder[name]
            child = add(held) if isinstance(held, dict) else FREE
            entries.append([name, 1 if isinstance(held, dict) else 2, b"" if isinstance(held, dict) else held, first, child])
            first = len(entries) - 1
        return first

    entries[0][4] = add(tree)
    sectors, fat, small, minis, starts = [], [], b"", [], []

    def fill(data, size):
        rest = -len(data) % size
        return data + (slack * (rest // len(slack) + 1))[:rest]

    def put(data):
        start, count = len(fat), (len(data) + 511) // 512
        padded = fill(data, 512)
        sectors.extend(padded[i * 512 : i * 512 + 512] for i in range(count))
        fat.extend([*range(start + 1, start + count), END] if count else [])
        return start if count else END

    for _, kind, data, _, _ in entries:
        if kind == 2 and 0 < len(data) < 4096:
            starts.append(len(minis))
            count = (len(data) + 63) // 64
            minis += [*range(len(minis) + 1, len(minis) + count), END]
            small += fill(data, 64)
        else:
            starts.append(put(data) if kind == 2 else END)
    starts[0] = put(small)
    table = b"".join(
        struct.pack("<64sHBBIII36xIQ", name.encode("utf-16-le"), 2 * len(name) + 2, kind, 1, FREE, after, child, start, len(small) if kind == 5 else len(data))
        for (name, kind, data, after, child), start in zip(entries, starts)
    )
    first_mini = put(struct.pack(f"<{len(minis)}I", *minis) + b"\xff" * (-4 * len(minis) % 512))
    first_entry = put(table + b"\0" * (-len(table) % 512))
    lost = put(fill(slack, 512))  # a sector of a stream that was deleted
    fat[lost] = FREE
    count = next(n for n in range(1, 100) if n * 128 >= len(fat) + n)
    places = [*range(len(fat), len(fat) + count)]
    fat += [0xFFFFFFFD] * count
    sectors.append(struct.pack(f"<{len(fat)}I", *fat) + b"\xff" * (-4 * len(fat) % 512))
    header = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(16) + struct.pack("<5H6x9I", 0x3E, 3, 0xFFFE, 9, 6, 0, count, first_entry, 0, 4096, first_mini, (len(minis) + 127) // 128, END, 0)
    return header + struct.pack("<109I", *places, *[FREE] * (109 - count)) + b"".join(sectors)


def packed(data):
    """The compressed form that never compresses: every byte as it is."""
    if not data:
        return b"\x01"
    if len(data) > 3600:  # as whole pieces, which the format allows too
        return b"\x01" + b"".join(struct.pack("<H", 0x3FFF) + data[at : at + 4096].ljust(4096, b"\n") for at in range(0, len(data), 4096))
    body = b"".join(b"\0" + data[i : i + 8] for i in range(0, len(data), 8))
    return b"\x01" + struct.pack("<H", 0xB000 | len(body) - 1) + body


def record(kind, data):
    return struct.pack("<HI", kind, len(data)) + data


def project(modules, *, name="VBAProject", planted=b"", description="", help_file="", constants="", references=(VBA_LIBRARY,), others=(), forms=None, page=1252, cut=None):
    """modules: name to code. "ThisWorkbook" and names that start with "Sheet" belong to the workbook, "Class..." is a class, a name in forms is a form.

    planted goes to all the places where Excel keeps compiled copies and other leftovers.
    """
    forms = forms or {}
    codec = f"cp{page}"
    kinds = {m: "BaseClass" if m in forms else "Document" if m.startswith(("ThisWorkbook", "Sheet")) else "Class" if m.startswith("Class") else "Module" for m in modules}

    def both(first, second, text):
        return record(first, text.encode(codec)) + record(second, text.encode("utf-16-le"))

    listed = record(1, struct.pack("<I", 1)) + record(2, struct.pack("<I", 0x409)) + record(0x14, struct.pack("<I", 0x409)) + record(3, struct.pack("<H", page))
    listed += record(4, name.encode(codec)) + both(5, 0x40, description) + record(6, help_file.encode(codec)) + record(0x3D, help_file.encode(codec))
    listed += record(7, bytes(4)) + record(8, bytes(4)) + struct.pack("<HIIH", 9, 4, 1652000000, 7) + both(0x0C, 0x3C, constants)
    for i, address in enumerate(references):
        listed += both(0x16, 0x3E, f"Library{i}") + record(0x0D, struct.pack("<I", len(address)) + address.encode(codec) + bytes(6))
    for i, address in enumerate(others):
        listed += both(0x16, 0x3E, f"Book{i}") + record(0x0E, struct.pack("<I", len(address)) + address.encode(codec) + struct.pack("<I", len(address)) + address.encode(codec) + bytes(6))
    listed += record(0x0F, struct.pack("<H", len(modules))) + record(0x13, b"\x12\x34")
    compiled = b"\x01\x16\x03" + planted + bytes(40)
    folder = {}
    for module, code in modules.items():
        base = next((b for start, b in BASES.items() if module.startswith(start)), None)
        head = f'Attribute VB_Name = "{module}"\n' + (f'Attribute VB_Base = "{base}"\n{SETTINGS}' if base else "")
        folder[module] = compiled + packed((head + code).replace("\n", "\r\n").encode(codec))
        listed += both(0x19, 0x47, module) + both(0x1A, 0x32, module) + both(0x1C, 0x48, description) + record(0x31, struct.pack("<I", len(compiled)))
        listed += record(0x1E, bytes(4)) + record(0x2C, b"\x12\x34") + record(0x21 if kinds[module] == "Module" else 0x22, b"") + record(0x2B, b"")
    folder["dir"] = packed(listed + record(0x10, b""))[:cut]
    folder["_VBA_PROJECT"] = b"\xcc\x61\xb2\x00\x00\x01\x00\xff" + planted
    folder["__SRP_0"] = planted * 3
    folder["__SRP_1"] = b"\x72\x55" + planted
    lines = ['ID="{12345678-ABCD-4321-ABCD-1234567890AB}"', *(f"{kinds[m]}={m}" + ("/&H00000000" if kinds[m] == "Document" else "") for m in modules)]
    lines += [f'HelpFile="{help_file}"', f'Name="{name}"', 'HelpContextID="0"', f'Description="{description}"', 'CMG="FFFD01234501234501234501234501"', 'DPB="C2C0C43F6C5C6C5C6C"', 'GC="8587830D840D84F2"', "", "[Host Extender Info]"]
    lines += ["&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000", "", "[Workspace]", *(f"{m}=26, 26, 1312, 733, C" for m in modules)]
    names = b"".join(m.encode(codec) + b"\0" + m.encode("utf-16-le") + b"\0\0" for m in modules) + b"\0\0"
    tree = {"VBA": folder, "PROJECT": "\r\n".join(lines).encode(codec), "PROJECTwm": names}
    tree |= {form: {"f": b"\0\4" + text, "o": text * 2, "\3VBFrame": b'VERSION 5.00\r\nCaption = "' + text + b'"', "\1CompObj": b"\1" * 30} for form, text in forms.items()}
    return compound(tree, planted or b"\0")


def workbook(path, rows, macros, more=None, sheets=("Sheet1",)):
    """An .xlsm with these cells on its first sheet and these macros."""
    book = xlsxwriter.Workbook(path, {"in_memory": True})
    book.set_properties({"created": datetime.datetime(2025, 1, 2)})
    (path.parent / "macros.bin").write_bytes(macros)
    book.add_vba_project(str(path.parent / "macros.bin"))
    book.set_vba_name("ThisWorkbook")
    made = [book.add_worksheet(name) for name in sheets]
    for i, sheet in enumerate(made, 1):
        sheet.set_vba_name(f"Sheet{i}")
    for r, row in enumerate(rows):
        for c, value in enumerate(row):
            if isinstance(value, tuple):
                made[0].write_formula(r, c, value[0], None, value[1])
            elif isinstance(value, str) and value.startswith("="):
                made[0].write_formula(r, c, value, None, "")
            elif value is not None:
                made[0].write(r, c, value)
    if more:
        more(book, made[0])
    book.close()
    return path


# --- reading a result, with another library and with code of its own --------------------------------------------------


def unpacked(data):
    assert data[:1] == b"\x01"
    out, at = bytearray(), 1
    while at < len(data):
        head = int.from_bytes(data[at : at + 2], "little")
        end, at, start = at + (head & 0xFFF) + 3, at + 2, len(out)
        if not head >> 15:
            out += data[at:end]
            at = end
        while at < end:
            flags, at = data[at], at + 1
            for bit in range(8):
                if at >= end:
                    break
                if flags >> bit & 1:
                    token, at = int.from_bytes(data[at : at + 2], "little"), at + 2
                    bits = next(b for b in range(4, 13) if 1 << b >= len(out) - start)
                    for _ in range((token & 0xFFFF >> bits) + 3):
                        out.append(out[-(token >> 16 - bits) - 1])
                else:
                    out.append(data[at])
                    at += 1
    return bytes(out)


def streams(path):
    """Every stream of the macros in a result, by its path."""
    with zipfile.ZipFile(path) as z:
        ole = olefile.OleFileIO(io.BytesIO(z.read("xl/vbaProject.bin")), raise_defects=olefile.DEFECT_INCORRECT)
    return {"/".join(name): ole.openstream(name).read() for name in ole.listdir()}


def code(path):
    """The text of each module of a result. It starts with the first byte of its stream, so nothing compiled stands before it."""
    held = {name[4:]: data for name, data in streams(path).items() if name.startswith("VBA/") and name not in {"VBA/dir", "VBA/_VBA_PROJECT"}}
    return {name: unpacked(data).decode("cp1252").replace("\r\n", "\n") for name, data in held.items()}
