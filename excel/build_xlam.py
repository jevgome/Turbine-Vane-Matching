#!/usr/bin/env python3
"""Build VaneMatch.xlam from VaneMatch.bas. Standard library only; no Excel needed.

The VBA project container follows Microsoft's MS-OVBA and MS-CFB specifications.
It holds source code only, which Excel compiles when the add-in is opened.
"""
import struct
import zipfile
from pathlib import Path

HERE = Path(__file__).parent
PROJECT_ID = "{6B1F6C52-3C0B-4B7E-9D53-5A0E6C1D7F21}"
FREE, END, FATSECT = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD


# ---- MS-OVBA ---------------------------------------------------------------

def compress(data):
    out = bytearray(b"\x01")
    for start in range(0, len(data), 4096):
        chunk = data[start:start + 4096]
        body, pos = bytearray(), 0
        while pos < len(chunk):
            flag_at, flags = len(body), 0
            body.append(0)
            for bit in range(8):
                if pos >= len(chunk):
                    break
                bits = max(4, (pos - 1).bit_length()) if pos else 4
                longest = min((0xFFFF >> bits) + 3, len(chunk) - pos)
                length = offset = 0
                while length < longest:
                    at = chunk.rfind(chunk[pos:pos + length + 1], 0, pos + length)
                    if at < 0:
                        break
                    length, offset = length + 1, pos - at
                if length >= 3:
                    body += struct.pack("<H", (offset - 1) << (16 - bits) | length - 3)
                    flags |= 1 << bit
                    pos += length
                else:
                    body.append(chunk[pos])
                    pos += 1
            body[flag_at] = flags
        if len(body) > 4096:
            raise ValueError("incompressible chunk")
        out += struct.pack("<H", 0xB000 | len(body) - 1) + body
    return bytes(out)


def encrypt(data, seed=0):
    key = sum(PROJECT_ID.encode()) & 0xFF
    out = [seed, seed ^ 2, seed ^ key]
    plain, e1, e2 = key, seed ^ key, seed ^ 2
    for byte in bytes((seed & 6) // 2) + struct.pack("<I", len(data)) + data:
        enc = byte ^ ((e2 + plain) & 0xFF)
        out.append(enc)
        e2, e1, plain = e1, enc, byte
    return bytes(out).hex().upper()


def rec(rid, data=b""):
    return struct.pack("<HI", rid, len(data)) + data


def dir_stream(modules):
    u32, u16 = (lambda x: struct.pack("<I", x)), (lambda x: struct.pack("<H", x))
    wide = lambda s: s.encode("utf-16-le")
    stdole = (rb"*\G{00020430-0000-0000-C000-000000000046}#2.0#0#"
              rb"C:\Windows\System32\stdole2.tlb#OLE Automation")
    out = [rec(0x01, u32(1)), rec(0x02, u32(0x409)), rec(0x14, u32(0x409)),
           rec(0x03, u16(1252)), rec(0x04, b"VaneMatching"),
           rec(0x05), rec(0x40), rec(0x06), rec(0x3D),
           rec(0x07, u32(0)), rec(0x08, u32(0)),
           struct.pack("<HIIH", 0x09, 4, 1, 1), rec(0x0C), rec(0x3C),
           rec(0x16, b"stdole"), rec(0x3E, wide("stdole")),
           rec(0x0D, u32(len(stdole)) + stdole + bytes(6)),
           rec(0x0F, u16(len(modules))), rec(0x13, u16(0xFFFF))]
    for name, _, is_doc in modules:
        out += [rec(0x19, name.encode()), rec(0x47, wide(name)),
                rec(0x1A, name.encode()), rec(0x32, wide(name)),
                rec(0x1C), rec(0x48), rec(0x31, u32(0)), rec(0x1E, u32(0)),
                rec(0x2C, u16(0xFFFF)), rec(0x22 if is_doc else 0x21), rec(0x2B)]
    out.append(rec(0x10))
    return b"".join(out)


def document_module(name, clsid):
    return (f'Attribute VB_Name = "{name}"\n'
            f'Attribute VB_Base = "0{{{clsid}-0000-0000-C000-000000000046}}"\n'
            "Attribute VB_GlobalNameSpace = False\n"
            "Attribute VB_Creatable = False\n"
            "Attribute VB_PredeclaredId = True\n"
            "Attribute VB_Exposed = True\n"
            "Attribute VB_TemplateDerived = False\n"
            "Attribute VB_Customizable = True\n")


def vba_project(sources):
    modules = [("ThisWorkbook", document_module("ThisWorkbook", "00020819"), True),
               ("Sheet1", document_module("Sheet1", "00020820"), True)]
    modules += [(name, text, False) for name, text in sources.items()]
    lines = [f'ID="{PROJECT_ID}"']
    lines += [f"Document={m}/&H00000000" if doc else f"Module={m}" for m, _, doc in modules]
    lines += ['Name="VaneMatching"', 'HelpContextID="0"', 'VersionCompatible32="393222000"',
              f'CMG="{encrypt(bytes(4))}"', f'DPB="{encrypt(bytes(1))}"',
              f'GC="{encrypt(bytes([255]))}"', "", "[Host Extender Info]",
              "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000",
              "", "[Workspace]"]
    lines += [f"{m}=0, 0, 0, 0, C" for m, _, _ in modules]
    crlf = lambda s: "\r\n".join(s.splitlines()).encode("cp1252") + b"\r\n"
    vba = {"dir": compress(dir_stream(modules)),
           "_VBA_PROJECT": b"\xCC\x61\xFF\xFF\x00\x00\x00"}
    vba.update({m: compress(crlf(text)) for m, text, _ in modules})
    names = b"".join(m.encode() + b"\0" + m.encode("utf-16-le") + b"\0\0"
                     for m, _, _ in modules) + b"\0\0"
    return cfb({"VBA": vba, "PROJECT": crlf("\n".join(lines)), "PROJECTwm": names})


# ---- MS-CFB (compound file, version 3) --------------------------------------

def cfb(tree):
    entries = [["Root Entry", 5, FREE, FREE, FREE, 1, None]]  # name type L R child color data

    def add(children):
        ids = []
        for name, value in sorted(children.items(), key=lambda x: (len(x[0]), x[0].upper())):
            i = len(entries)
            folder = isinstance(value, dict)
            entries.append([name, 1 if folder else 2, FREE, FREE, FREE, 1,
                            None if folder else value])
            if folder:
                entries[i][4] = add(value)
            ids.append(i)
        full = (len(ids) + 1).bit_length() - 1   # complete black levels

        def link(part, depth):
            if not part:
                return FREE
            mid = len(part) // 2
            e = entries[part[mid]]
            e[5] = 1 if depth < full else 0
            e[2], e[3] = link(part[:mid], depth + 1), link(part[mid + 1:], depth + 1)
            return part[mid]
        return link(ids, 0)

    entries[0][4] = add(tree)
    pad = lambda b, size: b + bytes(-len(b) % size)
    fat, sectors, minifat, mini = [], bytearray(), [], bytearray()

    def chain(table, count):
        first = len(table)
        table.extend(range(first + 1, first + count))
        table.append(END)
        return first

    def store(data):
        data = pad(data, 512)
        sectors.extend(data)
        return chain(fat, len(data) // 512)

    placed = {}
    for i, e in enumerate(entries):
        if e[1] == 2:
            if len(e[6]) >= 4096:
                placed[i] = store(e[6]), len(e[6])
            else:
                block = pad(e[6], 64)
                mini.extend(block)
                placed[i] = chain(minifat, len(block) // 64), len(e[6])
    placed[0] = store(bytes(mini)), len(mini)
    mf = b"".join(struct.pack("<I", x) for x in minifat)
    mf += b"\xff" * (-len(mf) % 512)
    minifat_at = store(mf)

    directory = b""
    for i, (name, kind, left, right, child, color, _) in enumerate(entries):
        raw = name.encode("utf-16-le") + b"\0\0"
        at, size = placed.get(i, (0, 0))
        directory += (raw.ljust(64, b"\0")
                      + struct.pack("<HBBIII", len(raw), kind, color, left, right, child)
                      + bytes(36) + struct.pack("<IQ", at, size))
    while len(directory) % 512:
        directory += bytes(68) + struct.pack("<III", FREE, FREE, FREE) + bytes(48)
    directory_at = store(directory)

    fat_count = 1
    while (len(fat) + fat_count) > fat_count * 128:
        fat_count += 1
    fat_at = len(fat)
    fat += [FATSECT] * fat_count
    fat += [FREE] * (fat_count * 128 - len(fat))
    header = (bytes.fromhex("D0CF11E0A1B11AE1") + bytes(16)
              + struct.pack("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6) + bytes(6)
              + struct.pack("<IIIIIIIII", 0, fat_count, directory_at, 0, 4096,
                            minifat_at, len(mf) // 512, END, 0))
    difat = list(range(fat_at, fat_at + fat_count)) + [FREE] * (109 - fat_count)
    return (header + struct.pack("<109I", *difat) + bytes(sectors)
            + struct.pack(f"<{len(fat)}I", *fat))


# ---- Workbook package --------------------------------------------------------

XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
PKG = "http://schemas.openxmlformats.org/package/2006"
DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
SHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml"


def relationships(items):
    return (XML + f'<Relationships xmlns="{PKG}/relationships">' + "".join(
        f'<Relationship Id="rId{i}" Type="{t}" Target="{target}"/>'
        for i, (t, target) in enumerate(items, 1)) + "</Relationships>")


def build(path, sources, addin=True):
    kind = "addin" if addin else "sheet"
    parts = {
        "[Content_Types].xml": XML + f'<Types xmlns="{PKG}/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
            f'<Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.{kind}.macroEnabled.main+xml"/>'
            f'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="{SHEET_TYPE}.worksheet+xml"/>'
            f'<Override PartName="/xl/styles.xml" ContentType="{SHEET_TYPE}.styles+xml"/>'
            '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
            '</Types>',
        "_rels/.rels": relationships([
            (DOC + "/officeDocument", "xl/workbook.xml"),
            (PKG + "/relationships/metadata/core-properties", "docProps/core.xml"),
            ("http://schemas.microsoft.com/office/2006/relationships/ui/extensibility",
             "customUI/customUI.xml")]),
        "docProps/core.xml": XML +
            f'<cp:coreProperties xmlns:cp="{PKG}/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Vane Matching</dc:title>'
            '<dc:description>Orders turbine vanes for equal flow areas.</dc:description>'
            '</cp:coreProperties>',
        "customUI/customUI.xml": XML +
            '<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui"><ribbon><tabs>'
            '<tab idMso="TabData"><group id="vaneMatchGroup" label="Turbine Vanes">'
            '<button id="vaneMatchButton" label="Match Vanes" size="large" imageMso="Refresh" '
            'screentip="Order vanes for equal flow areas" onAction="VaneMatch_Ribbon"/>'
            '</group></tab></tabs></ribbon></customUI>',
        "xl/workbook.xml": XML + f'<workbook xmlns="{MAIN}" xmlns:r="{DOC}">'
            '<workbookPr codeName="ThisWorkbook"/>'
            '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels": relationships([
            (DOC + "/worksheet", "worksheets/sheet1.xml"), (DOC + "/styles", "styles.xml"),
            ("http://schemas.microsoft.com/office/2006/relationships/vbaProject",
             "vbaProject.bin")]),
        "xl/worksheets/sheet1.xml": XML + f'<worksheet xmlns="{MAIN}">'
            '<sheetPr codeName="Sheet1"/><sheetData/></worksheet>',
        "xl/styles.xml": XML + f'<styleSheet xmlns="{MAIN}">'
            '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
            '<fills count="2"><fill><patternFill patternType="none"/></fill>'
            '<fill><patternFill patternType="gray125"/></fill></fills>'
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            '</styleSheet>',
        "xl/vbaProject.bin": vba_project(sources),
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0)), data, zipfile.ZIP_DEFLATED)


if __name__ == "__main__":
    build(HERE / "VaneMatch.xlam", {"VaneMatch": (HERE / "VaneMatch.bas").read_text()})
    print("built", HERE / "VaneMatch.xlam")
