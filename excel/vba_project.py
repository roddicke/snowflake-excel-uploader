"""VBA ソースから vbaProject.bin を生成する (Excel 不要)。

仕様: [MS-OVBA] (VBA プロジェクト) と [MS-CFB] (複合ファイル)。
コンパイル済みキャッシュは含めず、Excel が初回に開いたときソースからコンパイルする。
"""

from __future__ import annotations

import struct
import uuid
from dataclasses import dataclass

CODEPAGE = 932  # 日本語 (Shift_JIS)
LCID = 0x0411


@dataclass
class Module:
    name: str
    source: str
    kind: str = ""  # "workbook" / "sheet" / "class" / "" (標準モジュール)


# ---- MS-OVBA 2.4.1 圧縮 -------------------------------------------------------

def compress(data: bytes) -> bytes:
    out = bytearray(b"\x01")
    for start in range(0, len(data), 4096):
        out += _compress_chunk(data[start:start + 4096])
    return bytes(out)


def _compress_chunk(chunk: bytes) -> bytes:
    body = bytearray()
    pos = 0
    while pos < len(chunk):
        flags, tokens = 0, bytearray()
        for bit in range(8):
            if pos >= len(chunk):
                break
            offset_bits = max((pos - 1).bit_length(), 4) if pos else 4
            max_len = (0xFFFF >> offset_bits) + 3
            offset, length = _longest_match(chunk, pos, max_len)
            if length >= 3:
                flags |= 1 << bit
                tokens += struct.pack("<H", ((offset - 1) << (16 - offset_bits)) | (length - 3))
                pos += length
            else:
                tokens.append(chunk[pos])
                pos += 1
        body.append(flags)
        body += tokens
    if len(body) > 4096:  # 圧縮できない場合は生データ (4096 バイト固定)
        return struct.pack("<H", 0x3FFF) + chunk.ljust(4096, b"\0")
    return struct.pack("<H", 0xB000 | (len(body) + 2 - 3)) + bytes(body)


def _longest_match(chunk: bytes, pos: int, max_len: int) -> tuple[int, int]:
    best_len, best_off = 0, 0
    limit = min(max_len, len(chunk) - pos)
    for cand in range(pos - 1, -1, -1):
        n = 0
        while n < limit and chunk[cand + n] == chunk[pos + n]:
            n += 1
        if n > best_len:
            best_len, best_off = n, pos - cand
            if n == limit:
                break
    return best_off, best_len


# ---- MS-OVBA 2.3 プロジェクト情報 ----------------------------------------------

def _rec(rec_id: int, data: bytes) -> bytes:
    return struct.pack("<HI", rec_id, len(data)) + data


def _mbcs(s: str) -> bytes:
    return s.encode(f"cp{CODEPAGE}")


def _reference(name: str, libid: str) -> bytes:
    lib = libid.encode("ascii")
    registered = struct.pack("<I", len(lib)) + lib + b"\0" * 6
    return (_rec(0x16, name.encode()) + _rec(0x3E, name.encode("utf-16-le")) + _rec(0x0D, registered))


REFERENCES = [
    ("stdole", r"*\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\Windows\System32\stdole2.tlb#OLE Automation"),
    ("Office", r"*\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#C:\Program Files\Common Files\Microsoft Shared"
               r"\OFFICE16\MSO.DLL#Microsoft Office 16.0 Object Library"),
]


def _dir_stream(modules: list[Module]) -> bytes:
    u32 = lambda v: struct.pack("<I", v)  # noqa: E731
    u16 = lambda v: struct.pack("<H", v)  # noqa: E731
    out = _rec(0x01, u32(1)) + _rec(0x02, u32(LCID)) + _rec(0x14, u32(LCID)) + _rec(0x03, u16(CODEPAGE))
    out += _rec(0x04, b"VBAProject") + _rec(0x05, b"") + _rec(0x40, b"") + _rec(0x06, b"") + _rec(0x3D, b"")
    out += _rec(0x07, u32(0)) + _rec(0x08, u32(0))
    out += struct.pack("<HIIH", 0x09, 4, 1, 1)  # PROJECTVERSION
    out += _rec(0x0C, b"") + _rec(0x3C, b"")
    for name, libid in REFERENCES:
        out += _reference(name, libid)
    out += _rec(0x0F, u16(len(modules))) + _rec(0x13, u16(0xFFFF))
    for m in modules:
        n, w = m.name.encode("ascii"), m.name.encode("utf-16-le")
        out += _rec(0x19, n) + _rec(0x47, w) + _rec(0x1A, n) + _rec(0x32, w)
        out += _rec(0x1C, b"") + _rec(0x48, b"") + _rec(0x31, u32(0)) + _rec(0x1E, u32(0))
        out += _rec(0x2C, u16(0xFFFF)) + _rec(0x22 if m.kind else 0x21, b"") + _rec(0x2B, b"")
    return out + _rec(0x10, b"")


def _encrypt(data: bytes, project_id: str, seed: int = 0) -> str:
    """MS-OVBA 2.4.3.2 Data Encryption (CMG / DPB / GC 用)。"""
    key = sum(project_id.encode("ascii")) & 0xFF
    version = 2
    out = [seed, seed ^ version, seed ^ key]
    unencrypted, enc1, enc2 = key, out[2], out[1]
    plain = [7] * ((seed & 6) // 2) + list(struct.pack("<I", len(data))) + list(data)
    for b in plain:
        e = b ^ ((enc2 + unencrypted) & 0xFF)
        out.append(e)
        enc2, enc1, unencrypted = enc1, e, b
    return "".join(f"{b:02X}" for b in out)


def _project_stream(modules: list[Module]) -> bytes:
    project_id = "{" + str(uuid.uuid5(uuid.NAMESPACE_URL, "snowflake-excel-uploader/excel")).upper() + "}"
    lines = [f'ID="{project_id}"']
    prefix = {"": "Module={}", "class": "Class={}"}
    lines += [prefix.get(m.kind, "Document={}/&H00000000").format(m.name) for m in modules]
    lines += [
        'Name="VBAProject"', 'HelpContextID="0"', 'VersionCompatible32="393222000"',
        # 保護なし・パスワードなし・表示可 (今後も VBA を修正できるようにする)
        f'CMG="{_encrypt(bytes(4), project_id)}"',
        f'DPB="{_encrypt(bytes(1), project_id)}"',
        f'GC="{_encrypt(bytes([0xFF]), project_id)}"',
        "", "[Host Extender Info]",
        "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000",
        "", "[Workspace]",
    ]
    lines += [f"{m.name}=0, 0, 0, 0, C" for m in modules]
    return ("\r\n".join(lines) + "\r\n").encode("ascii")


def _module_source(m: Module) -> bytes:
    src = m.source.replace("\r\n", "\n")
    if m.kind:
        base = {"workbook": "0{00020819-0000-0000-C000-000000000046}",
                "sheet": "0{00020820-0000-0000-C000-000000000046}",
                "class": "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"}[m.kind]
        is_document = m.kind != "class"
        src = (f'Attribute VB_Name = "{m.name}"\n'
               f'Attribute VB_Base = "{base}"\n'
               "Attribute VB_GlobalNameSpace = False\nAttribute VB_Creatable = False\n"
               f"Attribute VB_PredeclaredId = {is_document}\nAttribute VB_Exposed = {is_document}\n"
               f"Attribute VB_TemplateDerived = False\nAttribute VB_Customizable = {is_document}\n") + src
    return _mbcs(src.replace("\n", "\r\n"))


def build(modules: list[Module]) -> bytes:
    vba = {m.name: compress(_module_source(m)) for m in modules}
    vba["dir"] = compress(_dir_stream(modules))
    vba["_VBA_PROJECT"] = bytes.fromhex("CC61FFFF000000")  # キャッシュなし
    wm = b"".join(m.name.encode("ascii") + b"\0" + m.name.encode("utf-16-le") + b"\0\0" for m in modules)
    return _compound_file({"VBA": vba, "PROJECT": _project_stream(modules), "PROJECTwm": wm + b"\0\0"})


# ---- MS-CFB (バージョン 3、512 バイトセクタ) ------------------------------------

FREE, END, FATSECT, NOSTREAM = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF


def _compound_file(tree: dict) -> bytes:
    entries: list[dict] = [{"name": "Root Entry", "type": 5, "data": b""}]

    def add_children(parent: int, children: dict) -> None:
        ids = []
        for name, value in children.items():
            entry = {"name": name, "type": 1 if isinstance(value, dict) else 2,
                     "data": b"" if isinstance(value, dict) else value}
            entries.append(entry)
            ids.append(len(entries) - 1)
            if isinstance(value, dict):
                add_children(len(entries) - 1, value)
        # 兄弟は名前の長さ → 大文字化した名前の順の二分木
        ids.sort(key=lambda i: (len(entries[i]["name"]), entries[i]["name"].upper()))
        entries[parent]["child"] = _balanced(entries, ids, _black_depth(len(ids)))

    add_children(0, tree)

    # 4096 バイト未満のストリームはミニストリームに置く
    mini, minifat = bytearray(), []
    fat: list[int] = []
    sectors = bytearray()

    def add_chain(data: bytes) -> int:
        first = len(fat)
        count = (len(data) + 511) // 512
        for i in range(count):
            fat.append(END if i == count - 1 else first + i + 1)
        sectors.extend(data.ljust(count * 512, b"\0"))
        return first if count else END

    for e in entries[1:]:
        data = e["data"]
        if e["type"] != 2:
            e["start"] = 0
        elif not data:
            e["start"] = END
        elif len(data) < 4096:
            first, count = len(minifat), (len(data) + 63) // 64
            minifat += [first + i + 1 for i in range(count - 1)] + [END]
            mini += data.ljust(count * 64, b"\0")
            e["start"] = first
        else:
            e["start"] = add_chain(data)

    entries[0]["start"] = add_chain(bytes(mini))
    entries[0]["data"] = bytes(mini)
    minifat_count = (len(minifat) * 4 + 511) // 512
    minifat += [FREE] * (minifat_count * 128 - len(minifat))
    minifat_start = add_chain(struct.pack(f"<{len(minifat)}I", *minifat))

    directory = b"".join(_dir_entry(e) for e in entries)
    empty = {"name": "", "type": 0, "data": b"", "start": 0}
    directory += _dir_entry(empty) * (-len(entries) % 4)
    dir_start = add_chain(directory)

    fat_count = 1
    while (len(fat) + fat_count) > fat_count * 128:
        fat_count += 1
    if fat_count > 109:
        raise ValueError("VBA project too large")
    fat_start = len(fat)
    fat += [FATSECT] * fat_count
    fat += [FREE] * (fat_count * 128 - len(fat))
    sectors += struct.pack(f"<{len(fat)}I", *fat)

    difat = [fat_start + i for i in range(fat_count)] + [FREE] * (109 - fat_count)
    header = bytes.fromhex("D0CF11E0A1B11AE1") + bytes(16)
    header += struct.pack("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6) + bytes(6)
    header += struct.pack("<IIIIIIIII", 0, fat_count, dir_start, 0, 4096,
                          minifat_start, minifat_count, END, 0)
    header += struct.pack("<109I", *difat)
    return header + bytes(sectors)


def _black_depth(n: int) -> int:
    """これより深いノードを赤にすると、赤黒木の条件 (黒の高さが等しい) を満たす。"""
    return (n + 1).bit_length() - 1


def _balanced(entries: list[dict], ids: list[int], black_levels: int, depth: int = 0) -> int:
    if not ids:
        return NOSTREAM
    mid = len(ids) // 2
    e = entries[ids[mid]]
    e["left"] = _balanced(entries, ids[:mid], black_levels, depth + 1)
    e["right"] = _balanced(entries, ids[mid + 1:], black_levels, depth + 1)
    e["color"] = 1 if depth < black_levels else 0
    return ids[mid]


def _dir_entry(e: dict) -> bytes:
    name = e["name"].encode("utf-16-le")
    name_len = len(name) + 2 if e["type"] else 0
    out = name.ljust(64, b"\0") + struct.pack("<HBB", name_len, e["type"], e.get("color", 1))
    out += struct.pack("<III", e.get("left", NOSTREAM), e.get("right", NOSTREAM), e.get("child", NOSTREAM))
    out += bytes(16 + 4 + 8 + 8)
    size = len(e["data"]) if e["type"] in (2, 5) else 0
    return out + struct.pack("<IQ", e["start"], size)
