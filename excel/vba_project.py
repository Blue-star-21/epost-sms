"""VBA 소스로 vbaProject.bin 을 만든다 (엑셀 없이). 형식: MS-OVBA, MS-CFB.

컴파일된 캐시는 넣지 않으므로 엑셀이 열 때 소스를 읽어 스스로 컴파일한다.
"""
import struct

CODEPAGE = 949
ENC = "cp949"


# ---------- MS-OVBA 압축 ----------
def _copy_bits(pos):
    bits = 4
    while (1 << bits) < pos:
        bits += 1
    return bits


def compress(data: bytes) -> bytes:
    out = bytearray(b"\x01")
    for start in range(0, len(data), 4096):
        chunk = data[start:start + 4096]
        body, pos = bytearray(), 0
        while pos < len(chunk):
            flag_at = len(body)
            body.append(0)
            for bit in range(8):
                if pos >= len(chunk):
                    break
                nbits = _copy_bits(pos)
                max_len = (0xFFFF >> nbits) + 3
                best_len = best_off = 0
                n = 3
                while pos and n <= max_len and pos + n <= len(chunk):
                    # 자기 자신과 겹치는 복사도 허용되므로 pos+n-1 앞까지 찾는다
                    at = chunk.rfind(chunk[pos:pos + n], 0, pos + n - 1)
                    if at < 0:
                        break
                    best_len, best_off = n, pos - at
                    n += 1
                if best_len >= 3:
                    body += struct.pack("<H", ((best_off - 1) << (16 - nbits)) | (best_len - 3))
                    body[flag_at] |= 1 << bit
                    pos += best_len
                else:
                    body.append(chunk[pos])
                    pos += 1
        if len(body) < 4096:
            out += struct.pack("<H", 0xB000 | (len(body) + 2 - 3)) + body
        else:
            out += struct.pack("<H", 0x3FFF) + chunk.ljust(4096, b"\0")
    return bytes(out)


# ---------- dir / PROJECT 스트림 ----------
def _rec(rid, data=b""):
    return struct.pack("<HI", rid, len(data)) + data


def _pair(rid, rid_u, text):
    return _rec(rid, text.encode(ENC)) + _rec(rid_u, text.encode("utf-16-le"))


def dir_stream(name, modules):
    d = _rec(0x01, struct.pack("<I", 1)) + _rec(0x02, struct.pack("<I", 0x409)) + _rec(0x14, struct.pack("<I", 0x409))
    d += _rec(0x03, struct.pack("<H", CODEPAGE)) + _rec(0x04, name.encode(ENC)) + _pair(0x05, 0x40, "")
    d += _rec(0x06) + _rec(0x3D) + _rec(0x07, struct.pack("<I", 0)) + _rec(0x08, struct.pack("<I", 0))
    d += struct.pack("<HIIH", 0x09, 4, 1, 1) + _pair(0x0C, 0x3C, "")
    refs = [
        ("stdole", r"*\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\Windows\System32\stdole2.tlb#OLE Automation"),
        ("Office", r"*\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#C:\Program Files\Common Files\Microsoft Shared\OFFICE16\MSO.DLL#Microsoft Office 16.0 Object Library"),
    ]
    for rname, libid in refs:
        lib = libid.encode(ENC)
        d += _pair(0x16, 0x3E, rname) + _rec(0x0D, struct.pack("<I", len(lib)) + lib + struct.pack("<IH", 0, 0))
    d += _rec(0x0F, struct.pack("<H", len(modules))) + _rec(0x13, struct.pack("<H", 0xFFFF))
    for m in modules:
        d += _pair(0x19, 0x47, m["name"]) + _pair(0x1A, 0x32, m["name"]) + _pair(0x1C, 0x48, "")
        d += _rec(0x31, struct.pack("<I", 0)) + _rec(0x1E, struct.pack("<I", 0)) + _rec(0x2C, struct.pack("<H", 0xFFFF))
        d += _rec(0x21 if m["kind"] == "std" else 0x22) + _rec(0x2B)
    return d + _rec(0x10)


def _protect(data, project_id, seed):
    key = sum(project_id.encode("ascii")) & 0xFF
    out = [seed, seed ^ 2, seed ^ key]
    e1, e2, u1 = out[2], out[1], key
    plain = [0] * ((seed & 6) // 2) + list(struct.pack("<I", len(data))) + list(data)
    for b in plain:
        enc = b ^ ((e2 + u1) & 0xFF)
        out.append(enc)
        e2, e1, u1 = e1, enc, b
    return "".join(f"{b:02X}" for b in out)


def project_stream(name, modules):
    pid = "{7C2B6F0E-5D0A-4E1B-9C55-3A1E0D6B2F41}"
    lines = [f'ID="{pid}"']
    lines += [(f"Document={m['name']}/&H00000000" if m["kind"] != "std" else f"Module={m['name']}") for m in modules]
    lines += [f'Name="{name}"', 'HelpContextID="0"', 'VersionCompatible32="393222000"',
              f'CMG="{_protect(bytes(4), pid, 0x1A)}"', f'DPB="{_protect(bytes(1), pid, 0x34)}"',
              f'GC="{_protect(bytes([255]), pid, 0x4E)}"', "", "[Host Extender Info]",
              "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000", "", "[Workspace]"]
    lines += [f"{m['name']}=0, 0, 0, 0, C" for m in modules]
    return ("\r\n".join(lines) + "\r\n").encode(ENC)


# ---------- MS-CFB ----------
FREE, END, FATSECT, NOSTREAM = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF


def cfb(root):
    """root: {이름: bytes 또는 dict(폴더)}"""
    entries = [{"name": "Root Entry", "type": 5, "data": b"", "child": NOSTREAM}]

    def add(children):
        idx = []
        for n in sorted(children, key=lambda s: (len(s.encode("utf-16-le")), s.upper())):
            v, i = children[n], len(entries)
            entries.append({"name": n, "type": 1 if isinstance(v, dict) else 2, "data": b"" if isinstance(v, dict) else v,
                            "child": NOSTREAM, "left": NOSTREAM, "right": NOSTREAM, "black": 1})
            idx.append(i)
            if isinstance(v, dict):
                entries[i]["child"] = add(v)
        return tree(idx, 0)[0]

    def tree(idx, depth):
        """균형 이진 트리. 가장 깊은 층만 빨강이면 레드블랙 규칙을 만족한다."""
        if not idx:
            return NOSTREAM, 0
        m = len(idx) // 2
        l, hl = tree(idx[:m], depth + 1)
        r, hr = tree(idx[m + 1:], depth + 1)
        e = entries[idx[m]]
        e["left"], e["right"], e["depth"] = l, r, depth
        return idx[m], max(hl, hr) + 1

    def paint(children_root):
        nodes, stack = [], [children_root]
        while stack:
            i = stack.pop()
            if i == NOSTREAM:
                continue
            nodes.append(entries[i])
            stack += [entries[i]["left"], entries[i]["right"]]
        deep = max(n["depth"] for n in nodes)
        full = len(nodes) == 2 ** (deep + 1) - 1
        for n in nodes:
            n["black"] = 0 if (n["depth"] == deep and deep > 0 and not full) else 1

    entries[0]["child"] = add(root)
    paint(entries[0]["child"])
    for e in entries[1:]:
        if e["type"] == 1:
            paint(e["child"])

    sectors, fat, mini, minifat = [], [], bytearray(), []

    def put(data):
        if not data:
            return END
        first = len(sectors)
        for o in range(0, len(data), 512):
            sectors.append(data[o:o + 512].ljust(512, b"\0"))
            fat.append(len(sectors))
        fat[-1] = END
        return first

    for e in entries[1:]:
        if e["type"] != 2:
            e["start"], e["size"] = 0, 0
            continue
        data = e["data"]
        e["size"] = len(data)
        if len(data) >= 4096:
            e["start"] = put(data)
        elif data:
            e["start"] = len(minifat)
            for o in range(0, len(data), 64):
                mini += data[o:o + 64].ljust(64, b"\0")
                minifat.append(len(minifat) + 1)
            minifat[-1] = END
        else:
            e["start"] = END
    entries[0].update(start=put(bytes(mini)), size=len(mini), left=NOSTREAM, right=NOSTREAM, black=1)
    mf = b"".join(struct.pack("<I", x) for x in minifat)
    mf_len = -(-len(mf) // 512)
    mf_start = put(mf.ljust(mf_len * 512, b"\xff"))

    d = b""
    for e in entries:
        nm = e["name"].encode("utf-16-le") + b"\0\0"
        d += nm.ljust(64, b"\0") + struct.pack("<HBBIII", len(nm), e["type"], e["black"], e["left"], e["right"], e["child"])
        d += bytes(16) + struct.pack("<IQQIQ", 0, 0, 0, e["start"], e["size"])
    while len(d) % 512:
        d += bytes(64) + struct.pack("<HBBIII", 0, 0, 0, NOSTREAM, NOSTREAM, NOSTREAM) + bytes(16) + struct.pack("<IQQIQ", 0, 0, 0, 0, 0)
    dir_start = put(d)

    nfat = 1
    while nfat * 128 < len(fat) + nfat:
        nfat += 1
    if nfat > 109:
        raise ValueError("too large")
    fat_at = len(sectors)
    table = fat + [FATSECT] * nfat
    table += [FREE] * (nfat * 128 - len(table))
    raw = struct.pack(f"<{len(table)}I", *table)
    sectors += [raw[o:o + 512] for o in range(0, len(raw), 512)]
    head = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(16) + struct.pack("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6) + bytes(6)
    head += struct.pack("<IIIIIIIII", 0, nfat, dir_start, 0, 4096, mf_start, mf_len, END, 0)
    head += struct.pack("<109I", *([fat_at + i for i in range(nfat)] + [FREE] * (109 - nfat)))
    return head + b"".join(sectors)


# ---------- 묶기 ----------
BASE = {"workbook": "0{00020819-0000-0000-C000-000000000046}", "sheet": "0{00020820-0000-0000-C000-000000000046}"}


def build(modules, name="VBAProject"):
    """modules: [{"name", "kind": "workbook"|"sheet"|"std", "code"}]"""
    vba = {"_VBA_PROJECT": struct.pack("<HHBH", 0x61CC, 0xFFFF, 0, 0), "dir": compress(dir_stream(name, modules))}
    wm = b""
    for m in modules:
        src = f'Attribute VB_Name = "{m["name"]}"\n'
        if m["kind"] != "std":
            src += (f'Attribute VB_Base = "{BASE[m["kind"]]}"\nAttribute VB_GlobalNameSpace = False\n'
                    "Attribute VB_Creatable = False\nAttribute VB_PredeclaredId = True\nAttribute VB_Exposed = True\n"
                    "Attribute VB_TemplateDerived = False\nAttribute VB_Customizable = True\n")
        src += m["code"]
        vba[m["name"]] = compress(src.replace("\r\n", "\n").replace("\n", "\r\n").encode(ENC))
        wm += m["name"].encode(ENC) + b"\0" + m["name"].encode("utf-16-le") + b"\0\0"
    return cfb({"VBA": vba, "PROJECT": project_stream(name, modules), "PROJECTwm": wm + b"\0\0"})
