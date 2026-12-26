"""
Builds an Excel VBA project file (xl/vbaProject.bin) straight from the .bas /
.txt source files, without Excel.

It follows Microsoft's published formats:
  * [MS-CFB]  Compound File Binary format (the container),
  * [MS-OVBA] Office VBA File Format (dir stream, compression, PROJECT stream).

The project is written "source only": _VBA_PROJECT has version 0xFFFF, so Excel
compiles the code itself the first time the workbook is opened, on any
Excel version or bitness.
"""
import random
import struct
import uuid

ENDOFCHAIN = 0xFFFFFFFE
FREESECT = 0xFFFFFFFF
FATSECT = 0xFFFFFFFD
NOSTREAM = 0xFFFFFFFF
CODEPAGE = "cp1252"

WORKBOOK_BASE = "0{00020819-0000-0000-C000-000000000046}"
SHEET_BASE = "0{00020820-0000-0000-C000-000000000046}"


# --------------------------------------------------------------- compression
def _compress_chunk(chunk):
    out = bytearray()
    n = len(chunk)
    cur = 0
    index = {}  # 3-byte prefix -> positions (ascending)

    def remember(p):
        if p + 3 <= n:
            index.setdefault(bytes(chunk[p:p + 3]), []).append(p)

    while cur < n:
        flag_pos = len(out)
        out.append(0)
        flags = 0
        for bit in range(8):
            if cur >= n:
                break
            bitcount = 4
            while (1 << bitcount) < cur:
                bitcount += 1
            max_len = (0xFFFF >> bitcount) + 3
            best_len, best_pos = 0, 0
            if cur + 3 <= n:
                cands = index.get(bytes(chunk[cur:cur + 3]), [])
                limit = min(max_len, n - cur)
                for p in reversed(cands[-256:]):
                    ln = 0
                    while ln < limit and chunk[p + ln] == chunk[cur + ln]:
                        ln += 1
                    if ln > best_len:
                        best_len, best_pos = ln, p
                        if ln == limit:
                            break
            if best_len >= 3:
                offset = cur - best_pos
                token = ((offset - 1) << (16 - bitcount)) | (best_len - 3)
                out += struct.pack("<H", token)
                flags |= 1 << bit
                for p in range(cur, cur + best_len):
                    remember(p)
                cur += best_len
            else:
                out.append(chunk[cur])
                remember(cur)
                cur += 1
        out[flag_pos] = flags

    if len(out) > 4096:
        if n != 4096:
            raise ValueError("chunk does not compress")
        return struct.pack("<H", 0x3FFF) + bytes(chunk)  # uncompressed chunk
    return struct.pack("<H", (len(out) + 2 - 3) | 0x3000 | 0x8000) + bytes(out)


def compress(data):
    out = bytearray(b"\x01")
    for i in range(0, len(data), 4096):
        out += _compress_chunk(data[i:i + 4096])
    return bytes(out)


def decompress(data):
    """Reference decompressor, used to self-check compress()."""
    assert data[0] == 1
    out = bytearray()
    pos = 1
    while pos < len(data):
        header = struct.unpack_from("<H", data, pos)[0]
        size = (header & 0x0FFF) + 3
        flag = header >> 15
        end = pos + size
        pos += 2
        start = len(out)
        if not flag:
            out += data[pos:pos + 4096]
            pos += 4096
            continue
        while pos < end:
            flags = data[pos]
            pos += 1
            for bit in range(8):
                if pos >= end:
                    break
                if not (flags >> bit) & 1:
                    out.append(data[pos])
                    pos += 1
                else:
                    token = struct.unpack_from("<H", data, pos)[0]
                    pos += 2
                    diff = len(out) - start
                    bitcount = 4
                    while (1 << bitcount) < diff:
                        bitcount += 1
                    length = (token & (0xFFFF >> bitcount)) + 3
                    offset = (token >> (16 - bitcount)) + 1
                    for _ in range(length):
                        out.append(out[-offset])
    return bytes(out)


# ------------------------------------------------------------------- records
def _rec(rid, payload):
    return struct.pack("<HI", rid, len(payload)) + payload


def _dir_stream(modules, project_name="VBAProject"):
    """modules: [(name, is_document)]"""
    enc = lambda s: s.encode(CODEPAGE)
    u16 = lambda s: s.encode("utf-16-le")
    d = bytearray()
    # PROJECTINFORMATION
    d += _rec(0x0001, struct.pack("<I", 1))           # SYSKIND: Win32
    d += _rec(0x0002, struct.pack("<I", 0x0409))      # LCID
    d += _rec(0x0014, struct.pack("<I", 0x0409))      # LCIDINVOKE
    d += _rec(0x0003, struct.pack("<H", 1252))        # CODEPAGE
    d += _rec(0x0004, enc(project_name))              # NAME
    d += _rec(0x0005, b"") + _rec(0x0040, b"")        # DOCSTRING (+ unicode)
    d += _rec(0x0006, b"") + _rec(0x003D, b"")        # HELPFILEPATH 1 + 2
    d += _rec(0x0007, struct.pack("<I", 0))           # HELPCONTEXT
    d += _rec(0x0008, struct.pack("<I", 0))           # LIBFLAGS
    d += struct.pack("<HIIH", 0x0009, 4, 1, 0)        # VERSION (reserved=4, major, minor)
    d += _rec(0x000C, b"") + _rec(0x003C, b"")        # CONSTANTS (+ unicode)
    # PROJECTREFERENCES: OLE Automation
    libid = r"*\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\Windows\System32\stdole2.tlb#OLE Automation"
    d += _rec(0x0016, enc("stdole")) + _rec(0x003E, u16("stdole"))
    lb = enc(libid)
    d += _rec(0x000D, struct.pack("<I", len(lb)) + lb + struct.pack("<IH", 0, 0))
    # PROJECTMODULES
    d += _rec(0x000F, struct.pack("<H", len(modules)))
    d += _rec(0x0013, struct.pack("<H", 0xFFFF))
    for name, is_doc in modules:
        d += _rec(0x0019, enc(name))
        d += _rec(0x0047, u16(name))
        d += _rec(0x001A, enc(name)) + _rec(0x0032, u16(name))
        d += _rec(0x001C, b"") + _rec(0x0048, b"")
        d += _rec(0x0031, struct.pack("<I", 0))       # source starts at offset 0
        d += _rec(0x001E, struct.pack("<I", 0))
        d += _rec(0x002C, struct.pack("<H", 0xFFFF))
        d += struct.pack("<HI", 0x0022 if is_doc else 0x0021, 0)
        d += struct.pack("<HI", 0x002B, 0)            # module terminator
    d += struct.pack("<HI", 0x0010, 0)                # dir terminator
    return bytes(d)


def _encrypt(project_id, data, seed):
    """[MS-OVBA] 2.4.3.2 Data encryption, returned as hex text."""
    proj_key = sum(project_id.encode(CODEPAGE)) & 0xFF
    version = 2
    out = bytearray([seed, seed ^ version, seed ^ proj_key])
    unenc1, enc1, enc2 = proj_key, seed ^ proj_key, seed ^ version
    payload = bytes([7] * ((seed & 6) // 2)) + struct.pack("<I", len(data)) + data
    for b in payload:
        e = b ^ ((enc2 + unenc1) & 0xFF)
        out.append(e)
        enc2, enc1, unenc1 = enc1, e, b
    return out.hex().upper()


def _project_stream(project_id, modules, rnd):
    lines = [f'ID="{project_id}"']
    for name, is_doc in modules:
        lines.append(f"Document={name}/&H00000000" if is_doc else f"Module={name}")
    lines += [
        'Name="VBAProject"',
        'HelpContextID="0"',
        'VersionCompatible32="393222000"',
        f'CMG="{_encrypt(project_id, struct.pack("<I", 0), rnd.randrange(256))}"',
        f'DPB="{_encrypt(project_id, b"\x00", rnd.randrange(256))}"',
        f'GC="{_encrypt(project_id, b"\xff", rnd.randrange(256))}"',
        "",
        "[Host Extender Info]",
        "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000",
        "",
    ]
    return ("\r\n".join(lines) + "\r\n").encode(CODEPAGE)


def _projectwm(modules):
    out = bytearray()
    for name, _ in modules:
        out += name.encode(CODEPAGE) + b"\x00" + name.encode("utf-16-le") + b"\x00\x00"
    return bytes(out + b"\x00\x00")


# ----------------------------------------------------------------------- CFB
class _Node:
    def __init__(self, name, kind, data=b"", children=None):
        self.name, self.kind, self.data = name, kind, data
        self.children = children or []
        self.left = self.right = self.child = NOSTREAM
        self.start, self.size = 0, 0


def _sort_key(node):
    return (len(node.name), node.name.upper())


def _cfb(root):
    nodes = []

    def flatten(n):
        nodes.append(n)
        for c in n.children:
            flatten(c)

    flatten(root)
    idx = {id(n): i for i, n in enumerate(nodes)}

    def tree(children):
        if not children:
            return NOSTREAM
        mid = len(children) // 2
        n = children[mid]
        n.left = tree(children[:mid])
        n.right = tree(children[mid + 1:])
        return idx[id(n)]

    for n in nodes:
        n.child = tree(sorted(n.children, key=_sort_key))

    # streams -> mini stream (< 4096 bytes) or regular sectors
    mini = bytearray()
    minifat = []
    big = []
    for n in nodes:
        if n.kind != "stream":
            continue
        n.size = len(n.data)
        if n.size == 0:
            n.start = ENDOFCHAIN
        elif n.size < 4096:
            first = len(mini) // 64
            count = (n.size + 63) // 64
            n.start = first
            minifat += [first + k + 1 for k in range(count - 1)] + [ENDOFCHAIN]
            mini += n.data + b"\x00" * (count * 64 - n.size)
        else:
            big.append(n)

    sec = lambda size: (size + 511) // 512
    dir_secs = sec(len(nodes) * 128)
    minifat_secs = sec(len(minifat) * 4)
    mini_secs = sec(len(mini))
    big_secs = sum(sec(n.size) for n in big)
    others = dir_secs + minifat_secs + mini_secs + big_secs
    fat_secs = 1
    while fat_secs * 128 < others + fat_secs:
        fat_secs += 1
    if fat_secs > 109:
        raise ValueError("project too large")

    fat = [FATSECT] * fat_secs
    next_sec = fat_secs

    def chain(count):
        nonlocal next_sec
        first = next_sec
        for k in range(count):
            fat.append(next_sec + 1 if k < count - 1 else ENDOFCHAIN)
            next_sec += 1
        return first if count else ENDOFCHAIN

    dir_start = chain(dir_secs)
    minifat_start = chain(minifat_secs)
    mini_start = chain(mini_secs)
    for n in big:
        n.start = chain(sec(n.size))
    root.start = mini_start
    root.size = len(mini)
    fat += [FREESECT] * (fat_secs * 128 - len(fat))

    def entry(n):
        name = n.name.encode("utf-16-le") + b"\x00\x00"
        kind = {"root": 5, "storage": 1, "stream": 2}[n.kind]
        return (name.ljust(64, b"\x00") + struct.pack("<HBB", len(name), kind, 1)
                + struct.pack("<III", n.left, n.right, n.child) + b"\x00" * 16
                + struct.pack("<I", 0) + b"\x00" * 16
                + struct.pack("<IQ", n.start if n.kind != "storage" else 0, n.size if n.kind != "storage" else 0))

    empty = b"\x00" * 64 + struct.pack("<HBB", 0, 0, 0) + struct.pack("<III", NOSTREAM, NOSTREAM, NOSTREAM) + b"\x00" * 52
    directory = b"".join(entry(n) for n in nodes)
    directory += empty * ((dir_secs * 512 - len(directory)) // 128)

    header = bytearray(b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1" + b"\x00" * 16)
    header += struct.pack("<HHHHH", 0x003E, 0x0003, 0xFFFE, 9, 6) + b"\x00" * 6
    header += struct.pack("<IIIIIIIII", 0, fat_secs, dir_start, 0, 4096,
                          minifat_start if minifat_secs else ENDOFCHAIN, minifat_secs, ENDOFCHAIN, 0)
    difat = list(range(fat_secs)) + [FREESECT] * (109 - fat_secs)
    header += struct.pack("<109I", *difat)
    assert len(header) == 512

    pad = lambda b: b + b"\x00" * (-len(b) % 512)
    body = struct.pack(f"<{len(fat)}I", *fat)
    body += directory
    body += pad(struct.pack(f"<{len(minifat)}I", *minifat)) if minifat else b""
    body += pad(bytes(mini))
    for n in big:
        body += pad(n.data)
    return bytes(header) + body


# ------------------------------------------------------------------ public
def module_source(name, code, base=None):
    """Full module text with the attribute header Excel expects."""
    code = code.replace("\r\n", "\n").strip("\n")
    lines = code.split("\n")
    if base is None:
        if not lines[0].startswith("Attribute VB_Name"):
            lines.insert(0, f'Attribute VB_Name = "{name}"')
    else:
        lines = [
            f'Attribute VB_Name = "{name}"',
            f'Attribute VB_Base = "{base}"',
            "Attribute VB_GlobalNameSpace = False",
            "Attribute VB_Creatable = False",
            "Attribute VB_PredeclaredId = True",
            "Attribute VB_Exposed = True",
            "Attribute VB_TemplateDerived = False",
            "Attribute VB_Customizable = True",
        ] + lines
    return ("\r\n".join(lines) + "\r\n").encode(CODEPAGE)


def build(modules, seed=1):
    """modules: [(name, source_bytes, is_document)] -> vbaProject.bin bytes."""
    rnd = random.Random(seed)
    project_id = "{" + str(uuid.UUID(int=rnd.getrandbits(128), version=4)).upper() + "}"
    mods = [(m[0], m[2]) for m in modules]

    for _, src, _ in modules:
        assert decompress(compress(src)) == src, "compression self-check failed"
    dir_raw = _dir_stream(mods)
    assert decompress(compress(dir_raw)) == dir_raw

    vba = _Node("VBA", "storage", children=[
        _Node("_VBA_PROJECT", "stream", b"\xCC\x61\xFF\xFF\x00\x00\x00"),
        _Node("dir", "stream", compress(dir_raw)),
    ] + [_Node(name, "stream", compress(src)) for name, src, _ in modules])
    root = _Node("Root Entry", "root", children=[
        vba,
        _Node("PROJECT", "stream", _project_stream(project_id, mods, rnd)),
        _Node("PROJECTwm", "stream", _projectwm(mods)),
    ])
    return _cfb(root)
