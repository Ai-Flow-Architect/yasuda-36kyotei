"""ZIP書き出し（客様ツール makeZip と同じ形：UTF-8名フラグ・deflate・フォルダ項目あり）。"""
from __future__ import annotations

import datetime as dt
import struct
import zlib


def _deflate_raw(b: bytes) -> bytes:
    c = zlib.compressobj(6, zlib.DEFLATED, -15)
    return c.compress(b) + c.flush()


def make_zip(entries, when: dt.datetime | None = None) -> bytes:
    """entries: [(名前, bytes|None)]。名前が / で終わるものはフォルダ。"""
    now = when or dt.datetime.now()
    tm = (now.hour << 11) | (now.minute << 5) | (now.second >> 1)
    dd = ((now.year - 1980) << 9) | (now.month << 5) | now.day
    parts, central, off = [], [], 0
    for name, data in entries:
        nb = name.encode("utf-8")
        is_dir = name.endswith("/")
        raw = b"" if is_dir else data
        comp = raw if is_dir else _deflate_raw(raw)
        crc = 0 if is_dir else zlib.crc32(raw) & 0xFFFFFFFF
        method = 0 if is_dir else 8
        lh = struct.pack("<IHHHHHIIIHH", 0x04034B50, 20, 0x0800, method, tm, dd, crc, len(comp), len(raw), len(nb), 0)
        parts += [lh, nb, comp]
        ch = struct.pack("<IHHHHHHIIIHHHHHII", 0x02014B50, 45, 20, 0x0800, method, tm, dd, crc, len(comp), len(raw), len(nb),
                         0, 0, 0, 0, 0x10 if is_dir else 0x20, off)
        central += [ch, nb]
        off += 30 + len(nb) + len(comp)
    csize = sum(len(x) for x in central)
    eo = struct.pack("<IHHHHIIH", 0x06054B50, 0, 0, len(entries), len(entries), csize, off, 0)
    return b"".join(parts + central + [eo])
