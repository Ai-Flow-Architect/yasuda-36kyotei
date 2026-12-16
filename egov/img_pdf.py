"""写真（JPG・PNG）→ PDF（客様ツール版2.4 imagesToPdf の移植）。

写真の向き（EXIF）を直し、A4（横長の写真はA4横）に余白5mmで収めて1枚1ページ。長辺は200dpi相当まで縮小し、JPEG（品質85）で埋め込む。
iPhone の HEIC は変換しない（客様ツールと同じく、JPGで受け取る案内を出す）。
"""
from __future__ import annotations

import io
import re

from PIL import Image, ImageOps

IMG_RE = re.compile(r"\.(jpe?g|png)$", re.I)
HEIC_RE = re.compile(r"\.(heic|heif)$", re.I)
HEIC_MSG = "はiPhoneのHEIC形式のため変換できません。JPGで送ってもらうか、iPhoneの「設定→カメラ→フォーマット→互換性優先」で撮影してもらってください"
A4 = (595.28, 841.89)
MARGIN = 14.17


def _num_key(name: str):
    return [int(t) if t.isdigit() else t.casefold() for t in re.split(r"(\d+)", name)]


def pdf_name_of(names: list[str]) -> str:
    return re.sub(r"\.[^.]+$", "", sorted(names, key=_num_key)[0]) + ".pdf"


def images_to_pdf(files: list[tuple[str, bytes]]) -> tuple[bytes, int]:
    """files: [(名前, 中身)]。名前順（数字は数として）に並べて1つのPDFにする。戻り値＝(PDF, ページ数)。"""
    pages = []
    for name, data in sorted(files, key=lambda f: _num_key(f[0])):
        try:
            im = ImageOps.exif_transpose(Image.open(io.BytesIO(data)))
        except Exception as e:  # noqa: BLE001
            raise ValueError(f"「{name}」を画像として読めません") from e
        if im.mode in ("I;16", "I;16B", "I;16L", "I;16N", "I", "F"):  # 16bit・32bitの階調は8bitへ縮める（そのままだと全面が白になる）
            scale = 1 / 257 if im.mode.startswith("I;16") or (im.mode == "I" and im.getextrema()[1] > 255) else 1
            im = (im.convert("I") if im.mode != "F" else im).point(lambda v: v * scale).convert("L")  # 濃さは変えず桁だけ縮める
        land = im.width > im.height
        pw, ph = (A4[1], A4[0]) if land else A4
        max_px = round(max(pw, ph) / 72 * 200)
        sc = min(1, max_px / max(im.width, im.height))
        w, h = max(1, round(im.width * sc)), max(1, round(im.height * sc))
        bg = Image.new("RGB", (w, h), "white")
        src = im.convert("RGBA").resize((w, h), Image.LANCZOS)
        bg.paste(src, mask=src.split()[3])
        buf = io.BytesIO()
        bg.save(buf, "JPEG", quality=85)
        s = min((pw - 2 * MARGIN) / w, (ph - 2 * MARGIN) / h)
        dw, dh = w * s, h * s
        pages.append({"pw": pw, "ph": ph, "w": w, "h": h, "jpg": buf.getvalue(), "x": (pw - dw) / 2, "y": (ph - dh) / 2, "dw": dw, "dh": dh})
    if not pages:
        raise ValueError("画像がありません")
    parts: list[bytes] = []
    offs: dict = {}
    size = 0

    def push(b):
        nonlocal size
        b = b.encode("latin-1") if isinstance(b, str) else b
        parts.append(b)
        size += len(b)

    def obj(n, *body):
        offs[n] = size
        push(f"{n} 0 obj\n")
        for x in body:
            push(x)
        push("\nendobj\n")
    push(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    n_pages = len(pages)
    obj(1, "<< /Type /Catalog /Pages 2 0 R >>")
    obj(2, f"<< /Type /Pages /Kids [{' '.join(f'{3 + i * 3} 0 R' for i in range(n_pages))}] /Count {n_pages} >>")
    for i, p in enumerate(pages):
        po = 3 + i * 3
        io_, co = po + 1, po + 2
        cs = f"q {p['dw']:.2f} 0 0 {p['dh']:.2f} {p['x']:.2f} {p['y']:.2f} cm /Im0 Do Q"
        obj(po, f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {p['pw']} {p['ph']}] /Resources << /XObject << /Im0 {io_} 0 R >> >> /Contents {co} 0 R >>")
        obj(io_, f"<< /Type /XObject /Subtype /Image /Width {p['w']} /Height {p['h']} /ColorSpace /DeviceRGB /BitsPerComponent 8 "
                 f"/Filter /DCTDecode /Length {len(p['jpg'])} >>\nstream\n", p["jpg"], "\nendstream")
        obj(co, f"<< /Length {len(cs)} >>\nstream\n{cs}\nendstream")
    n = 3 + n_pages * 3
    xref = size
    x = f"xref\n0 {n}\n0000000000 65535 f \n" + "".join(f"{offs[k]:010d} 00000 n \n" for k in range(1, n))
    push(x + f"trailer\n<< /Size {n} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n")
    return b"".join(parts), n_pages
