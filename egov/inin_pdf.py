"""委任状（提出代行に関する証明書）PDF を作る（客様ツール drawIninCanvas＋canvasToPdf の移植）。

客様ツールはブラウザの画面描画（MS ゴシック等）で A4・200dpi の画像を作り、画像1枚のPDFにしている。
ここでは Pillow で同じ寸法・同じ位置に描く。書体が違うため画素は一致しない（文言・配置・寸法は同じ）。
"""
from __future__ import annotations

import os
import re
import zlib
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

DPI = 200
MM = DPI / 25.4
W_PX, H_PX = round(595.28 * DPI / 72), round(841.89 * DPI / 72)

FONT_CANDIDATES = [
    os.environ.get("EGOV_ININ_FONT", ""),
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    str(Path.home() / ".local/share/fonts/NotoSansJP-VF.ttf"),
    "/usr/share/fonts/truetype/fonts-japanese-gothic.ttf",
]


def _font_path():
    for p in FONT_CANDIDATES:
        if p and Path(p).exists():
            return p
    raise FileNotFoundError("日本語フォントが見つかりません（環境変数 EGOV_ININ_FONT で指定してください）")


class _Canvas:
    def __init__(self):
        self.img = Image.new("L", (W_PX, H_PX), 255)
        self.d = ImageDraw.Draw(self.img)
        self.path = _font_path()
        self.font = None
        self._cache = {}

    def set_font(self, pt):
        px = pt * DPI / 72
        key = round(px * 4)
        if key not in self._cache:
            f = ImageFont.truetype(self.path, size=max(1, round(px)))
            try:
                f.set_variation_by_axes([400])
            except Exception:  # 可変フォントでなければそのまま
                pass
            self._cache[key] = f
        self.font = self._cache[key]

    def text(self, s, x, y, al="left"):
        anchor = {"left": "ls", "center": "ms", "right": "rs"}[al]
        self.d.text((x * MM, y * MM), s, fill=0, font=self.font, anchor=anchor)

    def width(self, s):
        return self.d.textlength(s, font=self.font)

    def line(self, x1, y1, x2, y2, w=0.25, dash=None):
        lw = max(1, round(w * MM))
        if not dash:
            self.d.line([(x1 * MM, y1 * MM), (x2 * MM, y2 * MM)], fill=0, width=lw)
            return
        on, off = dash[0] * MM, dash[1] * MM
        total = ((x2 - x1) ** 2 + (y2 - y1) ** 2) ** 0.5 * MM
        ux, uy = (x2 - x1) * MM / total, (y2 - y1) * MM / total
        p = 0.0
        while p < total:
            q = min(p + on, total)
            self.d.line([(x1 * MM + ux * p, y1 * MM + uy * p), (x1 * MM + ux * q, y1 * MM + uy * q)], fill=0, width=lw)
            p = q + off

    def rect(self, x, y, w, h, lw=0.25, dash=None):
        for a, b, c, d in ((x, y, x + w, y), (x + w, y, x + w, y + h), (x + w, y + h, x, y + h), (x, y + h, x, y)):
            self.line(a, b, c, d, lw, dash)

    def fit(self, s, maxmm, pt):
        p = pt
        self.set_font(p)
        while self.width(s) > maxmm * MM and p > 7:
            p -= 0.5
            self.set_font(p)


def addr_of(J):
    return (J.get('都道府県名') or '') + (J.get('事業所所在地1') or '') + (J.get('事業所所在地2') or '')


def draw(J, date, office) -> Image.Image:
    SR = office["sr"]
    c = _Canvas()
    c.set_font(15)
    c.text('提出代行に関する証明書', 105, 21, 'center')
    c.set_font(10.5)
    c.text(f"令和　{date[0]}　年　{date[1]}　月　{date[2]}　日", 190, 34, 'right')

    def row_s(label, val, yy, x0, x1):
        c.set_font(10.5)
        c.text(label, 23, yy)
        c.fit(val, x1 - x0 - 4, 10.5)
        c.text(val, x0 + 3, yy)
        c.line(x0, yy + 1.2, x1, yy + 1.2)
    row_s('○社会保険労務士事務所所在地', SR["addr"], 47, 78, 170)
    row_s('○社会保険労務士事務所名称', SR["office"], 59.5, 75, 170)
    row_s('○社会保険労務士氏名', SR["name"], 72, 78, 170)
    c.set_font(10.5)
    c.text('○登録番号', 23, 86)
    bx, bw = 76, (181 - 76) / 8
    for i in range(8):
        c.rect(bx + i * bw, 79, bw, 9.5)
        c.text(SR["reg"][i] if i < len(SR["reg"]) else '', bx + i * bw + bw / 2, 85.8, 'center')
    c.set_font(10.5)
    c.text('　私は、上記の者に、労働社会保険諸法令に基づく届書等の提出代行事務を委託していることを証します。', 22, 97)
    c.text('　また、私の署名に代わり、この証明書をもって、上記の者が提出代行して電子申請を行うことに同意し', 22, 103.5)
    c.text('ます。', 22, 110)
    c.text('以上', 188, 117, 'right')
    addr = addr_of(J)
    name = re.sub(r"\s+", "　", J.get('事業所名') or '')
    owner = f"{J.get('事業主役職名') or ''}　{J.get('事業主名') or ''}"
    owner = owner[1:] if owner.startswith('　') else owner

    def row_j(label, val, yy, x1):
        c.set_font(10.5)
        c.text(label, 23, yy)
        c.fit(val, x1 - 69, 10.5)
        c.text(val, 67, yy)
        c.line(65, yy + 1.2, x1, yy + 1.2)
    row_j('○事業所所在地', addr, 129, 160)
    row_j('○事業所名称', name, 141.5, 172)
    row_j('○事業主氏名', owner, 154, 172)
    c.rect(22, 160, 166, 23)
    c.line(43, 160, 43, 183)
    c.set_font(10)
    c.text('社 会 保 険', 32.5, 166, 'center')
    c.text('労　務　士', 32.5, 172.5, 'center')
    c.text('記　入　欄', 32.5, 179, 'center')
    c.text('この証明書は、今般の届書等の提出に関する手続において有効であることを証します。', 46, 166.5)
    c.text(f"氏名　　　　{SR['signName']}", 97, 179.5)
    c.line(92, 181, 176, 181)
    c.rect(23, 188.5, 79, 101.5, 0.25, [1, 0.8])
    c.rect(107, 188.5, 79, 101.5, 0.25, [1, 0.8])
    c.set_font(9)
    for i, s in enumerate(['ＧビズIDによる提出の場合は、', '社会保険労務士証票コピー貼付（表面）', '※電子証明書による申請の場合は、貼付不要']):
        c.text(s, 26, 231 + i * 6.5)
    for i, s in enumerate(['ＧビズIDによる提出の場合は、', '社会保険労務士証票コピー貼付（裏面）', '※記載がある場合のみ', '※電子証明書による申請の場合は、貼付不要']):
        c.text(s, 110, 227.5 + i * 6.5)
    return c.img


def image_to_pdf(img: Image.Image, producer: str = "36kyotei tool") -> bytes:
    """客様ツール canvasToPdf と同じ構成（6オブジェクト・グレー画像1枚・FlateDecode）。"""
    w, h = img.size
    data = zlib.compress(img.tobytes())
    parts, offs, length = [], {}, 0

    def push(b):
        nonlocal length
        u = b.encode("latin-1") if isinstance(b, str) else b
        parts.append(u)
        length += len(u)

    def obj(n, body):
        offs[n] = length
        push(f"{n} 0 obj\n")
        body()
        push("\nendobj\n")
    push("%PDF-1.4\n%\xE2\xE3\xCF\xD3\n".encode("utf-8"))
    obj(1, lambda: push('<< /Type /Catalog /Pages 2 0 R >>'))
    obj(2, lambda: push('<< /Type /Pages /Kids [3 0 R] /Count 1 >>'))
    obj(3, lambda: push('<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595.28 841.89] /Resources << /XObject << /Im0 5 0 R >> >> /Contents 4 0 R >>'))
    cs = 'q 595.28 0 0 841.89 0 0 cm /Im0 Do Q'
    obj(4, lambda: push(f"<< /Length {len(cs)} >>\nstream\n{cs}\nendstream"))

    def img_body():
        push(f"<< /Type /XObject /Subtype /Image /Width {w} /Height {h} /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode /Length {len(data)} >>\nstream\n")
        push(data)
        push("\nendstream")
    obj(5, img_body)
    obj(6, lambda: push(f'<< /Title (Teishutsu Daiko Shomeisho) /Producer ({producer}) >>'))
    xref = length
    push("xref\n0 7\n0000000000 65535 f \n" + "".join(f"{offs[n]:010d} 00000 n \n" for n in range(1, 7)))
    push(f"trailer\n<< /Size 7 /Root 1 0 R /Info 6 0 R >>\nstartxref\n{xref}\n%%EOF\n")
    return b"".join(parts)


def make_inin_pdf(J, date, office) -> bytes:
    return image_to_pdf(draw(J, date, office), office.get("pdf_producer", "36kyotei tool"))
