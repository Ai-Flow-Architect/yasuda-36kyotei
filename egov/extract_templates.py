"""客様ツール（HTML1枚）に埋め込まれた e-Gov 様式テンプレートを取り出し、実データを消して保存する。

客様ツールの埋め込みテンプレートには過去の届出の値（顧問先の住所等）が残っている。
ツール本体は ZIP 作成時に次の値を必ず上書き・空欄化するため、ここで先に消しても出力は変わらない:
  - 様式XML（*_01.xml）: A- で始まる本体要素の中の葉（末端）の文字は全部空欄にする（Form クラスと同じ）
  - kousei.xml: 申請者情報・連絡先情報の子・提出先識別子・提出先名称・添付書類属性情報・申請書属性情報
使い方: python3 -m egov.extract_templates <客様ツール.html> [出力先フォルダ]
"""
from __future__ import annotations

import base64
import io
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree

DEFAULT_OUT = Path(__file__).resolve().parent / "templates"


def _bundle_bytes(html_path: Path) -> bytes:
    text = html_path.read_text(encoding="utf-8")
    m = re.search(r'<script id="tpl-bundle" type="application/octet-stream">([^<]+)</script>', text)
    if not m:
        raise SystemExit("テンプレートの埋め込みが見つかりません（tpl-bundle）")
    return base64.b64decode(m.group(1).strip())


def _a_root(root):
    for c in root:
        if isinstance(c.tag, str) and c.tag.startswith("A-"):
            return c
    return None


def sanitize_form(xml: bytes) -> bytes:
    """A-本体の末端要素の文字を空にする（客様ツール Form コンストラクタと同じ処理）。"""
    tree = etree.fromstring(xml)
    a = _a_root(tree)
    if a is not None:
        for el in a.iter():
            if el is a or not isinstance(el.tag, str):
                continue
            if len([c for c in el if isinstance(c.tag, str)]) == 0:
                el.text = None
    return _serialize(tree, xml)


def sanitize_kousei(xml: bytes) -> bytes:
    tree = etree.fromstring(xml)
    for sec in ("申請者情報", "連絡先情報"):
        for e in tree.iter(sec):
            for c in e:
                c.text = None
    for tag in ("提出先識別子", "提出先名称"):
        for e in tree.iter(tag):
            e.text = None
    for tag in ("添付書類属性情報", "申請書属性情報"):
        for e in list(tree.iter(tag)):
            for c in e:
                c.text = None
    return _serialize(tree, xml)


def _serialize(tree, original: bytes) -> bytes:
    decl = original.split(b"?>", 1)[0] + b"?>\n" if original.startswith(b"<?xml") else b""
    return decl + etree.tostring(tree, encoding="utf-8")


def extract(html_path: Path, out_dir: Path = DEFAULT_OUT) -> list[Path]:
    z = zipfile.ZipFile(io.BytesIO(_bundle_bytes(html_path)))
    written = []
    for info in z.infolist():
        if info.is_dir():
            continue
        data = z.read(info)
        base = info.filename.split("/")[-1]
        if base == "kousei.xml":
            data = sanitize_kousei(data)
        elif base.endswith("_01.xml"):
            data = sanitize_form(data)
        p = out_dir / info.filename
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_bytes(data)
        written.append(p)
    # 埋め込みZIP内の並び順（客様ツールはこの順でZIPへ入れる）
    order = [i.filename for i in z.infolist() if not i.is_dir()]
    (out_dir / "order.txt").write_text("\n".join(order) + "\n", encoding="utf-8")
    return written


if __name__ == "__main__":
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    out = Path(sys.argv[2]) if len(sys.argv) > 2 else DEFAULT_OUT
    files = extract(Path(sys.argv[1]), out)
    print(f"テンプレート {len(files)} 本を {out} へ保存（実データは消去済み）")
