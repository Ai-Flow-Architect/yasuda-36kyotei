"""試験用：客様事務所自身の試し材料（顧問先の情報ではない）から入力をそろえる。

材料の置き場は環境変数 EGOV_SAMPLE_DIR（既定 tests/.egov_sample＝受領フォルダへのリンク・gitignore済み）。リポには入れない。
- 事業所基本情報CSV（社労夢）は受領物に無い → 前年の保存ZIPの申請者情報（＝同じ事務所自身の情報）から1行を作る
- 「返送後に画面で手入力する4項目」（成立日・届出日・労働者代表の職名/氏名）は人の入力なので、
  客様ツール出力の様式XMLから読む（＝客様が画面に入れた値をそのまま渡す）
"""
from __future__ import annotations

import io
import os
import zipfile
from pathlib import Path

from egov import core

BASE = Path(os.environ.get("EGOV_SAMPLE_DIR", str(Path(__file__).resolve().parent / ".egov_sample")))


def _one(pattern):
    hits = sorted(BASE.glob(pattern))
    return hits[0] if hits else None


def paths():
    kyokai = _one("x_kyokai/*")
    if not kyokai:
        return None
    p = {
        "tool": _one("x_tool/*.html"),
        "word_docx": _one("x_kyokai/*/協定書_*_修正.docx"),
        "word_doc": _one("x_kyokai/*/協定書_*.doc"),
        "prev_r7": _one("x_kyokai/*/*_申請.zip"),
        "expected": _one("x_kyokai/*/R8/*_e-Gov読込用.zip"),
        "k36_pdf": _one("x_kyokai/*/R8/*2026.pdf"),
    }
    return p if all(p.values()) else None


def read_zip_entries(path_or_bytes):
    data = Path(path_or_bytes).read_bytes() if isinstance(path_or_bytes, Path) else path_or_bytes
    z = zipfile.ZipFile(io.BytesIO(data))
    out = {}
    for name, info in core._zip_names(z):
        if name.endswith("/"):
            continue
        out["/".join(name.split("/")[1:])] = z.read(info)  # 先頭のランダム名フォルダを外す
    return out


def shohyo_from_prev(prev_zip: Path):
    ents = read_zip_entries(prev_zip)
    k = next(k for k in ents if k.endswith("証票.pdf"))
    return k.split("/")[-1], ents[k]


def jig_from_prev(prev_zip: Path) -> dict:
    z = core.read_egov_zip(prev_zip.read_bytes(), prev_zip.name)
    k, g = z["kousei"], core.prev_general(z)
    ap = core.first_tag(k, "申請者情報")
    v = {c.tag: "".join(c.itertext()).strip() for c in ap}
    addr = v.get("住所", "")
    pref = next((p for p in ("茨城県",) if addr.startswith(p)), "")
    return {"事業所コード": "9999", "事業所名": core.leaf(g, "事業の名称") or "", "事業所名カナ": "", "法人番号": "",
            "都道府県名": pref, "事業所所在地1": core.han(addr[len(pref):]), "事業所所在地2": "",
            "事業所郵便番号": v.get("郵便番号", ""), "事業所電話番号": v.get("電話番号", ""),
            # 事業主は前年の様式の「使用者」欄（申請者情報は社労士本人のため使わない）。カナは社労夢CSVにしか無いので空
            "事業主役職名": core.leaf(g, "使用者/職名") or "", "事業主名": core.leaf(g, "使用者/氏名") or "", "事業主名カナ": "",
            "本社所在地カナ": "", "監督署名": "", "事業内容": "", "業務委託終了日": "", "事業廃止年月日": ""}


def screen_edits_from_expected(expected_zip: Path) -> dict:
    """客様が画面（手順3）で直した／社労夢CSVから入った値。客様ツール出力から読み、overrides の形で返す。"""
    ents = read_zip_entries(expected_zip)
    form = core.parse_xml(next(v for k, v in ents.items() if k.endswith("_01.xml")))
    kousei = core.parse_xml(next(v for k, v in ents.items() if k.endswith("kousei.xml")))
    ap = {c.tag: "".join(c.itertext()).strip() for c in core.first_tag(kousei, "申請者情報")}
    return {"biz.tel": ap.get("電話番号", ""), "biz.ownerKana": ap.get("氏名フリガナ", ""), "biz.addrKana": ap.get("住所フリガナ", ""),
            "hol.0.kyujitsu": core.leaf(form, "休日労働1/所定休日/選択項目") or ""}


def manual_from_expected(expected_zip: Path) -> dict:
    ents = read_zip_entries(expected_zip)
    xml = next(v for k, v in ents.items() if k.endswith("_01.xml"))
    doc = core.parse_xml(xml)
    d = lambda p: ".".join(core.leaf(doc, f"{p}/{x}") or "" for x in ("年", "月", "日"))  # noqa: E731
    return {"seiritsu": d("協定の成立年月日"), "todokede": d("届出年月日"),
            "repTitle": core.leaf(doc, "労働者の過半数を代表する者/職名") or "",
            "repName": core.leaf(doc, "労働者の過半数を代表する者/氏名") or "",
            "senshutsu": core.leaf(doc, "協定の当事者の選出方法/選択項目") or "2"}
