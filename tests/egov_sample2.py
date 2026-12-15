"""試験用：特別条項付き（様式9号の2）と1年変形（様式4号）の照合材料（2026-12-15 受領）。

材料＝客様（client_c）が顧問先1社の分を客様ツールで作った e-Gov 保存ZIP 2つ（36協定＝特別条項付き／1年変形）。
置き場は環境変数 EGOV_SAMPLE2_DIR（既定 tests/.egov_sample2＝受領フォルダへのリンク・gitignore済み）。リポには入れない。

Word協定書は受領物に無い（ZIPに入っているのは署名済みのスキャンPDF＝文字なし）。
そのため x_tokubetsu/協定書_再現_*.docx に、スキャンの文面と表をそのまま写したWordを置いて入力にする
（スキャンで読めない箇所は書き足していない）。

前年の保存ZIPも無い。客様ツールは前年ZIPから写した値（労働保険番号・事業の種類・健康福祉措置・旧協定の欄など）を
使っているため、それらは「前年ZIPの代わりに人が入れた値」として overrides で渡し、試験の中で一覧にして区別する。
"""
from __future__ import annotations

import os
from pathlib import Path

from egov import core
from egov_sample import read_zip_entries

BASE = Path(os.environ.get("EGOV_SAMPLE2_DIR", str(Path(__file__).resolve().parent / ".egov_sample2")))


def _one(pattern):
    hits = sorted(BASE.glob(pattern))
    return hits[0] if hits else None


def paths():
    p = {
        "exp36": _one("*_36.zip"),
        "expH": _one("*_１年変形.zip"),
        "word": _one("x_tokubetsu/協定書_再現_*.docx"),
    }
    return p if all(p.values()) else None


def form(ents, fid):
    return core.parse_xml(next(v for k, v in ents.items() if k.endswith(f"{fid}_01.xml")))


def kousei(ents):
    return core.parse_xml(next(v for k, v in ents.items() if k.endswith("kousei.xml")))


def attach_of(ents, word):
    """ZIPに同梱の添付PDF（名前, 中身）を、名前に含まれる語で1つ返す。"""
    k = next(k for k in ents if k.endswith(".pdf") and word in k.split("/")[-1])
    return k.split("/")[-1], ents[k]


def jig_from_expected(exp36: Path) -> dict:
    """社労夢CSVの代わりの1行。申請者情報（kousei.xml）と様式の使用者欄から作る（同じ事業所の情報）。"""
    ents = read_zip_entries(exp36)
    k = kousei(ents)
    ap = {c.tag: "".join(c.itertext()).strip() for c in core.first_tag(k, "申請者情報")}
    g = form(ents, "495013320677030392")
    s = form(ents, "495013320677030402")
    addr = ap.get("住所", "")
    pref = next((p for p in ("茨城県",) if addr.startswith(p)), "")
    return {"事業所コード": "9999", "事業所名": core.leaf(g, "事業の名称") or "", "事業所名カナ": ap.get("法人団体名フリガナ", ""),
            "法人番号": core.han(core.leaf(g, "法人番号") or ""),
            "都道府県名": pref, "事業所所在地1": core.han(addr[len(pref):]), "事業所所在地2": "",
            "事業所郵便番号": ap.get("郵便番号", ""), "事業所電話番号": ap.get("電話番号", ""),
            "事業主役職名": core.leaf(s, "使用者/職名") or "", "事業主名": core.leaf(s, "使用者/氏名") or "",
            "事業主名カナ": ap.get("氏名フリガナ", ""), "本社所在地カナ": ap.get("住所フリガナ", ""),
            "監督署名": "", "事業内容": "", "業務委託終了日": "", "事業廃止年月日": ""}


def manual_from_expected(exp36: Path) -> dict:
    """返送後に人が入れる4項目＋選出方法。特別条項付きでは2枚目（特別条項の様式）に載る。"""
    s = form(read_zip_entries(exp36), "495013320677030402")
    d = lambda p: ".".join(core.leaf(s, f"{p}/{x}") or "" for x in ("年", "月", "日"))  # noqa: E731
    return {"seiritsu": d("協定の成立年月日"), "todokede": d("届出年月日"),
            "repTitle": core.leaf(s, "労働者の過半数を代表する者/職名") or "",
            "repName": core.leaf(s, "労働者の過半数を代表する者/氏名") or "",
            "senshutsu": core.leaf(s, "協定の当事者の選出方法/選択項目") or "2"}


def prev_values_from_expected(exp36: Path, expH: Path) -> dict:
    """客様ツールが前年ZIPから写した値（前年ZIPが受領物に無いので、人が入れた値として渡す）。"""
    e36, eH = read_zip_entries(exp36), read_zip_entries(expH)
    g, s, h = form(e36, "495013320677030392"), form(e36, "495013320677030402"), form(eH, "495013309667023097")
    lh = "-".join(core.han(core.leaf(g, f"労働保険番号/{x}") or "") for x in ("府県", "所掌", "管轄", "基幹番号", "枝番号"))
    mt = "限度時間を超えて労働する労働者に対する健康及び福祉を確保するための措置"
    meas = [i + 1 for i, t in enumerate(core.MEASURE_TAGS) if core.leaf(s, f"{mt}/チェックボックス/{t}")]
    ys = lambda p: [int(core.leaf(h, f"{p}/{x}")) for x in ("年", "月", "日")]  # noqa: E731
    return {"lh": lh, "jigyo": core.leaf(g, "事業の種類/選択項目"), "sp.meas": meas,
            "h.jigyoText": core.leaf(h, "事業の種類"), "h.joji": core.leaf(h, "常時使用する労働者数"),
            "h.gaito": core.leaf(h, "該当労働者数"), "h.oldStart": ys("旧協定の対象期間の起算年月日"),
            "h.oldDayH": core.leaf(h, "旧協定の労働時間が最も長い日の労働時間数/時間"),
            "h.oldDayM": core.leaf(h, "旧協定の労働時間が最も長い日の労働時間数/分"),
            "h.oldWeekH": core.leaf(h, "旧協定の労働時間が最も長い週の労働時間数/時間"),
            "h.oldWeekM": core.leaf(h, "旧協定の労働時間が最も長い週の労働時間数/分"),
            "h.oldDays": core.leaf(h, "旧協定の対象期間中の総労働日数")}
