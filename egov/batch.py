"""複数事業所のe-Gov読込用ZIPをまとめて作る（竹・画面から使う部品）。

流れ: 事業所一覧（管理Excelの行）× アップロードしたファイル → 事業所ごとに突き合わせ（Case）
     → 値を決める（build_model）→ 画面で確認・手直し（manual / overrides）→ ZIP。
画面（Streamlit）に依存しない＝試験から直接呼べる。e-Gov へは何も送らない。
"""
from __future__ import annotations

import copy
import csv
import datetime as dt
import io
import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

from . import core
from .bridge_old_tool import jig_from_excel, manual_from_excel
from . import img_pdf
from .inin_pdf import make_inin_pdf
from .textutil import co_key, dkey, fmt_r
from .word_reader import parse_word
from .zipio import make_zip

# 画面で手直しできる欄（表の列名 → モデルの場所）
EDIT_FIELDS = {
    "成立日": "seiritsu", "届出日": "todokede", "労働者代表の職名": "repTitle", "労働者代表の氏名": "repName",
    "選出方法": "senshutsu",
    "事業場名": "biz.name", "事業場の住所": "biz.addr", "事業場の電話": "biz.tel", "郵便番号": "biz.zip",
    "使用者の職名": "biz.ownerTitle", "使用者の氏名": "biz.ownerName", "使用者の氏名フリガナ": "biz.ownerKana",
    "住所フリガナ": "biz.addrKana",
    # 前年ZIPが無い・協定書の人数が手書きの時に、ここで入れられるように（2026-12-15 受領の見本で行き止まりになった欄）
    "労働保険番号": "lh", "事業の種類(番号)": "jigyo", "健康福祉措置(番号)": "sp.meas",
    "時間外の人数(行の順)": "ot.*.n", "休日の人数(行の順)": "hol.*.n",
    # 版2.4：様式の選択（一般／特別／運転）と、運転者の様式で「自動車運転の業務」の行（行の順に 1=運転 0=それ以外）
    "36協定の様式(一般/特別/運転)": "kind", "運転業務の行(行の順 1/0)": "ot.*.drv",
    "1年変形の事業の種類": "h.jigyoText", "1年変形の常時使用する労働者数": "h.joji", "1年変形の該当労働者数": "h.gaito",
}
MANUAL_KEYS = ("seiritsu", "todokede", "repTitle", "repName", "senshutsu")
_SEP = re.compile(r"[,，、・\s]+")


def _get(M, path):
    """モデルの値を画面の文字にする。行の欄（ot.*.n）は「13,5」、措置は「4,6,7」。無い欄は None。"""
    if ".*." in path:
        lst, key = path.split(".*.")
        rows = M.get(lst) or []
        val = lambda v: "" if v in (None, "") else (str(int(v)) if isinstance(v, bool) else str(v))  # noqa: E731
        return ",".join(val(r.get(key)) for r in rows) if rows else None
    obj = M
    for p in path.split("."):
        obj = obj.get(p) if isinstance(obj, dict) else None
    if path == "sp.meas" and isinstance(obj, list):
        return ",".join(str(x) for x in obj)
    return obj


def _to_overrides(M, path, text) -> dict:
    """画面の文字 → apply_manual に渡す {場所: 値}。モデルに無い欄（特別条項なしの措置・1年変形なしの欄）は何もしない。"""
    if ".*." in path:
        lst, key = path.split(".*.")
        rows = M.get(lst) or []
        out = {}
        for i, v in enumerate(text.split(",") if "," in text else _SEP.split(text)):
            v = v.strip()
            if i < len(rows) and v.isdigit():
                out[f"{lst}.{i}.{key}"] = int(v)
        return out
    head = path.split(".")[0]
    if head in ("sp", "h") and not M.get(head):
        return {}
    if path == "kind":
        k = next((k for k in ("一般", "特別", "運転") if k in text or (k == "運転" and "自動車" in text)), None)
        return {path: k} if k else {}
    if path == "sp.meas":
        ns = sorted({int(x) for x in _SEP.split(text) if x.isdigit() and 1 <= int(x) <= len(core.MEASURE_TAGS)})
        return {path: ns} if ns else {}  # 範囲外だけの入力で、前年ZIP・協定書の措置を空に上書きしない
    return {path: text}
SENSHUTSU_LABEL = {k: f"{k}:{v}" for k, v in core.SENSHUTSU_TXT.items()}


@dataclass
class FileIn:
    name: str
    data: bytes


@dataclass
class Case:
    """1事業所ぶんの材料と、決まった値。"""
    key: str
    record: dict
    words: list = field(default_factory=list)    # FileIn
    prevs: list = field(default_factory=list)    # FileIn（前年の保存ZIP）
    signed: list = field(default_factory=list)   # FileIn（返送された署名済みPDF・カレンダー）
    problems: list = field(default_factory=list)
    model: dict | None = None
    jig: dict | None = None


def _office_no(v) -> str:
    """事業所番号をそろえる（Excelの数値 1 と文字 "0001" を同じにする）。"""
    t = unicodedata.normalize("NFKC", str(v or "")).strip()
    if re.fullmatch(r"\d+(\.0)?", t):
        return str(int(float(t))).zfill(4)
    return t


def office_key(rec: dict) -> str:
    return f"{_office_no(rec.get('事業所番号'))}|{co_key(rec.get('事業所名') or '')}"


def _nk(s: str) -> str:
    """ファイル名・事業所名の比較用（全角半角・空白・法人格を除く）。"""
    t = unicodedata.normalize("NFKC", s or "")
    t = re.sub(r"(株式会社|有限会社|合同会社|一般社団法人|医療法人|社会福祉法人|\(株\)|\(有\))", "", t)
    return re.sub(r"[\s_\-・()（）【】「」\[\]]", "", t).lower()


def _num_prefix(name: str) -> str | None:
    m = re.match(r"^(\d{1,6})_", Path(name).name)
    return m.group(1).zfill(4) if m else None


# ファイル名の中で事業所名の前後に付く「書類の語」。これを除いた残りが事業所名と**完全に同じ**時だけ当てる
_DOC_WORDS = re.compile(r"(36協定書|36協定届|36協定|協定書|協定届|1年変形|一年変形|1年単位|年間カレンダー|カレンダー|署名済み?|返送|修正|控え?|"
                        r"様式第?\d+号(の\d+)?|令和\d+年度?|R\d+|\d{4}年度?|\d+)")


def _segments(stem: str) -> list[str]:
    t = unicodedata.normalize("NFKC", stem)
    return [x for x in re.split(r"[\s_\-・()（）【】「」\[\]]+", t) if x]


def _name_hit(seg: str, name_nk: str) -> bool:
    return bool(name_nk) and _nk(_DOC_WORDS.sub("", seg)) == name_nk


def assign_by_name(records: list[dict], files: list[FileIn]) -> dict[str, list[FileIn]]:
    """ファイル名で事業所に振り分ける。①先頭の事業所番号（0001_…）②ファイル名の区切り（_ や空白）ごとの語から
    書類の語（協定書・署名済・年度・数字など）を除いた残りが、事業所名と**完全に一致**した時だけ。

    「丸和商事_協定書」は名簿の「丸和」へは付けない（含まれるだけでは当てない＝名簿に無い別会社の書類を防ぐ）。
    同じ名前の事業所が名簿に2つある時は名前では当てない。どこにも当たらないファイルは key "" に集める（画面で手で選ぶ）。
    """
    out: dict[str, list[FileIn]] = {office_key(r): [] for r in records}
    out[""] = []
    by_num = {_office_no(r.get("事業所番号")): office_key(r) for r in records if _office_no(r.get("事業所番号"))}
    by_name: dict[str, list[str]] = {}
    for r in records:
        by_name.setdefault(_nk(r.get("事業所名") or ""), []).append(office_key(r))
    for f in files:
        k = by_num.get(_num_prefix(f.name) or "")
        if not k:
            hits = {key for seg in _segments(Path(f.name).stem) for n, keys in by_name.items() if _name_hit(seg, n)
                    for key in keys}
            k = next(iter(hits)) if len(hits) == 1 else ""
        out.setdefault(k, []).append(f)
    return out


def _prev_names(z: dict) -> set[str]:
    g = core.prev_general(z)
    h = core.prev_henkei(z)
    ns = {z.get("company") or ""}
    for doc in (g, h):
        if doc is not None:
            ns.add(core.leaf(doc, "事業の名称") or "")
    ns |= {x.get("name") or "" for x in z.get("ikkatsu", [])}
    return {co_key(n) for n in ns if n}


def _same_company(a: str, b: str) -> bool:
    a, b = co_key(a), co_key(b)
    if not a or not b:
        return False
    return a == b or (min(len(a), len(b)) >= 3 and (a.startswith(b) or b.startswith(a)))


def assign_prev_zips(records: list[dict], files: list[FileIn]) -> tuple[dict[str, list[FileIn]], list[str]]:
    """前年の保存ZIPを中身（事業の名称・申請者）で事業所に振り分ける。保存ZIPのファイル名は日時だけで社名が無いため。"""
    out: dict[str, list[FileIn]] = {office_key(r): [] for r in records}
    out[""] = []
    notes = []
    for f in files:
        k = by_num = None
        n = _num_prefix(f.name)
        if n:
            by_num = next((office_key(r) for r in records if _office_no(r.get("事業所番号")) == n), None)
        try:
            z = core.read_egov_zip(f.data, f.name)
        except Exception as e:
            notes.append(f"前年ZIP「{f.name}」を読めません：{e}")
            out[""].append(f)
            continue
        ns = _prev_names(z)
        hits = [office_key(r) for r in records if any(_same_company(r.get("事業所名") or "", x) for x in ns)]
        k = by_num or (hits[0] if len(hits) == 1 else "")
        if not k and len(hits) > 1:
            notes.append(f"前年ZIP「{f.name}」は複数の事業所に当たるため振り分けていません（画面で選んでください）")
        out.setdefault(k, []).append(f)
    return out, notes


def make_cases(records, words: list[FileIn], prevs: list[FileIn], signed: list[FileIn]) -> tuple[list[Case], dict[str, list[FileIn]], list[str]]:
    """事業所ごとの Case と、どこにも振れなかったファイル（key ""）を返す。"""
    w_map = assign_by_name(records, words)
    s_map = assign_by_name(records, signed)
    p_map, notes = assign_prev_zips(records, prevs)
    # Word はファイル名で当たらなければ、協定書の中の会社名で当てる
    rest = []
    for f in w_map.pop("", []):
        try:
            comp = parse_word(f.data, f.name).get("company") or ""
        except Exception:
            comp = ""
        hits = [office_key(r) for r in records if comp and _same_company(r.get("事業所名") or "", comp)]
        if len(hits) == 1:
            w_map[hits[0]].append(f)
        else:
            rest.append(f)
    # 名前・番号で当たった Word も、中の会社名が別の会社なら外す（ファイル名の付け間違い・取り違えを防ぐ）
    for r in records:
        keep = []
        for f in w_map.get(office_key(r), []):
            try:
                comp = parse_word(f.data, f.name).get("company") or ""
            except Exception:
                comp = ""
            if comp and not _same_company(r.get("事業所名") or "", comp):
                notes.append(f"協定書「{f.name}」の中の会社名「{comp}」が事業所「{r.get('事業所名', '')}」と違うため外しました（画面で選んでください）")
                rest.append(f)
            else:
                keep.append(f)
        w_map[office_key(r)] = keep
    cases = [Case(key=office_key(r), record=r, words=w_map.get(office_key(r), []), prevs=p_map.get(office_key(r), []),
                  signed=s_map.get(office_key(r), [])) for r in records]
    unassigned = {"words": rest, "prevs": p_map.get("", []), "signed": s_map.get("", [])}
    return cases, unassigned, notes


def _signed_kind(name: str) -> str:
    n = unicodedata.normalize("NFKC", name)
    if "カレンダー" in n or "calendar" in n.lower():
        return "cal"
    if ("変形" in n) and "36" not in n:
        return "kH"
    return "k36"


def signed_with_images(files: list[FileIn]) -> tuple[list[FileIn], list[str]]:
    """返送物のうち写真（JPG・PNG）を、書類の種類ごとに1つのPDFへまとめる（客様ツール版2.4）。HEICは使わず理由を返す。"""
    out, notes, groups = [], [], {}
    for f in files:
        if re.search(r"控|受付|到達|受理|公文書", unicodedata.normalize("NFKC", f.name)):  # 版2.4 guessPdfKey の skip
            notes.append(f"「{f.name}」→ 過去の申請控・e-Govの控えと判断し、使いません")
        elif img_pdf.HEIC_RE.search(f.name):
            notes.append(f"「{f.name}」{img_pdf.HEIC_MSG}")
        elif img_pdf.IMG_RE.search(f.name):
            groups.setdefault(_signed_kind(f.name), []).append(f)
        else:
            out.append(f)
    for k, fs in groups.items():
        try:
            data, n = img_pdf.images_to_pdf([(f.name, f.data) for f in fs])
        except ValueError as e:
            notes.append(f"画像の変換に失敗：{e}")
            continue
        nm = img_pdf.pdf_name_of([f.name for f in fs])
        out.append(FileIn(nm, data))
        notes.append(f"画像{len(fs)}枚（{'、'.join(sorted(f.name for f in fs))}）→ PDF「{nm}」（{n}ページ）に変換して添付しました")
    return out, notes


def pick_word(parsed: list[dict]) -> dict:
    """使う協定書を決める（客様ツール版2.4 pickWord）。36協定書と1年変形協定書が別々のWordの時は両方を組み合わせる。"""
    ws = sorted(parsed, key=lambda w: (-dkey(w.get("effStart")), -(w.get("lastModified") or 0)))
    w36 = next((w for w in ws if w.get("ot") and w["ot"].get("rows")), None)
    wH = next((w for w in ws if w.get("hasHenkei")), None)
    if w36 is not None and wH is not None and w36 is not wH and not w36.get("hasHenkei"):
        H = dict(wH.get("henkei") or {})
        if not H.get("start") and wH.get("effStart"):
            H["start"] = wH["effStart"]
        return {**w36, "hasHenkei": True, "henkei": H, "sepH": True, "fileH": wH.get("file"),
                "warn": list(w36.get("warn") or []) + ['1年変形協定書：' + x for x in (wH.get("warn") or [])]}
    return w36 if (w36 is not None and wH is None) else ws[0]


def prepare(case: Case, office: dict, today: dt.date, jig_all=None, extra_prevs=None) -> Case:
    """協定書を読み、前年ZIP・事業所一覧と合わせて値を決める（まだZIPは作らない）。"""
    case.problems = []
    case.model = None
    if not case.words:
        case.problems.append("協定書（Word）がありません")
        return case
    parsed = []
    for f in case.words:
        try:
            w = parse_word(f.data, f.name)
            w["lastModified"] = 0
            parsed.append(w)
        except Exception as e:
            case.problems.append(f"協定書「{f.name}」を読めません：{e}")
    if not parsed:
        return case
    Wd = pick_word(parsed)
    prevs = []
    for f in case.prevs:
        try:
            prevs.append(core.read_egov_zip(f.data, f.name))
        except Exception as e:
            case.problems.append(f"前年ZIP「{f.name}」を読めません：{e}")
    J = None
    if jig_all:
        J = core.find_jig(jig_all, case.record.get("事業所名")) or core.find_jig(jig_all, Wd.get("company"))
    if J is None:
        J = jig_from_excel(case.record)
    case.jig = J
    M = core.build_model(Wd, J, prevs, office.get("kyoku_default", ""), today)
    core.apply_manual(M, manual_from_excel(case.record))
    case.model = M
    return case


def current_values(case: Case) -> dict:
    """確認表に出す今の値（画面の列名 → 値）。"""
    M = case.model or {}
    out = {}
    for lab, path in EDIT_FIELDS.items():
        obj = _get(M, path)
        out[lab] = "" if obj is None else str(obj)
    return out


def summary_row(case: Case) -> dict:
    M = case.model or {}
    kind = []
    if M.get("make36"):
        kind.append("36協定（" + core.KIND_LABEL.get(M.get("kind", ""), "") + "）")
    if M.get("makeH"):
        kind.append("1年変形")
    eff = f"令和{fmt_r(M['effStart'])}〜令和{fmt_r(M['effEnd'])}" if M.get("effStart") and M.get("effEnd") else ""
    return {"事業所番号": case.record.get("事業所番号", ""), "事業所名": case.record.get("事業所名", ""),
            "種類": "・".join(kind), "有効期間": eff, "監督署": (M.get("sho") or "") and f"{M.get('sho')}労基署",
            "協定書": "／".join(f.name for f in case.words) or "❌ なし",
            "前年ZIP": "／".join(f.name for f in case.prevs) or "なし（推定で作成）",
            "署名済みPDF": "／".join(f.name for f in case.signed) or "⚠️ 未返送"}


def build(case: Case, office: dict, shohyo: FileIn | None, today: dt.date, edits: dict | None = None,
          all_prevs_for_codes=None, jig_all=None) -> core.BuildResult | None:
    """確認・手直し済みの値で ZIP を作る。edits は画面の列名 → 値。今の値と同じ欄は何もしない（変えた欄だけ反映）。"""
    if case.model is None:
        return None
    M = copy.deepcopy(case.model)
    manual = {}
    overrides = {}
    base = current_values(case)
    for lab, v in (edits or {}).items():
        path = EDIT_FIELDS.get(lab)
        if not path or v is None:
            continue
        v = str(v).strip()
        if path == "senshutsu":
            v = v.split(":")[0]
        if v == base.get(lab, ""):
            continue
        if path in MANUAL_KEYS:
            manual[path] = v
        else:
            overrides.update(_to_overrides(M, path, v))
    if overrides:
        manual["overrides"] = overrides
    core.apply_manual(M, manual)
    code_table = dict(office.get("code_table", {}))
    readable = []
    for f in (all_prevs_for_codes or case.prevs):
        try:
            readable.append(core.read_egov_zip(f.data, f.name))
        except Exception:
            pass
    core.learn_codes(code_table, readable)
    off = {**office, "code_table": code_table}
    attach = {}
    dup = []
    signed, img_notes = signed_with_images(case.signed)
    for f in sorted(signed, key=lambda f: f.name):
        k = _signed_kind(f.name)
        if k in attach:
            dup.append(f.name)
            continue
        attach[k] = {"name": f.name, "data": f.data}
    if shohyo:
        attach["shohyo"] = {"name": shohyo.name, "data": shohyo.data}
        if img_pdf.IMG_RE.search(shohyo.name):  # 証票を写真で受け取った時もPDFにして添付
            data, _ = img_pdf.images_to_pdf([(shohyo.name, shohyo.data)])
            attach["shohyo"] = {"name": img_pdf.pdf_name_of([shohyo.name]), "data": data}
    R = core.build_all(M, case.jig or {}, off, attach, today, inin_pdf_fn=make_inin_pdf, jig_all=jig_all)
    R.I.extend(img_notes)
    if dup:
        R.W.append(f"同じ種類の返送PDFが複数あるため使っていません：{'、'.join(dup)}（使う方だけを残してください）")
    return R


def bundle(results: list[tuple[Case, core.BuildResult | None]]) -> bytes:
    """全事業所の e-Gov読込用ZIP と結果一覧（CSV）を1つのZIPにまとめる（ダウンロード用）。"""
    files = []
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["事業所番号", "事業所名", "結果", "作成したZIP", "エラー", "注意", "お知らせ"])
    for case, R in results:
        if R is None:
            w.writerow([case.record.get("事業所番号", ""), case.record.get("事業所名", ""), "未作成", "", " / ".join(case.problems), "", ""])
            continue
        for name, data in R.zips.items():
            files.append((name, data))
        w.writerow([case.record.get("事業所番号", ""), case.record.get("事業所名", ""), "作成" if R.zips else "未作成",
                    " / ".join(R.zips), " / ".join(R.E), " / ".join(R.W), " / ".join(R.I)])
    files.append(("結果一覧.csv", ("﻿" + buf.getvalue()).encode("utf-8")))
    return make_zip(files)
