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
}
MANUAL_KEYS = ("seiritsu", "todokede", "repTitle", "repName", "senshutsu")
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


def office_key(rec: dict) -> str:
    return f"{(rec.get('事業所番号') or '').strip()}|{co_key(rec.get('事業所名') or '')}"


def _nk(s: str) -> str:
    """ファイル名・事業所名の比較用（全角半角・空白・法人格を除く）。"""
    t = unicodedata.normalize("NFKC", s or "")
    t = re.sub(r"(株式会社|有限会社|合同会社|一般社団法人|医療法人|社会福祉法人|\(株\)|\(有\))", "", t)
    return re.sub(r"[\s_\-・()（）【】「」\[\]]", "", t).lower()


def _num_prefix(name: str) -> str | None:
    m = re.match(r"^(\d{1,6})_", Path(name).name)
    return m.group(1).zfill(4) if m else None


def assign_by_name(records: list[dict], files: list[FileIn]) -> dict[str, list[FileIn]]:
    """ファイル名で事業所に振り分ける。①先頭の事業所番号（0001_…）②ファイル名に含まれる事業所名（最も長く一致した事業所）。

    「丸和」と「丸和興業」のように片方が他方を含む時は長い方へ振る＝短い名前の事業所へ誤って添付しない。
    どこにも当たらないファイルは key "" に集める（画面で手で選ぶ）。
    """
    out: dict[str, list[FileIn]] = {office_key(r): [] for r in records}
    out[""] = []
    by_num = {(r.get("事業所番号") or "").strip().zfill(4): office_key(r) for r in records if (r.get("事業所番号") or "").strip()}
    names = sorted(((_nk(r.get("事業所名") or ""), office_key(r)) for r in records), key=lambda x: -len(x[0]))
    for f in files:
        k = by_num.get(_num_prefix(f.name) or "")
        if not k:
            stem = _nk(Path(f.name).stem)
            k = next((key for n, key in names if len(n) >= 2 and n in stem), "")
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
            by_num = next((office_key(r) for r in records if (r.get("事業所番号") or "").strip().zfill(4) == n), None)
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
    Wd = sorted(parsed, key=lambda w: -dkey(w.get("effStart")))[0]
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
        obj = M
        for p in path.split("."):
            obj = obj.get(p) if isinstance(obj, dict) else None
        out[lab] = "" if obj is None else str(obj)
    return out


def summary_row(case: Case) -> dict:
    M = case.model or {}
    kind = []
    if M.get("make36"):
        kind.append("36協定（" + M.get("kind", "") + "条項）")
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
        if not path or v is None or str(v) == base.get(lab, ""):
            continue
        v = str(v).strip()
        if path in MANUAL_KEYS:
            manual[path] = v.split(":")[0] if path == "senshutsu" else v
        else:
            overrides[path] = v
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
    for f in case.signed:
        attach.setdefault(_signed_kind(f.name), {"name": f.name, "data": f.data})
    if shohyo:
        attach["shohyo"] = {"name": shohyo.name, "data": shohyo.data}
    return core.build_all(M, case.jig or {}, off, attach, today, inin_pdf_fn=make_inin_pdf, jig_all=jig_all)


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
