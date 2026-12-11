"""e-Gov読込用ZIPをコマンドで作る（試作）。

例:
  python3 -m egov.build --word 協定書.docx --prev 前年_申請.zip --csv 事業所基本情報.csv \
      --manual manual.json --attach k36=協定書.pdf --attach shohyo=社会保険労務士証票.pdf \
      --office egov/office_config.local.json --out output/egov
manual.json = {"seiritsu":"8.11.19","todokede":"8.11.19","repTitle":"…","repName":"…","senshutsu":"2"}
e-Gov へは何も送らない（ZIPを作るだけ）。
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import sys
from pathlib import Path

from . import core
from .inin_pdf import make_inin_pdf
from .office_from_tool import office_from_tool
from .textutil import dkey, fmt_r
from .word_reader import parse_word

ATTACH_KEYS = ("k36", "kH", "cal", "inin", "shohyo")


def load_office(path) -> dict:
    office = json.loads(Path(path).read_text(encoding="utf-8"))
    office.setdefault("code_table", {})
    return office


def pick_word(words):
    return sorted(words, key=lambda w: (-dkey(w.get("effStart")), -(w.get("lastModified") or 0)))[0]


def run(word_paths, prev_paths, J, manual, attach_paths, office, today, root=None, when=None, jig_all=None):
    words = []
    for p in word_paths:
        w = parse_word(Path(p).read_bytes(), str(p))
        w["lastModified"] = Path(p).stat().st_mtime
        words.append(w)
    Wd = pick_word(words)
    prevs = []
    for p in prev_paths:
        z = core.read_egov_zip(Path(p).read_bytes(), str(p))
        z["lastModified"] = Path(p).stat().st_mtime
        prevs.append(z)
    if J is None:
        J = core.find_jig(jig_all or [], Wd.get("company"))
        if J is None:
            raise SystemExit("事業所基本情報で一致する事業所が見つかりません（--jig-code で指定してください）")
    code_table = dict(office.get("code_table", {}))
    core.learn_codes(code_table, prevs)
    office = {**office, "code_table": code_table}
    M = core.build_model(Wd, J, prevs, office.get("kyoku_default", ""), today)
    core.apply_manual(M, manual or {})
    attach = {}
    for k, v in (attach_paths or {}).items():
        attach[k] = {"name": Path(v).name, "data": Path(v).read_bytes()}
    R = core.build_all(M, J, office, attach, today, inin_pdf_fn=make_inin_pdf, root=root, when=when, jig_all=jig_all)
    R.model = M
    return R


def main(argv=None):
    ap = argparse.ArgumentParser(description="e-Gov読込用ZIPを作る（36協定・1年変形）")
    ap.add_argument("--word", action="append", required=True, help="Word協定書（.docx/.doc）複数可")
    ap.add_argument("--prev", action="append", default=[], help="前年のe-Gov保存ZIP（複数可）")
    ap.add_argument("--csv", help="事業所基本情報CSV（社労夢・Shift_JIS）")
    ap.add_argument("--csv-encoding", default="shift_jis")
    ap.add_argument("--jig-code", help="事業所コード（省略時は協定書の会社名で照合）")
    ap.add_argument("--manual", help="人が入れる項目のJSON（成立日・届出日・労働者代表など）")
    ap.add_argument("--attach", action="append", default=[], help="添付 key=path（key: k36/kH/cal/inin/shohyo）")
    g = ap.add_mutually_exclusive_group(required=True)
    g.add_argument("--office", help="事務所設定JSON（連絡先・証明書の社労士欄・提出先コード）")
    g.add_argument("--office-from-tool", help="事務所の固定情報を客様ツール（HTML）から読む")
    ap.add_argument("--out", required=True)
    ap.add_argument("--today", help="判定に使う今日の日付 YYYY-MM-DD（試験用）")
    a = ap.parse_args(argv)
    today = dt.date.fromisoformat(a.today) if a.today else dt.date.today()
    jig_all = core.load_jig_csv(Path(a.csv).read_bytes(), a.csv_encoding) if a.csv else []
    J = next((r for r in jig_all if r.get("事業所コード") == a.jig_code), None) if a.jig_code else None
    manual = json.loads(Path(a.manual).read_text(encoding="utf-8")) if a.manual else {}
    attach = {}
    for s in a.attach:
        k, _, p = s.partition("=")
        if k not in ATTACH_KEYS:
            raise SystemExit(f"--attach の種類が不明: {k}")
        attach[k] = p
    office = load_office(a.office) if a.office else office_from_tool(a.office_from_tool)
    R = run(a.word, a.prev, J, manual, attach, office, today, jig_all=jig_all)
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    for name, data in R.zips.items():
        (out / name).write_bytes(data)
    M = R.model
    print(f"協定書: {M['W']['file']}（令和{fmt_r(M['effStart'])}〜令和{fmt_r(M['effEnd'])}）／種類: {'36協定 ' + M['kind'] if M['make36'] else ''}{' 1年変形' if M['makeH'] else ''}")
    for lab, xs in (("エラー", R.E), ("注意", R.W), ("お知らせ", R.I)):
        for x in xs:
            print(f"[{lab}] {x}")
    for n in M["bizNotes"]:
        print(f"[事業場] {n}")
    for name in R.zips:
        print(f"作成: {out / name}")
    if not R.zips:
        print("ZIPは作成していません（e-Govの入力ルールに合わない値があります）")
        return 2
    return 1 if R.E else 0


if __name__ == "__main__":
    sys.exit(main())
