"""客様ツール（HTML1枚）そのものと当方の Python 版に同じ材料を入れ、出てくる様式XML・kousei.xml を1項目ずつ比べる。

使い方（サンドボックス外・Chromium を使う）:
  python3 tools/diff_vs_client_tool.py <客様ツール.html> <場面の定義.json> [--only 名前]

場面の定義（JSON の配列）:
  [{"name": "協会_一般", "files": ["協定書.docx", "前年.zip"], "jig": {...社労夢CSVの1行...},
    "manual": {"seiritsu": "8.3.1", "todokede": "8.3.10", "repTitle": "…", "repName": "…", "senshutsu": "2"},
    "today": "2026-12-16"}]
材料は客様の実データなのでリポに置かない（定義ファイルも受領フォルダ側へ置く）。

比べないもの: 先頭のランダム名・添付PDFの中身と名前（kousei.xml の添付書類属性情報）・申請書属性情報の作成日時。
"""
from __future__ import annotations

import argparse
import asyncio
import csv
import datetime as dt
import io
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from egov import batch, core  # noqa: E402
from egov.office_from_tool import office_from_tool  # noqa: E402
from egov.word_reader import parse_word  # noqa: E402

MANUAL_KEYS = ("seiritsu", "todokede", "repTitle", "repName", "senshutsu")
SKIP_KOUSEI = ("添付書類属性情報", "申請書属性情報", "添付書類情報")


def leaves(xml: str | bytes, skip=()) -> dict:
    doc = core.parse_xml(xml)
    out = {}

    def walk(e, path):
        kids = [c for c in e if isinstance(c.tag, str)]
        if any(s in path for s in skip):
            return
        if not kids:
            out[path] = (e.text or "").strip()
            return
        seen: dict = {}
        for c in kids:
            seen[c.tag] = seen.get(c.tag, 0) + 1
            walk(c, f"{path}/{c.tag}" + (f"[{seen[c.tag]}]" if seen[c.tag] > 1 else ""))
    walk(doc, doc.tag)
    return out


def jig_csv(j: dict) -> str:
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(list(j))
    w.writerow([j[k] for k in j])
    return buf.getvalue()


# ---------------- 客様ツール（ブラウザ） ----------------
JS_BUILD = """async (manual) => {
  const A = window.__api;
  for (const [k, v] of Object.entries(manual)) {
    const el = document.querySelector(`#edit [data-k="${k}"]`);
    if (el) { el.value = v; }
  }
  const r = await A.buildAll();
  if (!r) return {err: 'buildAll returned nothing'};
  return {E: r.E, W: r.W, I: r.I, kind: A.S.model.kind,
          results: (r.results || []).map(x => ({j: x.j, pid: x.P.id, forms: x.forms.map(([f, F]) => [f, F.xml()]), kousei: x.kxml}))};
}"""


async def run_tool(html: Path, sc: dict) -> dict:
    from playwright.async_api import async_playwright
    async with async_playwright() as p:
        b = await p.chromium.launch()
        ctx = await b.new_context(accept_downloads=True)
        page = await ctx.new_page()
        errs = []
        page.on("pageerror", lambda e: errs.append(str(e)))
        await page.goto(html.as_uri())
        await page.wait_for_function("window.__api && window.__api.S")
        await page.evaluate("(t) => window.__api.loadJig(t)", jig_csv(sc["jig"]))
        await page.set_input_files("#f-any", [str(f) for f in sc["files"]])
        await page.wait_for_function("window.__api.S.model", timeout=20000)
        await page.wait_for_timeout(500)
        out = await page.evaluate(JS_BUILD, {k: sc["manual"][k] for k in MANUAL_KEYS if k in sc["manual"]})
        out["pageErrors"] = errs
        await b.close()
        return out


# ---------------- 当方（Python） ----------------
def run_py(html: Path, sc: dict) -> dict:
    today = dt.date.fromisoformat(sc.get("today") or dt.date.today().isoformat())
    words, prevs = [], []
    for f in map(Path, sc["files"]):
        if f.suffix.lower() in (".docx", ".doc"):
            words.append(parse_word(f.read_bytes(), f.name))
        elif f.suffix.lower() == ".zip":
            prevs.append(core.read_egov_zip(f.read_bytes(), f.name))
    Wd = batch.pick_word(words)
    office = office_from_tool(html)
    M = core.build_model(Wd, sc["jig"], prevs, office.get("kyoku_default", ""), today)
    core.apply_manual(M, {k: sc["manual"][k] for k in MANUAL_KEYS if k in sc["manual"]})
    code_table = dict(office["code_table"])
    core.learn_codes(code_table, prevs)
    R = core.build_all(M, sc["jig"], {**office, "code_table": code_table}, {}, today, inin_pdf_fn=batch.make_inin_pdf)
    res = []
    jobs = (['36'] if M["make36"] else []) + (['H'] if M["makeH"] else [])
    for j in jobs:
        lab = '36協定' if j == '36' else '1年変形'
        if lab in R.files:
            res.append({"j": j, "forms": list(R.files[lab]["forms"].items()), "kousei": R.files[lab]["kousei"]})
    return {"E": R.E, "W": R.W, "I": R.I, "kind": M["kind"], "results": res}


def compare(js: dict, py: dict) -> list[str]:
    diffs = []
    if js.get("kind") != py.get("kind"):
        diffs.append(f"様式の種類: 客様={js.get('kind')} 当方={py.get('kind')}")
    jr = {r["j"]: r for r in js.get("results", [])}
    pr = {r["j"]: r for r in py.get("results", [])}
    for j in sorted(set(jr) | set(pr)):
        if j not in jr or j not in pr:
            diffs.append(f"{j}: 片方だけ作成（客様={'有' if j in jr else '無'} 当方={'有' if j in pr else '無'}）")
            continue
        jf, pf = dict(jr[j]["forms"]), dict(pr[j]["forms"])
        if set(jf) != set(pf):
            diffs.append(f"{j}: 様式の組み合わせが違う 客様={sorted(jf)} 当方={sorted(pf)}")
        for fid in sorted(set(jf) & set(pf)):
            a, b = leaves(jf[fid]), leaves(pf[fid])
            for k in sorted(set(a) | set(b)):
                if a.get(k, "<なし>") != b.get(k, "<なし>"):
                    diffs.append(f"{j}/{fid}: {k.split('/', 2)[-1]}  客様={a.get(k, '<なし>')!r} 当方={b.get(k, '<なし>')!r}")
        a, b = leaves(jr[j]["kousei"], SKIP_KOUSEI), leaves(pr[j]["kousei"], SKIP_KOUSEI)
        for k in sorted(set(a) | set(b)):
            if a.get(k, "<なし>") != b.get(k, "<なし>"):
                diffs.append(f"{j}/kousei: {k.split('/', 1)[-1]}  客様={a.get(k, '<なし>')!r} 当方={b.get(k, '<なし>')!r}")
    return diffs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("html")
    ap.add_argument("scenarios")
    ap.add_argument("--only")
    ap.add_argument("--show-msgs", action="store_true")
    a = ap.parse_args()
    html = Path(a.html)
    total = 0
    for sc in json.loads(Path(a.scenarios).read_text(encoding="utf-8")):
        if a.only and sc["name"] != a.only:
            continue
        js = asyncio.run(run_tool(html, sc))
        py = run_py(html, sc)
        d = compare(js, py)
        total += len(d)
        print(f"■ {sc['name']}  様式={js.get('kind')}/{py.get('kind')}  作成={[r['j'] for r in js.get('results', [])]}/{[r['j'] for r in py.get('results', [])]}  差分 {len(d)} 件")
        if js.get("pageErrors"):
            print("  客様ツールのエラー:", js["pageErrors"])
        for x in d:
            print("  -", x)
        if a.show_msgs:
            for lab, k in (("客様", js), ("当方", py)):
                print(f"  [{lab}] E={k.get('E')}\n         W={k.get('W')}")
    print(f"合計 差分 {total} 件")
    sys.exit(1 if total else 0)


if __name__ == "__main__":
    main()
