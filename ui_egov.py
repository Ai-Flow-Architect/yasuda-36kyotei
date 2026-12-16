"""画面：e-Gov読込用ZIPを複数事業所まとめて作る（竹）。入力 → 突き合わせ → 確認・手直し → ZIP。

e-Gov へは何も送らない（作ったZIPを e-Gov の「作成済の申請書を読込」で読み込む）。
"""
from __future__ import annotations

import datetime as dt
import json
import os
from pathlib import Path

import streamlit as st

from egov import batch, core
from egov.batch import FileIn, office_key
from egov.office_from_tool import office_from_tool_text

EDIT_COLS = ["成立日", "届出日", "労働者代表の職名", "労働者代表の氏名", "選出方法",
             "事業場名", "事業場の住所", "郵便番号", "事業場の電話", "使用者の職名", "使用者の氏名", "使用者の氏名フリガナ", "住所フリガナ",
             "時間外の人数(行の順)", "休日の人数(行の順)", "労働保険番号", "事業の種類(番号)", "健康福祉措置(番号)",
             "1年変形の事業の種類", "1年変形の常時使用する労働者数", "1年変形の該当労働者数"]


def _step(label: str, title: str) -> None:
    st.markdown(f'<div class="step-box"><div class="step-label">{label}</div><div class="step-title">{title}</div></div>',
                unsafe_allow_html=True)


def _files(ups) -> list[FileIn]:
    return [FileIn(u.name, u.getvalue()) for u in (ups or [])]


def _office(up) -> dict | None:
    """事務所の固定情報（連絡先・社労士欄・提出先コード）。客様ツール（HTML）か設定JSONから読む。"""
    if up is not None:
        raw = up.getvalue()
        if up.name.lower().endswith(".json"):
            o = json.loads(raw.decode("utf-8"))
            o.setdefault("code_table", {})
            return o
        return office_from_tool_text(raw.decode("utf-8"))
    path = os.environ.get("KYOTEI_OFFICE_TOOL", "")  # ローカル確認用：客様ツールの置き場所
    if path and Path(path).exists():
        return office_from_tool_text(Path(path).read_text(encoding="utf-8"))
    return None


def render(records: list[dict], store) -> None:
    if not records:
        st.info("👆 上で事業所一覧（管理Excel）を選ぶと、ここで e-Gov 読込用ZIP をまとめて作れます。")
        return
    ss = st.session_state

    _step("e-Gov ①", "📥 材料をアップロード（返送された協定書がそろった事業所から）")
    c1, c2 = st.columns(2)
    with c1:
        words = st.file_uploader("協定書の Word（.docx / .doc・複数可）", type=["docx", "doc"], accept_multiple_files=True, key="eg_words")
        signed = st.file_uploader("返送された署名済みPDF（＋1年変形はカレンダー）・写真（JPG/PNG）も可＝自動でPDFに変換",
                                  type=["pdf", "jpg", "jpeg", "png", "heic"], accept_multiple_files=True, key="eg_signed")
        shohyo = st.file_uploader("社会保険労務士証票（PDF・JPG。全事業所で共通）", type=["pdf", "jpg", "jpeg", "png"], key="eg_shohyo")
    with c2:
        prevs = st.file_uploader("前年の e-Gov 保存ZIP（あれば・複数可）", type=["zip"], accept_multiple_files=True, key="eg_prevs",
                                 help="前年の届出から 労働保険番号・事業の種類・提出先 などを引き継ぎます。無くても文章から推定して作ります。")
        jig = st.file_uploader("事業所基本情報CSV（社労夢・任意）", type=["csv"], key="eg_jig")
        office_up = st.file_uploader("事務所の設定（36協定 e-Gov読込ZIP作成ツールのHTML か 設定JSON）", type=["html", "htm", "json"], key="eg_office",
                                     help="連絡先・社労士欄・提出先コードを、お使いのツールから読みます（同じ情報を二重に持たないため）。")
    with st.expander("判定に使う日（通常は今日のまま）"):
        if "eg_today" not in ss:
            ss.eg_today = dt.date.today()
        today = st.date_input("今日", key="eg_today")

    try:
        office = _office(office_up)
    except Exception as e:
        st.error(f"事務所の設定を読めません：{e}")
        office = None
    if office is None:
        st.warning("事務所の設定（ツールのHTML か 設定JSON）を選んでください。委任状と連絡先・提出先に使います。")
        return
    if not words:
        st.info("👆 協定書の Word を選ぶと、事業所ごとに突き合わせます。")
        return

    jig_all = []
    if jig is not None:
        try:
            jig_all = core.load_jig_csv(jig.getvalue())
        except Exception as e:
            st.error(f"事業所基本情報CSVを読めません（Shift_JIS のCSVを選んでください）：{e}")

    sig = (tuple((u.name, u.size) for u in words), tuple((u.name, u.size) for u in (signed or [])),
           tuple((u.name, u.size) for u in (prevs or [])), tuple(office_key(r) for r in records), str(today),
           jig.name if jig else "", office_up.name if office_up else "")
    if ss.get("eg_sig") != sig:
        with st.spinner("突き合わせています…"):
            cases, unassigned, notes = batch.make_cases(records, _files(words), _files(prevs), _files(signed))
            for c in cases:
                if c.words:
                    batch.prepare(c, office, today, jig_all=jig_all)
        ss.eg_sig, ss.eg_cases, ss.eg_unassigned, ss.eg_notes, ss.eg_results = sig, cases, unassigned, notes, None
        for c in cases:  # 署名済みPDFが届いた事業所＝返送済み
            if c.signed and store.stage(c.key) in ("未着手", "下書き済"):
                store.mark(c.key, "返送済", name=c.record.get("事業所名", ""))
    cases: list = ss.eg_cases
    targets = [c for c in cases if c.words]

    _step("e-Gov ②", "🔎 突き合わせ結果")
    st.dataframe([batch.summary_row(c) for c in targets] or [{"結果": "協定書が当たった事業所がありません"}],
                 use_container_width=True, hide_index=True)
    st.caption(f"協定書が当たった事業所 {len(targets)} 件 ／ 事業所一覧 {len(cases)} 件")
    for n in ss.eg_notes:
        st.warning(n)
    un = ss.eg_unassigned
    loose = [(kind, f) for kind in ("words", "signed", "prevs") for f in un.get(kind, [])]
    if loose:
        with st.expander(f"⚠️ どの事業所か分からなかったファイル {len(loose)} 件（選んでください）", expanded=True):
            opts = {"（使わない）": None} | {f"{c.record.get('事業所番号', '')} {c.record.get('事業所名', '')}": c for c in cases}
            picks = {}
            for i, (kind, f) in enumerate(loose):
                picks[i] = st.selectbox(f"{f.name}", list(opts), key=f"eg_pick_{i}_{f.name}")
            if st.button("この振り分けで進める", key="eg_assign"):
                for i, (kind, f) in enumerate(loose):
                    c = opts[picks[i]]
                    if c is None:
                        continue
                    getattr(c, kind).append(f)
                    un[kind].remove(f)
                    batch.prepare(c, office, today, jig_all=jig_all)
                    ss.eg_results = None  # 古い作成結果を残さない
                    if kind == "signed" and store.stage(c.key) in ("未着手", "下書き済"):
                        store.mark(c.key, "返送済", name=c.record.get("事業所名", ""))
                st.rerun()
    if not targets:
        return

    _step("e-Gov ③", "✏️ 確認・手直し（返送後に入れる項目と、事業場の情報）")
    st.caption("成立日・届出日・労働者代表は管理Excelから入れています。空欄や違う所だけ直してください。"
               "協定書の人数が手書きの時は「時間外の人数」「休日の人数」に行の順で（例 13,5）。前年ZIPが無い時は労働保険番号・事業の種類・措置もここで。"
               "日付は「8.11.19」（令和）か「2026-11-19」で入力できます。")
    rows = []
    for c in targets:
        v = batch.current_values(c) if c.model else {k: "" for k in EDIT_COLS}
        v["選出方法"] = batch.SENSHUTSU_LABEL.get(v.get("選出方法", ""), v.get("選出方法", ""))
        rows.append({"作る": c.model is not None, "事業所番号": c.record.get("事業所番号", ""), "事業所名": c.record.get("事業所名", ""),
                     **{k: v.get(k, "") for k in EDIT_COLS}, "問題": " / ".join(c.problems)})
    edited = st.data_editor(
        # 行の並び（どの事業所が何行目か）が変わったら別の表として作り直す＝手直しが別の事業所の行へずれない
        rows, key=f"eg_editor_{abs(hash((ss.eg_sig, tuple(c.key for c in targets))))}", hide_index=True, use_container_width=True,
        disabled=["事業所番号", "事業所名", "問題"],
        column_config={"作る": st.column_config.CheckboxColumn(width="small"),
                       "選出方法": st.column_config.SelectboxColumn(options=list(batch.SENSHUTSU_LABEL.values()))},
    )
    chosen = [(c, e) for c, e in zip(targets, edited) if e.get("作る") and c.model is not None]

    _step("e-Gov ④", "🗂 e-Gov 読込用ZIPを作る")
    st.caption("e-Gov の入力ルールで全項目を確かめ、違反がある事業所はZIPを作らずに理由を出します。e-Gov へは送りません。")
    if st.button(f"📦 選んだ {len(chosen)} 件のZIPを作る", type="primary", use_container_width=True, disabled=not chosen):
        sh = FileIn(shohyo.name, shohyo.getvalue()) if shohyo is not None else None
        all_prevs = [f for c in cases for f in c.prevs]  # 提出先コードは全事業所の前年ZIPから覚える
        results = []
        bar = st.progress(0, text="作成中…")
        for i, (c, e) in enumerate(chosen, 1):
            R = batch.build(c, office, sh, today, edits={k: e.get(k) for k in EDIT_COLS}, all_prevs_for_codes=all_prevs, jig_all=jig_all)
            results.append((c, R))
            if R is not None and R.zips:
                store.mark(c.key, "ZIP作成済", name=c.record.get("事業所名", ""))
            bar.progress(i / len(chosen), text=f"作成中… {i}/{len(chosen)}")
        bar.empty()
        ss.eg_results = results

    results = ss.get("eg_results")
    if results:
        ok = sum(1 for _, R in results if R is not None and R.zips)
        (st.success if ok == len(results) else st.warning)(f"ZIPを作成：{ok} / {len(results)} 件")
        st.dataframe([{"事業所名": c.record.get("事業所名", ""), "結果": "✅ 作成" if (R and R.zips) else "❌ 未作成",
                       "エラー": " / ".join((R.E if R else c.problems)), "注意": " / ".join(R.W if R else []),
                       "お知らせ": " / ".join(R.I if R else [])} for c, R in results],
                     use_container_width=True, hide_index=True)
        st.download_button("📥 まとめてダウンロード（事業所ごとのZIP＋結果一覧）", data=batch.bundle(results),
                           file_name=f"e-Gov読込用ZIP_{dt.date.today():%Y%m%d}.zip", mime="application/zip", use_container_width=True)
        with st.expander("事業所ごとにダウンロード"):
            for c, R in results:
                for name, data in ((R.zips if R else {}) or {}).items():
                    st.download_button(f"📄 {name}", data=data, file_name=name, mime="application/zip", key=f"eg_dl_{office_key(c.record)}_{name}")
