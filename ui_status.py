"""画面：事業所ごとの進み具合（送付 → 返送 → ZIP作成）（竹）。

メール下書き（送付）と e-Gov ZIP（返送・ZIP作成）が自動で書き込み、郵送やFAXで返ってきた分などは手で付けられる。
"""
from __future__ import annotations

import datetime as dt

import streamlit as st

from egov.batch import office_key
from kyotei_status import STAGES, STAMP


def render(records: list[dict], store) -> None:
    if not records:
        st.info("👆 上で事業所一覧（管理Excel）を選ぶと、ここで事業所ごとの進み具合を見られます。")
        return
    st.markdown('<div class="step-box"><div class="step-label">状況管理</div>'
                '<div class="step-title">📊 送付 → 返送 → ZIP作成 の進み具合</div></div>', unsafe_allow_html=True)
    cnt = store.counts(records, office_key)
    cols = st.columns(len(STAGES))
    for col, s in zip(cols, STAGES):
        col.metric(s, f"{cnt[s]} 件")

    table = store.table(records, office_key)
    flt = st.radio("表示", ["すべて"] + list(STAGES), horizontal=True, key="st_filter")
    view = [r for r in table if flt == "すべて" or r["状況"] == flt]
    rows = [{"送付": bool(r["送付日時"]), "返送": bool(r["返送日時"]), "ZIP作成": bool(r["ZIP作成日時"]),
             "事業所番号": r["事業所番号"], "事業所名": r["事業所名"], "状況": r["状況"],
             "送付日時": r["送付日時"], "返送日時": r["返送日時"], "ZIP作成日時": r["ZIP作成日時"], "メモ": r["メモ"]} for r in view]
    st.caption("メール下書きを保存すると「送付」、署名済みPDFを e-Gov タブに入れると「返送」、ZIPを作ると「ZIP作成」に自動で印が付きます。"
               "郵送で返ってきた分などは、ここで印を付けて「保存」を押してください。")
    edited = st.data_editor(rows, key=f"st_editor_{flt}", hide_index=True, use_container_width=True,
                            disabled=["事業所番号", "事業所名", "状況", "送付日時", "返送日時", "ZIP作成日時"])
    if st.button("💾 保存", key="st_save"):
        now = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        changed = 0
        for r, e in zip(view, edited):
            for col, stage in (("送付", "送付済"), ("返送", "返送済"), ("ZIP作成", "ZIP作成済")):
                had = bool(r[STAMP[stage]])
                if e[col] and not had:
                    store.mark(r["_key"], stage, name=r["事業所名"], when=now)
                    changed += 1
                elif had and not e[col]:
                    store.unmark(r["_key"], stage)
                    changed += 1
            if (e.get("メモ") or "") != (r["メモ"] or ""):
                store.set_note(r["_key"], e.get("メモ") or "")
                changed += 1
        st.success(f"{changed} か所を保存しました。")
        st.rerun()

    st.markdown("**控え（CSV）**")
    st.caption("クラウドで使う時は、作業の終わりに控えをダウンロードしておき、次回ここで読み戻してください（再起動で手元の記録が消えるため）。")
    c1, c2 = st.columns(2)
    with c1:
        st.download_button("📥 控えをダウンロード", data=store.to_csv(records, office_key),
                           file_name=f"36協定_状況_{dt.date.today():%Y%m%d}.csv", mime="text/csv", use_container_width=True)
    with c2:
        up = st.file_uploader("控えを読み戻す", type=["csv"], key="st_restore", label_visibility="collapsed")
        if up is not None and st.button("読み戻す", key="st_restore_btn"):
            n = store.load_csv(up.getvalue())
            st.success(f"{n} 件を読み戻しました。")
            st.rerun()
