"""画面：36協定のスケジュール（今月・来月の更新・残り日数・状態）（竹・先回り）。

Googleスプレッドシートを数分ごとに読む（読むだけ・書き戻さない）。Googleへつなぐ設定が無い時は、
表を「ファイル → ダウンロード → Excel」で落とした物を入れて同じ画面を見られる。
"""
from __future__ import annotations

import datetime as dt
import json
import os

import streamlit as st

import schedule_sheet as ss
from egov.batch import _office_no

READ_EVERY_SEC = 300   # Googleの表を読み直す間隔（5分）


def _secret(name: str):
    try:
        return st.secrets[name]
    except Exception:
        return None


@st.cache_data(ttl=READ_EVERY_SEC, show_spinner=False)
def _fetch_google(sheet_id: str, sa_json: str, tab: str) -> tuple[list, str]:
    values = ss.read_google_sheet(sheet_id, json.loads(sa_json) if sa_json else None, tab)
    return values, ss.now_jst().strftime("%H:%M:%S")


def _source():
    """(表の値, 出どころの説明) を返す。読めない時は (None, 理由)。"""
    sheet_id = ss.sheet_id_from(str(_secret("schedule_sheet_id") or os.environ.get("SCHEDULE_SHEET_ID", "")))
    sa = ss.sa_info_from(_secret("gcp_service_account"))
    # 鍵のJSONを置かず、動いている場所のアカウントで読む（Cloud Run の専用アカウント）＝ SCHEDULE_USE_RUNTIME_ACCOUNT=1
    runtime = os.environ.get("SCHEDULE_USE_RUNTIME_ACCOUNT") == "1"
    tab = ss.SCHEDULE_RULES["タブ"]
    if bool(sheet_id) != bool(sa or runtime):
        st.warning("Googleの表へつなぐ設定が足りません（表のIDと、読むアカウントの両方が要ります）。"
                   + ("鍵が無いか、JSONとして読めません。" if sheet_id else "表のIDがありません。"))
    if sheet_id and (sa or runtime):
        try:
            values, at = _fetch_google(sheet_id, json.dumps(sa, sort_keys=True) if sa else "", tab)
            return values, f"Googleの表を {at} に読みました（{READ_EVERY_SEC // 60}分ごとに読み直します）"
        except Exception as e:  # noqa: BLE001 — 画面に理由を出して、ファイルでの代わりへ進める
            st.warning(f"Googleの表を読めませんでした：{e}")
    path = os.environ.get("SCHEDULE_FILE", "")
    if path and os.path.exists(path):
        with open(path, "rb") as f:
            return ss.read_table_file(f.read(), path, tab), f"手元の表（{os.path.basename(path)}）を読みました"
    up = st.file_uploader("スケジュール表（Googleの「ダウンロード → Excel」で落とした物）", type=["xlsx", "csv", "tsv"], key="sch_file")
    if up is not None:
        return ss.read_table_file(up.getvalue(), up.name, tab), f"入れた表（{up.name}）を読みました"
    return None, "Googleの表へつなぐ設定がまだ無いため、表のファイルを入れてください。"


def system_stage(records: list[dict], store) -> dict:
    """システム側の印（下書き済・返送済・ZIP作成済）を (事業所番号, 事業所名) と、番号が1件だけの時は番号でも引けるようにする（見るだけ）。
    同じ番号の本社と支店は名前で分ける＝先の1件の印を両方に出さない。"""
    if not records or store is None:
        return {}
    from egov.batch import office_key
    by_pair, by_no = {}, {}
    for rec in records:
        no = _office_no(rec.get("事業所番号"))
        if not no:
            continue
        stage = store.stage(office_key(rec))
        by_pair[(no, ss.norm_name(rec.get("事業所名")))] = stage
        by_no.setdefault(no, []).append(stage)
    return {"pair": by_pair, "no": {k: v[0] for k, v in by_no.items() if len(v) == 1}}


def stage_for(sys_stage: dict, code: str, name: str) -> str:
    if not code:
        return "—"
    return sys_stage["pair"].get((code, ss.norm_name(name))) or sys_stage["no"].get(code) or "—"


def _view(items: list[dict], sys_stage: dict) -> list[dict]:
    rows = []
    for x in items:
        d = x["残り日数"]
        r = {"更新月": x["更新月"], "事業所コード": x["事業所コード"] or "（空）", "事業所名": x["事業所名"],
             "次の更新日": x["次の更新日"], "残り日数": "" if d is None else f"{d}日",
             "判定": x["判定"], "状態": x["状態"], "送付日": x["送付日"], "返送日": x["返送日"],
             "e-Gov申請日": x["e-Gov申請日"], "メールの確認": x["メールの確認"], "確認メモ": x["確認メモ"]}
        if sys_stage:
            r["システムの印"] = stage_for(sys_stage, x["事業所コード"], x["事業所名"])
        r["表の注意"] = x["問題"]
        rows.append(r)
    return rows


def render(records: list[dict] | None = None, store=None, today: dt.date | None = None) -> None:
    st.markdown('<div class="step-box"><div class="step-label">スケジュール</div>'
                '<div class="step-title">📅 今月・来月の36協定の更新</div></div>', unsafe_allow_html=True)
    if st.button("🔄 今すぐ読み直す", key="sch_reload"):
        _fetch_google.clear()
    values, how = _source()
    st.caption(how)
    if values is None:
        return
    if not values:
        st.error("表が空です（1行目に見出しが要ります）。")
        return
    try:
        rows = ss.parse_rows(values)
    except ValueError as e:
        st.error(str(e))
        return
    today = today or ss.today_jst()
    items = ss.schedule(rows, today)
    near = ss.this_and_next_month(items, today)
    sys_stage = system_stage(records or [], store)

    c = st.columns(4)
    c[0].metric("顧問先", f"{len(items)} 件")
    c[1].metric("今月・来月（未完了）", f"{len(near)} 件")
    c[2].metric("更新日が過ぎた（未完了）", f"{sum(1 for x in items if x['残り日数'] is not None and x['残り日数'] < 0 and x['状態'] != '完了')} 件")
    c[3].metric("メール・LINEが未登録", f"{sum(1 for x in items if x['_未登録'])} 件")
    rule = ss.SCHEDULE_RULES["起算日"]
    st.caption(f"次の更新日は、仮に「更新月の{rule if rule == '月末' else str(rule) + '日'}」で数えています（本当の起算日は打ち合わせで決めます）。"
               "状態は表の「状態」列のとおりです＝変える時はスプレッドシートで変えてください（ここからは書き換えません）。")

    t1, t2, t3 = st.tabs(["今月・来月", "すべて", "月別の件数"])
    with t1:
        if near:
            st.dataframe(_view(near, sys_stage), hide_index=True, use_container_width=True)
        else:
            st.success("今月・来月に更新の来る未完了の顧問先はありません。")
    with t2:
        flt = st.radio("状態", ["すべて"] + list(ss.STATES), horizontal=True, key="sch_state")
        view = [x for x in items if flt == "すべて" or x["状態"] == flt]
        st.dataframe(_view(view, sys_stage), hide_index=True, use_container_width=True)
    with t3:
        st.dataframe(ss.counts_by_month(items), hide_index=True, use_container_width=True)

    bad = [x for x in items if x["問題"] and "事業所コードが空" not in x["問題"]]
    if bad:
        with st.expander(f"⚠️ 表の書き方で気になる行 {len(bad)} 件"):
            st.dataframe([{"行": x["_row"], "事業所名": x["事業所名"], "内容": x["問題"]} for x in bad], hide_index=True)
