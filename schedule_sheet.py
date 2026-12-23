"""36協定のスケジュール表（Googleスプレッドシート「顧問先一覧」）を読み、今月・来月の更新と残り日数・状態を出す（竹・先回り）。

- 表は**読むだけ**（書き戻しはしない＝状態の列とシステムの印をつなぐかは年明けの仕様で決める）。
- 列は見出しの名前で探す＝列の順番が変わっても読める。
- 🔴「次の更新日」の起算日は未確定＝ `SCHEDULE_RULES["起算日"]` の1か所で変える（今は仮に更新月の1日＝表のL列と同じ）。
- 期限の数え方（残り日数・判定・取りこぼさない）は asset-library の 2-deadline-reminder の型を写した。メール通知は使わない。
"""
from __future__ import annotations

import calendar
import csv
import datetime as dt
import io
import json
import os
import re
import unicodedata
from dataclasses import dataclass, field

# ---- 決まっていない所はここだけで変える -------------------------------------------
SCHEDULE_RULES = {
    # 次の更新日＝更新月の何日か。数字（1〜31・その月に無い日は月末）か "月末"。🔴未確定（年明けに確認）
    "起算日": 1,
    # 残り日数がこの日数以下なら「もうすぐ」
    "もうすぐ": 30,
    # 表で読むタブの名前
    "タブ": "顧問先一覧",
    # 更新月を過ぎて未完了の行を「過ぎている」と出し続ける月数（0＝表のL列と同じ＝今月の分だけ）。
    # 🔴表の「状態」は12/18に作った列で、それより前の月は記録が無い＝今は0。状態を付け始めたら上げる（年明けに決める）
    "過ぎても残す月数": 0,
}

TZ = "Asia/Tokyo"   # 「今日」はサーバの時計でなく日本時間で数える（クラウドはUTCのことがある）


def today_jst() -> dt.date:
    from zoneinfo import ZoneInfo
    return dt.datetime.now(ZoneInfo(TZ)).date()


def now_jst() -> dt.datetime:
    from zoneinfo import ZoneInfo
    return dt.datetime.now(ZoneInfo(TZ))

# 表の「状態」のプルダウン（この順に進む）
STATES = ("未着手", "協定書を送付済み", "返送あり", "e-Gov申請済み", "完了")

# 見出し（表の1行目）→ 中で使う名前。見出しの言い換えは右の候補に足す
HEADERS = {
    "更新月": ("更新月",),
    "事業所コード": ("事業所コード", "事業所番号"),
    "事業所名": ("事業所名",),
    "担当者名": ("担当者名",),
    "メール": ("メールアドレス", "メール"),
    "メール2": ("メールアドレス2", "メール2"),
    "LINE ID": ("LINE ID", "LINEID"),
    "1年変形": ("1年変形",),
    "メールの確認": ("メールの確認",),
    "状態": ("状態",),
    "確認メモ": ("確認メモ",),
    "送付日": ("協定書の送付日", "送付日"),
    "返送日": ("返送日",),
    "e-Gov申請日": ("e-Gov申請日",),
}
REQUIRED = ("更新月", "事業所名")


def _n(s) -> str:
    return unicodedata.normalize("NFKC", str(s if s is not None else "")).strip()


def norm_code(v) -> str:
    """事業所コードをそろえる（表の 30 とシステムの "0030" を同じにする）。空は空のまま。"""
    t = _n(v)
    if re.fullmatch(r"\d+(\.0)?", t):
        return str(int(float(t))).zfill(4)
    return t


def norm_name(s) -> str:
    """事業所名の比べ用（全角半角・空白・法人格を除く）。"""
    t = _n(s)
    t = re.sub(r"(株式会社|有限会社|合同会社|一般社団法人|医療法人|社会福祉法人|\(株\)|\(有\))", "", t)
    return re.sub(r"[\s_\-・()（）【】「」\[\]]", "", t).lower()


@dataclass
class Row:
    行: int                     # 表の行番号（見出し=1）
    更新月: int | None
    事業所コード: str
    事業所名: str
    状態: str
    values: dict = field(default_factory=dict)
    問題: list = field(default_factory=list)

    @property
    def key(self) -> str:
        """行の見分け方。コードがあればコード＋名前（同じコードの本社・支店がある）、無ければ名前＋更新月。"""
        if self.事業所コード:
            return f"{self.事業所コード}|{norm_name(self.事業所名)}"
        return f"-|{norm_name(self.事業所名)}|{self.更新月 or ''}"


# ---- 表を読む ---------------------------------------------------------------------
def _find_cols(header: list) -> dict:
    hn = [_n(h).replace(" ", "") for h in header]
    cols = {}
    for name, cands in HEADERS.items():
        for c in cands:
            c2 = _n(c).replace(" ", "")
            if c2 in hn:
                cols[name] = hn.index(c2)
                break
    missing = [r for r in REQUIRED if r not in cols]
    if missing:
        raise ValueError(f"表の1行目に「{'」「'.join(missing)}」の見出しがありません（読めた見出し: {', '.join(h for h in header if h)}）")
    return cols


def _month(v) -> int | None:
    t = _n(v).replace("月", "")
    if re.fullmatch(r"\d+(\.0)?", t):
        m = int(float(t))
        return m if 1 <= m <= 12 else None
    return None


def parse_rows(values: list[list]) -> list[Row]:
    """表の値（1行目が見出し）を行に直す。空の行は飛ばす。書き間違いは行の「問題」に書いて残す（落とさない）。"""
    if not values:
        return []
    cols = _find_cols(values[0])
    rows = []
    for i, raw in enumerate(values[1:], start=2):
        raw = list(raw) + [""] * (len(values[0]) - len(raw))
        # 画面に出す文字は表のまま（全角の空白・括弧を変えない）。比べる時だけ _n / norm_name でそろえる
        get = {k: str(raw[c] if raw[c] is not None else "").strip() if c < len(raw) else "" for k, c in cols.items()}
        if not any(get.values()):
            continue
        if not get.get("事業所名") and not get.get("事業所コード"):
            continue
        r = Row(行=i, 更新月=_month(get.get("更新月")), 事業所コード=norm_code(get.get("事業所コード")),
                事業所名=get.get("事業所名", ""), 状態=_n(get.get("状態", "")), values=get)
        if r.更新月 is None:
            r.問題.append(f"更新月「{get.get('更新月')}」が1〜12の数字ではありません")
        if r.状態 and r.状態 not in STATES:
            r.問題.append(f"状態「{r.状態}」はプルダウンにない言葉です")
        if not r.事業所コード:
            r.問題.append("事業所コードが空（事業所名と更新月で見分けます）")
        rows.append(r)
    return rows


def read_table_file(data: bytes, filename: str, tab: str | None = None) -> list[list]:
    """Googleから「ダウンロード」した Excel / CSV を表の値にする（Googleへつなげない時の代わり）。"""
    tab = tab or SCHEDULE_RULES["タブ"]
    if filename.lower().endswith((".xlsx", ".xlsm")):
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=True)
        ws = wb[tab] if tab in wb.sheetnames else wb.worksheets[0]
        out = []
        for row in ws.iter_rows(values_only=True):
            out.append(["" if v is None else (v.strftime("%Y/%m/%d") if isinstance(v, (dt.date, dt.datetime)) else str(v)) for v in row])
        return out
    text = data.decode("utf-8-sig", errors="replace")
    if not text.strip():
        return []
    dialect = "excel-tab" if "\t" in text.splitlines()[0] else "excel"
    return [list(r) for r in csv.reader(io.StringIO(text), dialect=dialect)]


SCOPES = ["https://www.googleapis.com/auth/spreadsheets.readonly"]


def read_google_sheet(sheet_id: str, sa_info: dict | None, tab: str | None = None, timeout: float = 20) -> list[list]:
    """Google Sheets API で表を読む（読み取り専用の権限だけ）。表は読む側のアカウントへ「閲覧者」で共有しておく。
    sa_info（鍵のJSON）を渡せばその鍵で、None なら動いている場所のアカウントで読む
    （Cloud Run は画面に付けた専用アカウント＝鍵の実物をどこにも置かない）。"""
    from google.auth.transport.requests import AuthorizedSession
    from urllib.parse import quote

    tab = tab or SCHEDULE_RULES["タブ"]
    if sa_info:
        from google.oauth2 import service_account
        creds = service_account.Credentials.from_service_account_info(sa_info, scopes=SCOPES)
    else:
        import google.auth
        creds, _ = google.auth.default(scopes=SCOPES)
    s = AuthorizedSession(creds)
    # 範囲を書かずタブ名だけ＝行・列の上限で黙って切らない
    url = f"https://sheets.googleapis.com/v4/spreadsheets/{sheet_id}/values/{quote(tab, safe='')}"
    resp = s.get(url, params={"valueRenderOption": "FORMATTED_VALUE"}, timeout=timeout)
    if resp.status_code == 403:
        raise PermissionError("Googleの表を読む権限がありません（表をサービスアカウントへ閲覧者で共有してください）")
    if resp.status_code == 404:
        raise FileNotFoundError("Googleの表が見つかりません（表のIDかタブの名前を確かめてください）")
    resp.raise_for_status()
    return resp.json().get("values", [])


def sa_info_from(value) -> dict | None:
    """Secrets の値（表 or JSONの文字列）をサービスアカウントの情報にする。無ければ None。"""
    if not value:
        return None
    if isinstance(value, str):
        try:
            return json.loads(value)
        except ValueError:
            return None
    return dict(value)


# ---- 期限を数える -------------------------------------------------------------------
def _day_in(year: int, month: int, rule) -> dt.date:
    last = calendar.monthrange(year, month)[1]
    if rule == "月末":
        return dt.date(year, month, last)
    return dt.date(year, month, min(int(rule), last))


def next_due(month: int, today: dt.date, rule=None, done: bool = False, keep_months: int | None = None) -> dt.date:
    """次の更新日。更新月が今月以降なら今年、過ぎた月なら来年（表のL列と同じ考え方）。
    今月の分は日が過ぎても今年のまま＝「◯日過ぎている」と出す。
    未完了の行は「過ぎても残す月数」まで前の月も今年のまま（0なら今月の分だけ＝それより前の月は来年として出る）。"""
    rule = SCHEDULE_RULES["起算日"] if rule is None else rule
    keep = SCHEDULE_RULES["過ぎても残す月数"] if keep_months is None else keep_months
    back = (today.month - month) % 12          # 何か月前の更新月か（0＝今月）
    if back == 0:
        year = today.year                      # 今月の分は過ぎても今年
    elif not done and back <= keep:
        year = today.year if month < today.month else today.year - 1   # 前の月を残す（1月に見る12月分は去年）
    else:
        year = today.year if month > today.month else today.year + 1
    return _day_in(year, month, rule)


def judge(days: int, state: str, soon: int | None = None) -> str:
    soon = SCHEDULE_RULES["もうすぐ"] if soon is None else soon
    if state == "完了":
        return "完了"
    if days < 0:
        return f"{-days}日過ぎている"
    if days == 0:
        return "今日が更新日"
    if days <= soon:
        return "もうすぐ"
    return ""


def _add_months(d: dt.date, n: int) -> dt.date:
    y, m = divmod(d.month - 1 + n, 12)
    return dt.date(d.year + y, m + 1, 1)


def schedule(rows: list[Row], today: dt.date, rule=None) -> list[dict]:
    """全行に次の更新日・残り日数・判定を付ける（更新日の近い順）。更新月が読めない行は最後に。"""
    out = []
    for r in rows:
        st = r.状態 or "未着手"
        due = next_due(r.更新月, today, rule, done=(st == "完了")) if r.更新月 else None
        days = (due - today).days if due else None
        out.append({
            "_key": r.key, "_row": r.行,
            "更新月": f"{r.更新月}月" if r.更新月 else "?",
            "事業所コード": r.事業所コード, "事業所名": r.事業所名,
            "次の更新日": due.strftime("%Y/%m/%d") if due else "",
            "残り日数": days,
            "判定": judge(days, st) if days is not None else "更新月が読めない",
            "状態": st,
            "送付日": r.values.get("送付日", ""), "返送日": r.values.get("返送日", ""),
            "e-Gov申請日": r.values.get("e-Gov申請日", ""),
            "メールの確認": r.values.get("メールの確認", ""),
            "_未登録": _n(r.values.get("メールの確認", "")).startswith("要登録"),
            "確認メモ": r.values.get("確認メモ", ""),
            "問題": "／".join(r.問題),
            "_due": due,
        })
    out.sort(key=lambda x: (x["_due"] is None, x["_due"] or dt.date.max, x["_row"]))
    return out


def this_and_next_month(items: list[dict], today: dt.date) -> list[dict]:
    """今月1日〜翌々月1日の前日に更新日がある・完了でない行（表の「今月・来月」タブと同じ範囲）。"""
    start, end = dt.date(today.year, today.month, 1), _add_months(today, 2)
    return [x for x in items if x["_due"] and start <= x["_due"] < end and x["状態"] != "完了"]


def counts_by_month(items: list[dict]) -> list[dict]:
    """更新月ごとの件数と状態の内訳（表の「月別の件数」タブの代わり）。"""
    out = []
    for m in range(1, 13):
        xs = [x for x in items if x["更新月"] == f"{m}月"]
        row = {"更新月": f"{m}月", "件数": len(xs)}
        for s in STATES:
            row[s] = sum(1 for x in xs if x["状態"] == s)
        row["その他の状態"] = sum(1 for x in xs if x["状態"] not in STATES)   # 件数と内訳の合計を合わせる
        out.append(row)
    return out


def find(rows: list[Row], code: str | None = None, name: str | None = None, month: int | None = None) -> list[Row]:
    """行を探す。コードがあればコードで（同じコードが2行なら名前でしぼる）、コードが空の行は名前＋更新月で。"""
    c = norm_code(code) if code else ""
    nm = norm_name(name) if name else ""
    if c:
        hit = [r for r in rows if r.事業所コード == c]
        if nm and len(hit) > 1:
            hit = [r for r in hit if norm_name(r.事業所名) == nm]   # 本社と支店を名前で分ける。合わなければ候補にしない
        if hit:
            return hit
    if nm:
        hit = [r for r in rows if norm_name(r.事業所名) == nm]
        if month is not None:
            hit = [r for r in hit if r.更新月 == month]
        return hit
    return []


def sheet_id_from(text: str) -> str:
    """表のURLでもIDでも受け取る。"""
    m = re.search(r"/spreadsheets/d/([A-Za-z0-9_-]+)", text or "")
    return m.group(1) if m else (text or "").strip()


def config_from_env() -> dict:
    """手元の試し用：環境変数で表の置き場を渡す（SCHEDULE_FILE＝ダウンロードした表・SCHEDULE_SHEET_ID＝GoogleのID）。"""
    return {"file": os.environ.get("SCHEDULE_FILE", ""), "sheet_id": os.environ.get("SCHEDULE_SHEET_ID", "")}
