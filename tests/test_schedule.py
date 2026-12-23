"""スケジュール表の読み取り（竹・先回り）の試験。表は架空の見本（tests/schedule_sample.py）。"""
import csv
import datetime as dt
import io

import openpyxl
import pytest

import schedule_sheet as ss
from schedule_sample import HEADER, values

TODAY = dt.date(2026, 12, 23)


@pytest.fixture
def rows():
    return ss.parse_rows(values())


def test_reads_all_named_rows_and_skips_blank(rows):
    assert len(rows) == 13
    assert rows[0].事業所コード == "0030" and rows[0].更新月 == 1


def test_columns_found_by_header_name_not_position():
    v = values()
    order = list(reversed(range(len(HEADER))))
    shuffled = [[r[i] for i in order] for r in v]
    a = [(r.事業所名, r.更新月, r.状態) for r in ss.parse_rows(v)]
    b = [(r.事業所名, r.更新月, r.状態) for r in ss.parse_rows(shuffled)]
    assert a == b


def test_missing_required_header_is_clear_error():
    with pytest.raises(ValueError, match="更新月"):
        ss.parse_rows([["事業所名", "状態"], ["甲", "未着手"]])


def test_next_due_this_year_or_next_year():
    assert ss.next_due(1, TODAY) == dt.date(2027, 1, 1)
    assert ss.next_due(12, TODAY) == dt.date(2026, 12, 1)   # 今月の分は過ぎても今年＝取りこぼさない
    assert ss.next_due(11, TODAY) == dt.date(2027, 11, 1)


def test_kisan_rule_is_one_place_and_handles_month_end():
    assert ss.next_due(2, TODAY, rule=31) == dt.date(2027, 2, 28)
    assert ss.next_due(2, TODAY, rule="月末") == dt.date(2027, 2, 28)
    assert ss.next_due(4, TODAY, rule=15) == dt.date(2027, 4, 15)
    old = ss.SCHEDULE_RULES["起算日"]
    try:
        ss.SCHEDULE_RULES["起算日"] = "月末"
        assert ss.next_due(1, TODAY) == dt.date(2027, 1, 31)
    finally:
        ss.SCHEDULE_RULES["起算日"] = old


def test_days_and_judgement_match_sheet(rows):
    items = {x["事業所名"]: x for x in ss.schedule(rows, TODAY)}
    assert items["有限会社　甲野鋳造"]["残り日数"] == 9          # 表のM列「9日」と同じ
    assert items["有限会社　甲野鋳造"]["判定"] == "もうすぐ"
    assert items["有限会社　辛野"]["残り日数"] == -22           # 表のM列「-22日」と同じ
    assert items["有限会社　辛野"]["判定"] == "22日過ぎている"
    assert items["株式会社　壬野製菓"]["判定"] == "完了"
    assert ss.judge(0, "未着手") == "今日が更新日"
    assert ss.judge(31, "未着手") == ""


def test_blank_state_counts_as_not_started(rows):
    items = {x["事業所名"]: x for x in ss.schedule(rows, TODAY)}
    assert items["有限会社　辛野"]["状態"] == "未着手"


def test_this_and_next_month_same_range_as_sheet_tab(rows):
    near = ss.this_and_next_month(ss.schedule(rows, TODAY), TODAY)
    names = {x["事業所名"] for x in near}
    # 12月（完了を除く）と1月だけ。2月（2027/02/01）は翌々月1日＝範囲外
    assert names == {"有限会社　辛野", "癸野管理協会", "有限会社　甲野鋳造", "乙野工業株式会社",
                     "乙野工業株式会社　さいたま支店", "丙野ワークセンター"}
    assert "株式会社　壬野製菓" not in names


def test_sorted_by_due_and_bad_month_last(rows):
    items = ss.schedule(rows, TODAY)
    dues = [x["_due"] for x in items if x["_due"]]
    assert dues == sorted(dues)
    assert items[-1]["事業所名"] == "更新月の書き間違い社" and items[-1]["判定"] == "更新月が読めない"


def test_problems_are_kept_not_dropped(rows):
    by = {r.事業所名: r for r in rows}
    assert any("1〜12" in p for p in by["更新月の書き間違い社"].問題)
    assert any("プルダウン" in p for p in by["甲乙テック株式会社"].問題)
    assert any("コードが空" in p for p in by["庚野商店"].問題)


def test_find_by_code_duplicate_code_narrowed_by_name(rows):
    hit = ss.find(rows, code="1567")
    assert len(hit) == 2
    hit = ss.find(rows, code="1567", name="乙野工業株式会社　さいたま支店")
    assert [r.事業所名 for r in hit] == ["乙野工業株式会社　さいたま支店"]
    assert [r.事業所名 for r in ss.find(rows, code=30)] == ["有限会社　甲野鋳造"]   # 数値と "0030" を同じに


def test_find_without_code_by_name_and_month(rows):
    hit = ss.find(rows, name="癸野管理協会", month=12)
    assert len(hit) == 1 and hit[0].事業所コード == ""
    assert ss.find(rows, name="癸野管理協会", month=1) == []
    assert [r.事業所名 for r in ss.find(rows, name="庚野 商店")] == ["庚野商店"]  # 空白の違いは同じ


def test_keys_unique_even_with_duplicate_code_and_blank_code(rows):
    keys = [r.key for r in rows]
    assert len(keys) == len(set(keys))


def test_counts_by_month(rows):
    by = {r["更新月"]: r for r in ss.counts_by_month(ss.schedule(rows, TODAY))}
    assert by["1月"]["件数"] == 4 and by["1月"]["未着手"] == 4
    assert by["12月"]["件数"] == 3 and by["12月"]["完了"] == 1
    assert by["2月"]["協定書を送付済み"] == 1 and by["2月"]["返送あり"] == 1


def test_read_downloaded_xlsx_picks_named_tab(tmp_path):
    wb = openpyxl.Workbook()
    wb.active.title = "使い方"
    wb.active.append(["これは説明"])
    ws = wb.create_sheet("顧問先一覧")
    for r in values():
        ws.append([int(c) if c.isdigit() else c for c in r])
    ws.cell(row=2, column=12).value = dt.date(2027, 1, 1)
    p = tmp_path / "s.xlsx"
    wb.save(p)
    v = ss.read_table_file(p.read_bytes(), "s.xlsx")
    rows = ss.parse_rows(v)
    assert len(rows) == 13 and rows[0].事業所コード == "0030"
    assert v[1][11] == "2027/01/01"


def test_read_csv_and_tsv():
    for delim in (",", "\t"):
        buf = io.StringIO()
        csv.writer(buf, delimiter=delim).writerows(values())
        rows = ss.parse_rows(ss.read_table_file(buf.getvalue().encode("utf-8-sig"), "s.csv"))
        assert len(rows) == 13


def test_sheet_id_from_url_or_id():
    url = "https://docs.google.com/spreadsheets/d/AbC_123-x/edit#gid=0"
    assert ss.sheet_id_from(url) == "AbC_123-x"
    assert ss.sheet_id_from(" AbC_123-x ") == "AbC_123-x"


def test_sa_info_from_json_text_or_table():
    assert ss.sa_info_from('{"type": "service_account"}') == {"type": "service_account"}
    assert ss.sa_info_from({"type": "service_account"}) == {"type": "service_account"}
    assert ss.sa_info_from("") is None and ss.sa_info_from("not json") is None


def test_google_read_uses_readonly_scope_and_reports_permission(monkeypatch):
    seen = {}

    class FakeResp:
        def __init__(self, code, body=None):
            self.status_code, self._b = code, body or {}

        def json(self):
            return self._b

        def raise_for_status(self):
            assert self.status_code < 400

    class FakeSession:
        def __init__(self, creds):
            seen["scopes"] = creds.scopes

        def get(self, url, params=None, timeout=None):
            seen["url"] = url
            return seen["resp"]

    class FakeCreds:
        @staticmethod
        def from_service_account_info(info, scopes):
            c = FakeCreds()
            c.scopes = scopes
            return c

    import google.auth.transport.requests as gtr
    import google.oauth2.service_account as gsa
    monkeypatch.setattr(gtr, "AuthorizedSession", FakeSession)
    monkeypatch.setattr(gsa, "Credentials", FakeCreds)

    seen["resp"] = FakeResp(200, {"values": values()})
    v = ss.read_google_sheet("SID", {"type": "service_account"})
    assert seen["scopes"] == ["https://www.googleapis.com/auth/spreadsheets.readonly"]
    assert "/spreadsheets/SID/values/" in seen["url"] and len(ss.parse_rows(v)) == 13
    seen["resp"] = FakeResp(403)
    with pytest.raises(PermissionError, match="共有"):
        ss.read_google_sheet("SID", {"type": "service_account"})


def test_days_equal_real_sheet_L_M_columns_for_every_month():
    """12/23 に実物の表（L列・M列）で読んだ残り日数と、月ごとに一致する（名前は使わない）。"""
    real = {1: 9, 2: 40, 3: 68, 4: 99, 5: 129, 6: 160, 7: 190, 8: 221, 9: 252, 10: 282, 11: 313, 12: -22}
    for m, days in real.items():
        assert (ss.next_due(m, TODAY) - TODAY).days == days, m


# ---- 検査役（12/23）の指摘の再発防止 ----
class _Store:
    def __init__(self, stages):
        self.stages = stages

    def stage(self, key):
        return self.stages.get(key, "未着手")


def test_system_stage_does_not_mix_head_office_and_branch():
    import ui_schedule as us
    from egov.batch import office_key
    recs = [{"事業所番号": "1567", "事業所名": "乙野工業株式会社"},
            {"事業所番号": "1567", "事業所名": "乙野工業株式会社　さいたま支店"},
            {"事業所番号": "30", "事業所名": "甲野鋳造（一覧の書き方違い）"}]
    store = _Store({office_key(recs[0]): "ZIP作成済", office_key(recs[1]): "下書き済", office_key(recs[2]): "返送済"})
    m = us.system_stage(recs, store)
    assert us.stage_for(m, "1567", "乙野工業株式会社") == "ZIP作成済"
    assert us.stage_for(m, "1567", "乙野工業株式会社　さいたま支店") == "下書き済"
    assert us.stage_for(m, "1567", "乙野工業 横浜支店") == "—"          # 番号が2件ある時は名前が合わなければ出さない
    assert us.stage_for(m, "0030", "有限会社　甲野鋳造") == "返送済"     # 番号が1件だけなら名前の書き方違いでも引ける
    assert us.stage_for(m, "", "癸野管理協会") == "—"


def test_today_is_japan_time_not_server_clock(monkeypatch):
    real = dt.datetime

    class Fake(dt.datetime):
        @classmethod
        def now(cls, tz=None):
            utc = real(2026, 12, 31, 20, 0, tzinfo=dt.timezone.utc)   # 日本時間 1/1 5:00
            return utc.astimezone(tz) if tz else utc.replace(tzinfo=None)

    monkeypatch.setattr(ss.dt, "datetime", Fake)
    assert ss.today_jst() == dt.date(2027, 1, 1)


def test_keep_overdue_months_is_one_setting():
    t = dt.date(2027, 1, 15)
    assert ss.next_due(12, t) == dt.date(2027, 12, 1)                        # 既定0＝表のL列と同じ
    assert ss.next_due(12, t, keep_months=1) == dt.date(2026, 12, 1)         # 年をまたいで去年の12月を残す
    assert ss.next_due(12, t, keep_months=1, done=True) == dt.date(2027, 12, 1)
    assert ss.next_due(11, dt.date(2026, 12, 23), keep_months=1) == dt.date(2026, 11, 1)
    assert ss.next_due(10, dt.date(2026, 12, 23), keep_months=1) == dt.date(2027, 10, 1)


def test_counts_include_unknown_states(rows):
    for r in ss.counts_by_month(ss.schedule(rows, TODAY)):
        assert r["件数"] == sum(r[s] for s in ss.STATES) + r["その他の状態"], r


def test_find_with_dup_code_and_wrong_name_returns_nothing(rows):
    assert ss.find(rows, code="1567", name="存在しない名前") == []


def test_empty_file_does_not_crash():
    assert ss.read_table_file(b"", "a.csv") == []
    assert ss.parse_rows([]) == []


def test_google_read_asks_whole_tab_not_fixed_range(monkeypatch):
    seen = {}

    class R:
        status_code = 200

        def json(self):
            return {"values": []}

        def raise_for_status(self):
            pass

    class S:
        def __init__(self, c):
            pass

        def get(self, url, params=None, timeout=None):
            seen["url"] = url
            return R()

    class C:
        @staticmethod
        def from_service_account_info(i, scopes):
            return C()

    import google.auth.transport.requests as gtr
    import google.oauth2.service_account as gsa
    monkeypatch.setattr(gtr, "AuthorizedSession", S)
    monkeypatch.setattr(gsa, "Credentials", C)
    ss.read_google_sheet("SID", {"type": "service_account"})
    assert "%21" not in seen["url"] and "!" not in seen["url"] and seen["url"].endswith("/values/%E9%A1%A7%E5%95%8F%E5%85%88%E4%B8%80%E8%A6%A7")


def test_google_read_without_key_uses_runtime_account(monkeypatch):
    """鍵のJSONが無い時は、動いている場所のアカウント（Cloud Run の専用アカウント）で読む。"""
    seen = {}

    class R:
        status_code = 200

        def json(self):
            return {"values": values()}

        def raise_for_status(self):
            pass

    class S:
        def __init__(self, c):
            seen["creds"] = c

        def get(self, url, params=None, timeout=None):
            return R()

    import google.auth
    import google.auth.transport.requests as gtr
    monkeypatch.setattr(gtr, "AuthorizedSession", S)
    monkeypatch.setattr(google.auth, "default", lambda scopes: (("runtime", tuple(scopes)), "proj"))
    v = ss.read_google_sheet("SID", None)
    assert seen["creds"] == ("runtime", tuple(ss.SCOPES)) and len(ss.parse_rows(v)) == 13
