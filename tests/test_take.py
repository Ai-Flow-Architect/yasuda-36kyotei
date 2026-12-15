"""竹（画面統合・状況管理・PDF一括変換）の試験。

- 試し材料（EGOV_SAMPLE_DIR）が無い環境では、照合を使う試験だけ飛ばす。
- 実在の顧問先名は書かない（架空名：甲野・乙野）。
"""
from __future__ import annotations

import datetime as dt
import threading
import time

import pytest

import egov_sample as S
import graph_converter as G
from egov import batch, core
from egov.batch import FileIn
from egov.office_from_tool import office_from_tool
from kyotei_status import StatusStore

P = S.paths()
need_sample = pytest.mark.skipif(P is None, reason="試し材料（EGOV_SAMPLE_DIR）が無い")
TODAY = dt.date(2026, 12, 1)


def _rec(no, name, **kw):
    return {"事業所番号": no, "事業所名": name, **kw}


# ---------------- 振り分け ----------------
def test_assign_by_number_prefix_and_longest_name():
    recs = [_rec("0001", "丸和"), _rec("0002", "丸和興業株式会社"), _rec("0003", "甲野商事")]
    files = [FileIn("0003_36協定書_なんでも.docx", b""), FileIn("協定書_丸和興業2026.pdf", b""),
             FileIn("丸和_署名済み.pdf", b""), FileIn("乙野工業.pdf", b"")]
    m = batch.assign_by_name(recs, files)
    k = {r["事業所番号"]: batch.office_key(r) for r in recs}
    assert [f.name for f in m[k["0003"]]] == ["0003_36協定書_なんでも.docx"]
    # 「丸和」は「丸和興業」に含まれる → 長い方へ（短い名前の事業所へ誤添付しない）
    assert [f.name for f in m[k["0002"]]] == ["協定書_丸和興業2026.pdf"]
    assert [f.name for f in m[k["0001"]]] == ["丸和_署名済み.pdf"]
    assert [f.name for f in m[""]] == ["乙野工業.pdf"]


@need_sample
def test_prev_zip_is_assigned_by_content_not_filename():
    """保存ZIPのファイル名は日時だけ（社名なし）→ 中身の事業の名称で当てる。当たらない事業所には付けない。"""
    z = core.read_egov_zip(P["prev_r7"].read_bytes(), P["prev_r7"].name)
    name = core.leaf(core.prev_general(z), "事業の名称")
    recs = [_rec("0001", "甲野商事"), _rec("0002", name)]
    m, notes = batch.assign_prev_zips(recs, [FileIn(P["prev_r7"].name, P["prev_r7"].read_bytes()), FileIn("壊れた.zip", b"xx")])
    assert [f.name for f in m[batch.office_key(recs[1])]] == [P["prev_r7"].name]
    assert m[batch.office_key(recs[0])] == []
    assert any("壊れた.zip" in n for n in notes)


# ---------------- 一括作成（画面から使う部品）＝ コマンド版と同じ結果 ----------------
def _sample_cases():
    z = core.read_egov_zip(P["prev_r7"].read_bytes(), P["prev_r7"].name)
    name = core.leaf(core.prev_general(z), "事業の名称")
    recs = [_rec("0001", name), _rec("0002", "甲野商事")]
    F = lambda p: FileIn(p.name, p.read_bytes())  # noqa: E731
    return recs, batch.make_cases(recs, [F(P["word_docx"])], [F(P["prev_r7"])], [F(P["k36_pdf"])])


@need_sample
def test_batch_build_matches_command_version_and_customer_output(tmp_path):
    """画面の一括作成（batch）で、客様が画面で入れた値を同じく入れると、客様ツールの R8 と様式XML・kousei.xml が1バイトも違わない。"""
    recs, (cases, unassigned, notes) = _sample_cases()
    office = office_from_tool(P["tool"])
    c = batch.prepare(cases[0], office, TODAY)
    assert c.problems == [] and c.model is not None
    assert cases[1].words == []  # 協定書が無い事業所は作らない
    man = S.manual_from_expected(P["expected"])
    ed = S.screen_edits_from_expected(P["expected"])
    # 所定休日は画面の表に無い欄なのでモデルへ直接（客様ツールでは画面で直した欄）
    c.model["hol"][0]["kyujitsu"] = ed["hol.0.kyujitsu"]
    edits = {"成立日": man["seiritsu"], "届出日": man["todokede"], "労働者代表の職名": man["repTitle"], "労働者代表の氏名": man["repName"],
             "選出方法": man.get("senshutsu", "2"), "事業場の電話": ed["biz.tel"], "使用者の氏名フリガナ": ed["biz.ownerKana"],
             "住所フリガナ": ed["biz.addrKana"]}
    sname, sdata = S.shohyo_from_prev(P["prev_r7"])
    R = batch.build(c, office, FileIn(sname, sdata), TODAY, edits=edits)
    assert R.E == [], R.E
    got = S.read_zip_entries(next(iter(R.zips.values())))
    exp = S.read_zip_entries(P["expected"])
    assert sorted(got) == sorted(exp)
    for k in exp:
        if k.endswith(".xml"):
            assert got[k] == exp[k], k


@need_sample
def test_batch_edit_changes_only_that_field():
    recs, (cases, _, _) = _sample_cases()
    office = office_from_tool(P["tool"])
    c = batch.prepare(cases[0], office, TODAY)
    before = c.model["repName"]
    man = S.manual_from_expected(P["expected"])
    base = {"成立日": man["seiritsu"], "届出日": man["todokede"], "労働者代表の職名": man["repTitle"], "労働者代表の氏名": man["repName"]}
    sname, sdata = S.shohyo_from_prev(P["prev_r7"])
    R1 = batch.build(c, office, FileIn(sname, sdata), TODAY, edits=base)
    R2 = batch.build(c, office, FileIn(sname, sdata), TODAY, edits={**base, "労働者代表の氏名": "乙野　花子"})
    f1 = next(v for k, v in S.read_zip_entries(next(iter(R1.zips.values()))).items() if k.endswith("_01.xml"))
    f2 = next(v for k, v in S.read_zip_entries(next(iter(R2.zips.values()))).items() if k.endswith("_01.xml"))
    assert f1 != f2 and "乙野　花子".encode() in f2 and "乙野　花子".encode() not in f1
    assert c.model["repName"] == before  # 手直しは作る時だけ＝確認表の元の値は変えない


@need_sample
def test_bundle_has_each_zip_and_result_csv():
    recs, (cases, _, _) = _sample_cases()
    office = office_from_tool(P["tool"])
    batch.prepare(cases[0], office, TODAY)
    man = S.manual_from_expected(P["expected"])
    R = batch.build(cases[0], office, None, TODAY, edits={"届出日": man["todokede"]})
    data = batch.bundle([(cases[0], R), (cases[1], None)])
    import io
    import zipfile
    zf = zipfile.ZipFile(io.BytesIO(data))
    nm = [n for n, _ in core._zip_names(zf)]
    assert "結果一覧.csv" in nm and any(n.endswith("_e-Gov読込用.zip") for n in nm)
    csv_text = zf.read(dict(core._zip_names(zf))["結果一覧.csv"]).decode("utf-8-sig")
    assert "甲野商事" in csv_text and "未作成" in csv_text


# ---------------- 状況管理 ----------------
def test_status_store_stages_and_csv_roundtrip(tmp_path):
    recs = [_rec("0001", "甲野商事", メールアドレス="a@example.invalid"), _rec("0002", "乙野工業")]
    st = StatusStore(tmp_path / "s.json")
    k1, k2 = batch.office_key(recs[0]), batch.office_key(recs[1])
    assert st.stage(k1) == "未着手"
    st.mark(k1, "下書き済", name="甲野商事", 宛先="a@example.invalid")
    st.mark(k2, "返送済", name="乙野工業")  # 郵送で返ってきた（送付の記録なし）でも付けられる
    assert st.stage(k1) == "下書き済" and st.stage(k2) == "返送済"
    st.mark(k1, "ZIP作成済")
    assert st.stage(k1) == "ZIP作成済"
    assert StatusStore(tmp_path / "s.json").stage(k1) == "ZIP作成済"  # ファイルに残る
    st.unmark(k1, "ZIP作成済")
    assert st.stage(k1) == "下書き済"
    assert st.counts(recs, batch.office_key) == {"未着手": 0, "下書き済": 1, "返送済": 1, "ZIP作成済": 0}
    csv_bytes = st.to_csv(recs, batch.office_key)
    fresh = StatusStore(tmp_path / "t.json")  # クラウド再起動で消えた想定
    assert fresh.load_csv(csv_bytes) == 2
    assert fresh.stage(k1) == "下書き済" and fresh.stage(k2) == "返送済"
    with pytest.raises(ValueError):
        st.mark(k1, "完了")


# ---------------- PDF一括変換（読込30分の真因対策） ----------------
class _Resp:
    def __init__(self, code, body=b"", js=None, headers=None):
        self.status_code, self.content, self._js, self.headers = code, body, js, headers or {}

    def json(self):
        return self._js

    def raise_for_status(self):
        if self.status_code >= 400:
            raise RuntimeError(f"HTTP {self.status_code}")


class FakeGraph:
    """OneDrive を真似る。1往復ごとに latency 秒かかる。同時に何本来たかと、上げた中身を記録する。"""

    def __init__(self, latency=0.0, fail_first_pdf=0, expire_after=None):
        self.latency, self.lock = latency, threading.Lock()
        self.items, self.active, self.max_active, self.calls = {}, 0, 0, 0
        self.fail_first_pdf, self.expire_after, self.tokens_seen = fail_first_pdf, expire_after, set()

    def session(self):
        return self

    def request(self, method, url, headers=None, data=None, timeout=None, allow_redirects=None):
        with self.lock:
            self.active += 1
            self.max_active = max(self.max_active, self.active)
            self.calls += 1
            n = self.calls
        try:
            time.sleep(self.latency)
            tok = (headers or {}).get("Authorization", "")
            self.tokens_seen.add(tok)
            if self.expire_after and n > self.expire_after and tok.endswith("tok1"):
                return _Resp(401)
            if method == "PUT":
                with self.lock:
                    iid = f"id{len(self.items)}"
                    self.items[iid] = (url.split("/")[-2].split(":")[0], data)
                return _Resp(201, js={"id": iid})
            iid = url.split("/items/")[1].split("/")[0].split("?")[0]
            if method == "GET":
                with self.lock:
                    if self.fail_first_pdf > 0:
                        self.fail_first_pdf -= 1
                        return _Resp(429, headers={"Retry-After": "0"})
                return _Resp(200, b"%PDF-" + self.items[iid][1])
            return _Resp(204)
        finally:
            with self.lock:
                self.active -= 1


def _docs(tmp_path, n, same_name=False):
    out = []
    for i in range(n):
        d = tmp_path / f"d{i}"
        d.mkdir()
        p = d / ("協定書.docx" if same_name else f"{i:04d}_協定書_甲野{i}.docx")
        p.write_bytes(f"DOC{i}".encode())
        out.append(p)
    return out


def test_batch_gets_token_once_and_runs_in_parallel(tmp_path):
    fg = FakeGraph(latency=0.02)
    calls = []
    paths = _docs(tmp_path, 12)
    res = G.convert_many_graph(paths, lambda: calls.append(1) or "tok1", "https://g/me/drive", workers=6,
                               http_factory=fg.session, sleep=lambda s: None)
    assert len(calls) == 1, "トークンは一括で1回だけ"
    assert fg.max_active > 1, "同時に変換している"
    for p in paths:
        b, err = res[p]
        assert err == "" and b == b"%PDF-" + p.read_bytes()


def test_same_filename_never_swaps_content(tmp_path):
    """事業所が違っても協定書のファイル名が同じ時、OneDrive上で上書きし合って中身が入れ替わらない。"""
    fg = FakeGraph(latency=0.01)
    paths = _docs(tmp_path, 8, same_name=True)
    res = G.convert_many_graph(paths, lambda: "tok1", "https://g/me/drive", http_factory=fg.session, sleep=lambda s: None)
    assert len({n for n, _ in fg.items.values()}) == 8, "上げる名前は毎回一意"
    for p in paths:
        assert res[p][0] == b"%PDF-" + p.read_bytes()


def test_throttle_retry_and_token_refresh_mid_batch(tmp_path):
    fg = FakeGraph(fail_first_pdf=3, expire_after=10)
    toks = iter(["tok1", "tok2", "tok3"])
    paths = _docs(tmp_path, 6)
    res = G.convert_many_graph(paths, lambda: next(toks), "https://g/me/drive", workers=1, http_factory=fg.session, sleep=lambda s: None)
    assert all(res[p][1] == "" for p in paths), res
    assert "Bearer tok2" in fg.tokens_seen  # 途中で切れたら1回だけ取り直す


def test_login_failure_stops_all_without_uploading(tmp_path):
    fg = FakeGraph()

    def bad():
        raise RuntimeError("トークン更新失敗: invalid_grant")
    paths = _docs(tmp_path, 5)
    res = G.convert_many_graph(paths, bad, "https://g/me/drive", http_factory=fg.session)
    assert fg.calls == 0
    assert all(res[p][0] is None and "ログインに失敗" in res[p][1] for p in paths)


def test_speedup_against_old_serial_flow(tmp_path, monkeypatch):
    """旧実装（1件ずつ：毎回トークン→上げる→PDF→消す）と、同じ通信の遅さで比べる。1往復 0.03 秒・トークン 0.06 秒。"""
    lat = 0.03
    fg = FakeGraph(latency=lat)
    paths = _docs(tmp_path, 24)

    def token():
        time.sleep(lat * 2)  # msal の初期化＋トークン更新
        return "tok1"
    monkeypatch.setattr(G, "_get_token_from_refresh", lambda cid, rt: (token(), rt))
    monkeypatch.setattr(G.requests, "put", lambda url, **kw: fg.request("PUT", url, data=kw["data"].read(), headers=kw.get("headers")))
    monkeypatch.setattr(G.requests, "get", lambda url, **kw: fg.request("GET", url, headers=kw.get("headers")))
    monkeypatch.setattr(G.requests, "delete", lambda url, **kw: fg.request("DELETE", url, headers=kw.get("headers")))
    t = time.time()
    for p in paths:
        assert G.convert_docx_to_pdf_graph_personal(p, "cid", "rt", "")[1] == ""
    old = time.time() - t
    t = time.time()
    res = G.convert_many_graph(paths, token, "https://g/me/drive", workers=6, http_factory=fg.session)
    new = time.time() - t
    assert all(r[1] == "" for r in res.values())
    print(f"旧 {old:.2f}秒 → 新 {new:.2f}秒（{old / new:.1f}倍）")
    assert old / new >= 4


# ---------------- 検査役の指摘（2026-12-15）の再発防止 ----------------
def test_name_must_match_exactly_not_be_contained():
    """指摘1：名簿に無い「丸和商事」の書類を、名簿の「丸和」へ付けない。同じ名前の事業所が2つある時は名前で当てない。"""
    recs = [_rec("0001", "丸和"), _rec("0002", "丸和興業"), _rec("0003", "乙野工業"), _rec("0004", "乙野工業")]
    m = batch.assign_by_name(recs, [FileIn("丸和商事_協定書.docx", b""), FileIn("乙野工業_協定書.docx", b""),
                                    FileIn("R8_丸和興業_署名済.pdf", b"")])
    assert [f.name for f in m[""]] == ["丸和商事_協定書.docx", "乙野工業_協定書.docx"]
    assert [f.name for f in m[batch.office_key(recs[1])]] == ["R8_丸和興業_署名済.pdf"]


def test_office_key_same_for_number_and_zero_padded_text():
    """指摘4：Excelの数値 1 と文字 "0001" を同じ事業所として扱う。"""
    assert batch.office_key(_rec(1, "甲野商事")) == batch.office_key(_rec("0001", "甲野商事")) == batch.office_key(_rec("1.0", "甲野商事"))
    m = batch.assign_by_name([_rec(3, "甲野商事")], [FileIn("0003_協定書.docx", b"")])
    assert [f.name for f in m[batch.office_key(_rec("0003", "甲野商事"))]] == ["0003_協定書.docx"]


@need_sample
def test_word_inside_company_mismatch_is_unassigned():
    """指摘1：ファイル名で当たっても、協定書の中の会社名が別なら外す（取り違えを画面に出す）。"""
    recs = [_rec("0001", "甲野商事")]
    cases, un, notes = batch.make_cases(recs, [FileIn("0001_" + P["word_docx"].name, P["word_docx"].read_bytes())], [], [])
    assert cases[0].words == [] and len(un["words"]) == 1 and any("違うため外しました" in n for n in notes)


def test_new_round_after_zip_shows_draft_again(tmp_path):
    """指摘3：翌年に下書きを作り直したら「下書き済」に戻る。年度の切り替えで履歴へ移せる。"""
    st = StatusStore(tmp_path / "s.json")
    st.mark("k", "ZIP作成済", when="2026-12-01 10:00:00")
    st.mark("k", "下書き済", when="2027-11-01 10:00:00")
    assert st.stage("k") == "下書き済"
    assert st.new_round("令和8年度") == 1
    assert st.stage("k") == "未着手"
    st.mark("k", "返送済")
    import json
    data = json.loads((tmp_path / "s.json").read_text(encoding="utf-8"))
    assert "令和8年度" in data["history"] and data["rows"]["k"].get("返送日時")


def test_two_screens_do_not_erase_each_other(tmp_path):
    """指摘12：別の画面が付けた印を、自分の古い控えで消さない。CSVの式を無害化する。"""
    a, b = StatusStore(tmp_path / "s.json"), StatusStore(tmp_path / "s.json")
    a.mark("k1", "下書き済")
    b.mark("k2", "返送済")
    c = StatusStore(tmp_path / "s.json")
    assert c.stage("k1") == "下書き済" and c.stage("k2") == "返送済"
    c.set_note("k1", "=HYPERLINK(1)")
    csv_text = c.to_csv([{"事業所番号": "", "事業所名": "x"}], lambda r: "k1").decode("utf-8-sig")
    assert "'=HYPERLINK" in csv_text
    d = StatusStore(tmp_path / "t.json")
    d.load_csv(csv_text.encode("utf-8"))
    assert d.get("k1")["メモ"] == "=HYPERLINK(1)"


def test_simultaneous_401_refreshes_token_once(tmp_path):
    """指摘7：全スレッドが同時に401を受けても、トークンの取り直しは1回。"""
    gate = threading.Barrier(4)

    class F(FakeGraph):
        def request(self, method, url, headers=None, **kw):
            if (headers or {}).get("Authorization") == "Bearer tok1" and method == "PUT":
                try:
                    gate.wait(timeout=2)
                except threading.BrokenBarrierError:
                    pass
                return _Resp(401)
            return super().request(method, url, headers=headers, **kw)
    fg = F()
    calls = []

    def tok():
        calls.append(1)
        return f"tok{len(calls)}"
    paths = _docs(tmp_path, 4)
    res = G.convert_many_graph(paths, tok, "https://g/me/drive", workers=4, http_factory=fg.session, sleep=lambda s: None)
    assert all(r[1] == "" for r in res.values()), res
    assert len(calls) == 2


def test_same_file_twice_is_converted_once(tmp_path):
    """指摘9：同じファイルが2事業所に付いても1回だけ変換し、進み具合は100%に届く。"""
    fg = FakeGraph()
    p = _docs(tmp_path, 1)[0]
    seen = []
    res = G.convert_many_graph([p, p], lambda: "tok1", "https://g/me/drive", http_factory=fg.session,
                               on_done=lambda q, n, t: seen.append((n, t)))
    assert len(fg.items) == 1 and seen[-1] == (1, 1) and res[p][1] == ""
