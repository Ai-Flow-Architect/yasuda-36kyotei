"""e-Gov読込用ZIP作成（試作）の試験。

照合先＝客様ツール（版2.0）が客様事務所自身の分で作った R8 の e-Gov読込用ZIP。
材料が無い環境では照合試験は飛ばす（単体試験は常に走る）。
"""
from __future__ import annotations

import datetime as dt
import io
import zipfile
import zlib
import re

import pytest

from egov import build, core
from egov.bridge_old_tool import jig_from_excel, manual_from_excel
from egov.inin_pdf import make_inin_pdf
from egov.office_from_tool import office_from_tool
from egov.textutil import add_year_minus_day, parse_r, zen, zen_kana

import egov_sample as S

P = S.paths()
need_sample = pytest.mark.skipif(P is None, reason="試し材料（EGOV_SAMPLE_DIR）が無い")
TODAY = dt.date(2026, 12, 1)  # 客様ツールでR8のZIPを作った日


def _build(tmp_path, word_key="word_docx", overrides=None):
    sname, sdata = S.shohyo_from_prev(P["prev_r7"])
    (tmp_path / sname).write_bytes(sdata)
    manual = S.manual_from_expected(P["expected"])
    if overrides:
        manual["overrides"] = overrides
    return build.run([P[word_key]], [P["prev_r7"]], S.jig_from_prev(P["prev_r7"]), manual,
                     {"k36": P["k36_pdf"], "shohyo": tmp_path / sname}, office_from_tool(P["tool"]), TODAY)


def _xml_diff_tags(a: bytes, b: bytes):
    """値が違う末端要素のパス一覧。"""
    ta, tb = core.parse_xml(a), core.parse_xml(b)
    ea, eb = list(ta.iter()), list(tb.iter())
    assert [e.tag for e in ea] == [e.tag for e in eb], "要素の並びが違う"
    out = []
    for x, y in zip(ea, eb):
        if len(x) == 0 and (x.text or "") != (y.text or ""):
            chain = [p.tag for p in [x, *x.iterancestors()] if not (p.tag.startswith("A-") or p.tag == "DataRoot")]
            out.append("/".join(reversed(chain[:3])))
    return out


@need_sample
def test_exact_match_when_same_inputs(tmp_path):
    """(b) 客様が画面で直した値・CSVの値を同じく渡せば、様式XML・kousei.xml は1バイトも違わない。"""
    R = _build(tmp_path, overrides=S.screen_edits_from_expected(P["expected"]))
    assert R.E == []
    got = S.read_zip_entries(next(iter(R.zips.values())))
    exp = S.read_zip_entries(P["expected"])
    assert sorted(got) == sorted(exp), "ZIPの中のファイル構成が違う"
    for k in exp:
        if k.endswith("提出代行証明書.pdf"):
            continue  # 画像PDF：別の試験で確認
        assert got[k] == exp[k], f"不一致: {k}"


@need_sample
def test_raw_inputs_differ_only_in_explained_fields(tmp_path):
    """(a) 入力そのままの差分は5項目だけで、すべて理由がある（画面での手直し2・CSVにしか無い値3）。"""
    R = _build(tmp_path)
    got = S.read_zip_entries(next(iter(R.zips.values())))
    exp = S.read_zip_entries(P["expected"])
    fk = next(k for k in exp if k.endswith("_01.xml"))
    kk = next(k for k in exp if k.endswith("kousei.xml"))
    assert _xml_diff_tags(exp[fk], got[fk]) == ["事業の所在地/電話/加入者番号", "休日労働1/所定休日/選択項目"]
    assert _xml_diff_tags(exp[kk], got[kk]) == ["申請者連絡先情報/申請者情報/氏名フリガナ", "申請者連絡先情報/申請者情報/住所フリガナ",
                                                "申請者連絡先情報/申請者情報/電話番号"]
    assert any("氏名フリガナ" in w for w in R.W), "フリガナ欠落の注意が出ること"


@need_sample
def test_old_doc_agreement_is_shifted_one_year(tmp_path):
    """前年の .doc 協定書（R7の日付）を入れても、1年進めて同じR8の届出になり、注意が出る。"""
    R = _build(tmp_path, "word_doc", overrides=S.screen_edits_from_expected(P["expected"]))
    assert R.model["dateShift"]["n"] == 1
    assert any("古い日付を1年進めた" in w for w in R.W)
    got = S.read_zip_entries(next(iter(R.zips.values())))
    exp = S.read_zip_entries(P["expected"])
    fk = next(k for k in exp if k.endswith("_01.xml"))
    assert got[fk] == exp[fk]


@need_sample
def test_inin_pdf_same_layout(tmp_path):
    """委任状PDF：同じ寸法(1654×2339・200dpi)・同じ構成の画像PDF。書体の違いで画素は一致しない。"""
    R = _build(tmp_path)
    got = S.read_zip_entries(next(iter(R.zips.values())))
    exp = S.read_zip_entries(P["expected"])
    k = next(k for k in exp if k.endswith("提出代行証明書.pdf"))

    def info(pdf):
        m = re.search(rb"/Width (\d+) /Height (\d+).*?/Length (\d+) >>\nstream\n", pdf, re.S)
        w, h, n = map(int, m.groups())
        px = zlib.decompress(pdf[m.end():m.end() + n])
        rows = [i for i in range(h) if min(px[i * w:(i + 1) * w]) < 128]  # 黒い画素がある行
        return w, h, len(px), rows, pdf.count(b" obj\n")
    we, he, ne, re_, oe = info(exp[k])
    wg, hg, ng, rg, og = info(got[k])
    assert (we, he, ne, oe) == (wg, hg, ng, og)
    # 罫線・文字の行位置が近いこと（黒い行の集合の一致率）
    near = sum(1 for r in re_ if any(abs(r - x) <= 6 for x in rg[max(0, 0):])) / len(re_)
    assert near > 0.9, f"行位置の一致率 {near:.2f}"


@need_sample
def test_egov_check_rejects_bad_value(tmp_path):
    """e-Govの入力ルール違反（労働保険番号の桁不足）はZIPを作らずエラーにする。"""
    R = _build(tmp_path, overrides={**S.screen_edits_from_expected(P["expected"]), "lh": "08-3-04-93625-001"})
    assert not R.zips
    assert any(e.startswith("e-Govチェック") and "労働保険番号/枝番号" in e for e in R.E), R.E
    assert any("14桁" in e for e in R.E), "法令側の桁数チェックも出ること"


@need_sample
def test_swap_inputs_change_only_those_fields(tmp_path):
    """循環でないことの確認：人の入力を架空値に替えると、変わるのはその欄だけ（他は当方の計算のまま一致）。"""
    sname, sdata = S.shohyo_from_prev(P["prev_r7"])
    (tmp_path / sname).write_bytes(sdata)
    manual = {"seiritsu": "8.11.1", "todokede": "8.11.2", "repTitle": "係長", "repName": "甲野花子", "senshutsu": "1",
              "overrides": {**S.screen_edits_from_expected(P["expected"]), "biz.tel": "029-000-0000"}}
    R = build.run([P["word_docx"]], [P["prev_r7"]], S.jig_from_prev(P["prev_r7"]), manual,
                  {"k36": P["k36_pdf"], "shohyo": tmp_path / sname}, office_from_tool(P["tool"]), TODAY)
    got = S.read_zip_entries(next(iter(R.zips.values())))
    exp = S.read_zip_entries(P["expected"])
    fk = next(k for k in exp if k.endswith("_01.xml"))
    diff = set(_xml_diff_tags(exp[fk], got[fk]))
    allowed = {"協定の成立年月日/日", "協定の成立年月日/月", "届出年月日/日", "届出年月日/月", "労働者の過半数を代表する者/職名",
               "労働者の過半数を代表する者/氏名", "協定の当事者の選出方法/選択項目", "事業の所在地/電話/市内局番", "事業の所在地/電話/加入者番号",
               "事業の所在地/電話/市外局番"}
    assert diff and diff <= allowed, diff - allowed
    assert "労働者の過半数を代表する者/氏名" in diff


@need_sample
def test_inference_without_prev_zip_matches_client(tmp_path):
    """前年ZIPなし＝当方の推定ルールだけで、協定書の文章から事由・業務・所定休日の区分を出す。客様の届出値と一致するか。"""
    from egov.word_reader import parse_word
    Wd = parse_word(P["word_docx"].read_bytes(), str(P["word_docx"]))
    M = core.build_model(Wd, S.jig_from_prev(P["prev_r7"]), [], "茨城労働局", TODAY)
    exp = core.parse_xml(next(v for k, v in S.read_zip_entries(P["expected"]).items() if k.endswith("_01.xml")))
    b = "時間外労働/下記2に該当しない労働者1"
    assert (M["ot"][0]["jiyu"], M["ot"][0]["gyomu"]) == (core.leaf(exp, f"{b}/時間外労働をさせる必要のある具体的事由/選択項目"),
                                                       core.leaf(exp, f"{b}/業務の種類/上段括弧なし/選択項目"))
    h = M["hol"][0]
    assert (h["jiyu"], h["gyomu"], h["kyujitsu"]) == (core.leaf(exp, "休日労働1/休日労働をさせる必要のある具体的事由/選択項目"),
                                                    core.leaf(exp, "休日労働1/業務の種類/上段括弧なし/選択項目"),
                                                    core.leaf(exp, "休日労働1/所定休日/選択項目"))
    assert M["src"]["ot0j"] == "推定"


# ---------------- 単体試験（材料なしで走る） ----------------
def test_other_client_warning():
    jig = [{"事業所名": "株式会社乙野商店"}, {"事業所名": "丙野工業"}]
    assert core.other_client_in("乙野商店_R8_36協定書.pdf", "丙野工業", jig) == "株式会社乙野商店"
    assert core.other_client_in("丙野工業_R8_36協定書.pdf", "丙野工業", jig) is None


def test_egov_check_counts_like_js():
    """𠮷（UTF-16で2文字）41個＝JSでは82文字 → 事業の名称の上限80文字を超えるとして弾く（客様ツールと同じ判定）。"""
    pid, fid = "4950013320681000", "495013320681030430"
    F = core.Form((core.TEMPLATES / pid / f"{fid}_01.xml").read_bytes())
    F.set("事業の名称", "𠮷" * 41)
    assert any("事業の名称" in e and "82文字" in e for e in core.egov_check(F, pid, fid))
    F.set("事業の名称", "𠮷" * 40)
    assert not any("事業の名称" in e and "文字以内" in e for e in core.egov_check(F, pid, fid))

def test_textutil():
    assert zen("08-3") == "０８－３"
    assert zen_kana("ﾔｽﾀﾞ ｹﾝｲﾁ", True) == "ヤスダ　ケンイチ".replace("　", "　")
    assert parse_r("8.11.19") == [8, 11, 19]
    assert parse_r("2026-11-19") == [8, 11, 19]
    assert add_year_minus_day([8, 12, 11]) == [9, 12, 10]
    assert add_year_minus_day([10, 2, 29]) == [11, 2, 28]


def test_safe_name():
    assert core.safe_name("協定書 2026.PDF") == "協定書2026.pdf"
    assert core.safe_name("kousei.pdf") == "添付_kousei.pdf"
    assert core.safe_name("a#b.pdf") == "a_b.pdf"


def test_bridge_old_excel_row():
    rec = {"協定締結日": dt.datetime(2026, 11, 19), "届出作成日": "令和8年11月20日", "労働者代表_職": "事務員",
           "労働者代表_氏名": "甲野花子", "事業所名": "乙野商店", "事業主職名": "代表", "届出_事業主名": "乙野一郎",
           "所轄労基署": "土浦労働基準監督署", "電話番号": "029-000-0000"}
    assert manual_from_excel(rec) == {"seiritsu": "8.11.19", "todokede": "8.11.20", "repTitle": "事務員", "repName": "甲野花子"}
    J = jig_from_excel(rec)
    assert J["監督署名"] == "土浦" and J["事業主名"] == "乙野一郎"


def test_make_zip_readable():
    from egov.zipio import make_zip
    data = make_zip([("r/", None), ("r/日本語.txt", "あ".encode())])
    z = zipfile.ZipFile(io.BytesIO(data))
    assert z.testzip() is None
    assert z.read("r/日本語.txt") == "あ".encode()


def test_inin_pdf_standalone():
    office = {"sr": {"addr": "東京都千代田区１", "office": "甲野事務所", "name": "代表社員　甲野　太郎", "reg": "00000000", "signName": "甲野　太郎"}}
    pdf = make_inin_pdf({"事業所名": "乙野商店", "事業所所在地1": "東京都", "事業主役職名": "代表", "事業主名": "乙野一郎"}, [8, 11, 19], office)
    assert pdf.startswith(b"%PDF-1.4") and pdf.rstrip().endswith(b"%%EOF")
