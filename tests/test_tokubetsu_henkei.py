"""特別条項付き（様式9号の2）と1年変形（様式4号）の照合試験（2026-12-15 受領の保存ZIP）。

照合先＝客様が顧問先1社の分を提出した時の e-Gov 保存ZIP（36協定＝特別条項付き・1年変形の2つ）。
入力の Word は受領物に無いため、署名済みスキャンの文面と表をそのまま写した再現Wordを使う（egov_sample2 の説明）。
材料が無い環境では照合試験は飛ばす（単体試験は常に走る）。
"""
from __future__ import annotations

import datetime as dt
import io

import pytest
from docx import Document

from egov import build, core
from egov.office_from_tool import office_from_tool
from egov.word_reader import parse_word

import egov_sample as S1
import egov_sample2 as S

P = S.paths()
P1 = S1.paths()
need = pytest.mark.skipif(P is None or P1 is None, reason="試し材料（EGOV_SAMPLE2_DIR / EGOV_SAMPLE_DIR）が無い")
TODAY = dt.date(2026, 12, 4)  # 届出日（協定の成立日と同じ日）
F_GEN, F_SP, F_H = "495013320677030392", "495013320677030402", "495013309667023097"


def _run(tmp_path, with_prev_values: bool):
    e36, eH = S1.read_zip_entries(P["exp36"]), S1.read_zip_entries(P["expH"])
    att = {}
    for key, ents, word in (("k36", e36, "協定書"), ("cal", eH, "カレンダー"), ("shohyo", e36, "証票")):
        n, b = S.attach_of(ents, word)
        (tmp_path / n).write_bytes(b)
        att[key] = tmp_path / n
    J = S.jig_from_expected(P["exp36"])
    J["監督署名"] = "古河"  # 社労夢CSVの「監督署名」欄（前年ZIPが無いため）
    manual = S.manual_from_expected(P["exp36"])
    if with_prev_values:
        manual["overrides"] = S.prev_values_from_expected(P["exp36"], P["expH"])
    R = build.run([P["word"]], [], J, manual, att, office_from_tool(P1["tool"]), TODAY)
    got = {lab: S1.read_zip_entries(next(v for k, v in R.zips.items() if lab in k)) for lab in ("36協定", "1年変形")}
    return R, got, {"36協定": e36, "1年変形": eH}


def _leaves(xml: bytes):
    t = core.parse_xml(xml)
    return {"/".join(p.tag for p in reversed([e, *e.iterancestors()])): (e.text or "") for e in t.iter() if len(e) == 0}


def _diff(a: bytes, b: bytes):
    la, lb = _leaves(a), _leaves(b)
    return sorted(p.split("/", 2)[-1] for p in set(la) | set(lb) if la.get(p) != lb.get(p))


@need
def test_same_content_when_prev_values_given(tmp_path):
    """前年ZIPから写す値を同じく渡せば、様式XML3枚・kousei.xml 2つ・添付は提出物と同じ中身になる。

    違いは①様式XMLの末尾の改行1つ（提出物は e-Gov で保存し直したZIP＝客様ツールは末尾に改行を付けない。XMLとしては同一）
    ②委任状PDF（書体の違い・別の試験で寸法を確認済み）だけ。
    """
    R, got, exp = _run(tmp_path, True)
    assert not [e for e in R.E if e.startswith("e-Govチェック")], R.E
    for lab in ("36協定", "1年変形"):
        assert sorted(got[lab]) == sorted(exp[lab]), f"{lab}：ZIPの中のファイル構成が違う"
        for k, v in exp[lab].items():
            if k.endswith("提出代行証明書.pdf"):
                continue
            if k.endswith("_01.xml"):
                assert got[lab][k].rstrip(b"\n") == v.rstrip(b"\n"), f"{lab}：{k} {_diff(v, got[lab][k])}"
            else:
                assert got[lab][k] == v, f"{lab}：不一致 {k}"
    # 特別条項の2枚目と kousei.xml は末尾まで1バイトも違わない
    sp = next(k for k in exp["36協定"] if k.endswith(f"{F_SP}_01.xml"))
    assert got["36協定"][sp] == exp["36協定"][sp]


@need
def test_without_prev_only_prev_fields_are_blank(tmp_path):
    """前年ZIPが無い時に空くのは、前年ZIPにしか無い欄だけ（協定書から読む欄は全部一致）。画面のエラーで知らせる。"""
    R, got, exp = _run(tmp_path, False)
    k = lambda lab, fid: next(x for x in exp[lab] if x.endswith(f"{fid}_01.xml"))  # noqa: E731
    d_gen = _diff(exp["36協定"][k("36協定", F_GEN)], got["36協定"][k("36協定", F_GEN)])
    d_sp = _diff(exp["36協定"][k("36協定", F_SP)], got["36協定"][k("36協定", F_SP)])
    d_h = _diff(exp["1年変形"][k("1年変形", F_H)], got["1年変形"][k("1年変形", F_H)])
    assert all(p.startswith(("労働保険番号/", "事業の種類/")) for p in d_gen) and d_gen, d_gen
    assert all("健康及び福祉を確保するための措置/チェックボックス" in p for p in d_sp) and len(d_sp) == 3, d_sp
    assert all(p.startswith(("旧協定の", "事業の種類", "常時使用する労働者数")) for p in d_h), d_h
    assert "該当労働者数" not in d_h, "該当労働者数は協定書の②の人数から推定して一致すること"
    for msg in ("労働保険番号が未入力", "事業の種類が未選択", "健康福祉確保措置が未選択"):
        assert msg in R.E, R.E


@need
def test_henkei_days_and_average_from_monthly_hours():
    """1年変形：日数の行が空で「時間(7.5h／月)」だけの表から、総労働日数255日・週平均36時間40分を出す（提出物と同じ）。"""
    W = parse_word(P["word"].read_bytes(), P["word"].name)
    H = W["henkei"]
    assert H["daily"] == [7, 30]
    assert H["tableHours"] == 1912.5
    assert H["days"] == 255 and H["daysFromHours"]
    M = core.build_model(W, S.jig_from_expected(P["exp36"]), [], "", TODAY)
    assert (M["h"]["avgH"], M["h"]["avgM"]) == (36, 40)
    assert M["src"]["hdays"] == "推定"
    assert W["sp"]["mtext"] == [], "1年変形の章の対象外の人の列挙を健康福祉措置として拾わない"


# ---------------- 単体（材料なしで常に走る） ----------------
def _docx(paras_and_tables) -> bytes:
    d = Document()
    for x in paras_and_tables:
        if isinstance(x, str):
            d.add_paragraph(x)
        else:
            t = d.add_table(rows=len(x), cols=max(len(r) for r in x))
            for i, r in enumerate(x):
                for j, v in enumerate(r):
                    t.cell(i, j).text = v
    b = io.BytesIO()
    d.save(b)
    return b.getvalue()


HEAD = ["時間外労働及び休日労働及び1年単位の変形労働時間に関する協定書", "第１６条　本協定の有効期間は、令和9年1月1日から1年間とする。"]


def test_unit_monthly_table_days_hours_heads_with_decimals():
    data = _docx(HEAD + ["第１３条　変形対象期間における労働時間は、7時間30分時間とする。",
                         [["2027年"] + [f"2027年{m}月" for m in range(1, 13)], ["日数"] + [""] * 12,
                          ["時間(7.5h／月)"] + ["150", "150", "180", "172.5", "157.5", "165", "157.5", "142.5", "150", "172.5", "165", "150"]]])
    H = parse_word(data, "x.docx")["henkei"]
    assert H["tableHours"] == 1912.5 and H["days"] == 255 and H["daysFromHours"]


def test_unit_old_style_table_unchanged():
    """従来の型（所定労働日数／所定労働時間・整数）は今までどおり。日数は表の値を使い、推定の印は付かない。"""
    data = _docx(HEAD + ["1日の所定労働時間は8時間とする。",
                         [["", "1月", "2月", "3月"], ["所定労働日数", "20日", "19日", "21日"], ["所定労働時間", "160時間", "152時間", "168時間"]]])
    H = parse_word(data, "x.docx")["henkei"]
    assert (H["tableDays"], H["days"], H["tableHours"]) == (60, 60, 480)
    assert isinstance(H["tableHours"], int) and not H.get("daysFromHours")


def test_unit_hours_not_divisible_warns_and_leaves_days_blank():
    data = _docx(HEAD + ["1日の所定労働時間は7時間30分とする。",
                         [["", "1月", "2月", "3月"], ["日数", "", "", ""], ["時間", "150", "150", "151"]]])
    W = parse_word(data, "x.docx")
    assert not W["henkei"].get("days")
    assert any("割り切れず" in w for w in W["warn"]), W["warn"]


def test_unit_time_table_is_not_monthly():
    """始業・終業・休憩の表（月の見出しが無い）は月別の表として読まない。"""
    data = _docx(HEAD + ["1日の所定労働時間は7時間30分とする。", [["始業", "終業", "休憩"], ["8時00分", "17時00分", "12時00分より13時00分まで"]]])
    H = parse_word(data, "x.docx")["henkei"]
    assert "tableHours" not in H and not H.get("days")


SP = "第７条　特別条項として、労使の協議を経て1か月60時間、1年間を通じて720時間まで延長することができる。回数は6回までとする。割増賃金率は25%とする。"


def test_unit_special_measures_stop_at_next_chapter():
    data = _docx(HEAD + [SP, "第2章　1年変形制について", "(1)　妊産婦で適用除外のあった者", "(2)　育児又は介護を行う者"])
    sp = parse_word(data, "x.docx")["sp"]
    assert sp["mtext"] == [] and sp["measures"] == []


def test_unit_special_measures_in_following_article_still_read():
    """措置が次の条（健康・福祉・措置の語を含む）に列挙されている型は今までどおり読む。"""
    data = _docx(HEAD + [SP, "第８条　健康及び福祉を確保するための措置として次のとおり行う。", "(1)　医師による面接指導", "(2)　年休の取得促進",
                         "第９条　その他"])
    sp = parse_word(data, "x.docx")["sp"]
    assert sp["measures"] == [1, 6] and len(sp["mtext"]) == 2


# ---------------- 検査役の指摘（2026-12-15）の再発防止 ----------------
MONTHS = [f"{m}月" for m in range(1, 13)]


def test_unit_total_column_not_double_counted():
    """指摘1：月別の表に「合計」の列があっても2倍にしない（新型・旧型とも）。"""
    new = _docx(HEAD + ["1日の所定労働時間は7時間30分とする。",
                        [["月"] + MONTHS + ["合計"], ["日数"] + ["20"] * 12 + ["240"], ["時間(7.5h／月)"] + ["150"] * 12 + ["1800"]]])
    H = parse_word(new, "x.docx")["henkei"]
    assert (H["tableDays"], H["tableHours"]) == (240, 1800)
    old = _docx(HEAD + ["1日の所定労働時間は8時間とする。",
                        [[""] + MONTHS + ["年間合計"], ["所定労働日数"] + ["20"] * 12 + ["240"], ["所定労働時間"] + ["160"] * 12 + ["1920"]]])
    H = parse_word(old, "x.docx")["henkei"]
    assert (H["tableDays"], H["tableHours"]) == (240, 1920)


def test_unit_overtime_monthly_table_not_taken_as_henkei():
    """指摘2：「時間外労働」の月別の表を1年変形の表として読まない。"""
    data = _docx(HEAD + ["1日の所定労働時間は7時間30分とする。", [["区分"] + MONTHS, ["時間外労働"] + ["45"] * 12]])
    H = parse_word(data, "x.docx")["henkei"]
    assert "tableHours" not in H and not H.get("days")


def test_unit_old_style_ignores_other_rows():
    """指摘3：旧型の表は「所定労働日数／所定労働時間」の行だけを足す（「労働時間」の行を混ぜない）。"""
    data = _docx(HEAD + ["1日の所定労働時間は8時間とする。",
                         [[""] + MONTHS, ["所定労働日数"] + ["20"] * 12, ["所定労働時間"] + ["160"] * 12, ["労働時間"] + ["1"] * 12]])
    H = parse_word(data, "x.docx")["henkei"]
    assert H["tableHours"] == 1920


def test_unit_measures_under_article_without_keyword_are_read():
    """指摘4：「第9条（面接指導）」のように措置の語を含まない条の下の列挙も読む。"""
    data = _docx(HEAD + [SP, "第９条（面接指導）", "(1)　医師による面接指導", "(2)　代償休日の付与", "第１０条　その他"])
    sp = parse_word(data, "x.docx")["sp"]
    assert sp["measures"] == [1, 4]


def test_unit_gaito_estimate_only_without_prev():
    """指摘5・6：前年ZIPが無い時だけ②の人数で推定（印は推定）。前年ZIPありの時は core の ph is None の条件で上書きしない。"""
    data = _docx(HEAD + ["1日の所定労働時間は8時間とする。",
                         [["", "時間外労働をさせる必要のある具体的事由", "業務の種類", "労働者数", "1日", "1ヶ月", "1年", "期間"],
                          ["②1年単位の変形労働時間制により労働する労働者", "受注の集中", "製造", "5人", "3時間", "42時間", "320時間", ""]]])
    W = parse_word(data, "x.docx")
    M = core.build_model(W, {"事業所名": "甲野工業"}, [], "", TODAY)
    assert (M["h"]["gaito"], M["src"]["hgaito"]) == ("5", "推定")


def test_unit_overtime_row_in_monthly_table_not_added():
    """指摘2の続き：日数の行がある表でも「時間外労働」の行は時間に足さない。"""
    data = _docx(HEAD + ["1日の所定労働時間は7時間30分とする。",
                         [["月"] + MONTHS, ["日数"] + ["20"] * 12, ["時間"] + ["150"] * 12, ["時間外労働"] + ["45"] * 12]])
    H = parse_word(data, "x.docx")["henkei"]
    assert (H["tableDays"], H["tableHours"]) == (240, 1800)
