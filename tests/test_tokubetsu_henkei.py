"""特別条項付き（様式9号の2）と1年変形（様式4号）の照合試験（2026-12-15 受領の保存ZIP）。

照合先＝客様が顧問先1社の分を提出した時の e-Gov 保存ZIP（36協定＝特別条項付き・1年変形の2つ）。
入力の Word は受領物に無いため、客様の本物の協定書Word（同じ雛形の系統）を土台に、署名済みスキャンの活字部分を写した
再現Wordを使う。スキャンで手書きの欄（労働者数・日付・労働者代表）は本物と同じく空欄＝画面で人が入れる（egov_sample2 の説明）。
材料が無い環境では照合試験は飛ばす（単体試験は常に走る）。
"""
from __future__ import annotations

import datetime as dt
import io

import pytest
from docx import Document

from egov import batch, build, core
from egov.batch import Case, FileIn
from egov.office_from_tool import office_from_tool
from egov.word_reader import parse_word

import egov_sample as S1
import egov_sample2 as S

P = S.paths()
P1 = S1.paths()
need = pytest.mark.skipif(P is None or P1 is None, reason="試し材料（EGOV_SAMPLE2_DIR / EGOV_SAMPLE_DIR）が無い")
TODAY = dt.date(2026, 12, 4)  # 届出日（協定の成立日と同じ日）
F_GEN, F_SP, F_H = "495013320677030392", "495013320677030402", "495013309667023097"
HANDWRITTEN = {"ot.0.n": 13, "hol.0.n": 13}  # スキャンで手書きの人数（画面で人が入れる値）


def _exp():
    return {"36協定": S1.read_zip_entries(P["exp36"]), "1年変形": S1.read_zip_entries(P["expH"])}


def _attach(tmp_path, exp):
    att = {}
    for key, lab, word in (("k36", "36協定", "協定書"), ("cal", "1年変形", "カレンダー"), ("shohyo", "36協定", "証票")):
        n, b = S.attach_of(exp[lab], word)
        (tmp_path / n).write_bytes(b)
        att[key] = tmp_path / n
    return att


def _jig():
    J = S.jig_from_expected(P["exp36"])
    J["監督署名"] = "古河"  # 社労夢CSVの「監督署名」欄（前年ZIPが無いため）
    return J


def _run(tmp_path, overrides):
    exp = _exp()
    manual = {**S.manual_from_expected(P["exp36"]), "overrides": overrides}
    R = build.run([P["word"]], [], _jig(), manual, _attach(tmp_path, exp), office_from_tool(P1["tool"]), TODAY)
    got = {lab: S1.read_zip_entries(next(v for k, v in R.zips.items() if lab in k)) for lab in ("36協定", "1年変形")}
    return R, got, exp


def _leaves(xml: bytes):
    t = core.parse_xml(xml)
    return {"/".join(p.tag for p in reversed([e, *e.iterancestors()])): (e.text or "") for e in t.iter() if len(e) == 0}


def _diff(a: bytes, b: bytes):
    la, lb = _leaves(a), _leaves(b)
    return sorted(p.split("/", 2)[-1] for p in set(la) | set(lb) if la.get(p) != lb.get(p))


def _assert_same(got, exp, allow=None):
    """様式XMLは末尾の改行1つを除いて一致（提出物は e-Gov で保存し直したZIP＝XMLとしては同一）。allow＝差があってよい欄（様式ID→欄の接頭語）。"""
    for lab in ("36協定", "1年変形"):
        assert sorted(got[lab]) == sorted(exp[lab]), f"{lab}：ZIPの中のファイル構成が違う"
        for k, v in exp[lab].items():
            if k.endswith("提出代行証明書.pdf"):
                continue  # 書体の違い（寸法は test_egov_zip で確認）
            if k.endswith("_01.xml"):
                d = _diff(v, got[lab][k])
                ok = [p for p in d if allow and any(p.startswith(a) for a in allow.get(k.split("/")[-1][:18], ()))]
                assert d == ok, f"{lab}：{k} {sorted(set(d) - set(ok))}"
                if not d:
                    assert got[lab][k].rstrip(b"\n") == v.rstrip(b"\n"), f"{lab}：{k} 書式の違い"
            else:
                assert got[lab][k] == v, f"{lab}：不一致 {k}"


@need
def test_same_content_when_prev_values_and_handwritten_counts_given(tmp_path):
    """前年ZIPから写す値と手書きの人数を同じく入れれば、様式XML3枚・kousei.xml 2つ・添付は提出物と同じ中身になる。"""
    R, got, exp = _run(tmp_path, {**S.prev_values_from_expected(P["exp36"], P["expH"]), **HANDWRITTEN})
    assert not [e for e in R.E if e.startswith("e-Govチェック")], R.E
    assert R.E == [], R.E
    _assert_same(got, exp)
    sp = next(k for k in exp["36協定"] if k.endswith(f"{F_SP}_01.xml"))
    assert got["36協定"][sp] == exp["36協定"][sp], "特別条項の2枚目は末尾まで1バイトも違わない"


@need
def test_handwritten_counts_are_blank_and_flagged(tmp_path):
    """本物の協定書は人数が手書き＝Wordでは空欄。届に空で出さないよう、時間外・休日の両方をエラーで知らせる。"""
    W = parse_word(P["word"].read_bytes(), P["word"].name)
    assert W["ot"]["rows"][0]["n"] is None and W["hol"][0]["n"] is None
    R, got, exp = _run(tmp_path, S.prev_values_from_expected(P["exp36"], P["expH"]))
    assert "時間外1行目の労働者数が未入力" in R.E and "休日労働1行目の労働者数が未入力" in R.E, R.E
    _assert_same(got, exp, allow={F_GEN: ("休日労働1/労働者数", "時間外労働/"), F_SP: ("一行目/労働者数",)})


@need
def test_screen_path_without_prev_zip(tmp_path):
    """画面の経路（確認表に値を入れてZIPを作る）・前年ZIPなし：人が入れるのは表の欄だけ。
    該当労働者数は入れた人数から推定。違いが残るのは前年ZIPにしか無い「旧協定」の欄だけ（e-Gov の必須ではない）。"""
    exp = _exp()
    att = _attach(tmp_path, exp)
    office = office_from_tool(P1["tool"])
    J = _jig()
    case = Case(key="x", record={"事業所番号": "0001", "事業所名": J["事業所名"]},
                words=[FileIn(P["word"].name, P["word"].read_bytes())],
                signed=[FileIn(att[k].name, att[k].read_bytes()) for k in ("k36", "cal")])
    batch.prepare(case, office, TODAY, jig_all=[J])
    assert case.model is not None, case.problems
    v = batch.current_values(case)
    assert v["時間外の人数(行の順)"] == "" and v["休日の人数(行の順)"] == ""
    m = S.manual_from_expected(P["exp36"])
    pv = S.prev_values_from_expected(P["exp36"], P["expH"])
    edits = {"成立日": m["seiritsu"], "届出日": m["todokede"], "労働者代表の職名": m["repTitle"], "労働者代表の氏名": m["repName"],
             "選出方法": m["senshutsu"], "時間外の人数(行の順)": "13", "休日の人数(行の順)": "13",
             "労働保険番号": pv["lh"], "事業の種類(番号)": pv["jigyo"], "健康福祉措置(番号)": "4,6,7",
             "1年変形の事業の種類": pv["h.jigyoText"], "1年変形の常時使用する労働者数": pv["h.joji"]}
    shohyo = FileIn(att["shohyo"].name, att["shohyo"].read_bytes())
    R = batch.build(case, office, shohyo, TODAY, edits=edits, jig_all=[J])
    assert R.E == [], R.E
    assert R.model["h"]["gaito"] == "13" and R.model["src"]["hgaito"] == "推定"
    got = {lab: S1.read_zip_entries(next(v for k, v in R.zips.items() if lab in k)) for lab in ("36協定", "1年変形")}
    _assert_same(got, exp, allow={F_H: ("旧協定の",)})
    d_h = _diff(*(x[next(k for k in exp["1年変形"] if k.endswith(f"{F_H}_01.xml"))] for x in (exp["1年変形"], got["1年変形"])))
    assert d_h and all(p.startswith("旧協定の") for p in d_h), d_h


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


# ---------------- 画面で入れる欄（12/15 追加）の単体 ----------------
def _model_for_edit():
    data = _docx(HEAD + ["1日の所定労働時間は8時間とする。",
                         [["", "時間外労働をさせる必要のある具体的事由", "業務の種類", "労働者数", "1日", "1ヶ月", "1年", "期間"],
                          ["②1年単位の変形労働時間制により労働する労働者", "受注の集中", "製造", "　人", "3時間", "42時間", "320時間", ""],
                          ["②", "臨時の業務", "検査", "　人", "2時間", "30時間", "300時間", ""]]])
    return core.build_model(parse_word(data, "x.docx"), {"事業所名": "甲野工業"}, [], "", TODAY)


def test_unit_screen_counts_by_row_order():
    M = _model_for_edit()
    assert batch._get(M, "ot.*.n") == ","
    ov = batch._to_overrides(M, "ot.*.n", "13、5")
    assert ov == {"ot.0.n": 13, "ot.1.n": 5}
    assert batch._to_overrides(M, "ot.*.n", ",5") == {"ot.1.n": 5}, "空けた行は触らない"
    assert batch._to_overrides(M, "ot.*.n", "1,2,3") == {"ot.0.n": 1, "ot.1.n": 2}, "行より多い数は捨てる"
    core.apply_manual(M, {"overrides": ov})
    assert batch._get(M, "ot.*.n") == "13,5"
    assert (M["h"]["gaito"], M["src"]["hgaito"]) == ("18", "推定"), "人数を入れた後に該当労働者数を推定"


def test_unit_screen_measures_and_missing_sections():
    M = _model_for_edit()
    assert M["sp"] is None
    assert batch._to_overrides(M, "sp.meas", "4,6,7") == {}, "特別条項なしの協定書では措置を触らない"
    M["sp"] = {"meas": []}
    assert batch._to_overrides(M, "sp.meas", "7、4，6 99") == {"sp.meas": [4, 6, 7]}, "範囲外の番号は捨て、並べ替える"
    M["sp"]["meas"] = [4, 6, 7]
    assert batch._get(M, "sp.meas") == "4,6,7"
    del M["h"]
    assert batch._to_overrides(M, "h.joji", "13") == {}, "1年変形なしの協定書では1年変形の欄を触らない"


# ---------------- 12/15 検査役の指摘（R-261215-68〜）の再発防止 ----------------
def test_unit_holiday_count_falls_back_to_overtime_row():
    """休日の人数が空でも、同じ行の時間外の人数があれば止めない（書き出しと同じ判定）。両方空の時だけ止める。"""
    M = _model_for_edit()
    M["hol"] = [{**(M["hol"][0] if M["hol"] else {}), "n": None, "jiyu": "受注の集中", "gyomu": "製造"}]
    M["ot"][0]["n"] = 5
    assert core.hol_count(M, 0) == 5
    assert not [e for e in core.law_check(M, TODAY)[0] if "休日労働1行目の労働者数" in e]
    M["ot"][0]["n"] = None
    assert core.hol_count(M, 0) == ''
    assert [e for e in core.law_check(M, TODAY)[0] if "休日労働1行目の労働者数" in e]


def test_unit_measures_out_of_range_only_does_not_clear():
    M = _model_for_edit()
    M["sp"] = {"meas": [4]}
    assert batch._to_overrides(M, "sp.meas", "11") == {}, "範囲外だけの入力で措置を空にしない"


def test_unit_gaito_estimate_follows_later_counts_and_screen_marks():
    M = _model_for_edit()
    core.apply_manual(M, {"overrides": {"ot.0.n": 3}})
    assert (M["h"]["gaito"], M["src"]["hgaito"]) == ("3", "推定")
    core.apply_manual(M, {"overrides": {"ot.1.n": 4}})
    assert M["h"]["gaito"] == "7", "推定は人数が増えたら計算し直す"
    core.apply_manual(M, {"overrides": {"h.gaito": "6"}})
    assert (M["h"]["gaito"], M["src"]["hgaito"]) == ("6", "画面"), "人が入れた値は推定で上書きしない"
    core.apply_manual(M, {"overrides": {"ot.0.n": 10}})
    assert M["h"]["gaito"] == "6"


def test_unit_jigyo_code_must_be_in_list():
    M = _model_for_edit()
    M["jigyo"] = "3"
    assert [e for e in core.law_check(M, TODAY)[0] if "番号の一覧にありません" in e]
    M["jigyo"] = "0117"
    assert not [e for e in core.law_check(M, TODAY)[0] if "番号の一覧にありません" in e]
