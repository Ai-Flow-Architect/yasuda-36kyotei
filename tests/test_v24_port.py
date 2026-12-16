"""客様ツール版2.4（2026-12-16 受領）で増えた動きの移植試験。

照合の正本は tools/diff_vs_client_tool.py（客様ツールそのものをブラウザで動かし、同じ材料で出力を1項目ずつ比べる）。
ここではその結果を固定する：単体（材料不要）＋受領材料から作った協定書の変形（材料が無い環境では飛ばす）。
"""
from __future__ import annotations

import datetime as dt
import io

import pytest
from docx import Document
from PIL import Image
from pypdf import PdfReader

from egov import batch, core, img_pdf
from egov.batch import FileIn
from egov.word_reader import is_drv_text, parse_word

import egov_sample2 as S

P = S.paths()
need = pytest.mark.skipif(P is None, reason="試し材料（EGOV_SAMPLE2_DIR）が無い")
TODAY = dt.date(2026, 12, 16)
F_DRV_GEN, F_DRV_SP = "495013320934031155", "495013320934031165"


# ---------------- 単体（材料不要） ----------------
@pytest.mark.parametrize("t,exp", [("トラック運転（配送）", True), ("ドライバー", True), ("配達員", True), ("乗務員", True),
                                   ("フォークリフト運転", False), ("クレーン運転", False), ("ボイラー運転", False), ("製造担当者", False)])
def test_is_drv_text(t, exp):
    assert is_drv_text(t) is exp


def _jpg(w, h, orient=None, fmt="JPEG"):
    im = Image.new("RGB", (w, h), (200, 30, 30))
    buf = io.BytesIO()
    if orient:
        ex = Image.Exif()
        ex[0x0112] = orient
        im.save(buf, fmt, exif=ex)
    else:
        im.save(buf, fmt)
    return buf.getvalue()


def test_images_to_pdf_pages_orientation_and_order():
    # 縦長、横長、EXIFで90度回転（保存は横長だが実際は縦）、PNG
    files = [("p10.jpg", _jpg(800, 1200)), ("p2.jpg", _jpg(1200, 800)), ("p3.jpg", _jpg(1200, 800, orient=6)),
             ("p1.png", _jpg(600, 900, fmt="PNG"))]
    data, n = img_pdf.images_to_pdf(files)
    assert n == 4
    r = PdfReader(io.BytesIO(data))
    sizes = [(round(float(p.mediabox.width)), round(float(p.mediabox.height))) for p in r.pages]
    # 名前の数字順＝p1, p2, p3, p10
    assert sizes == [(595, 842), (842, 595), (595, 842), (595, 842)]
    assert img_pdf.pdf_name_of([f for f, _ in files]) == "p1.pdf"


def test_images_to_pdf_bad_image():
    with pytest.raises(ValueError, match="画像として読めません"):
        img_pdf.images_to_pdf([("x.jpg", b"not an image")])


def test_signed_with_images_groups_and_heic():
    files = [FileIn("0001_協定書_1.jpg", _jpg(800, 1200)), FileIn("0001_協定書_2.jpg", _jpg(800, 1200)),
             FileIn("0001_カレンダー.png", _jpg(1200, 800, fmt="PNG")), FileIn("0001_協定書.heic", b"x"), FileIn("0001_協定書.pdf", b"%PDF")]
    out, notes = batch.signed_with_images(files)
    names = sorted(f.name for f in out)
    assert names == ["0001_カレンダー.pdf", "0001_協定書.pdf", "0001_協定書_1.pdf"]
    assert len(PdfReader(io.BytesIO(next(f for f in out if f.name == "0001_協定書_1.pdf").data)).pages) == 2
    assert any("HEIC" in n for n in notes)


def test_pick_word_combines_separate_36_and_henkei():
    w36 = {"file": "a.docx", "effStart": [9, 1, 1], "ot": {"rows": [{"kubun": "②"}]}, "hasHenkei": False, "warn": ["x"]}
    wH = {"file": "b.docx", "effStart": [9, 1, 1], "ot": {"rows": []}, "hasHenkei": True, "henkei": {"days": 255}, "warn": ["y"]}
    W = batch.pick_word([w36, wH])
    assert W["hasHenkei"] and W["sepH"] and W["henkei"]["days"] == 255 and W["henkei"]["start"] == [9, 1, 1]
    assert W["warn"] == ["x", "1年変形協定書：y"]
    assert batch.pick_word([w36]) is w36


# ---------------- 受領材料から作る協定書の変形 ----------------
def _set_cell(cell, text):
    for p in cell.paragraphs[1:]:
        p._element.getparent().remove(p._element)
    p = cell.paragraphs[0]
    for r in p.runs[1:]:
        r._element.getparent().remove(r._element)
    if p.runs:
        p.runs[0].text = text
    else:
        p.add_run(text)


def _variant(kind) -> bytes:
    d = Document(str(P["word"]))
    sp_para = next(p for p in d.paragraphs if p.text.startswith("特別条項"))
    if kind == "no_special":
        sp_para._element.getparent().remove(sp_para._element)
    elif kind == "driver":
        _set_cell(d.tables[0].rows[4].cells[2], "トラック運転（配送）")
        sp_para.insert_paragraph_before("自動車運転者の労働時間等の改善のための基準（改善基準告示）を遵守する。")
    elif kind == "no_tables":
        for t in d.tables[:2]:
            t._element.getparent().remove(t._element)
    elif kind in ("kubun_moved", "kubun_moved_hours"):
        t = d.tables[0]
        for c in (1, 2, 4, 5, 6):
            _set_cell(t.rows[3].cells[c], t.rows[4].cells[c].text)
            _set_cell(t.rows[4].cells[c], "")
        _set_cell(t.rows[3].cells[3], "人")  # 雛形どおり両方の行に「人」だけ印刷が残る
        if kind == "kubun_moved_hours":  # 時間数も前年と違う＝「前年も今回も1行だけ」の規則でだけ対応できる
            _set_cell(t.rows[3].cells[5], "40時間")
    buf = io.BytesIO()
    d.save(buf)
    return buf.getvalue()


def _model(word_bytes, with_prev=True):
    prevs = [core.read_egov_zip(P[k].read_bytes(), P[k].name) for k in ("exp36", "expH")] if with_prev else []
    W = batch.pick_word([parse_word(word_bytes, "v.docx")])
    M = core.build_model(W, S.jig_from_expected(P["exp36"]), prevs, "", TODAY)
    core.apply_manual(M, S.manual_from_expected(P["exp36"]))
    return M, prevs


def _office(prevs):
    ct = core.learn_codes({}, prevs)
    return {"kyoku_default": "", "code_table": ct, "renrakusaki": {}, "sr": {}, "pdf_producer": "t"}


@need
def test_no_special_in_word_takes_special_from_prev_zip():
    M, _ = _model(_variant("no_special"))
    ps = core.prev_special(core.read_egov_zip(P["exp36"].read_bytes(), P["exp36"].name))
    assert M["kind"] == "特別" and M["src"]["kind"] == "前年ZIP" and M["src"]["sp"] == "前年ZIP"
    assert str(M["sp"]["m1"]) == core.leaf(ps, "一行目/一箇月/延長することができる時間数及び休日労働の時間数/法定労働時間を超える労働時間数/時間")
    assert str(M["sp"]["y1"]) == core.leaf(ps, "一行目/一年/延長することができる時間数/法定労働時間を超える時間数/時間")
    assert M["sp"]["meas"] and any("前年は特別条項付き" in n for n in M["kindNotes"])


@need
def test_driver_word_makes_driver_form_that_passes_egov_rules():
    M, prevs = _model(_variant("driver"))
    assert M["kind"] == "運転" and M["make36"] and M["ot"][0]["drv"]
    M["ot"][0]["n"] = 13
    R = core.build_all(M, S.jig_from_expected(P["exp36"]), _office(prevs), {}, TODAY, inin_pdf_fn=lambda *a: b"%PDF-1.4")
    assert not [e for e in R.E if e.startswith("e-Govチェック")], R.E
    forms = R.files["36協定"]["forms"]
    assert set(forms) == {F_DRV_GEN, F_DRV_SP}
    sp = core.parse_xml(forms[F_DRV_SP])
    assert core.leaf(sp, "自動車の運転の業務に従事する労働者/一行目/業務の種類/上段括弧なし/選択項目")
    assert "4950013320934000" in R.files["36協定"]["kousei"]


@need
def test_driver_over_960_hours_is_an_error():
    M, _ = _model(_variant("driver"))
    M["sp"]["y1"] = 961
    E, _, _ = core.law_check(M, TODAY)
    assert "特別条項（自動車運転者）の1年が960時間を超える" in E


@need
def test_no_ot_table_uses_prev_rows():
    M, _ = _model(_variant("no_tables"))
    assert M["noOtWord"] and M["make36"] and len(M["ot"]) == 1 and M["ot"][0]["prev"]
    assert len(M["hol"]) == 1 and M["hol"][0]["unit"]
    assert any("前年の届出の行" in n for n in M["kindNotes"])


@need
def test_row_in_other_kubun_still_matches_prev():
    M, _ = _model(_variant("kubun_moved"))
    assert M["ot"][0]["kubun"] == "①" and M["ot"][0]["prev"] is not None
    assert any("前年の届出では②の欄" in n for n in M["kindNotes"])


@need
def test_single_row_in_other_kubun_matches_even_if_hours_differ():
    M, _ = _model(_variant("kubun_moved_hours"))
    assert M["ot"][0]["kubun"] == "①" and M["ot"][0]["m1"] == 40
    assert M["ot"][0]["prev"] is not None and M["src"].get("ot0j") == "前年ZIP"


@need
def test_template_row_with_only_unit_mark_is_not_a_row():
    M, _ = _model(_variant("kubun_moved"))
    assert len(M["ot"]) == 1  # 空き行（「人」だけ）は数えない


@need
def test_screen_kind_change_to_driver_and_drv_rows():
    """画面の「36協定の様式」を運転に変える→特別条項の欄ができ、運転業務の行の印が付く（版2.4の様式の選択）。"""
    M, _ = _model(_variant("no_special"))
    case = batch.Case(key="9999", record={"事業所名": "x"}, words=[], prevs=[], signed=[])
    case.model = M
    vals = batch.current_values(case)
    assert vals["36協定の様式(一般/特別/運転)"] == "特別" and vals["運転業務の行(行の順 1/0)"] == "0"
    M2 = __import__("copy").deepcopy(M)
    core.apply_manual(M2, {"overrides": batch._to_overrides(M2, "kind", "自動車運転者")})
    assert M2["kind"] == "運転" and M2["src"]["kind"] == "画面"
    core.apply_manual(M2, {"overrides": batch._to_overrides(M2, "ot.*.drv", "1")})
    assert M2["ot"][0]["drv"] is True
    E, Wn, _ = core.law_check(M2, TODAY)
    assert not any("自動車運転の業務の行がありません" in w for w in Wn)


def test_16bit_png_is_not_whitened():
    im = Image.new("I;16", (100, 100))
    im.putdata([16383] * 10000)  # 25%の明るさ（灰色）
    buf = io.BytesIO()
    im.save(buf, "PNG")
    data, _ = img_pdf.images_to_pdf([("scan.png", buf.getvalue())])
    jpg = data[data.index(b"\xff\xd8"):data.index(b"\xff\xd9") + 2]
    px = Image.open(io.BytesIO(jpg)).convert("L").getpixel((50, 50))
    assert 55 <= px <= 75  # 白(255)にならない


def test_image_order_ignores_case():
    assert img_pdf.pdf_name_of(["img_10.jpg", "IMG_2.jpg"]) == "IMG_2.pdf"


def test_copies_of_past_filing_are_skipped():
    out, notes = batch.signed_with_images([FileIn("0001_受付控.jpg", _jpg(80, 120)), FileIn("0001_協定書.pdf", b"%PDF")])
    assert [f.name for f in out] == ["0001_協定書.pdf"] and any("控え" in n for n in notes)


def test_special_law_check_accepts_decimal_and_blank():
    M = {"effStart": [9, 1, 1], "effEnd": [9, 12, 31], "used": {"p36": None, "pH": None}, "dateShift": None,
         "seiritsu": "", "todokede": "", "repTitle": "", "repName": "", "sho": "x", "src": {},
         "biz": {"name": "a", "addr": "b", "zip": "1234567", "tel": "03-1234-5678", "ownerName": "c", "ownerKana": "", "addrKana": ""},
         "make36": True, "lh": "08-1-01-123456-000", "jigyo": "0117", "ot": [], "hol": [], "makeH": False, "kind": "特別",
         "sp": {"m1": "", "y1": "", "count": "", "rate": "25.5", "meas": [1], "mtext": ""}}
    E, _, I = core.law_check(M, TODAY)
    assert not any("特別条項の" in e for e in E) and "限度時間超えの割増率が25％未満" not in I
