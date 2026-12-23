"""画面確認用の材料一式を作る（竹）。リポには実データを入れず、試し材料（EGOV_SAMPLE_DIR）から手元のフォルダへ作る。

使い方: python3 tools/make_take_demo.py <出力フォルダ>
できる物:
  事業所一覧.xlsx   … 1行目＝事務所自身（試し材料）／2〜3行目＝架空の事業所（協定書なし＝状況管理の見本）
  協定書/  返送PDF/  前年ZIP/  証票/  … それぞれ画面のアップロード欄へ入れる
  事務所ツール.html … 事務所の設定（連絡先・社労士欄・提出先コード）
"""
from __future__ import annotations

import shutil
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "tests"), str(ROOT)]
import egov_sample as S  # noqa: E402
from egov import core  # noqa: E402
from excel_reader import COLUMN_MAP, EMAIL_COLUMN, OFFICE_NUMBER_COLUMN  # noqa: E402


def make_schedule(path: Path) -> None:
    """スケジュール表の見本（架空・Googleの「ダウンロード → Excel」と同じ形＝タブ「顧問先一覧」）。"""
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tests"))
    from schedule_sample import values
    wb = openpyxl.Workbook()
    wb.active.title = "使い方"
    ws = wb.create_sheet("顧問先一覧")
    for r in values():
        ws.append([int(c) if str(c).isdigit() else c for c in r])
    wb.save(path)


def main(out: Path) -> None:
    P = S.paths()
    if P is None:
        raise SystemExit("試し材料が見つかりません（EGOV_SAMPLE_DIR）")
    out.mkdir(parents=True, exist_ok=True)
    for d in ("協定書", "返送PDF", "前年ZIP", "証票"):
        (out / d).mkdir(exist_ok=True)
    z = core.read_egov_zip(P["prev_r7"].read_bytes(), P["prev_r7"].name)
    g = core.prev_general(z)
    name = core.leaf(g, "事業の名称")
    man = S.manual_from_expected(P["expected"])

    def reiwa_to_date(t):
        y, m, d = (int(x) for x in t.split("."))
        return f"{y + 2018}-{m:02d}-{d:02d}"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "36協定管理"
    for k, c in COLUMN_MAP.items():
        ws.cell(row=1, column=c, value=k)
    ws.cell(row=1, column=EMAIL_COLUMN, value="メールアドレス")
    ws.cell(row=1, column=OFFICE_NUMBER_COLUMN, value="事業所番号")
    rows = [
        {"事業所名": name, "事業主名": core.leaf(g, "使用者/氏名") or "", "事業主職名": core.leaf(g, "使用者/職名") or "",
         "事業の種類": "その他の事業", "時間外_業務の種類": "事務", "労働者数": "5",
         "協定締結日": reiwa_to_date(man["seiritsu"]), "届出作成日": reiwa_to_date(man["todokede"]),
         "労働者代表_職": man["repTitle"], "労働者代表_氏名": man["repName"], "_email": "office@example.invalid", "_no": "0001"},
        {"事業所名": "甲野商事株式会社", "事業主名": "甲野 太郎", "事業の種類": "小売業", "時間外_業務の種類": "販売", "労働者数": "12",
         "_email": "kono@example.invalid", "_no": "0002"},
        {"事業所名": "乙野工業", "事業主名": "乙野 次郎", "事業の種類": "金属製品製造業", "時間外_業務の種類": "製造", "労働者数": "30",
         "_email": "", "_no": "0003"},
    ]
    for i, r in enumerate(rows, start=2):
        for k, c in COLUMN_MAP.items():
            if k in r:
                ws.cell(row=i, column=c, value=r[k])
        ws.cell(row=i, column=EMAIL_COLUMN, value=r["_email"])
        ws.cell(row=i, column=OFFICE_NUMBER_COLUMN, value=r["_no"])
    wb.save(out / "事業所一覧.xlsx")

    shutil.copy(P["word_docx"], out / "協定書" / f"0001_{P['word_docx'].name}")
    shutil.copy(P["k36_pdf"], out / "返送PDF" / P["k36_pdf"].name)
    shutil.copy(P["prev_r7"], out / "前年ZIP" / P["prev_r7"].name)
    sname, sdata = S.shohyo_from_prev(P["prev_r7"])
    (out / "証票" / sname).write_bytes(sdata)
    shutil.copy(P["tool"], out / "事務所ツール.html")
    make_schedule(out / "スケジュール表.xlsx")
    print(f"作成: {out}")


if __name__ == "__main__":
    main(Path(sys.argv[1]) if len(sys.argv) > 1 else Path("take_demo"))
