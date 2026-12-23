"""画面の通し確認（竹）：Streamlit を立ち上げ、ブラウザで 事業所一覧 → e-Gov ZIP → 状況管理 → 送付 を操作する。

使い方: python3 tools/e2e_take.py <make_take_demo.py の出力フォルダ> <スクショ置き場>
"""
from __future__ import annotations

import io
import os
import re
import subprocess
import sys
import tempfile
import time
import urllib.request
import zipfile
from pathlib import Path

from playwright.sync_api import expect, sync_playwright

ROOT = Path(__file__).resolve().parents[1]
DEMO = Path(sys.argv[1])
SHOT = Path(sys.argv[2])
SHOT.mkdir(parents=True, exist_ok=True)
PORT = 8611
# 載せた先（Cloud Run 等）を確かめる時：E2E_URL と、パスワードのJSONと名前（E2E_PW_JSON・E2E_PW_KEY）を渡す。手元のサーバは立てない
REMOTE = os.environ.get("E2E_URL", "").rstrip("/")


def idle(page):
    """再描画が終わるまで待つ（描き直しの途中は古い画面と新しい画面が重なり、古い方へ入れたファイルは消える）。"""
    page.wait_for_timeout(1500 if REMOTE else 300)   # 載せた先は描き直しが始まるまで遅い
    for _ in range(120):
        running = page.locator('[data-testid="stStatusWidget"]').count() and page.locator('[data-testid="stStatusWidget"]').first.is_visible()
        if not running and page.locator('[data-testid="stTab"]').count() <= 7:
            return
        page.wait_for_timeout(250)


def upload(page, label, files):
    """入れた後、その欄にファイル名が出たことまで確かめる（入ったつもりで進まない）。"""
    files = files if isinstance(files, list) else [files]
    idle(page)
    for attempt in range(2):   # 描き直しで欄が入れ替わると入れたファイルが消える＝もう1回だけ入れ直す
        box = page.locator('[data-testid="stFileUploader"]', has_text=label).last
        box.locator('input[type=file]').set_input_files(files)
        try:
            # 新しい Streamlit は長い名前を「先頭…末尾」に縮めて出す＝末尾8文字で確かめる
            tail = Path(files[0]).name[-8:]
            expect(box.get_by_text(re.compile(re.escape(tail) + "$")).first).to_be_visible(timeout=20000)
            break
        except AssertionError:
            if attempt:
                page.screenshot(path=str(SHOT / "fail_upload.png"), full_page=True)
                raise
            idle(page)
    idle(page)


def uploader(page, label):
    return page.locator('[data-testid="stFileUploader"]', has_text=label).locator('input[type=file]')


def tab(page, name):
    idle(page)
    loc = page.get_by_role("tab", name=name)
    for _ in range(60):  # 再描画中は古い画面と新しい画面が一瞬重なる
        if loc.count() == 1:
            break
        page.wait_for_timeout(250)
    loc.click()


def main():
    status = Path(tempfile.mkdtemp()) / "status.json"
    sched = status.parent / "スケジュール表.xlsx"
    sys.path.insert(0, str(ROOT / "tools"))
    from make_take_demo import make_schedule
    make_schedule(sched)
    env = {**os.environ, "KYOTEI_STATUS_PATH": str(status), "SCHEDULE_FILE": str(sched)}
    base = REMOTE or f"http://localhost:{PORT}"
    srv = None if REMOTE else subprocess.Popen([sys.executable, "-m", "streamlit", "run", "app.py", "--server.port", str(PORT), "--server.headless", "true",
                            "--browser.gatherUsageStats", "false"], cwd=ROOT, env=env, stdout=subprocess.DEVNULL, stderr=subprocess.PIPE)
    try:
        for _ in range(60):
            try:
                urllib.request.urlopen(f"{base}/_stcore/health", timeout=5)
                break
            except Exception:
                time.sleep(0.5)
        with sync_playwright() as p:
            b = p.chromium.launch()
            page = b.new_page(viewport={"width": 1400, "height": 1000}, accept_downloads=True)
            page.goto(f"{base}/")
            if REMOTE:
                import json
                pw = json.load(open(os.environ["E2E_PW_JSON"]))[os.environ["E2E_PW_KEY"]]
                box = page.get_by_placeholder("パスワードを入力")
                expect(box).to_be_visible(timeout=60000)
                box.fill(pw)
                box.press("Enter")
                page.wait_for_timeout(1500)
                if page.get_by_role("button", name="ログイン").count():
                    page.get_by_role("button", name="ログイン").first.click()
            expect(page.get_by_text("事業所一覧（36協定管理Excel）")).to_be_visible(timeout=30000)
            t0 = time.time()
            upload(page, "36協定管理Excel", str(DEMO / "事業所一覧.xlsx"))
            expect(page.get_by_text("3 件 のデータを読み取りました").first).to_be_visible(timeout=30000)
            print(f"Excel読込 {time.time() - t0:.1f}秒")

            # --- e-Gov ZIP ---
            tab(page, "🗂 e-Gov読込ZIP")
            upload(page, "事務所の設定", str(DEMO / "事務所ツール.html"))
            upload(page, "返送された署名済みPDF", [str(x) for x in (DEMO / "返送PDF").iterdir()])
            upload(page, "社会保険労務士証票", [str(x) for x in (DEMO / "証票").iterdir()][0])
            upload(page, "前年の e-Gov 保存ZIP", [str(x) for x in (DEMO / "前年ZIP").iterdir()])
            t0 = time.time()
            upload(page, "協定書の Word", [str(x) for x in (DEMO / "協定書").iterdir()])
            try:
                expect(page.get_by_text("突き合わせ結果")).to_be_visible(timeout=60000)
            except AssertionError:
                page.screenshot(path=str(SHOT / "fail.png"), full_page=True)
                print(page.inner_text("body")[-1500:])
                raise
            expect(page.get_by_text("協定書が当たった事業所 1 件")).to_be_visible(timeout=60000)
            print(f"突き合わせ {time.time() - t0:.1f}秒")
            page.wait_for_timeout(800)
            page.screenshot(path=str(SHOT / "1_egov_match.png"), full_page=True)
            btn = page.get_by_role("button", name="📦 選んだ 1 件のZIPを作る")
            btn.click()
            expect(page.get_by_text("ZIPを作成：1 / 1 件")).to_be_visible(timeout=60000)
            page.wait_for_timeout(500)
            page.screenshot(path=str(SHOT / "2_egov_built.png"), full_page=True)
            with page.expect_download() as dl:
                page.get_by_role("button", name="📥 まとめてダウンロード（事業所ごとのZIP＋結果一覧）").click()
            data = Path(dl.value.path()).read_bytes()
            names = [i.filename for i in zipfile.ZipFile(io.BytesIO(data)).infolist()]
            assert any(n.endswith("_e-Gov読込用.zip") for n in names) and "結果一覧.csv" in names, names
            print("まとめZIP:", names)

            # --- 状況管理 ---
            tab(page, "📊 状況管理")
            expect(page.get_by_text("下書き → 返送 → ZIP作成 の進み具合")).to_be_visible()
            page.wait_for_timeout(500)
            page.screenshot(path=str(SHOT / "3_status.png"), full_page=True)
            metrics = page.locator('[data-testid="stMetric"]').all_inner_texts()
            print("状況:", [m.replace("\n", " ") for m in metrics])
            assert any("ZIP作成済" in m and "1 件" in m for m in metrics), metrics
            assert any("未着手" in m and "2 件" in m for m in metrics), metrics

            # --- スケジュール（先回り）：表を読み、今月・来月と月別の件数 ---
            tab(page, "📅 スケジュール")
            expect(page.get_by_text("今月・来月の36協定の更新")).to_be_visible(timeout=30000)
            google = REMOTE and os.environ.get("E2E_EXPECT_GOOGLE") == "1"
            if google:
                # 載せた先が Google の表を直接読む時（中身は本物の表＝件数は見ず、読めたことと表の形を確かめる）
                expect(page.get_by_text(re.compile("Googleの表を .* に読みました"))).to_be_visible(timeout=60000)
                page.wait_for_timeout(800)
                # 本物の顧問先名が写るので画面の写真は撮らない
                sm = [m.replace("\n", " ") for m in page.locator('[data-testid="stMetric"]').all_inner_texts()]
                print("スケジュール（Google）:", [m for m in sm if any(w in m for w in ("顧問先", "今月", "過ぎた", "未登録"))])
                kk = [m for m in sm if "顧問先" in m]
                assert kk, sm
                n = int(re.search(r"(\d+)\s*件", kk[0]).group(1))
                assert n >= int(os.environ.get("E2E_MIN_ROWS", "1")), f"顧問先が{n}件＝表が空か読めていない"
                assert "Googleの表を読めませんでした" not in page.inner_text("body")
            elif REMOTE:
                upload(page, "スケジュール表", str(sched))
                expect(page.get_by_text("入れた表（スケジュール表.xlsx）を読みました")).to_be_visible(timeout=30000)
            else:
                expect(page.get_by_text("手元の表（スケジュール表.xlsx）を読みました")).to_be_visible(timeout=30000)
            if not google:
                page.wait_for_timeout(800)
                page.screenshot(path=str(SHOT / "5_schedule.png"), full_page=True)
                sm = [m.replace("\n", " ") for m in page.locator('[data-testid="stMetric"]').all_inner_texts()]
                print("スケジュール:", sm)
                assert any("顧問先" in m and "13 件" in m for m in sm), sm
                assert any("表の書き方で気になる行 2 件" in t for t in [page.inner_text("body")]), "注意の行"

            # --- 送付（従来の流れ）：変換できない時にエラーが画面に残るか ---
            tab(page, "📨 送付（メール下書き）")
            upload(page, "完成済み36協定書", [str(x) for x in (DEMO / "協定書").iterdir()])
            expect(page.get_by_text("マッチ: 1/3")).to_be_visible(timeout=30000)
            page.get_by_role("button", name="📄 PDFを準備する").click()
            page.wait_for_timeout(3000)
            body = page.inner_text("body")
            conv_ok = "PDFを準備しました" in body
            print("送付タブ: PDF準備", "表示あり" if conv_ok else "表示なし", "／ 変換エラー表示", "あり" if "PDFにできなかったファイル" in body else "なし")
            page.screenshot(path=str(SHOT / "4_mail.png"), full_page=True)
            b.close()
        print("E2E 合格")
    finally:
        if srv is not None:
            srv.terminate()
            try:
                err = srv.communicate(timeout=10)[1].decode(errors="replace")
            except Exception:
                err = ""
            if "Traceback" in err:
                print("サーバのエラー:\n", err[-3000:])
                sys.exit(1)


if __name__ == "__main__":
    main()
