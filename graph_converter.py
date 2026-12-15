"""
graph_converter.py — Microsoft Graph API を使ったWord→PDF完全変換

【対応認証方式】
- 個人Microsoftアカウント（OneDrive個人）: リフレッシュトークン方式
- M365 Business: client_credentials方式（既存）

MS Wordエンジンで変換するためフォント・レイアウトが完全一致する。
"""
import time
from pathlib import Path

import requests

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
TEMP_FOLDER = "36kyotei_temp"

# 個人アカウント用 Azure パブリックアプリ設定
_AUTHORITY = "https://login.microsoftonline.com/consumers"
_SCOPES = ["https://graph.microsoft.com/Files.ReadWrite"]


# ──────────────────────────────────────────────
# 個人Microsoftアカウント（リフレッシュトークン方式）
# ──────────────────────────────────────────────

def _get_token_from_refresh(client_id: str, refresh_token: str) -> tuple[str, str]:
    """リフレッシュトークンからアクセストークンを取得。
    Returns: (access_token, new_refresh_token)
    """
    import msal
    app = msal.PublicClientApplication(client_id, authority=_AUTHORITY)
    result = app.acquire_token_by_refresh_token(refresh_token, scopes=_SCOPES)
    if "access_token" not in result:
        err = result.get("error_description") or result.get("error") or str(result)
        raise RuntimeError(f"トークン更新失敗: {err}")
    return result["access_token"], result.get("refresh_token", refresh_token)


def convert_docx_to_pdf_graph_personal(
    docx_path: Path,
    client_id: str,
    refresh_token: str,
    user_email: str,
) -> tuple[bytes | None, str]:
    """個人Microsoftアカウント（OneDrive）経由でWord→PDF変換。

    Returns:
        (pdf_bytes, error_msg): 成功時は (bytes, "")、失敗時は (None, エラーメッセージ)
    """
    try:
        access_token, _ = _get_token_from_refresh(client_id, refresh_token)
        headers = {"Authorization": f"Bearer {access_token}"}

        # 1. OneDriveに一時アップロード（/me/drive を使用）
        filename = docx_path.name
        upload_url = f"{GRAPH_BASE}/me/drive/root:/{TEMP_FOLDER}/{filename}:/content"
        with docx_path.open("rb") as f:
            upload_resp = requests.put(
                upload_url,
                headers={**headers, "Content-Type": "application/octet-stream"},
                data=f,
                timeout=60,
            )
        upload_resp.raise_for_status()
        item_id = upload_resp.json()["id"]

        # 2. MS Wordエンジン経由でPDFとして取得
        pdf_url = f"{GRAPH_BASE}/me/drive/items/{item_id}/content?format=pdf"
        pdf_resp = None
        for attempt in range(3):
            pdf_resp = requests.get(pdf_url, headers=headers, timeout=60, allow_redirects=True)
            if pdf_resp.status_code == 200:
                break
            time.sleep(2)
        else:
            pdf_resp.raise_for_status()

        pdf_bytes = pdf_resp.content

        # 3. 一時ファイルを削除
        requests.delete(
            f"{GRAPH_BASE}/me/drive/items/{item_id}",
            headers=headers,
            timeout=30,
        )

        return pdf_bytes, ""

    except Exception as e:
        return None, f"Graph API変換失敗（個人）: {e}"


# ──────────────────────────────────────────────
# M365 Business（client_credentials方式）
# ──────────────────────────────────────────────

def _get_token_client_credentials(tenant_id: str, client_id: str, client_secret: str) -> str:
    url = f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
    resp = requests.post(
        url,
        data={
            "grant_type": "client_credentials",
            "client_id": client_id,
            "client_secret": client_secret,
            "scope": "https://graph.microsoft.com/.default",
        },
        timeout=30,
    )
    resp.raise_for_status()
    return resp.json()["access_token"]


def convert_docx_to_pdf_graph(
    docx_path: Path,
    tenant_id: str,
    client_id: str,
    client_secret: str,
    user_email: str,
) -> tuple[bytes | None, str]:
    """M365 Business（client_credentials）でWord→PDF変換。

    Returns:
        (pdf_bytes, error_msg)
    """
    try:
        token = _get_token_client_credentials(tenant_id, client_id, client_secret)
        headers = {"Authorization": f"Bearer {token}"}

        filename = docx_path.name
        upload_url = (
            f"{GRAPH_BASE}/users/{user_email}/drive/root:/"
            f"{TEMP_FOLDER}/{filename}:/content"
        )
        with docx_path.open("rb") as f:
            upload_resp = requests.put(
                upload_url,
                headers={**headers, "Content-Type": "application/octet-stream"},
                data=f,
                timeout=60,
            )
        upload_resp.raise_for_status()
        item_id = upload_resp.json()["id"]

        pdf_url = (
            f"{GRAPH_BASE}/users/{user_email}/drive/items/{item_id}/content?format=pdf"
        )
        pdf_resp = None
        for attempt in range(3):
            pdf_resp = requests.get(pdf_url, headers=headers, timeout=60, allow_redirects=True)
            if pdf_resp.status_code == 200:
                break
            time.sleep(2)
        else:
            pdf_resp.raise_for_status()

        pdf_bytes = pdf_resp.content

        requests.delete(
            f"{GRAPH_BASE}/users/{user_email}/drive/items/{item_id}",
            headers=headers,
            timeout=30,
        )

        return pdf_bytes, ""

    except Exception as e:
        return None, f"Graph API変換失敗（M365）: {e}"


# ──────────────────────────────────────────────
# まとめて変換（2026-12-15 竹・前回の「読込30分」の真因対策）
# ──────────────────────────────────────────────
# 真因: 上の1件用の関数を協定書の数だけ「直列に」呼んでいた。1件ごとに
#   ①msal の初期化（認可サーバの情報取得）②トークン更新 ③OneDriveへ上げる ④PDFで受け取る
#   ⑤消す ＝ 毎回6〜7往復の通信を新しい接続でやり直す。1件5〜10秒 × 協定書150〜300件 ≒ 25〜50分。
#   さらに Streamlit は実行中に画面を触ると最初からやり直すため、途中で触ると0件から再開になる。
# 直し: トークンは1回だけ取り、接続を使い回し、複数件を同時に変換する（既定6本）。
#   同じ名前の協定書が同時に上がって中身が入れ替わらないよう、OneDrive上の名前は毎回一意にする。

import threading
import uuid
from concurrent.futures import ThreadPoolExecutor, as_completed

_RETRY_STATUS = {202, 404, 409, 429, 500, 502, 503, 504}


class _GraphBatch:
    def __init__(self, token_fn, drive_base: str, http_factory=None, sleep=time.sleep, max_tries: int = 5):
        self._token_fn = token_fn
        self._drive_base = drive_base
        self._http_factory = http_factory or requests.Session
        self._sleep = sleep
        self._max_tries = max_tries
        self._lock = threading.Lock()
        self._local = threading.local()
        self._token = None
        self.token_calls = 0

    def _http(self):
        s = getattr(self._local, "s", None)
        if s is None:
            s = self._local.s = self._http_factory()
        return s

    def _headers(self, stale=None):
        """stale＝切れたと分かったトークン。今のトークンがそれと同じ時だけ取り直す
        （複数スレッドが同時に401を受けても取り直しは1回＝個人アカウントの更新用トークンを何度も入れ替えない）。"""
        with self._lock:
            if self._token is None or (stale is not None and self._token == stale):
                self._token = self._token_fn()
                self.token_calls += 1
            return {"Authorization": f"Bearer {self._token}"}

    def _call(self, method, url, headers=None, timeout=60, **kw):
        h = self._headers()
        extra = headers or {}
        resp = None
        for attempt in range(self._max_tries):
            resp = self._http().request(method, url, headers={**h, **extra}, timeout=timeout, **kw)
            if resp.status_code == 401 and attempt == 0:
                h = self._headers(stale=h["Authorization"][len("Bearer "):])  # 長い一括の途中でトークンが切れた時だけ
                continue
            retry = _RETRY_STATUS if method == "GET" else {429, 503}  # 上げる・消すは「混雑」の時だけ再試行（二重に上がった残骸を作らない）
            if resp.status_code in retry and attempt < self._max_tries - 1:
                ra = resp.headers.get("Retry-After", "")
                self._sleep(min(float(ra), 30) if ra.replace(".", "", 1).isdigit() else 1.5 * (attempt + 1))
                continue
            break
        return resp

    def convert(self, path: Path) -> tuple[bytes | None, str]:
        try:
            remote = f"{uuid.uuid4().hex[:12]}_{path.name}"
            up = self._call("PUT", f"{self._drive_base}/root:/{TEMP_FOLDER}/{remote}:/content",
                            headers={"Content-Type": "application/octet-stream"}, data=path.read_bytes())
            up.raise_for_status()
            item_id = up.json()["id"]
            try:
                r = self._call("GET", f"{self._drive_base}/items/{item_id}/content?format=pdf", allow_redirects=True)
                r.raise_for_status()
                if r.status_code != 200 or not r.content.startswith(b"%PDF"):
                    return None, f"PDFを受け取れませんでした（状態 {r.status_code}）"
                return r.content, ""
            finally:
                try:
                    self._call("DELETE", f"{self._drive_base}/items/{item_id}", timeout=30)
                except Exception:
                    pass
        except Exception as e:
            return None, f"Graph API変換失敗: {e}"


def convert_many_graph(paths: list[Path], token_fn, drive_base: str, workers: int = 6,
                       on_done=None, http_factory=None, sleep=time.sleep) -> dict:
    """複数の Word を同時に PDF へ。戻り値 {path: (pdf_bytes|None, error)}。on_done(path, n_done, n_total) で進み具合。"""
    batch = _GraphBatch(token_fn, drive_base, http_factory=http_factory, sleep=sleep)
    out: dict = {}
    paths = list(dict.fromkeys(paths))  # 同じファイルを2回変換しない（進み具合の件数もそろう）
    if not paths:
        return out
    try:
        batch._headers()  # 最初に1回だけ取る（取れない時は全件同じ理由で止める＝1件ずつ同じ失敗を繰り返さない）
    except Exception as e:
        return {p: (None, f"Microsoftへのログインに失敗: {e}") for p in paths}
    with ThreadPoolExecutor(max_workers=max(1, workers)) as ex:
        futs = {ex.submit(batch.convert, p): p for p in paths}
        for f in as_completed(futs):
            p = futs[f]
            out[p] = f.result()
            if on_done:
                on_done(p, len(out), len(paths))
    return out


def personal_batch_args(client_id: str, refresh_token: str):
    return (lambda: _get_token_from_refresh(client_id, refresh_token)[0]), f"{GRAPH_BASE}/me/drive"


def business_batch_args(tenant_id: str, client_id: str, client_secret: str, user_email: str):
    return (lambda: _get_token_client_credentials(tenant_id, client_id, client_secret)), f"{GRAPH_BASE}/users/{user_email}/drive"
