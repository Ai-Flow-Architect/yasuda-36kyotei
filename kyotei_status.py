"""事業所ごとの進み具合（送付 → 返送 → ZIP作成）を記録する（竹）。

- 鍵は事業所一覧（管理Excel）の行＝事業所番号＋事業所名。メール下書きとe-Gov ZIPの両方が同じ鍵で書く＝一覧の共通化。
- 置き場は JSON 1つ（既定 kyotei_status.json・環境変数 KYOTEI_STATUS_PATH で変更）。書き込みは一時ファイル→置き換え。
- クラウド（Streamlit Community Cloud）は再起動で手元のファイルが消えるため、CSVで保存・読み戻しできる。
"""
from __future__ import annotations

import csv
import datetime as dt
import io
import json
import os
from pathlib import Path

# 「下書き済」＝Yahoo の下書きに保存した所まで（実際に送ったかは当方からは分からない＝送ったと書かない）
STAGES = ("未着手", "下書き済", "返送済", "ZIP作成済")
STAMP = {"下書き済": "下書き日時", "返送済": "返送日時", "ZIP作成済": "ZIP作成日時"}
CSV_COLS = ["事業所番号", "事業所名", "状況", "下書き日時", "返送日時", "ZIP作成日時", "宛先", "メモ"]


def default_path() -> Path:
    return Path(os.environ.get("KYOTEI_STATUS_PATH") or Path(__file__).resolve().parent / "kyotei_status.json")


def _now() -> str:
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


class StatusStore:
    def __init__(self, path: Path | str | None = None):
        self.path = Path(path) if path else default_path()
        self.rows: dict[str, dict] = {}
        if self.path.exists():
            try:
                self.rows = json.loads(self.path.read_text(encoding="utf-8")).get("rows", {})
            except (ValueError, OSError):
                self.rows = {}

    def _reload(self) -> None:
        """書く直前に読み直す＝別の人・別の画面が付けた印を、自分の古い控えで消さない。"""
        if self.path.exists():
            try:
                self.rows = json.loads(self.path.read_text(encoding="utf-8")).get("rows", {})
            except (ValueError, OSError):
                pass

    def save(self) -> None:
        tmp = self.path.with_suffix(self.path.suffix + ".tmp")
        tmp.write_text(json.dumps({"version": 1, "rows": self.rows, "history": self._history()}, ensure_ascii=False, indent=1),
                       encoding="utf-8")
        os.replace(tmp, self.path)

    def get(self, key: str) -> dict:
        return self.rows.get(key, {})

    def stage(self, key: str) -> str:
        """一番新しい印の段階（同じ時刻なら先の段階）。翌年の下書きを作ると、前年の「ZIP作成済」より新しいので「下書き済」に戻る。"""
        r = self.get(key)
        best = None
        for i, s in enumerate(STAGES[1:], 1):
            t = r.get(STAMP[s])
            if t and (best is None or (t, i) >= best):
                best = (t, i)
        return STAGES[best[1]] if best else STAGES[0]

    def mark(self, key: str, stage: str, name: str = "", when: str | None = None, **extra) -> None:
        """その段階の日時を記録する。前の段階を飛ばしても記録はする（例：郵送で返送があった事業所）。"""
        if stage not in STAMP:
            raise ValueError(f"段階が不明: {stage}")
        self._reload()
        r = self.rows.setdefault(key, {})
        if name:
            r["事業所名"] = name
        r[STAMP[stage]] = when or _now()
        for k, v in extra.items():
            if v not in (None, ""):
                r[k] = v
        self.save()

    def unmark(self, key: str, stage: str) -> None:
        self._reload()
        r = self.rows.get(key)
        if r and stage in STAMP:
            r.pop(STAMP[stage], None)
            self.save()

    def set_note(self, key: str, note: str) -> None:
        self._reload()
        self.rows.setdefault(key, {})["メモ"] = note
        self.save()

    def table(self, records: list[dict], key_fn) -> list[dict]:
        """事業所一覧の順に、今の状況を並べる。"""
        out = []
        for rec in records:
            k = key_fn(rec)
            r = self.get(k)
            out.append({"事業所番号": rec.get("事業所番号", ""), "事業所名": rec.get("事業所名", ""), "状況": self.stage(k),
                        "下書き日時": r.get("下書き日時", ""), "返送日時": r.get("返送日時", ""), "ZIP作成日時": r.get("ZIP作成日時", ""),
                        "宛先": r.get("宛先", "") or rec.get("メールアドレス", ""), "メモ": r.get("メモ", ""), "_key": k})
        return out

    def to_csv(self, records: list[dict], key_fn) -> bytes:
        buf = io.StringIO()
        w = csv.DictWriter(buf, fieldnames=CSV_COLS + ["_key"])
        w.writeheader()
        for row in self.table(records, key_fn):
            # Excel で開いた時に = + - @ で始まる欄が式として動かないよう ' を付ける
            w.writerow({k: ("'" + v if isinstance(v, str) and v[:1] in "=+-@" else v) for k, v in row.items()})
        return ("﻿" + buf.getvalue()).encode("utf-8")

    def load_csv(self, data: bytes) -> int:
        """保存しておいたCSVを読み戻す（日時が入っている欄だけ上書き）。戻り値＝読んだ行数。"""
        text = data.decode("utf-8-sig")
        self._reload()
        n = 0
        for row in csv.DictReader(io.StringIO(text)):
            k = (row.get("_key") or "").strip()
            if not k:
                continue
            r = self.rows.setdefault(k, {})
            for col in ("事業所名", "下書き日時", "返送日時", "ZIP作成日時", "宛先", "メモ"):
                v = (row.get(col) or "").strip()
                if v.startswith("'") and v[1:2] in ("=", "+", "-", "@"):
                    v = v[1:]
                if v:
                    r[col] = v
            n += 1
        self.save()
        return n

    def new_round(self, label: str) -> int:
        """年度の切り替え：今の印を履歴へ移して全事業所を「未着手」に戻す（消さない）。戻り値＝移した件数。"""
        self._reload()
        hist = self._history()
        hist[label] = self.rows
        n = len(self.rows)
        self.rows = {}
        tmp = self.path.with_suffix(self.path.suffix + ".tmp")
        tmp.write_text(json.dumps({"version": 1, "rows": {}, "history": hist}, ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tmp, self.path)
        return n

    def _history(self) -> dict:
        if self.path.exists():
            try:
                return json.loads(self.path.read_text(encoding="utf-8")).get("history", {})
            except (ValueError, OSError):
                return {}
        return {}

    def counts(self, records: list[dict], key_fn) -> dict:
        c = {s: 0 for s in STAGES}
        for row in self.table(records, key_fn):
            c[row["状況"]] += 1
        return c
