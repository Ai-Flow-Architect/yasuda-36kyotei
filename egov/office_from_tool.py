"""事務所の固定情報（連絡先・証明書の社労士欄・提出先コード）を、客様ツール（HTML1枚）から読む。

実データをリポや別ファイルへ写さず、客様ツールを唯一の置き場にするため。
"""
from __future__ import annotations

import json
import re
from pathlib import Path


def _js_obj(text: str, name: str) -> dict:
    m = re.search(r"const\s+" + re.escape(name) + r"\s*=\s*(\{.*?\});", text, re.S)
    if not m:
        raise ValueError(f"客様ツールに {name} が見つかりません")
    body = re.sub(r"(?<=[{,])\s*([A-Za-z_]\w*)\s*:", r'"\1":', m.group(1))  # キーに引用符
    return json.loads(body.replace("'", '"'))


def office_from_tool(html_path) -> dict:
    return office_from_tool_text(Path(html_path).read_text(encoding="utf-8"))


def office_from_tool_text(t: str) -> dict:
    """画面でアップロードされた客様ツール（HTML）の中身から読む。"""
    offices = _js_obj(t, "OFFICES")
    prod = re.search(r"/Producer \(([^)]*)\)", t)
    return {"kyoku_default": next(iter(offices), ""), "code_table": _js_obj(t, "TEISHUTSU_SEED"),
            "renrakusaki": _js_obj(t, "RENRAKUSAKI"), "sr": _js_obj(t, "SR"),
            "pdf_producer": prod.group(1) if prod else "36kyotei tool"}
