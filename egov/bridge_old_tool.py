"""以前の当方ツール（Streamlit版）の入口＝管理Excelの1行を、ZIP作成の入力へ渡す橋渡し。

管理Excelには、客様ツールでは「返送後に画面で手入力する5項目」に当たる列がすでにある:
  協定締結日(AL)→成立日 / 届出作成日(AM)→届出日 / 労働者代表_職(AI)・氏名(AJ) / 所轄労基署(AQ)
また事業所名(D)・事業主名(E)・事業主職名(AN)・電話番号(F) は、社労夢CSVが無い時の最低限の事業所情報になる。
"""
from __future__ import annotations

import datetime as dt
import re

from .textutil import fmt_r, parse_r


def _date_text(v) -> str:
    if v in (None, ""):
        return ""
    if isinstance(v, (dt.date, dt.datetime)):
        return fmt_r([v.year - 2018, v.month, v.day])
    t = parse_r(str(v))
    return fmt_r(t) if t else str(v)


def manual_from_excel(rec: dict) -> dict:
    """管理Excelの1行 → 人が画面で入れる項目（apply_manual に渡す形）。"""
    out = {"seiritsu": _date_text(rec.get("協定締結日")), "todokede": _date_text(rec.get("届出作成日")),
           "repTitle": (rec.get("労働者代表_職") or "").strip(), "repName": (rec.get("労働者代表_氏名") or "").strip()}
    return {k: v for k, v in out.items() if v}


def jig_from_excel(rec: dict) -> dict:
    """社労夢CSVが無い時に、管理Excelの1行から事業所基本情報の最低限を作る。"""
    sho = re.sub(r"(労働基準)?監督署$", "", (rec.get("所轄労基署") or "").strip())
    return {"事業所コード": "", "事業所名": (rec.get("事業所名") or "").strip(),
            "事業主名": (rec.get("届出_事業主名") or rec.get("事業主名") or "").strip(),
            "事業主役職名": (rec.get("事業主職名") or "").strip(), "事業所電話番号": (rec.get("電話番号") or "").strip(),
            "監督署名": sho}
