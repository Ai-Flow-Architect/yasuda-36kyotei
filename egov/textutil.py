"""文字・和暦の小道具（客様ツール版2.0 の同名関数を Python へ移したもの）。"""
from __future__ import annotations

import calendar
import datetime as dt
import re
import unicodedata


def nfkc(s: str) -> str:
    return unicodedata.normalize("NFKC", s or "")


def nz(s) -> str:
    """丸数字（①〜⑳）だけ残して NFKC。ゼロ幅スペースは消す。"""
    s = (s or "").replace("​", "")
    out = []
    for c in s:
        cp = ord(c)
        out.append(c if 0x2460 <= cp <= 0x2473 else unicodedata.normalize("NFKC", c))
    return "".join(out)


_WS = re.compile(r"\s+")


def flat(s) -> str:
    return _WS.sub("", nz(s))


def zen(s) -> str:
    out = []
    for c in str("" if s is None else s):
        x = ord(c)
        if c == "-":
            out.append("－")
        elif c == " ":
            out.append("　")
        elif 0x21 <= x <= 0x7E:
            out.append(chr(x + 0xFEE0))
        else:
            out.append(c)
    return "".join(out)


def kana_full(s) -> str:
    return zen(nfkc(s or ""))


def han(s) -> str:
    return nfkc("" if s is None else str(s))


_HOJIN_WORDS = re.compile(r"\s|株式会社|有限会社|\(株\)|\(有\)|合同会社|医療法人|社会福祉法人")


def name_key(x) -> str:
    return _HOJIN_WORDS.sub("", nfkc(x or ""))


co_key = name_key


def ad_key(x) -> str:
    return re.sub(r"[－ー‐―−]", "-", re.sub(r"[\s　]", "", han(x or "")))


def zen_kana(s, is_name: bool = False) -> str:
    """フリガナを全角カタカナ・全角数字・全角ハイフンにそろえる。"""
    t = nfkc(s or "")
    t = re.sub(r"[ぁ-ゖ]", lambda m: chr(ord(m.group(0)) + 0x60), t)
    t = re.sub(r"(\d)\s*[-‐−–—―ー](?=\s*\d)", r"\1-", t)
    t = _WS.sub(" ", t.strip()) if is_name else _WS.sub("", t)
    return re.sub(r"[‐−–—―]", "－", zen(t))


PREF_KANA = {'北海道': 'ホッカイドウ', '青森県': 'アオモリケン', '岩手県': 'イワテケン', '宮城県': 'ミヤギケン', '秋田県': 'アキタケン', '山形県': 'ヤマガタケン', '福島県': 'フクシマケン', '茨城県': 'イバラキケン', '栃木県': 'トチギケン', '群馬県': 'グンマケン', '埼玉県': 'サイタマケン', '千葉県': 'チバケン', '東京都': 'トウキョウト', '神奈川県': 'カナガワケン', '新潟県': 'ニイガタケン', '富山県': 'トヤマケン', '石川県': 'イシカワケン', '福井県': 'フクイケン', '山梨県': 'ヤマナシケン', '長野県': 'ナガノケン', '岐阜県': 'ギフケン', '静岡県': 'シズオカケン', '愛知県': 'アイチケン', '三重県': 'ミエケン', '滋賀県': 'シガケン', '京都府': 'キョウトフ', '大阪府': 'オオサカフ', '兵庫県': 'ヒョウゴケン', '奈良県': 'ナラケン', '和歌山県': 'ワカヤマケン', '鳥取県': 'トットリケン', '島根県': 'シマネケン', '岡山県': 'オカヤマケン', '広島県': 'ヒロシマケン', '山口県': 'ヤマグチケン', '徳島県': 'トクシマケン', '香川県': 'カガワケン', '愛媛県': 'エヒメケン', '高知県': 'コウチケン', '福岡県': 'フクオカケン', '佐賀県': 'サガケン', '長崎県': 'ナガサキケン', '熊本県': 'クマモトケン', '大分県': 'オオイタケン', '宮崎県': 'ミヤザキケン', '鹿児島県': 'カゴシマケン', '沖縄県': 'オキナワケン'}


def pref_of(addr) -> str:
    a = (addr or "").strip()
    for p in PREF_KANA:
        if a.startswith(p):
            return p
    return ""


def ad_loose(x) -> str:
    a = re.sub(r"[\s　]", "", han(x or ""))
    p = pref_of(a)
    if p:
        a = a[len(p):]
    a = re.sub(r"丁目|番地|番|号", "-", a)
    a = re.sub(r"[－ー‐―−]", "-", a)
    a = re.sub(r"-+", "-", a)
    return re.sub(r"-$", "", a)


# ---------------- 和暦（令和のみ。[年, 月, 日] のリストで持つ） ----------------
def r2d(t) -> dt.date:
    return dt.date(2018 + t[0], t[1], t[2])


def d2r(d: dt.date) -> list[int]:
    return [d.year - 2018, d.month, d.day]


def add_year_minus_day(t):
    d = r2d(t)
    y = d.year + 1
    day = min(d.day, calendar.monthrange(y, d.month)[1])
    # JS の Date(y+1, m, d) は 2/29→3/1 に繰り上がる。その1日前＝2/28 なので結果は同じ
    e = dt.date(y, d.month, day) if day == d.day else dt.date(y, 3, 1)
    return d2r(e - dt.timedelta(days=1))


def fmt_r(t) -> str:
    return f"{t[0]}.{t[1]}.{t[2]}" if t else ""


def parse_r(s):
    t = han(s or "").strip()
    if not t:
        return None
    m = re.search(r"(\d+)\D+(\d+)\D+(\d+)", t) or re.match(r"^(\d{4})(\d{2})(\d{2})$", t)
    if not m:
        return None
    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if 1989 <= y < 2019 + 80:
        y -= 2018
    if y < 1 or y > 99 or mo < 1 or mo > 12 or d < 1 or d > 31:
        return None
    return [y, mo, d]


def reiwa_date(text, warn: list):
    t = flat(text)
    m = re.search(r"令和(\d+)年(\d+)月(\d+)日", t)
    if m:
        return [int(m.group(1)), int(m.group(2)), int(m.group(3))]
    m = re.search(r"令和(\d+)月(\d+)月(\d+)日", t)
    if m:
        warn.append(f"日付の誤記「令和{m.group(1)}月{m.group(2)}月{m.group(3)}日」を令和{m.group(1)}年と解釈")
        return [int(m.group(1)), int(m.group(2)), int(m.group(3))]
    return None


def dkey(t) -> int:
    return t[0] * 10000 + t[1] * 100 + t[2] if t else 0


def add_years_r(t, n):
    if not t:
        return t
    y, m, d = t
    y += n
    if m == 2 and d == 29 and not calendar.isleap(2018 + y):
        d = 28
    return [y, m, d]
