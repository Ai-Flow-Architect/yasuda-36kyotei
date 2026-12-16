"""Word協定書（.docx / .doc）を読み、36協定・1年変形の項目を取り出す（客様ツール版2.0 parseWord の移植）。"""
from __future__ import annotations

import re
import struct
import zipfile
import io
from pathlib import Path

from lxml import etree

from .textutil import add_year_minus_day, flat, fmt_r, nz, reiwa_date

WNS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = "{%s}" % WNS

def is_drv_text(t) -> bool:
    """自動車運転の業務か（客様ツール版2.4 isDrvText）。クレーン・フォークリフト等の機械運転は除く。"""
    f = flat(t or "")
    return bool(re.search(r"運転|ドライバー|乗務|運送|配送|配達", f)) and not re.search(r"機械運転|クレーン|フォークリフト|重機|ボイラー|機関運転|設備運転", f)


MEASURE_WORDS = [['面接', 1], ['深夜', 2], ['休息', 3], ['インターバル', 3], ['代償休日', 4], ['代休', 4], ['特別な休暇', 4], ['健康診断', 5], ['有給', 6], ['年休', 6], ['相談窓口', 7], ['配置転換', 8], ['産業医', 9], ['保健指導', 9]]


# ---------------- .docx ----------------
def _local(el) -> str:
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def _kids(el, name):
    return [c for c in el if _local(c) == name]


def _run_text(el) -> str:
    out = []

    def walk(n):
        for c in n:
            ln = _local(c)
            if ln == "t":
                out.append(c.text or "")
            elif ln == "tab":
                out.append("\t")
            elif ln in ("br", "cr"):
                out.append("\n")
            elif ln in ("del", "instrText"):
                continue
            else:
                walk(c)
    walk(el)
    return "".join(out)


def _cell_text(tc) -> str:
    return "\n".join(_run_text(p) for p in _kids(tc, "p"))


def _table_rows(tbl):
    rows, above = [], {}
    for tr in _kids(tbl, "tr"):
        col, cells = 0, []
        gb = tr.find(f".//{W}gridBefore")
        if gb is not None:
            try:
                col = int(gb.get(f"{W}val") or 0)
            except ValueError:
                col = 0
        for tc in _kids(tr, "tc"):
            pr = (_kids(tc, "tcPr") or [None])[0]
            gs = _kids(pr, "gridSpan")[0] if pr is not None and _kids(pr, "gridSpan") else None
            try:
                span = int(gs.get(f"{W}val")) if gs is not None else 1
            except (TypeError, ValueError):
                span = 1
            span = span or 1
            vm = _kids(pr, "vMerge")[0] if pr is not None and _kids(pr, "vMerge") else None
            txt = _cell_text(tc).strip()
            if vm is not None and vm.get(f"{W}val") != "restart" and col in above:
                txt = above[col]
            above[col] = txt
            cells.append(txt)
            col += span
        rows.append(cells)
    return rows


def read_docx(data: bytes):
    z = zipfile.ZipFile(io.BytesIO(data))
    try:
        xml = z.read("word/document.xml")
    except KeyError:
        raise ValueError("Word(.docx)の本文が見つかりません")
    doc = etree.fromstring(xml)
    body = doc.find(f"{W}body")
    items = []
    for c in body:
        ln = _local(c)
        if ln == "p":
            t = _run_text(c).strip()
            if t:
                items.append(("p", t))
        elif ln == "tbl":
            items.append(("t", _table_rows(c)))
    return items


# ---------------- .doc（旧形式：CFB → ピーステーブル＋段落プロパティ） ----------------
def read_doc(data: bytes):
    u = data
    u16 = lambda o: struct.unpack_from("<H", u, o)[0]  # noqa: E731
    u32 = lambda o: struct.unpack_from("<I", u, o)[0]  # noqa: E731
    if u32(0) != 0xE011CFD0:
        raise ValueError("Word(.doc)形式ではありません")
    ss, mss = 1 << u16(0x1E), 1 << u16(0x20)
    dir_start, mini_cut, mini_fat_start, n_mini_fat = u32(0x30), u32(0x38), u32(0x3C), u32(0x40)
    difat_sec, n_difat = u32(0x44), u32(0x48)
    so = lambda n: (n + 1) * ss  # noqa: E731
    fat_secs = [v for v in (u32(0x4C + i * 4) for i in range(109)) if v < 0xFFFFFFFA]
    k = 0
    while k < n_difat and difat_sec < 0xFFFFFFFA:
        o = so(difat_sec)
        for i in range(ss // 4 - 1):
            v = u32(o + i * 4)
            if v < 0xFFFFFFFA:
                fat_secs.append(v)
        difat_sec = u32(o + ss - 4)
        k += 1
    fat = []
    for s in fat_secs:
        fat.extend(struct.unpack_from(f"<{ss // 4}I", u, so(s)))

    def chain(start, t):
        out, s, g = [], start, 0
        while s < 0xFFFFFFFA and g < 1_000_000:
            out.append(s)
            s = t[s]
            g += 1
        return out

    def read_chain(start, size=None):
        b = b"".join(u[so(s):so(s) + ss] for s in chain(start, fat))
        return b if size is None else b[:size]

    dir_b = read_chain(dir_start)
    dirs = []
    for o in range(0, len(dir_b) - 127, 128):
        nl = struct.unpack_from("<H", dir_b, o + 0x40)[0]
        if not nl:
            dirs.append(None)
            continue
        name = dir_b[o:o + nl - 2].decode("utf-16-le", errors="replace")
        dirs.append({"name": name, "type": dir_b[o + 0x42],
                     "start": struct.unpack_from("<I", dir_b, o + 0x74)[0],
                     "size": struct.unpack_from("<I", dir_b, o + 0x78)[0]})
    root = dirs[0]
    mini_stream = read_chain(root["start"], root["size"])
    mf_b = read_chain(mini_fat_start) if n_mini_fat else b""
    minifat = list(struct.unpack_from(f"<{len(mf_b) // 4}I", mf_b, 0)) if mf_b else []

    def stream(name):
        d = next((x for x in dirs if x and x["name"] == name and x["type"] == 2), None)
        if not d:
            return None
        if d["size"] < mini_cut:
            b = b"".join(mini_stream[s * mss:s * mss + mss] for s in chain(d["start"], minifat))
            return b[:d["size"]]
        return read_chain(d["start"], d["size"])

    wd = stream("WordDocument")
    if not wd:
        raise ValueError("WordDocumentストリームがありません")
    w16 = lambda o: struct.unpack_from("<H", wd, o)[0]  # noqa: E731
    w32 = lambda o: struct.unpack_from("<I", wd, o)[0]  # noqa: E731
    flags = w16(0x0A)
    if flags & 0x0100:
        raise ValueError("パスワード付きの.docは読めません")
    tb = stream("1Table" if flags & 0x0200 else "0Table")
    t16 = lambda o: struct.unpack_from("<H", tb, o)[0]  # noqa: E731
    t32 = lambda o: struct.unpack_from("<I", tb, o)[0]  # noqa: E731
    ccp_text = w32(0x4C)
    fc_clx, fc_bte, lcb_bte = w32(0x1A2), w32(0x102), w32(0x106)
    p = fc_clx
    while tb[p] == 1:
        p += 3 + t16(p + 1)
    if tb[p] != 2:
        raise ValueError("本文の位置情報を読めません")
    lcb = t32(p + 1)
    pl = p + 5
    n = (lcb - 4) // 12
    pieces = []
    for i in range(n):
        cs, ce, raw = t32(pl + i * 4), t32(pl + (i + 1) * 4), t32(pl + (n + 1) * 4 + i * 8 + 2)
        comp = bool(raw & 0x40000000)
        pieces.append((cs, ce, comp, (raw & 0x3FFFFFFF) // 2 if comp else raw))
    text_chars, fcs = [], []
    for cs, ce, comp, fc0 in pieces:
        if cs >= ccp_text:
            break
        end = min(ce, ccp_text)
        for cp in range(cs, end):
            k = cp - cs
            if comp:
                fc = fc0 + k
                ch = wd[fc:fc + 1].decode("cp1252", errors="replace")
            else:
                fc = fc0 + k * 2
                ch = chr(w16(fc))
            text_chars.append(ch)
            fcs.append(fc)
    # 段落プロパティ（表内・行末）
    runs = []
    nb = (lcb_bte - 4) // 8
    for i in range(nb):
        pn = t32(fc_bte + (nb + 1) * 4 + i * 4) & 0x3FFFFF
        base = pn * 512
        crun = wd[base + 511]
        for r in range(crun):
            f0, f1 = w32(base + r * 4), w32(base + (r + 1) * 4)
            bo = wd[base + (crun + 1) * 4 + r * 13] * 2
            in_t = ttp = False
            itap = 0
            if bo:
                cb = wd[base + bo]
                if cb == 0:
                    cb = wd[base + bo + 1]
                    q = base + bo + 2
                    ln = cb * 2
                else:
                    q = base + bo + 1
                    ln = cb * 2 - 1
                e = q + ln
                q += 2  # istd
                while q + 2 <= e:
                    sp = w16(q)
                    q += 2
                    spra = sp >> 13
                    if spra in (0, 1):
                        sz = 1
                    elif spra in (2, 4, 5):
                        sz = 2
                    elif spra == 3:
                        sz = 4
                    elif spra == 7:
                        sz = 3
                    else:
                        sz = (w16(q) + 1) if sp in (0xD606, 0xD608) else wd[q] + 1
                    if sp == 0x2416:
                        in_t = wd[q] == 1
                    elif sp == 0x2417:
                        ttp = wd[q] == 1
                    elif sp == 0x6649:
                        itap = w32(q)
                    elif sp == 0x244C and wd[q] == 1:
                        ttp = True
                    q += sz
            runs.append((f0, f1, in_t or itap > 0, ttp))

    def prop_at(fc):
        for f0, f1, it, tp in runs:
            if f0 <= fc < f1:
                return it, tp
        return False, False

    def clean(s):
        out, depth = [], []
        for c in s:
            x = ord(c)
            if x == 0x13:
                depth.append(True)
                continue
            if x == 0x14:
                if depth:
                    depth[-1] = False
                continue
            if x == 0x15:
                if depth:
                    depth.pop()
                continue
            if any(depth):
                continue
            if x == 0x0B:
                out.append("\n")
            elif x == 0x1E:
                out.append("-")
            elif x in (0x1F, 0x01, 0x08, 0x0C, 0x05, 0x02):
                continue
            else:
                out.append(c)
        return "".join(out)

    items, cur, cell_paras, row, table = [], "", [], [], None

    def flush_table():
        nonlocal table, row
        if table is not None:
            if row:
                table.append(row)
                row = []
            if table:
                items.append(("t", table))
            table = None

    for i, c in enumerate(text_chars):
        if c not in ("\r", "\x07"):
            cur += c
            continue
        in_t, ttp = prop_at(fcs[i])
        if not in_t and c == "\r":
            flush_table()
            s = clean(cur).strip()
            if s:
                items.append(("p", s))
            cur = ""
            continue
        if table is None:
            table = []
        if ttp or (c == "\x07" and not in_t):
            if cell_paras or clean(cur).strip():
                cell_paras.append(clean(cur))
                row.append("\n".join(cell_paras).strip())
                cell_paras = []
            table.append(row)
            row = []
            cur = ""
            continue
        cell_paras.append(clean(cur))
        cur = ""
        if c == "\x07":
            row.append("\n".join(cell_paras).strip())
            cell_paras = []
    flush_table()
    s = clean(cur).strip()
    if s:
        items.append(("p", s))
    return items


# ---------------- 項目の取り出し ----------------
HOURS = re.compile(r"^(\d+)時間$")


def parse_ot(rows, warn):
    res = {"tsuki": None, "nen": None, "rows": []}
    last_kubun = None
    for r in rows:
        j = flat("".join(r))
        m = re.search(r"毎月(\d+)日", j)
        if m:
            res["tsuki"] = int(m.group(1))
        m = re.search(r"毎年(\d+)月(\d+)日", j)
        if m:
            res["nen"] = [int(m.group(1)), int(m.group(2))]
    for r in rows:
        if not r:
            continue
        head = flat(r[0])
        if not head and last_kubun and any(HOURS.match(flat(x)) for x in r[1:-1]):
            head = last_kubun
        if not (head.startswith("①") or head.startswith("②")):
            continue
        last_kubun = head[0]
        mid = [flat(x) for x in r[1:-1]]
        hours = [int(HOURS.match(c).group(1)) for c in mid if HOURS.match(c)]
        # 「人」「名」だけ印刷された空き行（雛形の未使用行）は行として数えない（版2.4も数えてしまう＝当方で追加の直し）
        texts = [c for c in mid if c and not HOURS.match(c) and not re.fullmatch(r"[人名]", c)]
        if not hours and not texts:
            continue
        gyomu_raw = nz(r[2] if len(r) > 2 else "").strip()
        nm = re.search(r"(\d+)", flat(r[3] if len(r) > 3 else ""))
        row = {"kubun": head[0], "jiyu": re.sub(r"\n+", "／", nz(r[1] if len(r) > 1 else "").strip()),
               "gyomuList": [g for g in re.split(r"[\n・]", gyomu_raw) if g.strip()],
               "gyomu": gyomu_raw.replace("\n", " "), "n": int(nm.group(1)) if nm else None,
               "d1": hours[0] if len(hours) > 0 else None, "m1": hours[1] if len(hours) > 1 else None,
               "y1": hours[2] if len(hours) > 2 else None}
        if len(hours) != 3:
            warn.append(f"時間外の行（{row['gyomu']}）の時間数が読み取れない")
        res["rows"].append(row)
    return res


_TIME_RE = re.compile(r"(午前|午後)?(\d{1,2})(?::(\d{2})|時(?:(\d{1,2})分)?)(?=から|まで|~|～|〜|[①-⑳]|終業|休憩|\d|$)")


def parse_times(t):
    t = flat(t)
    out = []
    for m in _TIME_RE.finditer(t):
        h = int(m.group(2))
        mi = int(m.group(3) or m.group(4) or 0)
        if m.group(1) == "午後" and h < 12:
            h += 12
        out.append([h, mi])
    return out


def parse_hol(rows, warn):
    res = []
    for r in rows[1:]:
        if len(r) < 5 or not flat("".join(c for c in r[:5] if not re.fullmatch(r"[人名]", flat(c)))) or flat(r[0]).startswith("休日労働"):
            continue
        kyujitsu = flat(r[3])
        nissu = flat(r[4]) if len(r) >= 6 else flat(r[3])
        if len(r) == 5:
            kyujitsu = ""
            nissu = flat(r[3])
        m = re.search(r"(1か月|1ヶ月|1ヵ月|1箇月|2週間|1週間|4週間|2か月|3か月)に(\d+)(?:日|回)", nissu)
        times = parse_times(re.sub(r".*?に\d+(?:日|回)", "", nissu, count=1))
        gy = nz(r[1]).strip()
        nm = re.search(r"(\d+)", flat(r[2]))
        row = {"jiyu": re.sub(r"\n+", "／", nz(r[0]).strip()), "gyomuList": [x for x in re.split(r"[\n・]", gy) if x.strip()],
               "gyomu": gy.replace("\n", " "), "n": int(nm.group(1)) if nm else None, "kyujitsu": kyujitsu, "nissu": nissu,
               "unit": m.group(1) if m else None, "count": int(m.group(2)) if m else None,
               "start": times[0] if times else None, "end": times[1] if len(times) > 1 else None}
        if not m:
            warn.append(f"休日労働（{row['gyomu']}）の日数が読み取れない：{nissu}")
        if len(times) > 2:
            warn.append(f"休日労働（{row['gyomu']}）に複数の始業終業時刻あり（1つ目を入力）：{nissu}")
        res.append(row)
    return res


def parse_special(paras, warn):
    txt, idx = None, -1
    for i, p in enumerate(paras):
        f = flat(p)
        if ("特別条項" in f or ("延長することができる" in f and ("720" in f or "600" in f))
                or (re.search(r"1か月に?\d+時間.*1年", f) and "延長" in f)):
            txt, idx = f, i
            break
    if not txt:
        return None
    month = [int(m.group(1)) for m in re.finditer(r"(?:1か月|1ヶ月|1箇月)に?(\d+)時間", txt) if int(m.group(1)) not in (45, 42)]
    year = [int(m.group(1)) for m in re.finditer(r"(?:1年|年間|1年間を通じて)(?:間)?(\d{3})時間", txt) if int(m.group(1)) not in (360, 320)]
    cnt = re.search(r"(\d+)回", txt)
    rate = re.search(r"割増(?:賃金)?率(?:は|を)?(\d+)[%％]", txt)
    sp = {"text": txt, "m1": month[0] if month else None, "y1": year[0] if year else None,
          "count": int(cnt.group(1)) if cnt else None, "rate": int(rate.group(1)) if rate else None,
          "tetsuzuki": "1" if "協議" in txt else "2" if "通告" in txt else "3", "measures": [], "mtext": [], "d1": None}
    for p in paras[idx + 1: idx + 12]:
        f = flat(p)
        # 次の章に入ったら探さない（1年変形の章の「(1) 妊産婦…」のような対象外の人の列挙を措置として拾わない）。
        # 次の条では止めない＝「第9条（面接指導）」のように措置の語を含まない見出しの下の列挙も読む
        if re.match(r"^第\S{1,3}章", f):
            break
        if re.match(r"^[(（]\d+[)）]", f):
            sp["mtext"].append(re.sub(r"^[(（]\d+[)）]", "", f))
            for k, v in MEASURE_WORDS:
                if k in f and v not in sp["measures"]:
                    sp["measures"].append(v)
        elif sp["mtext"] and (f.startswith("第") or f.startswith("令和")):
            break
    sp["measures"].sort()
    for k, lab in (("m1", "1箇月"), ("y1", "1年"), ("count", "回数"), ("rate", "割増率")):
        if sp[k] is None:
            warn.append(f"特別条項の「{lab}」が読み取れない")
    if not sp["measures"]:
        warn.append("健康福祉確保措置が協定書に見当たらない（特別条項付きでは協定事項）")
    return sp


def parse_henkei_word(paras, tables, Wd):
    H = {}
    for p in paras:
        f = flat(p)
        if "daily" not in H:
            for pat in (r"所定労働時間は、?(?:休憩時間を除き)?(\d+)時間(?:(\d+)分)?", r"1日の所定労働時間は、?(\d+)時間(?:(\d+)分)?",
                        r"変形対象期間における労働時間は、?(\d+)時間(?:(\d+)分)?"):
                m = re.search(pat, f)
                if m:
                    H["daily"] = [int(m.group(1)), int(m.group(2) or 0)]
                    break
        if "days" not in H:
            m = re.search(r"労働日数は(\d+)日(以内)?", f)
            if m:
                H["days"] = int(m.group(1))
                if m.group(2):
                    H["daysMax"] = True
        if "consec" not in H:
            m = re.search(r"連続して労働させる日数の限度は(\d+)日", f)
            if m:
                H["consec"] = int(m.group(1))
        if "start" not in H:
            m = re.search(r"対象期間は、?令和(\d+)年(\d+)月(\d+)日から", f)
            if m:
                H["start"] = [int(m.group(1)), int(m.group(2)), int(m.group(3))]
        if re.search(r"特定期間(は|を)?(ないもの|定めない|設けない)", f):
            H["noTokutei"] = True
    for t in tables:
        heads = [flat(r[0] if r else "") for r in t]
        # 月別の表は2つの型を読む：
        #  旧型＝行見出し「所定労働日数／所定労働時間」（従来どおり、この2つの見出しの行だけを足す）
        #  新型＝行見出し「日数／時間(7.5h／月)」で月の列が3つ以上（2026-12-15 受領の特別条項＋1年変形の協定書）
        #        日数の行と時間の行の両方がある表だけ（「時間外労働」の月別実績のような別の表を拾わない）
        hdr = next((r for r in t if sum(1 for c in r if _MONTH_COL.search(flat(c))) >= 3), None)
        if any(h.startswith("所定労働日数") for h in heads):
            is_d, is_h = (lambda h: h.startswith("所定労働日数")), (lambda h: h.startswith("所定労働時間"))
        elif hdr and any(_NEW_DAYS.match(h) for h in heads) and any(_NEW_HOURS.match(h) for h in heads):
            is_d, is_h = _NEW_DAYS.match, _NEW_HOURS.match
        else:
            continue
        # 月の見出しがある表は月の列だけを足す（「合計」の列を足すと2倍になる）
        cols = [i for i, c in enumerate(hdr) if i > 0 and _MONTH_COL.search(flat(c))] if hdr else None
        days = hours = 0
        for r, h in zip(t, heads):
            nums = []
            for i, c in enumerate(r):
                if i == 0 or (cols is not None and i not in cols):
                    continue
                m = re.search(r"(\d+(?:\.\d+)?)", flat(c))  # 172.5 時間のような小数も読む（切り捨てない）
                nums.append(float(m.group(1)) if m else 0)
            if is_d(h):
                days += sum(nums)
            elif is_h(h):
                hours += sum(nums)
        if days:
            H["tableDays"] = int(days)
            H["days"] = H.get("days") or int(days)
        if hours:
            H["tableHours"] = int(hours) if float(hours).is_integer() else hours
    # 日数の行が空で時間だけの表：総労働日数＝月別時間の合計÷1日の所定労働時間（割り切れる時だけ）
    if not H.get("days") and H.get("tableHours") and H.get("daily"):
        per = H["daily"][0] + H["daily"][1] / 60
        q = H["tableHours"] / per if per else 0
        if q and abs(q - round(q)) < 1e-9:
            H["days"] = int(round(q))
            H["daysFromHours"] = True
        else:
            Wd["warn"].append(f"1年変形：月別の時間の合計（{H['tableHours']}時間）が1日の時間で割り切れず、総労働日数を出せない")
    H["start"] = H.get("start") or Wd.get("kisan") or Wd.get("effStart")
    return H


_MONTH_COL = re.compile(r"\d+月(?!.*計)")
_NEW_DAYS = re.compile(r"^(?:労働)?日数(?:$|[(（])")
_NEW_HOURS = re.compile(r"^(?:労働)?時間(?:$|[(（])")  # 「時間外労働」は当てない


def parse_word(data: bytes, fname: str) -> dict:
    items = read_doc(data) if re.search(r"\.doc$", fname, re.I) else read_docx(data)
    paras = [x[1] for x in items if x[0] == "p"]
    tables = [x[1] for x in items if x[0] == "t"]
    warn: list[str] = []
    Wd: dict = {"file": Path(fname).name, "warn": warn, "effStart": None, "effEnd": None, "kisan": None}
    Wd["title"] = flat(paras[0] if paras else "")
    Wd["hasHenkei"] = "変形" in Wd["title"]
    Wd["company"] = None
    for p in paras[:4]:
        m = re.match(r"^(.*?)\(以下「甲」", nz(p).strip())
        if m:
            Wd["company"] = m.group(1).strip()
            break
    for p in paras:
        f = flat(p)
        if re.search(r"有効(期間|時間)は", f) and not Wd["effStart"]:
            if "有効時間" in f:
                warn.append("本文の「有効時間」は「有効期間」の誤記")
            st = reiwa_date(f, warn)
            m2 = re.search(r"から令和(\d+)年(\d+)月(\d+)日まで", f)
            if st:
                Wd["effStart"] = st
                Wd["effEnd"] = [int(m2.group(1)), int(m2.group(2)), int(m2.group(3))] if m2 else add_year_minus_day(st)
        if "起算日" in f and "はいずれも" in f and not Wd["kisan"]:
            Wd["kisan"] = reiwa_date(f, warn)
    ot = next((t for t in tables if any(("具体的事由" in flat("".join(r)) and "時間外" in flat("".join(r))) for r in t)), None)
    hol = next((t for t in tables if t and flat(t[0][0] if t[0] else "").startswith("休日労働")), None)
    spt = next((t for t in tables if any("臨時的に限度時間" in flat("".join(r)) for r in t)), None)
    Wd["ot"] = parse_ot(ot, warn) if ot else {"rows": [], "tsuki": None, "nen": None}
    Wd["hol"] = parse_hol(hol, warn) if hol else []
    Wd["sp"] = parse_special(paras, warn)
    if spt and not Wd["sp"]:  # 表形式の特別条項
        r = next((r for r in spt if re.match(r"^[①②]", flat(r[0] if r else "")) and flat("".join(r[1:]))), None)
        if r:
            nums = []
            for c in r[4:]:
                m = re.search(r"(\d+)", flat(c))
                nums.append(int(m.group(1)) if m else None)
            nums += [None] * 4
            Wd["sp"] = {"text": "表形式", "d1": nums[0], "count": nums[1], "m1": nums[2], "y1": nums[3], "rate": None,
                        "tetsuzuki": "1", "measures": [], "mtext": []}
            for p in paras:
                m = re.search(r"割増賃金率は(\d+)[%％]", flat(p))
                if m and Wd["sp"]["rate"] is None:
                    Wd["sp"]["rate"] = int(m.group(1))
            for t in tables:
                for rr in t:
                    if "健康及び福祉" in flat(rr[0] if rr else ""):
                        for k, v in MEASURE_WORDS:
                            if k in flat("".join(rr)) and v not in Wd["sp"]["measures"]:
                                Wd["sp"]["measures"].append(v)
            Wd["sp"]["measures"].sort()
    Wd["signer"] = None
    for i, p in enumerate(paras):
        f = nz(p).strip()
        if "(甲)" in f:
            nx = nz(paras[i + 1] if i + 1 < len(paras) else "").strip()
            if "(乙)" in nx:
                nx = ""
            s = re.sub(r"^.*?\(甲\)", "", f, count=1) + " " + nx
            s = re.sub(r"\(乙\).*", "", s).replace("印", "")
            Wd["signer"] = re.sub(r"\s+", " ", s).strip()
            break
    # 版2.4：行ごとに「自動車運転の業務か」を持つ（クレーン・フォークリフト等の機械運転は除く）
    for r in Wd["ot"]["rows"]:
        r["drv"] = is_drv_text(r["gyomu"])
    Wd["driver"] = any(r["drv"] for r in Wd["ot"]["rows"]) or any(re.search(r"改善基準|自動車運転者の労働時間", flat(p)) for p in paras)
    if Wd["kisan"] and Wd["ot"].get("nen") and (Wd["ot"]["nen"][0] != Wd["kisan"][1] or Wd["ot"]["nen"][1] != Wd["kisan"][2]):
        warn.append(f"表の「毎年{Wd['ot']['nen'][0]}月{Wd['ot']['nen'][1]}日」と本文の起算日が不一致")
    if Wd["effStart"] and Wd["kisan"] and fmt_r(Wd["effStart"]) != fmt_r(Wd["kisan"]):
        warn.append(f"有効期間の開始(令和{fmt_r(Wd['effStart'])})と起算日(令和{fmt_r(Wd['kisan'])})が異なる")
    if Wd["hasHenkei"]:
        Wd["henkei"] = parse_henkei_word(paras, tables, Wd)
    return Wd
