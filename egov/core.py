"""e-Gov「作成済の申請書を読込」用ZIPを作る本体（客様ツール版2.0 の buildModel〜packZip を Python へ移植）。

入力: Word協定書の読取結果・事業所基本情報（CSVの1行）・前年のe-Gov保存ZIP・画面で人が入れる5項目・添付PDF
出力: 36協定（一般/特別条項）と1年変形の e-Gov読込用ZIP（bytes）とチェック結果（E/W/I）
"""
from __future__ import annotations

import csv
import io
import math
import random
import re
import string
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree

from .word_reader import is_drv_text
from .textutil import (PREF_KANA, ad_key, ad_loose, add_year_minus_day, add_years_r, co_key, dkey, flat, fmt_r, han,
                       kana_full, nfkc, parse_r, pref_of, r2d, zen, zen_kana)
from .zipio import make_zip

TEMPLATES = Path(__file__).resolve().parent / "templates"

JIGYO_NAMES = {"0101": "食料品製造業", "0102": "繊維工業", "0103": "衣服その他の繊維製品製造業", "0104": "木材・木製品製造業", "0105": "家具・装備品製造業", "0106": "パルプ・紙・紙加工品製造業", "0107": "印刷・製本業", "0108": "化学工業", "0109": "窯業土石製品製造業", "0110": "鉄鋼業", "0111": "非鉄金属製造業", "0112": "金属製品製造業", "0113": "一般機械器具製造業", "0114": "電気機械器具製造業", "0115": "輸送用機械等製造業", "0116": "電気・ガス・水道業", "0117": "その他の製造業", "0201": "石炭鉱業", "0202": "土石採取業", "0203": "その他の鉱業", "0301": "土木工事業", "0302": "建築工事業", "0303": "その他の建設業", "0401": "鉄道・軌道・水運・航空業", "0402": "道路旅客運送業", "0403": "道路貨物運送業", "0404": "その他の運輸交通業", "0501": "陸上貨物取扱業", "0502": "港湾運送業", "0601": "農業", "0602": "林業", "0701": "畜産業", "0702": "水産業", "0801": "卸売業", "0802": "小売業", "0803": "理美容業", "0804": "その他の商業", "0901": "金融業", "0902": "広告・あっせん業", "1001": "映画・演劇業", "1101": "通信業", "1201": "教育・研究業", "1301": "医療保健業", "1302": "社会福祉施設", "1303": "その他の保健衛生業", "1401": "旅館業", "1402": "飲食店", "1403": "その他の接客娯楽業", "1501": "清掃・と畜業", "1601": "官公署", "1701": "派遣業", "1702": "その他の事業"}
PROC = {
    '一般': {'id': '4950013320681000', 'name': '時間外労働・休日労働に関する協定届（各事業場単位による届出）（一般条項のみ）／電子申請',
           'forms': [['495013320681030430', '0005', '時間外労働／休日労働に関する協定届【様式第９号（第１６条第１項関係）】']]},
    '特別': {'id': '4950013320677000', 'name': '時間外労働・休日労働に関する協定届（各事業場単位による届出）（特別条項付き）／電子申請',
           'forms': [['495013320677030392', '0005', '時間外労働／休日労働に関する協定届【様式第９号の２（第１６条第１項関係）】（一般条項）'],
                     ['495013320677030402', '0005', '時間外労働／休日労働に関する協定届【様式第９号の２（第１６条第１項関係）】（特別条項）']]},
    '運転': {'id': '4950013320934000', 'name': '時間外労働・休日労働に関する協定届（自動車運転者）（各事業場単位による届出）（特別条項付き）／電子申請',
           'forms': [['495013320934031155', '0002', '時間外労働／休日労働に関する協定届【様式第９号の３の５（第７０条関係）】（一般条項）'],
                     ['495013320934031165', '0002', '時間外労働／休日労働に関する協定届【様式第９号の３の５（第７０条関係）】（特別条項）']]},
    '変形': {'id': '4950013309667000', 'name': '１年単位の変形労働時間制に関する協定届／電子申請',
           'forms': [['495013309667023097', '0004', '１年単位の変形労働時間制に関する協定届【様式第４号（第１２条の４第６項関係）】']]},
}
DRIVER_PID = '4950013320934000'
KIND_LABEL = {'一般': '一般条項のみ', '特別': '特別条項付き', '運転': '自動車運転者'}
JIYU_NAMES = {"1": "予算・決算・経理業務", "2": "人事業務（採用・異動等）", "3": "事業計画・経営計画の策定、見直し", "4": "株主総会への対応", "5": "大規模なシステム等の導入、更新", "6": "新規事業・プロジェクトの立ち上げ", "7": "事務所の新設・移転", "8": "顧客等の都合による仕様変更への対応、納期のひっ迫", "9": "季節的要因等による受注・一般顧客の集中による業務の繁忙", "10": "天候不順等の自然的な要因による業務増加", "11": "急な離職等による人員不足", "12": "取引先、官公庁等への対応", "13": "クレームへの対応", "14": "機械の故障等トラブルへの対応", "15": "災害、重大な事故からの復旧", "16": "その他（事由不明を含む。）"}
GYOMU_NAMES = {"1": "管理的職業従事者", "2": "医師", "3": "専門的・技術的職業従事者", "4": "事務従事者", "5": "販売従事者", "6": "サービス職業従事者", "7": "生活衛生サービス職業従事者", "8": "飲食物調理従事者", "9": "保安職業従事者", "10": "農林漁業従事者", "11": "生産工程従事者", "12": "輸送・機械運転従事者", "13": "自動車運転従事者", "14": "建設・採掘従事者", "15": "運搬・掃除・包装等従事者", "16": "分類不能の職業"}
DRV_SECT = '自動車の運転の業務に従事する労働者'
SHO_DISPLAY = {'龍ケ崎': '龍ヶ崎'}
KANJI_ROW = ['一', '二', '三', '四', '五', '六', '七', '八']
MEASURE_TAGS = ['面接指導の実施', '深夜労働の回数制限', '休息時間の確保', '代休等の付与', '健康診断の実施', '年休取得の促進', '相談窓口の設置', '配置転換', '産業医等による保健指導等', 'その他']
MEASURE_TEXT = {1: '医師による面接指導', 2: '深夜業の回数制限', 3: '勤務間インターバルの確保', 4: '代償休日の付与', 5: '健康診断の実施', 6: '年次有給休暇の取得促進', 7: '相談窓口の設置', 8: '配置転換', 9: '産業医等による保健指導'}
SENSHUTSU_TXT = {'1': '投票による', '2': '挙手による', '3': '労働者の話合いによる', '4': '持ち回り決議による', '6': 'その他'}
JIYU_RULES = [(r'決算|経理|予算', '1'), (r'採用|人事', '2'), (r'納期|仕様|発注の変更|受注内容の変更', '8'), (r'季節|時季|繁忙|需要の増大|受注の集中|受注増', '9'),
              (r'離職|欠員|病欠|シフト', '11'), (r'顧客|取引先|接客|急患', '12'), (r'クレーム', '13'), (r'故障|トラブル', '14'), (r'天候', '10'), (r'災害|事故', '15')]
GYOMU_RULES = [(r'医師', '2'), (r'事務|受付|経理', '4'), (r'看護|技師|技術|設計|整備', '3'), (r'販売|営業', '5'), (r'調理', '8'), (r'接客|介護|葬', '6'), (r'理容|美容', '7'),
               (r'警備', '9'), (r'農|栽培|収穫', '10'), (r'製造|加工|生産|工場', '11'), (r'運転', '13'), (r'建設|土木|大工', '14'), (r'運搬|清掃|包装|倉庫|配送', '15')]
GENBA_BY_JIGYO = [('01', '11'), ('03', '14'), ('06', '10'), ('07', '10'), ('04', '13'), ('13', '3')]
HOL_UNIT = {'1か月': '1', '1ヶ月': '1', '1ヵ月': '1', '1箇月': '1', '1週間': '2', '2週間': '3', '4週間': '4', '2か月': '5', '3か月': '6'}
HOJIN_KANA = [('株式会社', 'カブシキガイシャ'), ('有限会社', 'ユウゲンガイシャ'), ('合同会社', 'ゴウドウガイシャ'), ('医療法人', 'イリョウホウジン'), ('社会福祉法人', 'シャカイフクシホウジン')]
TITLE_RE = re.compile(r'(代表取締役社長|代表取締役|取締役社長|代表社員|代表理事|理事長|院長|所長|工場長|支店長|営業所長|店長|社長|会長|事業主|代表者)')


def _num(v, empty=0):
    """数の欄を数にする（JSの +v と同じ向き）。空・読めない値は empty。"""
    if v is None or v == '':
        return empty
    if isinstance(v, (int, float)):
        return v
    try:
        f = float(str(v).strip())
        return int(f) if f.is_integer() else f
    except ValueError:
        return empty


def first_rule(text, rules):
    t = flat(text)
    best = None
    for pat, c in rules:
        m = re.search(pat, t)
        if m and (best is None or m.start() < best[0]):
            best = (m.start(), c)
    return best[1] if best else None


# ---------------- XML の小道具 ----------------
def _children(e):
    return [c for c in e if isinstance(c.tag, str)]


def a_root(doc):
    if doc is None:
        return None
    root = doc if not hasattr(doc, "getroot") else doc.getroot()
    return next((c for c in _children(root) if c.tag.startswith("A-")), None)


def leaf(doc, path):
    if doc is None:
        return None
    e = a_root(doc)
    for s in path.split("/"):
        if e is None:
            return None
        e = next((c for c in _children(e) if c.tag == s), None)
    if e is None:
        return None
    t = "".join(e.itertext()).strip()
    return t or None


def first_tag(doc, tag):
    return next(iter(doc.iter(tag)), None) if doc is not None else None


def tag_text(doc, tag):
    e = first_tag(doc, tag)
    return "".join(e.itertext()).strip() if e is not None else ""


def parse_xml(b):
    if isinstance(b, str):
        b = b.encode("utf-8")
    return etree.fromstring(b)


# ---------------- 事業所基本情報（社労夢CSV） ----------------
def load_jig_csv(data: bytes, encoding: str = "shift_jis"):
    text = data.decode(encoding)
    rows = list(csv.reader(io.StringIO(text)))
    head = rows[0]
    return [{h: (r[i] if i < len(r) else "").strip() for i, h in enumerate(head)} for r in rows[1:] if len(r) >= len(head) - 1]


def find_jig(jig, name):
    k = co_key(name)
    if not k:
        return None
    act = [r for r in jig if not r.get('業務委託終了日') and not r.get('事業廃止年月日')]
    h = [r for r in act if co_key(r.get('事業所名')) == k]
    if len(h) == 1:
        return h[0]
    pre = sorted([r for r in act if len(co_key(r.get('事業所名'))) >= 3 and k.startswith(co_key(r.get('事業所名')))],
                 key=lambda r: -len(co_key(r.get('事業所名'))))
    if pre and (len(pre) == 1 or len(co_key(pre[0]['事業所名'])) > len(co_key(pre[1]['事業所名']))):
        return pre[0]
    return None


# ---------------- 前年の e-Gov 保存ZIP ----------------
def _zip_names(z: zipfile.ZipFile):
    out = []
    for info in z.infolist():
        name = info.filename
        if not (info.flag_bits & 0x800):  # UTF-8フラグなし：cp437で読まれた名前を元に戻す
            raw = name.encode("cp437")
            try:
                name = raw.decode("utf-8")
            except UnicodeDecodeError:
                name = raw.decode("shift_jis", errors="replace")
        out.append((name, info))
    return out


def read_egov_zip(data: bytes, fname: str) -> dict:
    z = zipfile.ZipFile(io.BytesIO(data))
    out = {"file": Path(fname).name, "forms": {}, "texts": {"forms": {}}, "ikkatsu": []}
    for name, info in _zip_names(z):
        b = name.split("/")[-1]
        if not b:
            continue
        if b == "kousei.xml":
            t = z.read(info).decode("utf-8")
            out["texts"]["kousei"] = t
            out["kousei"] = parse_xml(t)
        elif re.match(r"^\d{18}_01\.xml$", b):
            t = z.read(info).decode("utf-8")
            out["texts"]["forms"][b[:18]] = t
            out["forms"][b[:18]] = parse_xml(t)
    if "kousei" not in out:
        raise ValueError("e-Govの保存ZIPではありません（kousei.xmlがない）")
    for name, info in _zip_names(z):
        if not name.lower().endswith(".csv"):
            continue
        t = z.read(info).decode("utf-8", errors="replace").lstrip("﻿")
        if not t.startswith("JKNGAI_IKKATUDE"):
            continue
        rows = list(csv.reader(io.StringIO(t)))
        H = rows[1] if len(rows) > 1 else []
        for r in rows[2:]:
            if len(r) < 5:
                continue
            d = {h: (r[i] if i < len(r) else "").strip() for i, h in enumerate(H)}
            out["ikkatsu"].append({"name": d.get('事業の名称'), "zip": re.sub(r"\D", "", han(d.get('郵便番号', ''))), "addr": d.get('所在地'),
                                   "tel": han(d.get('電話番号', '')), "kyoku": d.get('管轄労働局'),
                                   "sho": (d.get('所轄労働基準監督署長名') or '').replace('ヶ', 'ケ'),
                                   "lh": [han(d.get(k) or '') for k in ('府県', '所掌', '管轄', '基幹番号', '枝番号')],
                                   "repTitle": d.get('過半数代表者職名'), "repName": d.get('過半数代表者氏名')})
    k = out["kousei"]
    out["pid"], out["code"], out["dest"], out["company"] = tag_text(k, '手続ID'), tag_text(k, '提出先識別子'), tag_text(k, '提出先名称'), tag_text(k, '法人団体名')
    out["eff"] = zip_eff(out)
    return out


def prev_general(p):
    if not p:
        return None
    return next((p["forms"][f] for f in ('495013320681030430', '495013320677030392', '495013320676030370', '495013320934031155') if f in p["forms"]), None)


def prev_special(p):
    if not p:
        return None
    return next((p["forms"][f] for f in ('495013320677030402', '495013320676030376', '495013320934031165') if f in p["forms"]), None)


def prev_henkei(p):
    return p["forms"].get('495013309667023097') if p else None


def zip_eff(z):
    g = prev_general(z)
    if g is not None:
        y = leaf(g, '協定の有効期間の上段括弧なし/開始年月日/年')
        if y:
            return [int(y), int(leaf(g, '協定の有効期間の上段括弧なし/開始年月日/月')), int(leaf(g, '協定の有効期間の上段括弧なし/開始年月日/日'))]
    h = prev_henkei(z)
    if h is not None:
        y = leaf(h, '協定の有効期間の起算年月日/年') or leaf(h, '対象期間の起算年月日/年')
        if y:
            return [int(y), int(leaf(h, '協定の有効期間の起算年月日/月') or leaf(h, '対象期間の起算年月日/月')),
                    int(leaf(h, '協定の有効期間の起算年月日/日') or leaf(h, '対象期間の起算年月日/日'))]
    return None


def split_dest(dest):
    m = re.match(r"^(.+?労働局),(.+?)労働基準監督署", dest or "")
    return [m.group(1), m.group(2).replace('ヶ', 'ケ')] if m else None


def group_of(pid):
    return 'drv' if pid == DRIVER_PID else 'std'


def learn_codes(code_table: dict, prevs):
    """前年ZIPの提出先コードを覚える（客様ツールの learnCode と同じ）。"""
    for z in prevs:
        d = split_dest(z.get("dest"))
        if d and z.get("code"):
            code_table[f"{group_of(z['pid'])}|{d[0]}|{d[1]}"] = z["code"]
    return code_table


def pick_prev(prevs, kind, Wd):
    c = [p for p in prevs if (prev_general(p) is not None if kind == '36' else prev_henkei(p) is not None)]
    if not c:
        return None
    cur = dkey(Wd.get("effStart"))
    older = sorted([p for p in c if p.get("eff") and cur and dkey(p["eff"]) < cur], key=lambda p: -dkey(p["eff"]))
    if older:
        return older[0]
    return sorted(c, key=lambda p: (-dkey(p.get("eff")), -(p.get("lastModified") or 0)))[0]


# ---------------- 事業場・モデル ----------------
def split_signer(s):
    s = re.sub(r"\s+", " ", nfkc_keep_circ(s or "")).strip()
    m = TITLE_RE.search(s)
    if not m:
        return {"co": s, "title": "", "name": ""}
    return {"co": s[:m.start()].strip(), "title": m.group(1), "name": re.sub(r" +", "　", s[m.end():].strip())}


def nfkc_keep_circ(s):
    from .textutil import nz
    return nz(s)


def csv_addr(J):
    return (J.get('都道府県名') or '') + (J.get('事業所所在地1') or '') + (J.get('事業所所在地2') or '')


def resolve_biz(Wd, J, pg, ps, ph, pk, src, notes, ikk):
    sig = split_signer(Wd.get("signer") or Wd.get("company") or "")
    prev_name = leaf(pg, '事業の名称') or leaf(ph, '事業の名称')
    formal = prev_name or J.get('事業所名')
    name = formal
    src["bname"] = '前年ZIP' if prev_name else 'CSV'
    wk, fk = co_key(sig["co"]), co_key(formal)
    branch = ''
    if wk and wk != fk:
        if wk.startswith(fk):
            branch = wk[len(fk):]
            name = re.sub(r"[\s　]+$", "", formal) + '　' + branch
            src["bname"] = 'Word'
            notes.append(f"協定書の事業場名「{sig['co']}」を採用（{'前年の届出' if prev_name else '事業所基本情報'}は「{formal}」）")
        elif not fk.startswith(wk):
            notes.append(f"協定書の会社名の表記「{sig['co']}」が正式名称「{formal}」と異なります（正式名称を採用。協定書の誤記でないか確認）")
    if prev_name and co_key(prev_name) != co_key(J.get('事業所名')) and not co_key(prev_name).startswith(co_key(J.get('事業所名'))):
        notes.append(f"前年の届出の事業場名「{prev_name}」が事業所基本情報「{J.get('事業所名')}」と異なります")
    p_zip = han((leaf(pg, '事業の所在地/郵便番号/配達番号') or '') + (leaf(pg, '事業の所在地/郵便番号/町域番号') or ''))
    p_addr = leaf(pg, '事業の所在地/住所') or leaf(ph, '事業の所在地')
    if pg is not None:
        tp = [han(leaf(pg, '事業の所在地/電話/' + k) or '') for k in ('市外局番', '市内局番', '加入者番号')]
    elif ph is not None:
        tp = [han(leaf(ph, '事業の所在地の電話番号/' + k) or '') for k in ('市外局番', '市内局番', '加入者番号')]
    else:
        tp = None
    p_tel = '-'.join(tp) if tp and all(tp) else ''
    c_addr, c_zip, c_tel = csv_addr(J), re.sub(r"\D", "", J.get('事業所郵便番号') or ''), J.get('事業所電話番号') or ''
    addr = p_addr or c_addr
    src["baddr"] = '前年ZIP' if p_addr else 'CSV'
    zp = p_zip if len(p_zip) == 7 else ''
    src["bzip"] = '前年ZIP' if zp else ''
    if not zp:
        if ad_key(addr) == ad_key(c_addr) or not p_addr:
            zp, src["bzip"] = c_zip, 'CSV'
        else:
            zp, src["bzip"] = c_zip, '推定'
            notes.append('郵便番号は前年の届出にないため事業所基本情報から入れました（住所と合っているか確認）')
    tel = p_tel or c_tel
    src["btel"] = '前年ZIP' if p_tel else 'CSV'
    if p_addr and ad_key(p_addr) != ad_key(c_addr):
        notes.append(f"所在地：前年の届出「{p_addr}」を採用（事業所基本情報は「{c_addr}」）")
    if p_tel and p_tel != c_tel:
        notes.append(f"電話：前年の届出「{p_tel}」を採用（事業所基本情報は「{c_tel}」）")
    ik = next((x for x in (ikk or []) if co_key(x["name"]) == co_key(name)), None)
    if ik:
        if ik.get("addr"):
            addr, src["baddr"] = ik["addr"], '前年ZIP'
        if len(ik.get("zip") or '') == 7:
            zp, src["bzip"] = ik["zip"], '前年ZIP'
        if ik.get("tel"):
            tel, src["btel"] = ik["tel"], '前年ZIP'
        notes.append(f"前年の一括届出の事業場一覧から「{ik['name']}」の所在地・電話{'・労働保険番号' if ik['lh'][3] else ''}{'・監督署' if ik.get('sho') else ''}を反映しました")
    elif branch and not (prev_name and branch in co_key(prev_name)):
        src["baddr"] = src["btel"] = '推定'
        if src["bzip"] != '':
            src["bzip"] = '推定'
        notes.append(f"事業場「{branch}」の所在地・電話番号は前年の届出・事業所基本情報に見当たりません。表示の住所（本社の可能性）を確認・修正してください")
    sig_f = ps if ps is not None else pg
    pT = leaf(sig_f, '使用者/職名') or leaf(ph, '使用者の職名') or ''
    pN = leaf(sig_f, '使用者/氏名') or leaf(ph, '使用者の氏名') or ''
    if sig["title"] and sig["name"]:
        oT, oN, src["bowner"] = sig["title"], sig["name"], 'Word'
    elif branch and pN and branch in co_key(prev_name or ''):
        oT, oN, src["bowner"] = pT, pN, '前年ZIP'
    elif J.get('事業主名'):
        oT, oN, src["bowner"] = J.get('事業主役職名') or pT, J['事業主名'], 'CSV'
    else:
        oT, oN, src["bowner"] = pT, pN, '前年ZIP' if pN else ''
    if pN and co_key(pN) != co_key(oN):
        notes.append(f"使用者：前年の届出は「{pT} {pN}」、今回は「{oT} {oN}」")
    if src["bowner"] == 'Word' and J.get('事業主名') and co_key(J['事業主名']) != co_key(oN):
        notes.append(f"使用者：協定書は「{oT} {oN}」、事業所基本情報は「{J.get('事業主役職名') or ''} {J['事業主名']}」です（協定書を採用。どちらが正しいか確認してください）")

    def pkv(t):
        e = first_tag(pk, '申請者情報')
        c = next((x for x in _children(e) if x.tag == t), None) if e is not None else None
        return "".join(c.itertext()).strip() if c is not None else ''
    oK = ''
    if co_key(oN) == co_key(J.get('事業主名')):
        oK = zen_kana(J.get('事業主名カナ'), True)
    elif co_key(oN) == co_key(pkv('氏名')):
        oK = zen_kana(pkv('氏名フリガナ'), True)

    def pfx(k):
        pf = pref_of(addr)
        pkn = PREF_KANA.get(pf) if pf else None
        z = zen_kana(k)
        return pkn + z if pkn and not z.startswith(pkn) else z
    aK = ''
    if pkv('住所フリガナ') and ad_loose(addr) == ad_loose(pkv('住所')):
        aK, src["bakana"] = pfx(pkv('住所フリガナ')), '前年ZIP'
    elif J.get('本社所在地カナ') and ad_loose(addr) == ad_loose(c_addr):
        aK, src["bakana"] = pfx(J['本社所在地カナ']), 'CSV'
    elif pref_of(addr):
        src["bakana"] = ''
        notes.append(f"所在地「{addr}」のフリガナは前年の届出・事業所基本情報から取れません。手順3の「所在地フリガナ」に入力してください（半角で入力しても全角に直します）")
    if oN and not oK:
        notes.append(f"使用者「{oN}」の氏名フリガナが取れません。手順3で入力してください")
    return {"name": name, "zip": zp, "addr": addr, "tel": tel, "ownerTitle": oT or '', "ownerName": oN or '', "ownerKana": oK, "addrKana": aK}


def biz_j(M, J):
    b = M["biz"]
    out = dict(J)
    out.update({'事業所名': b["name"], '都道府県名': '', '事業所所在地1': b["addr"], '事業所所在地2': '', '事業所郵便番号': b["zip"], '事業所電話番号': b["tel"],
                '事業主役職名': b["ownerTitle"], '事業主名': b["ownerName"], '事業主名カナ': b["ownerKana"], '本社所在地カナ': b["addrKana"], '__biz': True})
    return out


def build_model(Wd, J, prevs, kyoku_default, today, no_date_shift=False):
    p36, pH = pick_prev(prevs, '36', Wd), pick_prev(prevs, 'H', Wd)
    pg, ps, ph = prev_general(p36), prev_special(p36), prev_henkei(pH)
    src: dict = {}
    M: dict = {"src": src, "W": Wd, "used": {"word": Wd, "p36": p36, "pH": pH}}

    def pick(key, prev_val, rule):
        if prev_val:
            src[key] = '前年ZIP'
            return prev_val
        if rule:
            src[key] = '推定'
            return rule
        return ''
    ikk_all = [x for p in (p36, pH) if p for x in p.get("ikkatsu", [])]
    M["bizNotes"] = []
    pany = p36 or pH
    M["biz"] = resolve_biz(Wd, J, pg, ps, ph, pany["kousei"] if pany else None, src, M["bizNotes"], ikk_all)
    M["ikk"] = next((x for x in ikk_all if co_key(x["name"]) == co_key(M["biz"]["name"])), None)
    # 版2.4：様式（一般／特別／自動車運転者）は協定書を基本に、前年の届出の様式で補う
    M["psRaw"] = ps
    M["kindNotes"] = []
    ppid = p36.get("pid") if p36 else None
    ps_drv = ps is not None and any(c.tag == DRV_SECT for c in _children(a_root(ps)))
    M["psDrv"] = ps_drv
    prev_kind = '運転' if (ppid == DRIVER_PID or ps_drv) else ('特別' if ps is not None else ('一般' if ppid == '4950013320681000' else None))
    word_kind = '運転' if Wd.get("driver") else ('特別' if Wd.get("sp") else '一般')
    M["kind"], src["kind"] = word_kind, 'Word'
    if prev_kind == '運転' and word_kind != '運転':
        M["kind"], src["kind"] = '運転', '前年ZIP'
        M["kindNotes"].append('前年は自動車運転者の様式（第9号の3の5）で届け出ているため、同じ様式にしました')
    elif prev_kind == '特別' and word_kind == '一般':
        M["kind"], src["kind"] = '特別', '前年ZIP'
        M["kindNotes"].append('協定書から特別条項を読み取れませんでしたが、前年は特別条項付きで届け出ているため、特別条項付きにしました（内容は前年の届出から）')
    elif prev_kind and prev_kind != word_kind:
        M["kindNotes"].append(f"前年の届出の様式（{KIND_LABEL[prev_kind]}）と今回の協定書の内容が異なります（協定書を採用）")
    M["makeH"] = bool(Wd.get("hasHenkei"))
    if pg is not None and leaf(pg, '労働保険番号/基幹番号'):
        M["lh"] = '-'.join(han(leaf(pg, '労働保険番号/' + k) or '') for k in ('府県', '所掌', '管轄', '基幹番号', '枝番号'))
        src["lh"] = '前年ZIP'
    else:
        M["lh"] = ''
    M["jigyo"] = pick('jigyo', leaf(pg, '事業の種類/選択項目'), None)
    kyoku, sho = kyoku_default, J.get('監督署名') or ''
    src["sho"] = 'CSV' if sho else ''
    if not sho and pany:
        d = split_dest(pany.get("dest"))
        if d:
            kyoku, sho, src["sho"] = d[0], d[1], '前年ZIP'
    if M["ikk"]:
        if M["ikk"]["lh"][3]:
            M["lh"] = re.sub(r"-$", "", '-'.join(M["ikk"]["lh"]))
            src["lh"] = '前年ZIP'
        if M["ikk"].get("sho"):
            sho, src["sho"] = M["ikk"]["sho"], '前年ZIP'
            if M["ikk"].get("kyoku"):
                kyoku = M["ikk"]["kyoku"] if M["ikk"]["kyoku"].endswith('労働局') else M["ikk"]["kyoku"] + '労働局'
    M["kyoku"], M["sho"] = kyoku, sho
    M["effStart"], M["effEnd"], M["kisan"], M["dateShift"] = Wd.get("effStart"), Wd.get("effEnd"), Wd.get("kisan") or Wd.get("effStart"), None
    prev_eff = sorted([e for e in (p36 and p36.get("eff"), pH and pH.get("eff")) if e], key=lambda e: -dkey(e))
    prev_eff = prev_eff[0] if prev_eff else None

    def stale(n):
        return ((Wd.get("effEnd") and r2d(add_years_r(Wd["effEnd"], n)) < today)
                or (prev_eff and dkey(add_years_r(Wd["effStart"], n)) <= dkey(prev_eff)))
    if Wd.get("effStart") and not no_date_shift and stale(0):
        n = 1
        while n < 10 and stale(n):
            n += 1
        M["dateShift"] = {"n": n, "from": [Wd["effStart"], Wd.get("effEnd")], "prevEff": prev_eff}
        M["effStart"] = add_years_r(Wd["effStart"], n)
        M["effEnd"] = add_years_r(Wd["effEnd"], n) if Wd.get("effEnd") else add_year_minus_day(M["effStart"])
        M["kisan"] = add_years_r(M["kisan"], n)
        src["eff"] = '推定'
    PSECT = {'①': '下記2に該当しない労働者', '②': '一年単位の変形労働時間制により労働する労働者'}
    prev_rows = {'①': [], '②': []}
    if pg is not None:
        for k in ('①', '②'):
            for n in range(1, 5):
                b = f"時間外労働/{PSECT[k]}{n}"
                j = leaf(pg, f"{b}/時間外労働をさせる必要のある具体的事由/選択項目")
                g = leaf(pg, f"{b}/業務の種類/上段括弧なし/選択項目")
                if j or g:
                    num = lambda p: int(leaf(pg, p)) if leaf(pg, p) and leaf(pg, p).isdigit() and int(leaf(pg, p)) else None  # noqa: E731
                    prev_rows[k].append({"n": n, "j": j, "g": g,
                                         "d1": num(f"{b}/延長することができる時間数/一日/法定労働時間を超える時間数/時間"),
                                         "m1": num(f"{b}/延長することができる時間数/一箇月/法定労働時間を超える時間数/時間"),
                                         "y1": num(f"{b}/延長することができる時間数/一年/法定労働時間を超える時間数/時間")})
    # 版2.4：協定書（Word）から時間外の表を読めない時は、前年の届出の行で作る
    rows = [dict(r) for r in Wd["ot"]["rows"]]
    M["noOtWord"] = not rows
    if not rows and (prev_rows['①'] or prev_rows['②']):
        for k in ('①', '②'):
            for p in prev_rows[k]:
                gt = GYOMU_NAMES.get(p["g"] or '') or '（前年の届出の業務）'
                rows.append({"kubun": k, "jiyu": JIYU_NAMES.get(p["j"] or '', ''), "gyomu": gt, "gyomuList": [gt], "drv": False, "n": None,
                             "d1": p["d1"], "m1": p["m1"], "y1": p["y1"], "fromPrev": True})
        M["kindNotes"].append('協定書（Word）から時間外労働の表を読み取れなかったため、前年の届出の行（業務・事由・時間数）で36協定を作成しました。時間数が今回の協定書と同じか確認してください')
    # 版2.4：協定書で1行にまとめた業務を、前年の届出の行数に合わせて業務ごとに分ける
    for k in ('①', '②'):
        wr = [r for r in rows if r["kubun"] == k]
        if len(prev_rows[k]) > len(wr) and any(len(r["gyomuList"]) > 1 for r in wr):
            new = []
            for r in rows:
                if r["kubun"] == k and len(r["gyomuList"]) > 1:
                    new.extend({**r, "gyomu": g.strip(), "gyomuList": [g.strip()], "splitFrom": r["gyomu"], "drv": is_drv_text(g), "n": None}
                               for g in r["gyomuList"])
                else:
                    new.append(r)
            rows = new
    w_count = {k: len([r for r in rows if r["kubun"] == k]) for k in ('①', '②')}
    used = {'①': set(), '②': set()}

    def match_prev(r, k):
        L = prev_rows[r["kubun"]]
        m, how = None, ''
        if len(L) == w_count[r["kubun"]]:
            m, how = (L[k - 1] if k - 1 < len(L) else None), '順番'
        if not m:
            m = next((p for p in L if p["n"] not in used[r["kubun"]] and p["d1"] == r["d1"] and p["m1"] == r["m1"] and p["y1"] == r["y1"]), None)
            how = '時間数'
        if not m and k - 1 < len(L) and L[k - 1]["n"] not in used[r["kubun"]]:
            m, how = L[k - 1], '順番'
        if m:
            used[r["kubun"]].add(m["n"])
            return {**m, "how": how}
        # 版2.4：区分（①②）をまたいで、時間数が同じ行、または前年も今回も1行だけの場合は対応させる
        ok = '②' if r["kubun"] == '①' else '①'
        L2 = prev_rows[ok]
        m = next((p for p in L2 if p["n"] not in used[ok] and p["d1"] == r["d1"] and p["m1"] == r["m1"] and p["y1"] == r["y1"]), None)
        if not m and len(rows) == 1 and len(prev_rows['①']) + len(prev_rows['②']) == 1:
            m = L2[0] if L2 else None
        if m:
            used[ok].add(m["n"])
            M["kindNotes"].append(f"時間外労働「{flat(r['gyomu'])}」は、協定書では{'①（下記2に該当しない労働者）' if r['kubun'] == '①' else '②（1年単位の変形労働時間制）'}の欄ですが、"
                                  f"前年の届出では{ok}の欄でした。協定書どおり{r['kubun']}で作成しています（前年の内容は引き継ぎ済み）")
            return {**m, "how": '時間数'}
        return None

    def gyomu_code(text):
        g = first_rule(text, GYOMU_RULES)
        if not g and '現場' in text:
            g = next((c for p, c in GENBA_BY_JIGYO if (M["jigyo"] or '').startswith(p)), None)
        return g
    M["ot"] = []
    cnt = {'①': 0, '②': 0}
    for i, r in enumerate(rows):
        cnt[r["kubun"]] += 1
        pm = match_prev(r, cnt[r["kubun"]])
        M["ot"].append({"kubun": r["kubun"], "jiyuText": r["jiyu"], "gyomuText": r["gyomu"], "multi": len(r["gyomuList"]) > 1,
                        "splitFrom": r.get("splitFrom"), "drv": bool(r.get("drv")),
                        "jiyu": pick(f"ot{i}j", pm and pm["j"], first_rule(r["jiyu"], JIYU_RULES) or '16'),
                        "gyomu": pick(f"ot{i}g", pm and pm["g"], gyomu_code(r["gyomu"])), "prev": pm, "prevExists": pg is not None,
                        "n": r["n"] if r["n"] is not None else '', "sh": 8, "sm": 0, "d1": r["d1"], "m1": r["m1"], "y1": r["y1"]})
    # 版2.4：運転の様式では、業務の種類が「12 輸送・機械運転」「13 自動車運転」の行も運転業務とみなす
    if M["kind"] == '運転':
        for o in M["ot"]:
            if not o["drv"] and str(o["gyomu"]) in ('12', '13') and not re.search(r"機械運転|クレーン|フォークリフト", flat(o["gyomuText"])):
                o["drv"] = True
        if not any(o["drv"] for o in M["ot"]) and len(M["ot"]) == 1:
            M["ot"][0]["drv"] = True
    hk = Wd.get("henkei") or {}
    if hk.get("daily"):
        for o in M["ot"]:
            if o["kubun"] == '②':
                o["sh"], o["sm"] = hk["daily"]
    # 版2.4：協定書に時間外の表も休日の表も無い時は、前年の届出の休日労働の行で作る
    hrows = [dict(h) for h in Wd["hol"]]
    prev_hol_n = len([n for n in (1, 2) if leaf(pg, f"休日労働{n}/業務の種類/上段括弧なし/選択項目") or leaf(pg, f"休日労働{n}/休日労働をさせる必要のある具体的事由/選択項目")])
    if not hrows and M["noOtWord"] and prev_hol_n:
        def _hm(n, which):
            b = f"休日労働{n}/労働させることができる法定休日における始業及び終業の時刻/{which}"
            x = leaf(pg, f"{b}/時")
            return [int(x), int(leaf(pg, f"{b}/分") or 0)] if x not in (None, '') else None
        for n in range(1, prev_hol_n + 1):
            gt = GYOMU_NAMES.get(leaf(pg, f"休日労働{n}/業務の種類/上段括弧なし/選択項目") or '', '')
            cnt_v = leaf(pg, f"休日労働{n}/労働させることができる法定休日の日数/休日回数")
            hrows.append({"jiyu": JIYU_NAMES.get(leaf(pg, f"休日労働{n}/休日労働をさせる必要のある具体的事由/選択項目") or '', ''), "gyomu": gt, "gyomuList": [gt],
                          "kyujitsu": '', "nissu": '', "unit": '', "count": int(cnt_v) if cnt_v and cnt_v.isdigit() and int(cnt_v) else None,
                          "prevUnit": leaf(pg, f"休日労働{n}/労働させることができる法定休日の日数/選択項目") or '',
                          "start": _hm(n, '始業時刻'), "end": _hm(n, '終業時刻'), "n": None})
    if prev_hol_n > len(hrows) and any(len(h["gyomuList"]) > 1 for h in hrows):
        hrows = [x for h in hrows for x in ([{**h, "gyomu": g.strip(), "gyomuList": [g.strip()], "splitFrom": h["gyomu"], "n": None} for g in h["gyomuList"]]
                                             if len(h["gyomuList"]) > 1 else [h])]
    M["hol"] = []
    for i, h in enumerate(hrows[:2]):
        base = f"休日労働{i + 1}"
        k = h["kyujitsu"]
        if re.search(r"勤務計画|カレンダー|シフト", k):
            kr = '10'
        elif '土日祝' in k:
            kr = '1'
        elif '土' in k and '日' in k:
            kr = '2'
        elif '日曜' in k:
            kr = '4'
        else:
            kr = '11' if k else '10'
        pj, pgy = leaf(pg, f"{base}/休日労働をさせる必要のある具体的事由/選択項目"), leaf(pg, f"{base}/業務の種類/上段括弧なし/選択項目")
        M["hol"].append({"prev": {"j": pj, "g": pgy} if (pj or pgy) else None, "splitFrom": h.get("splitFrom"), "jiyuText": h["jiyu"], "gyomuText": h["gyomu"],
                         "jiyu": pick(f"h{i}j", pj, first_rule(h["jiyu"], JIYU_RULES) or '16'),
                         "gyomu": pick(f"h{i}g", pgy, gyomu_code(h["gyomu"])),
                         "kyujitsu": pick(f"h{i}k", leaf(pg, f"{base}/所定休日/選択項目"), kr),
                         "unit": HOL_UNIT.get(h["unit"], '') or h.get("prevUnit", ''), "count": h["count"] if h["count"] is not None else '',
                         "sh": h["start"][0] if h["start"] else '', "sm": h["start"][1] if h["start"] else '',
                         "eh": h["end"][0] if h["end"] else '', "em": h["end"][1] if h["end"] else '', "n": h["n"] if h["n"] is not None else ''})
    M["sp"] = None
    M["spJiyuPrev"] = None
    M["measDiff"] = None
    M["measFromPrev"] = None
    mt_prev = ('限度時間を超えて労働させる労働者に対する健康及び福祉を確保するための措置' if ps_drv
               else '限度時間を超えて労働する労働者に対する健康及び福祉を確保するための措置')
    if not Wd.get("sp") and M["kind"] != '一般' and ps is not None:
        # 版2.4：協定書に特別条項が無いが前年が特別条項付き＝前年の届出の値で作る
        R = f"{DRV_SECT}/一行目" if ps_drv else '一行目'
        mh = ('延長することができる時間数及び休日労働の時間数/法定労働時間を超える時間数' if ps_drv
              else '延長することができる時間数及び休日労働の時間数/法定労働時間を超える労働時間数')

        def num(path):
            return _num(leaf(ps, path), '')
        meas = [i + 1 for i, t in enumerate(MEASURE_TAGS) if leaf(ps, f"{mt_prev}/チェックボックス/{t}")]
        M["sp"] = {"d1": num(f"{R}/一日/延長することができる時間数/法定労働時間を超える時間数/時間"), "m1": num(f"{R}/一箇月/{mh}/時間"),
                   "count": num(f"{R}/一箇月/限度時間を超えて労働させることができる回数"),
                   "y1": num(f"{R}/一年/延長することができる時間数/法定労働時間を超える時間数/時間"),
                   "rate": num(f"{R}/一箇月/限度時間を超えた場合の割増賃金率/数値入力") or 25,
                   "tetsuzuki": leaf(ps, '限度時間を超えて労働させる場合における手続/選択項目') or '1', "meas": meas,
                   "mtext": leaf(ps, f"{mt_prev}/具体的内容") or '、'.join(MEASURE_TEXT[v] for v in meas if v in MEASURE_TEXT)}
        src["sp"], src["meas"] = '前年ZIP', '前年ZIP'
        M["kindNotes"].append('特別条項の時間数・回数・割増率・健康福祉確保措置は前年の届出の値です。今回の協定書と合っているか確認してください')
    elif not Wd.get("sp") and M["kind"] != '一般':
        M["sp"] = {"d1": '', "m1": '', "count": '', "y1": '', "rate": 25, "tetsuzuki": '1', "meas": [], "mtext": ''}
        src["sp"] = '推定'
        M["kindNotes"].append('特別条項の内容を協定書・前年の届出から読み取れません。下の特別条項の欄に入力してください')
    if Wd.get("sp"):
        mt = mt_prev
        meas = list(Wd["sp"]["measures"])
        src["meas"] = 'Word'
        pm = [i + 1 for i, t in enumerate(MEASURE_TAGS) if ps is not None and leaf(ps, f"{mt}/チェックボックス/{t}")]
        if not meas and pm:
            meas, src["meas"] = pm, '前年ZIP'
        M["measDiff"] = pm if (Wd["sp"]["measures"] and pm and pm != Wd["sp"]["measures"]) else None
        # 版2.4：協定書から読めた措置が前年の届出の一部だけなら、前年の届出（選択と具体的内容）を引き継ぐ
        if M["measDiff"] and all(v in pm for v in Wd["sp"]["measures"]):
            meas, src["meas"] = pm, '前年ZIP'
            M["measFromPrev"] = leaf(ps, f"{mt}/具体的内容") or ''
            M["measDiff"] = None
            M["kindNotes"].append('健康福祉確保措置は、協定書から読み取れた番号が前年の届出の一部だったため、前年の届出（' + '・'.join(map(str, pm)) + '番）を引き継ぎました')
        d1 = None
        if ps is not None:
            d1 = (leaf(ps, '一行目/一日/延長することができる時間数/法定労働時間を超える時間数/時間')
                  or leaf(ps, f'{DRV_SECT}/一行目/一日/延長することができる時間数/法定労働時間を超える時間数/時間'))
        wd1 = Wd["sp"].get("d1")
        M["sp"] = {"m1": Wd["sp"]["m1"], "y1": Wd["sp"]["y1"], "count": Wd["sp"]["count"],
                   "rate": Wd["sp"]["rate"] if Wd["sp"]["rate"] is not None else 25, "tetsuzuki": Wd["sp"]["tetsuzuki"],
                   "d1": wd1 if wd1 is not None else (d1 if d1 is not None else ''), "meas": meas}
        if wd1 is None and d1 is not None:
            src["spd1"] = '前年ZIP'
        M["sp"]["mtext"] = M["measFromPrev"] or '、'.join(MEASURE_TEXT[v] for v in meas if v in MEASURE_TEXT)
        if ps is not None and leaf(ps, '一行目/臨時的に限度時間を超えて労働させることができる場合/選択項目'):
            M["spJiyuPrev"] = ps
    M["make36"] = len(M["ot"]) > 0  # 版2.4：自動車運転者の様式にも対応したため、運転でも作る
    if M["kind"] != '一般' and not M["sp"]:
        M["sp"] = {"d1": '', "m1": '', "count": '', "y1": '', "rate": 25, "tetsuzuki": '1', "meas": [], "mtext": ''}
    M.update({"seiritsu": '', "todokede": '', "repTitle": '', "repName": '', "senshutsu": '2'})
    if M["makeH"]:
        H = hk
        hm = H.get("daily") or [8, 0]
        start = add_years_r(H["start"], M["dateShift"]["n"]) if (H.get("start") and M["dateShift"]) else (H.get("start") or M["effStart"])
        days = H.get("days") or ''
        total_hours = H.get("tableHours") or (days * (hm[0] + hm[1] / 60) if days else 0)
        pd = (r2d(add_year_minus_day(start)) - r2d(start)).days + 1 if start else 365
        avg = ['', '']
        if total_hours:
            mins = math.floor(total_hours * 60 * 7 / pd)
            avg = [mins // 60, mins % 60]
        consec = H.get("consec") or 6
        joji = leaf(ph, '常時使用する労働者数')
        x = {"jigyoText": leaf(ph, '事業の種類') or zen((J.get('事業内容') or '')[:20]) or JIGYO_NAMES.get(M["jigyo"], ''), "joji": han(joji) if joji else '',
             "gaito": leaf(ph, '該当労働者数') or '', "minor": '0', "start": start, "avgH": avg[0], "avgM": avg[1], "dayH": hm[0], "dayM": hm[1],
             "weekH": '', "weekM": '', "days": days, "w48streak": 0, "w48count": 0, "consec": consec, "tokutei": '', "tokuteiConsec": 0,
             "oldStart": None, "oldDayH": leaf(ph, '労働時間が最も長い日の労働時間数/時間') or '', "oldDayM": leaf(ph, '労働時間が最も長い日の労働時間数/分') or '',
             "oldWeekH": leaf(ph, '労働時間が最も長い週の労働時間数/時間') or '', "oldWeekM": leaf(ph, '労働時間が最も長い週の労働時間数/分') or '',
             "oldDays": leaf(ph, '対象期間中の総労働日数') or '', "daysMax": bool(H.get("daysMax"))}
        if ph is not None:
            ys = [leaf(ph, f'対象期間の起算年月日/{k}') for k in ('年', '月', '日')]
            x["oldStart"] = [int(v) for v in ys] if all(v and v.isdigit() for v in ys) else None
            src.update({"hjigyo": '前年ZIP', "hjoji": '前年ZIP', "hgaito": '前年ZIP', "hold": '前年ZIP'})
        M["h"] = x
        estimate_gaito(M)
        if ph is not None and leaf(ph, '労働時間が最も長い週の労働時間数/時間'):
            x["weekH"] = leaf(ph, '労働時間が最も長い週の労働時間数/時間')
            x["weekM"] = leaf(ph, '労働時間が最も長い週の労働時間数/分') or 0
            src["hweek"] = '前年ZIP'
        else:
            w = min(consec, 6) * (hm[0] * 60 + hm[1])
            x["weekH"], x["weekM"] = w // 60, w % 60
            src["hweek"] = '推定'
        if H.get("days"):
            src["hdays"] = '推定' if (H.get("daysMax") or H.get("daysFromHours")) else 'Word'
        M["h"] = x
    return M


def apply_manual(M, manual: dict):
    """画面の「返送後に入力する項目」と各欄の手直し（人が入れる値）を反映する。"""
    for k in ("seiritsu", "todokede", "repTitle", "repName", "senshutsu"):
        if manual.get(k) not in (None, ""):
            M[k] = str(manual[k])
    for k, v in (manual.get("overrides") or {}).items():  # 例: "biz.addrKana": "..."
        obj = M
        ks = k.split(".")
        for p in ks[:-1]:
            obj = obj[int(p)] if isinstance(obj, list) else obj[p]
        obj[ks[-1]] = v
        mark = SCREEN_SRC.get(k)
        if mark:
            M["src"][mark] = '画面'  # 人が入れた値＝「推定」「前年ZIP」の印・注意を出さない
    if "kind" in (manual.get("overrides") or {}):  # 版2.4：画面で様式を選び直した時
        if M["kind"] != '一般' and not M.get("sp"):
            M["sp"] = {"d1": '', "m1": '', "count": '', "y1": '', "rate": 25, "tetsuzuki": '1', "meas": [], "mtext": ''}
        if M["kind"] == '運転' and not any(o.get("drv") for o in M["ot"]):
            for o in M["ot"]:
                o["drv"] = is_drv_text(o["gyomuText"]) or str(o["gyomu"]) in ('12', '13')
    for o in M["ot"]:
        o["drv"] = bool(o.get("drv"))
    estimate_gaito(M)  # 手書きの人数を画面で入れた後にも、1年変形の該当労働者数を埋める
    return M


# 画面で入れた欄 → 出どころの印（src のキー）
SCREEN_SRC = {"kind": "kind", "h.gaito": "hgaito", "h.joji": "hjoji", "h.jigyoText": "hjigyo", "lh": "lh", "sp.meas": "meas"}


def hol_count(M, i):
    """休日労働 i 行目の人数。空なら同じ行の時間外の人数（客様ツール版2.0と同じ）。"""
    n = M["hol"][i]["n"]
    if n in ('', None):
        n = M["ot"][i]["n"] if i < len(M["ot"]) else ''
    return '' if n is None else n


def estimate_gaito(M):
    """1年変形の「該当労働者数」が空で前年ZIPから来ていない時だけ、時間外の表「②1年単位の変形労働時間制により労働する労働者」の
    人数の合計で仮置き（画面で確認）。同じ人が複数の行に出る協定書では多めになるため、印は「推定」。"""
    x = M.get("h")
    if not x or M["src"].get("hgaito") in ('前年ZIP', '画面'):
        return
    if x.get("gaito") not in (None, '') and M["src"].get("hgaito") != '推定':
        return  # 人数の出どころが推定以外（協定書など）＝触らない。推定は人数が増えたら計算し直す
    ns = []
    for o in M["ot"]:
        n = o["n"]
        if o["kubun"] == '②' and (isinstance(n, int) or (isinstance(n, str) and n.isdigit())):
            ns.append(int(n))
    if ns and sum(ns) > 0:
        x["gaito"], M["src"]["hgaito"] = str(sum(ns)), '推定'


# ---------------- 様式XML ----------------
class Form:
    def __init__(self, xml: bytes):
        self.doc = parse_xml(xml)
        self.a = a_root(self.doc)
        for el in self.a.iter():
            if el is not self.a and isinstance(el.tag, str) and not _children(el):
                el.text = None
        self.set('Xmit', '0')

    def find(self, path):
        e = self.a
        for s in path.split('/'):
            e = next((c for c in _children(e) if c.tag == s), None)
            if e is None:
                raise KeyError('項目が見つかりません: ' + path)
        return e

    def set(self, path, v):
        e = self.find(path)
        e.text = None if v is None or v == '' else str(v)

    def date(self, path, t, era='年号'):
        if not t:
            return
        self.set(f"{path}/{era}", '令和')
        self.set(f"{path}/年", t[0])
        self.set(f"{path}/月", t[1])
        self.set(f"{path}/日", t[2])

    def hm(self, path, h, m=0):
        if h == '' or h is None:
            return
        self.set(f"{path}/時間", h)
        self.set(f"{path}/分", 0 if m == '' or m is None else m)

    def xml(self) -> str:
        return '<?xml version="1.0" encoding="UTF-8"?>\n' + etree.tostring(self.doc, encoding="unicode")


def addr_of(J):
    return (J.get('都道府県名') or '') + (J.get('事業所所在地1') or '') + (J.get('事業所所在地2') or '')


def tel_parts(J):
    t = han(J.get('事業所電話番号') or '')
    t = re.sub(r"[‐―−ー]", "-", t)
    t = re.sub(r"[()（）]", "-", t)
    t = re.sub(r"-+", "-", t)
    t = re.sub(r"^-|-$", "", t).split('-')
    return t if len(t) == 3 and all(re.fullmatch(r"\d+", x) for x in t) else None


def fill_sign(F, M, J):
    F.date('協定の成立年月日', parse_r(M["seiritsu"]) if M["seiritsu"] else None)
    F.set('労働者の過半数を代表する者/職名', M["repTitle"])
    F.set('労働者の過半数を代表する者/氏名', M["repName"])
    F.set('協定の当事者の選出方法/選択項目', M["senshutsu"])
    F.set('労働組合が全ての労働者の過半数又は代表する者が全ての労働者の過半数を代表する者であることの確認チェックボックス', '1')
    F.set('労働者の過半数を代表する者が監督又は管理の地位にある者でなく投票挙手等の方法による手続により選出された者であつて使用者の意向に基づき選出されたものでないことの確認チェックボックス', '1')
    F.date('届出年月日', parse_r(M["todokede"]) if M["todokede"] else None)
    F.set('使用者/職名', J.get('事業主役職名'))
    F.set('使用者/氏名', J.get('事業主名'))
    F.set('宛先署名', SHO_DISPLAY.get(M["sho"], M["sho"]))


def fill_36_general(F, M, J, sign_here):
    if M["lh"]:
        p = re.sub(r"[^\d]", "", han(M["lh"]))
        for k, a, b in (('府県', 0, 2), ('所掌', 2, 3), ('管轄', 3, 5), ('基幹番号', 5, 11), ('枝番号', 11, 14)):
            F.set(f"労働保険番号/{k}", zen(p[a:b]))
    if J.get('法人番号'):
        F.set('法人番号', zen(J['法人番号']))
    F.set('事業の種類/選択項目', M["jigyo"])
    F.set('事業の名称', zen(J.get('事業所名')))
    zp = re.sub(r"\D", "", J.get('事業所郵便番号') or '')
    F.set('事業の所在地/郵便番号/配達番号', zen(zp[:3]))
    F.set('事業の所在地/郵便番号/町域番号', zen(zp[3:]))
    F.set('事業の所在地/住所', zen(addr_of(J)))
    t = tel_parts(J)
    if t:
        for i, k in enumerate(('市外局番', '市内局番', '加入者番号')):
            F.set(f"事業の所在地/電話/{k}", zen(t[i]))
    F.date('協定の有効期間の上段括弧なし/開始年月日', M["effStart"])
    F.date('協定の有効期間の上段括弧なし/終了年月日', M["effEnd"])
    try:
        F.set('所定労働時間の1日', '１日')  # 自動車運転者の様式（9号の3の5）には無い欄
    except KeyError:
        pass
    F.date('延長することができる時間数の起算日', M["kisan"])
    c = {'①': 0, '②': 0}
    for o in M["ot"]:
        c[o["kubun"]] += 1
        if c[o["kubun"]] > 4:
            continue
        b = f"時間外労働/{'下記2に該当しない労働者' if o['kubun'] == '①' else '一年単位の変形労働時間制により労働する労働者'}{c[o['kubun']]}"
        F.set(f"{b}/時間外労働をさせる必要のある具体的事由/選択項目", o["jiyu"])
        F.set(f"{b}/業務の種類/上段括弧なし/選択項目", o["gyomu"])
        F.set(f"{b}/労働者数", o["n"])
        F.hm(f"{b}/所定労働時間の上段括弧なし", o["sh"], o["sm"])
        F.hm(f"{b}/延長することができる時間数/一日/法定労働時間を超える時間数", o["d1"])
        F.hm(f"{b}/延長することができる時間数/一箇月/法定労働時間を超える時間数", o["m1"])
        F.hm(f"{b}/延長することができる時間数/一年/法定労働時間を超える時間数", o["y1"])
    for i, o in enumerate(M["hol"]):
        b = f"休日労働{i + 1}"
        n = hol_count(M, i)
        F.set(f"{b}/休日労働をさせる必要のある具体的事由/選択項目", o["jiyu"])
        F.set(f"{b}/業務の種類/上段括弧なし/選択項目", o["gyomu"])
        F.set(f"{b}/労働者数", n)
        F.set(f"{b}/所定休日/選択項目", o["kyujitsu"])
        F.set(f"{b}/労働させることができる法定休日の日数/選択項目", o["unit"])
        F.set(f"{b}/労働させることができる法定休日の日数/休日回数", o["count"])
        t = f"{b}/労働させることができる法定休日における始業及び終業の時刻"
        if o["sh"] != '':
            F.set(f"{t}/始業時刻/時", o["sh"])
            F.set(f"{t}/始業時刻/分", 0 if o["sm"] == '' else o["sm"])
        if o["eh"] != '':
            F.set(f"{t}/終業時刻/時", o["eh"])
            F.set(f"{t}/終業時刻/分", 0 if o["em"] == '' else o["em"])
    F.set('時間外労働及び休日労働を合算した時間数の確認チェックボックス', '1')
    if sign_here:
        fill_sign(F, M, J)


def fill_36_special(F, M, J):
    sp, ps = M["sp"], M["spJiyuPrev"]
    F.date('一年の起算日', M["kisan"])
    for i, o in enumerate(M["ot"][:8]):
        b = f"{KANJI_ROW[i]}行目"
        F.set(f"{b}/臨時的に限度時間を超えて労働させることができる場合/選択項目",
              (leaf(ps, f"{b}/臨時的に限度時間を超えて労働させることができる場合/選択項目") if ps is not None else None) or o["jiyu"])
        F.set(f"{b}/業務の種類/上段括弧なし/選択項目", o["gyomu"])
        F.set(f"{b}/労働者数", o["n"])
        if sp["d1"] != '' and sp["d1"] is not None:
            F.hm(f"{b}/一日/延長することができる時間数/法定労働時間を超える時間数", sp["d1"])
        F.set(f"{b}/一箇月/限度時間を超えて労働させることができる回数", sp["count"])
        F.hm(f"{b}/一箇月/延長することができる時間数及び休日労働の時間数/法定労働時間を超える労働時間数", sp["m1"])
        F.set(f"{b}/一箇月/限度時間を超えた場合の割増賃金率/数値入力", sp["rate"])
        F.hm(f"{b}/一年/延長することができる時間数/法定労働時間を超える時間数", sp["y1"])
        F.set(f"{b}/一年/限度時間を超えた場合の割増賃金率/数値入力", sp["rate"])
    F.set('限度時間を超えて労働させる場合における手続/選択項目', sp["tetsuzuki"])
    mt = '限度時間を超えて労働する労働者に対する健康及び福祉を確保するための措置'
    for v in sp["meas"]:
        F.set(f"{mt}/チェックボックス/{MEASURE_TAGS[v - 1]}", v)
    F.set(f"{mt}/具体的内容", zen(sp["mtext"] or ''))
    F.set('時間外労働及び休日労働を合算した時間数の確認チェックボックス', '1')
    fill_sign(F, M, J)


def fill_36_driver(F, M, J):
    """自動車運転者の様式（第9号の3の5）の特別条項（客様ツール版2.4 fill36Driver）。運転業務と、それ以外の者を別の欄に各4行まで。"""
    sp, ps = M["sp"], M.get("psRaw")
    F.date('一年の起算日', M["kisan"])
    idx = {'drv': 0, 'oth': 0}
    for o in M["ot"]:
        g = 'drv' if o.get("drv") else 'oth'
        if idx[g] >= 4:
            continue
        sect = DRV_SECT if o.get("drv") else '下記2以外の者'
        b = f"{sect}/{KANJI_ROW[idx[g]]}行目"
        idx[g] += 1
        pj = leaf(ps, f"{b}/臨時的に限度時間を超えて労働させることができる場合/選択項目") if ps is not None else None
        F.set(f"{b}/臨時的に限度時間を超えて労働させることができる場合/選択項目", pj or o["jiyu"])
        F.set(f"{b}/業務の種類/上段括弧なし/選択項目", o["gyomu"])
        F.set(f"{b}/労働者数", o["n"])
        if sp["d1"] != '' and sp["d1"] is not None:
            F.hm(f"{b}/一日/延長することができる時間数/法定労働時間を超える時間数", sp["d1"])
        F.set(f"{b}/一箇月/限度時間を超えて労働させることができる回数", sp["count"])
        F.hm(f"{b}/一箇月/延長することができる時間数及び休日労働の時間数/法定労働時間を超える時間数", sp["m1"])
        F.set(f"{b}/一箇月/限度時間を超えた場合の割増賃金率/数値入力", sp["rate"])
        F.hm(f"{b}/一年/延長することができる時間数/法定労働時間を超える時間数", sp["y1"])
        F.set(f"{b}/一年/限度時間を超えた場合の割増賃金率/数値入力", sp["rate"])
    F.set('限度時間を超えて労働させる場合における手続/選択項目', sp["tetsuzuki"])
    mt = '限度時間を超えて労働させる労働者に対する健康及び福祉を確保するための措置'
    for v in sp["meas"]:
        F.set(f"{mt}/チェックボックス/{MEASURE_TAGS[v - 1]}", v)
    F.set(f"{mt}/具体的内容", zen(sp["mtext"] or ''))
    F.set('時間外労働及び休日労働を合算した時間数の確認チェックボックス', '1')
    fill_sign(F, M, J)

def fill_henkei(F, M, J):
    x = M["h"]
    F.set('事業の種類', zen(x["jigyoText"]))
    F.set('事業の名称', zen(J.get('事業所名')))
    F.set('事業の所在地', zen(addr_of(J)))
    t = tel_parts(J)
    if t:
        for i, k in enumerate(('市外局番', '市内局番', '加入者番号')):
            F.set(f"事業の所在地の電話番号/{k}", zen(t[i]))
    F.set('常時使用する労働者数', x["joji"])
    F.set('該当労働者数', x["gaito"])
    F.set('該当労働者数の満18歳未満の者', 0 if x["minor"] == '' else x["minor"])
    F.set('対象期間指定', '期間')
    F.date('対象期間の起算年月日', x["start"], '和暦')
    F.set('対象期間/数', 1)
    F.set('対象期間/単位', '年')
    for p in ('対象期日の開始年月日', '対象期日の終了年月日', '協定の有効期日の開始年月日', '協定の有効期日の終了年月日', '旧協定の対象期日の開始年月日', '旧協定の対象期日の終了年月日'):
        F.set(f"{p}/和暦", '令和')
    F.set('特定期間', zen(x["tokutei"] or ''))
    F.hm('対象期間中の1週間の平均労働時間数', x["avgH"], x["avgM"])
    F.set('協定の有効期間指定', '期間')
    F.date('協定の有効期間の起算年月日', M["effStart"], '和暦')
    F.set('協定の有効期間/数', 1)
    F.set('協定の有効期間/単位', '年')
    F.hm('労働時間が最も長い日の労働時間数', x["dayH"], x["dayM"])
    F.hm('労働時間が最も長い週の労働時間数', x["weekH"], x["weekM"])
    F.set('対象期間中の総労働日数', x["days"])
    F.set('労働時間が48時間を超える週の最長連続週数', x["w48streak"])
    F.set('対象期間中の労働時間が48時間を超える週数', x["w48count"])
    F.set('対象期間中の最も長い連続労働日数', x["consec"])
    F.set('特定期間中の最も長い連続労働日数', 0 if x["tokuteiConsec"] == '' else x["tokuteiConsec"])
    if x["oldStart"]:
        F.set('旧協定の対象期間指定/期間', '期間')
        F.date('旧協定の対象期間の起算年月日', x["oldStart"], '和暦')
        F.set('旧協定の対象期間/数', 1)
        F.set('旧協定の対象期間/単位', '年')
    F.hm('旧協定の労働時間が最も長い日の労働時間数', x["oldDayH"], x["oldDayM"])
    F.hm('旧協定の労働時間が最も長い週の労働時間数', x["oldWeekH"], x["oldWeekM"])
    F.set('旧協定の対象期間中の総労働日数', x["oldDays"])
    F.date('協定の成立年月日', parse_r(M["seiritsu"]) if M["seiritsu"] else None)
    F.set('労働者の過半数を代表する者/職名', M["repTitle"])
    F.set('労働者の過半数を代表する者/氏名', M["repName"])
    F.set('労働者の過半数を代表する者/選出方法', SENSHUTSU_TXT.get(M["senshutsu"]))
    F.set('労働組合が全ての労働者の過半数又は代表する者が全ての労働者の過半数を代表する者であることの確認チェックボックス', '1')
    F.set('労働者の過半数を代表する者が監督又は管理の地位にある者でなく投票挙手等の方法による手続により選出された者であつて使用者の意向に基づき選出されたものでないことの確認チェックボックス', '1')
    F.date('報告年月日', parse_r(M["todokede"]) if M["todokede"] else None)
    F.set('使用者の職名', J.get('事業主役職名'))
    F.set('使用者の氏名', J.get('事業主名'))
    F.set('宛先署名', SHO_DISPLAY.get(M["sho"], M["sho"]))


def build_kousei(P, M, J, JC, attach, code, renrakusaki) -> str:
    doc = parse_xml((TEMPLATES / P["id"] / "kousei.xml").read_bytes())

    def g(t):
        return first_tag(doc, t)
    g('手続ID').text = P["id"]
    g('手続名称').text = P["name"]
    hojin = bool(JC.get('法人番号')) or bool(re.search(r"株式会社|有限会社|合同会社|法人", JC.get('事業所名') or ''))
    ck = kana_full(JC.get('事業所名カナ')).replace('　', '')
    for kj, kk in HOJIN_KANA:
        if kj in (JC.get('事業所名') or '') and kk not in ck:
            ck = kk + ck if JC['事業所名'].startswith(kj) else ck + kk
    addr = addr_of(J)
    ak = J.get('本社所在地カナ') or ''
    if not J.get('__biz') and J.get('都道府県名') == '茨城県' and not ak.startswith('ｲﾊﾞﾗｷ'):
        ak = 'ｲﾊﾞﾗｷｹﾝ' + ak
    vals = {'氏名': J.get('事業主名'), '氏名フリガナ': zen_kana(J.get('事業主名カナ'), True), '役職': J.get('事業主役職名'),
            '法人団体名': (JC.get('事業所名') or '').replace('　', '') if hojin else '', '法人団体名フリガナ': ck if hojin else '',
            '郵便番号': re.sub(r"\D", "", J.get('事業所郵便番号') or ''), '住所': zen(addr), '住所フリガナ': zen_kana(ak), '電話番号': J.get('事業所電話番号')}
    for e in _children(g('申請者情報')):
        e.text = vals.get(e.tag) or None
    for e in _children(g('連絡先情報')):
        e.text = renrakusaki.get(e.tag) or None
    g('提出先識別子').text = code or None
    g('提出先名称').text = f"{M['kyoku']},{M['sho'].replace('ヶ', 'ケ')}労働基準監督署" if code else None
    ki = g('構成情報')
    for e in list(ki.iter('添付書類属性情報')) + list(ki.iter('申請書属性情報')):
        e.getparent().remove(e)

    def mk(name, pairs):
        e = etree.Element(name)
        for t, v in pairs:
            c = etree.SubElement(e, t)
            c.text = v if v not in (None, '') else None
        return e
    ref = g('提出先情報')
    pos = list(ki).index(ref) + 1
    for a in attach:
        ki.insert(pos, mk('添付書類属性情報', [('添付種別', '添付'), ('添付書類名称', a["label"]), ('添付書類ファイル名称', a["name"]), ('提出情報', '1')]))
        pos += 1
    for fid, ver, fname in P["forms"]:
        ki.append(mk('申請書属性情報', [('申請書様式ID', fid), ('申請書様式バージョン', ver), ('申請書様式名称', fname), ('申請書ファイル名称', f"{fid}_01.xml")]))
    # 空白だけの文字ノードを消し、各要素の前に改行＋タブ2つ（客様ツールと同じ整形）
    kids = list(ki)
    ki.text = '\n\t\t'
    for i, el in enumerate(kids):
        el.tail = '\n\t\t' if i < len(kids) - 1 else '\n\t'
    return '<?xml version="1.0" encoding="utf-8"?>\n' + etree.tostring(doc, encoding="unicode")


# ---------------- チェック ----------------
_HALF = re.compile(r"[\x20-\x7e｡-ﾟ]")


def egov_check(F, pid, fid):
    ck = etree.parse(str(TEMPLATES / pid / f"{fid}check.xml")).getroot()
    errs = []
    tree = F.doc.getroottree()
    for it in ck:
        if it.tag != 'checkItem':
            continue
        xp, tag, ic = it.findtext('xpath'), it.findtext('errtag'), it.find('inputCheck')
        if not xp or ic is None:
            continue
        try:
            nodes = tree.xpath(xp)
        except etree.XPathError:
            continue
        if not nodes:
            continue
        v = "".join(nodes[0].itertext()).strip() if hasattr(nodes[0], "itertext") else str(nodes[0]).strip()
        if not v:
            continue
        ch = ic.find('char')
        if ch is not None:
            for rg in ch.findall('range'):
                n = int(rg.findtext('.//number'))
                vl = len(v.encode('utf-16-le')) // 2  # 客様ツール(JS)と同じ数え方（𠮷等は2文字）
                if rg.find('equal') is not None and vl != n:
                    errs.append(f"{tag}：「{v}」は{n}桁が必要")
                if rg.find('within') is not None and vl > n:
                    errs.append(f"{tag}：「{v}」は{n}文字以内（{vl}文字）")
            cs = ch.findall('contents')
            okv = [c.findtext('.//value') for c in cs if c.find('.//equal') is not None]
            ng = [c.findtext('.//value') for c in cs if c.find('.//notEqual') is not None]
            if okv and v not in okv:
                errs.append(f"{tag}：「{v}」は選択肢にない")
            if v in ng:
                errs.append(f"{tag}：「{v}」は入力できない値")
        nu = ic.find('numerical')
        if nu is not None:
            if not re.fullmatch(r"-?\d+(\.\d+)?", v):
                errs.append(f"{tag}：「{v}」は半角数字で入力")
                continue
            x = float(v)
            for pt in nu.findall('point'):
                lim, eq = float(pt.findtext('.//value')), pt.find('.//equal') is not None
                if pt.find('.//lessThan') is not None and not (x < lim or (eq and x == lim)):
                    errs.append(f"{tag}：「{v}」は{lim:g}以下")
                if pt.find('.//moreThan') is not None and not (x > lim or (eq and x == lim)):
                    errs.append(f"{tag}：「{v}」は{lim:g}以上")
        idt = ic.find('inputData')
        if idt is not None and idt.find('.//fullAllChar') is not None:
            allowed = {li.text for li in idt.iter('list')}
            bad = [c for c in v if _HALF.match(c) and c not in allowed]
            if bad:
                errs.append(f"{tag}：半角文字「{''.join(bad)}」は使えない")
        if idt is not None and idt.find('.//fullNumeral') is not None and re.search(r"[0-9]", v):
            errs.append(f"{tag}：「{v}」は全角数字が必要")
    return errs


def law_check(M, today):
    E, Wn, I = [], [], []
    if not M["effStart"] or not M["effEnd"]:
        E.append('有効期間が未入力')
    else:
        if r2d(M["effEnd"]) <= r2d(M["effStart"]):
            E.append(f"有効期間の終了(令和{fmt_r(M['effEnd'])})が開始以前")
        if (r2d(M["effEnd"]) - r2d(M["effStart"])).days > 366:
            Wn.append('有効期間が1年を超えている')
    U = M["used"]
    pe = sorted([e for e in (U["p36"] and U["p36"].get("eff"), U["pH"] and U["pH"].get("eff")) if e], key=lambda e: -dkey(e))
    pe = pe[0] if pe else None
    if M["effEnd"] and r2d(M["effEnd"]) < today:
        E.append(f"有効期間（令和{fmt_r(M['effStart'])}〜令和{fmt_r(M['effEnd'])}）がすでに終わっています。最新の協定書か、期間の入力を確認してください")
    if pe and M["effStart"] and dkey(M["effStart"]) <= dkey(pe):
        E.append(f"有効期間の開始（令和{fmt_r(M['effStart'])}）が前年の届出（令和{fmt_r(pe)}〜）以前です。最新の協定書か、期間の入力を確認してください")
    if M["dateShift"] and fmt_r(M["effStart"]) == fmt_r(add_years_r(M["dateShift"]["from"][0], M["dateShift"]["n"])):
        Wn.append(f"有効期間は協定書（Word）の古い日付を{M['dateShift']['n']}年進めたものです（令和{fmt_r(M['effStart'])}〜）。署名済みの協定書と合っているか確認してください")
    se = parse_r(M["seiritsu"]) if M["seiritsu"] else None
    td = parse_r(M["todokede"]) if M["todokede"] else None
    if M["seiritsu"] and not se:
        E.append(f"協定成立日「{M['seiritsu']}」を日付として読めません（例：8.10.27）")
    if M["todokede"] and not td:
        E.append(f"届出日「{M['todokede']}」を日付として読めません（例：8.10.27）")
    if not se:
        E.append('協定成立日が未入力')
    if not td:
        E.append('届出日が未入力')
    if not M["repTitle"] or not M["repName"]:
        E.append('労働者代表の職名・氏名が未入力')
    if se and M["effStart"] and r2d(se) > r2d(M["effStart"]):
        Wn.append('協定成立日が有効期間の開始より後')
    if td and M["effStart"] and r2d(td) > r2d(M["effStart"]):
        Wn.append('届出日が有効期間の開始より後（起算日までに届出が必要）')
    if not M["sho"]:
        E.append('監督署が未入力')
    b = M["biz"]
    if not b["name"]:
        E.append('事業場の名称が未入力')
    if not b["addr"]:
        E.append('事業場の所在地が未入力')
    if len(re.sub(r"\D", "", han(b["zip"]))) != 7:
        E.append('郵便番号は7桁で入力')
    if not tel_parts({'事業所電話番号': b["tel"]}):
        E.append(f"電話番号「{b['tel']}」は「市外局番-市内局番-番号」の形で入力")
    if not b["ownerName"]:
        E.append('使用者の氏名が未入力')
    if not b["ownerKana"]:
        Wn.append('申請者（使用者）の氏名フリガナが空欄です（e-Gov読込後に入力が必要）')
    if not b["addrKana"]:
        Wn.append('申請者の所在地フリガナが空欄です（e-Gov読込後に入力が必要）')
    if any(M["src"].get(k) == '推定' for k in ('bname', 'baddr', 'btel', 'bzip')):
        Wn.append('届出する事業場の情報に「推定」の項目があります。黄色の欄を確認してください')
    if M["make36"]:
        if not M["lh"]:
            E.append('労働保険番号が未入力')
        elif len(re.sub(r"\D", "", han(M["lh"]))) not in (11, 14):
            E.append('労働保険番号は14桁（府県2・所掌1・管轄2・基幹6・枝3。枝番号なしは11桁）')
        if not M["jigyo"]:
            E.append('事業の種類が未選択')
        elif str(M["jigyo"]) not in JIGYO_NAMES:
            E.append(f'事業の種類「{M["jigyo"]}」は番号の一覧にありません（4桁・例 0117）')
        for i, o in enumerate(M["ot"]):
            lm, ly = (42, 320) if o["kubun"] == '②' else (45, 360)
            if o["n"] == '' or o["n"] is None:
                E.append(f"時間外{i + 1}行目の労働者数が未入力")
            if not o["jiyu"] or not o["gyomu"]:
                E.append(f"時間外{i + 1}行目の事由・業務の種類が未選択")
            if o["m1"] is not None and o["m1"] > lm:
                E.append(f"時間外{i + 1}行目の1箇月{o['m1']}時間が限度時間{lm}時間を超える")
            if o["y1"] is not None and o["y1"] > ly:
                E.append(f"時間外{i + 1}行目の1年{o['y1']}時間が限度時間{ly}時間を超える")
        for i in range(len(M["hol"])):
            # 書き出しと同じ判定（空なら同じ行の時間外の人数を使う）で、それでも空の時だけ止める＝届に空で出さない
            # （協定書の人数を印刷後に手書きする事務所がある＝2026-12-15 受領の見本）
            if hol_count(M, i) in ('', None):
                E.append(f"休日労働{i + 1}行目の労働者数が未入力")
        if len([o for o in M["ot"] if o["kubun"] == '①']) > 4 or len([o for o in M["ot"] if o["kubun"] == '②']) > 4:
            E.append('時間外労働の行が4行を超える（e-Govは各区分4行まで。協定書を添付し主要な行を入力）')
        if M["kind"] == '運転':
            sp = M["sp"]
            nn = _num
            if nn(sp["y1"]) > 960:
                E.append('特別条項（自動車運転者）の1年が960時間を超える')
            if not any(o.get("drv") for o in M["ot"]):
                Wn.append('自動車運転の業務の行がありません（時間外労働の表で「自動車運転の業務」に印を付けてください）')
            if len([o for o in M["ot"] if o.get("drv")]) > 4 or len([o for o in M["ot"] if not o.get("drv")]) > 4:
                E.append('特別条項の行が区分ごとに4行を超えます')
            if not sp["meas"]:
                E.append('健康福祉確保措置が未選択')
            if len(sp["mtext"] or '') > 42:
                E.append('措置の具体的内容が42字を超える')
            if nn(sp["rate"]) < 25:
                I.append('限度時間超えの割増率が25％未満')
        if M["kind"] == '特別':
            sp = M["sp"]
            sp_n = {k: _num(sp.get(k)) for k in ("m1", "y1", "count", "rate")}
            if sp_n["m1"] >= 100:
                E.append('特別条項の1箇月が100時間以上')
            if sp_n["y1"] > 720:
                E.append('特別条項の1年が720時間を超える')
            if sp_n["count"] > 6:
                E.append('特別条項の回数が年6回を超える')
            if not sp["meas"]:
                E.append('健康福祉確保措置が未選択')
            if len(sp["mtext"] or '') > 42:
                E.append('措置の具体的内容が42字を超える')
            if sp_n["rate"] < 25:
                I.append('限度時間超えの割増率が25％未満')
    if M["makeH"]:
        x = M["h"]
        num = lambda v: float(v) if v not in ('', None) else 0.0  # noqa: E731
        if not x["joji"] or not x["gaito"]:
            E.append('1年変形：常時使用する労働者数・該当労働者数が未入力')
        if not x["days"]:
            E.append('1年変形：総労働日数が未入力')
        if x["daysMax"] and M["src"].get("hdays") == '推定':
            Wn.append(f"1年変形：協定書の労働日数（{x['days']}日）は「以内」の上限値です。年間カレンダーの実際の労働日数に直し、1週平均も確認してください")
        wk, dy = num(x["weekH"]) * 60 + num(x["weekM"]), num(x["dayH"]) * 60 + num(x["dayM"])
        if wk <= dy:
            E.append(f"1年変形：最も長い週（{x['weekH']}時間{x['weekM']}分）が1日分以下になっています。年間カレンダーで最も長い週の合計時間を入力してください")
        if x["oldWeekH"] != '' and num(x["oldWeekH"]) * 60 + num(x["oldWeekM"]) <= num(x["oldDayH"]) * 60 + num(x["oldDayM"]):
            Wn.append('1年変形：旧協定の最も長い週が1日分以下（前年の届出の誤りの可能性）')
        if num(x["days"]) > 280:
            Wn.append('1年変形：総労働日数が280日を超える（対象期間3か月超の上限）')
        if dy > 600:
            E.append('1年変形：1日の労働時間が10時間を超える')
        if wk > 52 * 60:
            E.append('1年変形：1週の労働時間が52時間を超える')
        if num(x["consec"]) > 6 and not x["tokutei"]:
            Wn.append('1年変形：連続労働日数が6日を超える（特定期間以外は6日まで）')
        if num(x["avgH"]) * 60 + num(x["avgM"]) > 40 * 60:
            E.append('1年変形：1週平均が40時間を超える')
        if num(x["w48count"]) > 0 and num(x["w48streak"]) > 3:
            E.append('1年変形：48時間超の週が連続3週を超える')
    return E, Wn, I


# ---------------- 添付ファイル名 ----------------
def safe_name(n):
    i = n.rfind('.')
    base, ext = (n[:i], n[i:].lower()) if i > 0 else (n, '')
    base = ''.join(c if c in '【】「」・' else nfkc(c) for c in base)
    base = re.sub(r"\s+", "", base).replace('―', 'ー').replace('－', '-')
    base = re.sub(r"[\\%#^?<>{}\[\]∥～~£¢¬￡￠￢]", "_", base)
    if base == 'kousei' or re.fullmatch(r"\w{18}(_\d{2})?", base, re.ASCII):
        base = '添付_' + base
    return (base or '添付') + ext


def short_name(n):
    s = re.sub(r"\s+", "", nfkc(n or ''))
    s = re.sub(r"株式会社|有限会社|合同会社|合資会社|合名会社|医療法人社団|医療法人財団|医療法人|社会福祉法人|一般社団法人|公益社団法人|\(株\)|\(有\)|\(医\)", "", s)
    return s[:20]


# ---------------- ZIP ----------------
def rnd_root():
    c = string.ascii_uppercase + string.ascii_lowercase + string.digits
    return ''.join(random.choice(c) for _ in range(20))


def pack_zip(P, forms, kxml, attach, root=None, when=None) -> bytes:
    root = root or rnd_root()
    sub = f"{root}/{P['id']}/"
    ents = [(root + '/', None), (sub, None)]
    tdir = TEMPLATES / P["id"]
    names = list(_TPL_ORDER.get(P["id"], {})) or sorted(q.name for q in tdir.iterdir() if q.is_file() and not q.name.startswith('.'))
    for name in names:
        if name.endswith('_01.xml') or name == 'kousei.xml':
            continue
        ents.append((sub + name, (tdir / name).read_bytes()))
    for fid, F in forms:
        ents.append((sub + f"{fid}_01.xml", F.xml().encode('utf-8')))
    ents.append((sub + 'kousei.xml', kxml.encode('utf-8')))
    for a in attach:
        ents.append((sub + a["name"], a["data"]))
    return make_zip(ents, when=when)


# 客様ツールの埋め込みZIPでのテンプレートの並び順（ZIP内の並びを合わせるため）
_TPL_ORDER: dict = {}


def load_template_order():
    f = TEMPLATES / "order.txt"
    if f.exists():
        for line in f.read_text(encoding="utf-8").splitlines():
            if "/" in line:
                pid, name = line.split("/", 1)
                _TPL_ORDER.setdefault(pid, {})[name] = len(_TPL_ORDER.get(pid, {}))


load_template_order()


# ---------------- まとめて作る ----------------
@dataclass
class BuildResult:
    E: list = field(default_factory=list)
    W: list = field(default_factory=list)
    I: list = field(default_factory=list)
    zips: dict = field(default_factory=dict)   # ファイル名 → bytes
    files: dict = field(default_factory=dict)  # ジョブ → {"forms":{fid:xml}, "kousei":xml, "attach":[...]}
    model: dict = field(default_factory=dict)


def other_client_in(fname, mine, jig_all):
    """ファイル名に、契約中の別の顧問先の略称が入っていればその名前を返す。"""
    key = re.sub(r"\s+", "", nfkc(fname or ''))
    if mine and mine in key:
        return None
    for r in jig_all:
        if r.get('業務委託終了日') or r.get('事業廃止年月日'):
            continue
        sn = short_name(r.get('事業所名'))
        if len(sn) >= 3 and sn != mine and sn in key:
            return r.get('事業所名')
    return None


def build_all(M, JC, office, attach_in: dict, today, inin_pdf_fn=None, root=None, when=None, jig_all=None) -> BuildResult:
    """attach_in: {"k36"|"kH"|"cal"|"inin"|"shohyo": {"name": 元のファイル名, "data": bytes, "label": 任意}}"""
    R = BuildResult(model=M)
    J = biz_j(M, JC)
    E, Wn, I = law_check(M, today)
    W_combined = bool(M["W"].get("hasHenkei") and not M["W"].get("sepH") and M["make36"])  # 版2.4：別々のWordなら協定書PDFも別
    att_list = []
    if M["make36"]:
        att_list.append(('k36', '協定書', '36協定書（返送された署名済みPDF）'))
    if M["makeH"]:
        if not M["make36"] or not W_combined:
            att_list.append(('kH', '協定書', '1年変形協定書（署名済みPDF）'))
        att_list.append(('cal', 'カレンダー', '年間カレンダーPDF'))
    att_list += [('inin', '委任状', '提出代行に関する証明書PDF'), ('shohyo', '証票', '社会保険労務士証票PDF')]
    labels = {k: lab for k, lab, _ in att_list}
    descs = {k: d for k, _, d in att_list}
    doc_name = {'k36': '36・1年変形協定書' if W_combined else '36協定書', 'kH': '1年変形協定書', 'cal': '年間カレンダー', 'inin': '提出代行証明書'}

    def std_name(key):
        if key == 'shohyo':
            return '社会保険労務士証票.pdf'
        y = M["effStart"][0] if M["effStart"] else ''
        return safe_name(f"{short_name(JC.get('事業所名'))}_R{y}_{doc_name[key]}.pdf")
    inin_auto = None
    if not (attach_in.get('inin') or {}).get('data'):
        td = parse_r(M["todokede"]) if M["todokede"] else None
        if td and inin_pdf_fn:
            inin_auto = inin_pdf_fn(J, td, office)
        else:
            E.append('委任状（提出代行に関する証明書）を自動作成するには届出日の入力が必要です')

    def att(k):
        a = attach_in.get(k) or {}
        label = a.get("label") or labels.get(k)
        if k == 'inin' and inin_auto:
            return {"label": label, "name": std_name(k), "data": inin_auto}
        if a.get("data"):
            return {"label": label, "name": safe_name(a.get("name") or std_name(k)), "data": a["data"]}
        return None
    # 添付の取り違え防止（客様ツール otherClientIn）と、名前の自動修正のお知らせ
    mine = short_name(JC.get('事業所名'))
    for k, a in attach_in.items():
        orig = (a or {}).get("name") or ''
        if not orig:
            continue
        other = other_client_in(orig, mine, jig_all or [])
        if other:
            Wn.append(f"添付「{orig}」のファイル名に別の顧問先「{other}」が含まれています（取り違えの可能性）")
        if safe_name(orig) != orig:
            I.append(f"添付ファイル名「{orig}」を「{safe_name(orig)}」に変更（e-Govで使えない文字のため）")
    code_table = office["code_table"]
    jobs = (['36'] if M["make36"] else []) + (['H'] if M["makeH"] else [])
    results = []
    for j in jobs:
        P = PROC[M["kind"]] if j == '36' else PROC['変形']
        forms = []
        if j == '36':
            G = Form((TEMPLATES / P["id"] / f"{P['forms'][0][0]}_01.xml").read_bytes())
            fill_36_general(G, M, J, M["kind"] == '一般')
            forms.append((P['forms'][0][0], G))
            if M["kind"] in ('特別', '運転'):
                Sx = Form((TEMPLATES / P["id"] / f"{P['forms'][1][0]}_01.xml").read_bytes())
                (fill_36_driver if M["kind"] == '運転' else fill_36_special)(Sx, M, J)
                forms.append((P['forms'][1][0], Sx))
        else:
            F = Form((TEMPLATES / P["id"] / f"{P['forms'][0][0]}_01.xml").read_bytes())
            fill_henkei(F, M, J)
            forms.append((P['forms'][0][0], F))
        lab = '36協定' if j == '36' else '1年変形'
        for fid, F in forms:
            E.extend(f"e-Govチェック（{lab}）：{e}" for e in egov_check(F, P["id"], fid))
        keys = ['k36', 'inin', 'shohyo'] if j == '36' else (['k36', 'cal', 'inin', 'shohyo'] if W_combined else ['kH', 'cal', 'inin', 'shohyo'])
        attach = [a for a in (att(k) for k in keys) if a]
        miss = [descs.get(k, k) for k in keys if not att(k)]
        if miss:
            Wn.append(f"{lab}：添付なし → {'、'.join(miss)}（e-Gov側で追加も可）")
        seen = set()
        for a in attach:
            if a["name"] in seen:
                E.append(f"添付ファイル名が重複：{a['name']}")
            seen.add(a["name"])
        code = code_table.get(f"{group_of(P['id'])}|{M['kyoku']}|{M['sho'].replace('ヶ', 'ケ')}", '')
        if not code:
            I.append(f"{lab}：提出先コード未登録のため提出先は空欄。e-Govの「提出先選択」で{M['kyoku']} {M['sho']}労働基準監督署を選んでください")
        kxml = build_kousei(P, M, J, JC, attach, code, office["renrakusaki"])
        results.append((j, P, forms, kxml, attach))
    Wn.extend('様式・前年との対応：' + n for n in M.get("kindNotes") or [])
    if M["sp"] and M["src"].get("meas") == '前年ZIP' and not M.get("measFromPrev") and M["src"].get("sp") != '前年ZIP':
        Wn.append('健康福祉確保措置が協定書に記載されていないため、前年の届出の選択を使いました（協定書への追記をおすすめします）')
    Wn.extend('協定書：' + w for w in M["W"]["warn"])
    if M["measDiff"]:
        I.append(f"健康福祉確保措置：前年の届出（{'・'.join(map(str, M['measDiff']))}番）と今回の協定書（{'・'.join(map(str, M['sp']['meas']))}番）が異なります")
    R.E, R.W, R.I = E, Wn, I
    if any(x.startswith('e-Govチェック') for x in E):
        return R  # 客様ツールと同じく、e-Govの入力ルール違反があるときはZIPを作らない
    nm = (J.get('事業所名') or '').replace('　', '')
    ry = M["effStart"][0] if M["effStart"] else ''
    for j, P, forms, kxml, attach in results:
        lab = '36協定' if j == '36' else '1年変形'
        R.zips[f"{nm}_R{ry}_{lab}_e-Gov読込用.zip"] = pack_zip(P, forms, kxml, attach, root=root, when=when)
        R.files[lab] = {"forms": {fid: F.xml() for fid, F in forms}, "kousei": kxml, "attach": attach}
    return R
