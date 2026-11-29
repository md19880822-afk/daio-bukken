#!/usr/bin/env python3
"""会社の様式（SharePoint 売買チーム/00_フォーマット の Excel）に値を入れる道具。査定書と媒介契約書に使う。

査定書（01_査定書）・媒介契約書（04_媒介時書類）は、この様式を基本にする（代表の決定 2026.11.29）。様式をコピーし、決まったセルに値を入れる。
会社の式・書式・印刷の設定・ロゴはそのまま残す（Excel の中身を直接書き換えるため）。

使い方:
  python3 fill_satei_template.py 入力.json                  … 様式に値を入れて、新しい Excel を作る
  python3 fill_satei_template.py --inspect 様式.xlsx|.xls     … 様式のシート・セル・式を一覧にする（位置を調べるとき）
  python3 fill_satei_template.py --check 様式.xlsx 種類       … 様式が登録したときと同じ形か（目印の見出しの位置）を確かめる
  python3 fill_satei_template.py --diff 前の版.xlsx 新しい版.xlsx … 2つの版の違い（シート・見出し・式）を一覧にする
  python3 fill_satei_template.py --newest フォルダ 名前の一部   … ファイル名の日付（_YYMMDD）が一番新しい版を選ぶ

様式は定期的に変わる。毎回 00_フォーマット の一番新しい版をコピーして使い、入れる前に目印を確かめる。
目印が合わないときは、決まったセルには入れず「様式が変わった可能性」と知らせる（違う欄に入れてしまわないため）。
  （引数なしで動かすと入力の例が出る）

様式（入力の "様式"）:
  戸建      … 戸建査定書（物件名）_261116.xlsx（シート：戸建査定書・計算用紙）
  区分MS    … 区分収益ＭＳ査定書（物件名）_261116.xlsx（シート：区分MS査定書・計算用紙）
  収益      … 収益物件査定書（物件名）_261116.xlsx（シート：AP査定書・収益還元・積算・取引事例法・RR）
  土地／古家付土地 … .xls の様式。位置がまだ登録されていないため、--inspect で調べて "セル" か "見出し" で指定する
  専属専任媒介／専任媒介 … 04_媒介時書類 の 専属専任媒介契約書（A3）・専任媒介契約書（A3）（.xls）。同じく "セル" か "見出し" で指定する
  一般媒介 … AI売買部が専任の様式にならって作った 一般媒介契約書（A3）（make_ippan_baikai.py）。"入力" に項目名で入れる
             （様式の隠しシート「_入力セル」に位置が書いてある。甲1の住所・契約日・有効期間・登録の有無・媒介価額_総額 など）
  （.xls は LibreOffice で .xlsx に直してから入れる）

入れ方（どの様式でも使える）:
  "セル":   {"シート名!C12": 値}                       … 番地を決めて入れる
  "見出し": [{"文字": "有効期間", "右": 3, "下": 0, "値": 3, "シート": "（省略可）", "何番目": 1}]
            … その文字を含むセルを探し、そこから右・下へずらしたセルに入れる（.xls の様式で位置が少し変わっても入る）

してくれること:
  - 物件概要の欄は、見出しの文字（・所在地 など）を探して、その右の欄に入れる。入力にない欄は空にする
    （様式に前の案件の値が残っているため。前の宛名・物件名・金額をお客様に出さない）
  - 計算用紙の入力のセル（建築坪単価・土地坪単価・調整率・事例など）に入れる。式のセルは書き換えない（"セル" で指定したときだけ）
  - 式の計算の結果（前の案件の数字）を消し、開いたとき・PDFにしたときに計算し直されるようにする
  - 社内のメモのシート（Sheet1）と、別の物件のレントロールのシート（RR）は隠す（冊子・印刷に入らない）
  - 結果の .json に、入れたセル・空にした欄・注意（耐用年数を超えた建物・式の壊れ など）を出す
"""
import datetime as dt
import html
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from xml.sax.saxutils import escape

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
CALC = "計算用紙（再調達・積算・取引事例・収益還元）"

# 物件概要の見出し（・のあとの言葉）→ 入力のキー、値を入れる列（見出しの右から数えて何列目か）
LABELS = [
    ("物件名", "物件名", [1]), ("所在地", "所在地", [1]), ("家屋番号", "家屋番号", [1]), ("種類", "種類", [1]),
    ("構造", "構造", [1]), ("築年月日", "築年月日", [1]), ("延べ床面積", "延べ床面積", [1]), ("専有面積", "専有面積", [1]),
    ("管理費・修繕積立金", ("管理費", "修繕積立金"), [1, 3]), ("駐車場", "駐車場", [1]), ("バイク・自転車", ("バイク", "自転車"), [1, 3]),
    ("地番", "地番", [1]), ("地目", "地目", [1]), ("土地面積", "土地面積", [1]), ("持分割合", ("持分の分母", "持分の分子"), [1, 3]),
    ("都市計画", "都市計画", [1]), ("用途地域", "用途地域", [1]), ("建ぺい率", "建ぺい率", [1]), ("容積率", "容積率", [1]),
    ("接道（道路間口）", ("接道の方位", "接道の長さ"), [1, 2]), ("道路幅員", ("幅員の方位", "幅員"), [1, 2]),
    ("地勢", "地勢", [1]), ("周辺環境", "周辺環境", [1]), ("その他", "その他", [1]),
]

# 様式ごとの決まったセル
TYPES = {
    "戸建": {
        "main": "戸建査定書", "calc": CALC,
        "cells": {"物件名": "戸建査定書!B3", "宛名": "戸建査定書!B4", "作成者": f"{CALC}!J3",
                  "建築坪単価": f"{CALC}!B7", "観察評価": f"{CALC}!H7", "法定耐用年数": f"{CALC}!L6",
                  "土地坪単価": f"{CALC}!D11", "調整率": f"{CALC}!F16", "調整の理由": f"{CALC}!B18",
                  "建築価格表の単価": f"{CALC}!D29"},
        "keep_default": ["建築坪単価", "観察評価", "法定耐用年数", "建築価格表の単価"],
        "hide": ["Sheet1"],
    },
    "区分MS": {
        "main": "区分MS査定書", "calc": CALC,
        "cells": {"物件名": "区分MS査定書!B3", "宛名": "区分MS査定書!B4", "作成者": f"{CALC}!J3",
                  "建築坪単価": f"{CALC}!B7", "土地坪単価": f"{CALC}!D11", "調整率": f"{CALC}!D36",
                  "調整の理由": f"{CALC}!B38", "査定額": "区分MS査定書!D40"},
        "examples": {"rows": [(16, 18), (19, 21), (22, 24), (25, 27)], "name_col": "C",
                     "cols": {"取引価格": "B", "建物面積_坪": "D", "築年月": "F", "取引日": "H"}},
        "keep_default": ["建築坪単価"],
        "hide": ["Sheet1"],
    },
    "収益": {
        "main": "AP査定書", "calc": "収益還元・積算・取引事例法",
        "cells": {"物件名": "AP査定書!B3", "宛名": "AP査定書!B4", "備考": "AP査定書!B41",
                  "作成者": "収益還元・積算・取引事例法!J3",
                  "貸床割合": "収益還元・積算・取引事例法!D9", "賃貸坪単価": "収益還元・積算・取引事例法!F9",
                  "駐車場の単価": "収益還元・積算・取引事例法!B13", "駐車場の台数": "収益還元・積算・取引事例法!D13",
                  "経費率": "収益還元・積算・取引事例法!D19", "月額収入の説明": "収益還元・積算・取引事例法!B22",
                  "想定月額収入": "収益還元・積算・取引事例法!C24", "表面利回り": "収益還元・積算・取引事例法!D26",
                  "建築坪単価": "収益還元・積算・取引事例法!B35", "観察評価": "収益還元・積算・取引事例法!H35",
                  "法定耐用年数": "収益還元・積算・取引事例法!M35", "土地坪単価": "収益還元・積算・取引事例法!D39",
                  "調整率": "収益還元・積算・取引事例法!F43", "路線価": "収益還元・積算・取引事例法!B59",
                  "路線価の割戻し": "収益還元・積算・取引事例法!F59",
                  "土地の固定資産税評価額": "収益還元・積算・取引事例法!D61", "建物の固定資産税評価額": "収益還元・積算・取引事例法!D62"},
        "keep_default": ["貸床割合", "経費率", "建築坪単価", "観察評価", "法定耐用年数", "路線価の割戻し"],
        "hide": ["RR"],
        # 様式の壊れた式（#REF!）を、動く式に直す
        "fix": {"収益還元・積算・取引事例法!B9": "=AP査定書!E19"},
    },
}
for _k in ("専属専任媒介", "専任媒介", "一般媒介", "土地", "古家付土地"):
    TYPES.setdefault(_k, {"main": None, "calc": None, "cells": {}, "keep_default": [], "hide": []})

# 目印：決まったセルに入れる前に、様式のこの位置にこの文字があるかを確かめる（様式は定期的に変わるため）
ANCHORS = {
    "戸建": {"戸建査定書!D3": "価格査定書", "戸建査定書!B12": "・所在地", "戸建査定書!B24": "・土地面積",
             f"{CALC}!B6": "現建築坪単価", f"{CALC}!H6": "観察評価", f"{CALC}!L5": "法定耐用年数",
             f"{CALC}!D10": "土地坪単価", f"{CALC}!F15": "調整率", f"{CALC}!B29": "建築価格表"},
    "区分MS": {"区分MS査定書!F3": "価格査定書", "区分MS査定書!B11": "・所在地", "区分MS査定書!B40": "弊社",
               f"{CALC}!B6": "現建築坪単価", f"{CALC}!D10": "土地坪単価", f"{CALC}!F10": "持ち分",
               f"{CALC}!B16": "取引事例①", f"{CALC}!D35": "調整率"},
    "収益": {"AP査定書!D3": "価格査定書", "AP査定書!B12": "・所在地",
             "収益還元・積算・取引事例法!B8": "建物総面積", "収益還元・積算・取引事例法!D8": "貸床割合",
             "収益還元・積算・取引事例法!F8": "賃貸坪単価", "収益還元・積算・取引事例法!B24": "想定月額収入",
             "収益還元・積算・取引事例法!B26": "表面利回り", "収益還元・積算・取引事例法!B34": "現建築坪単価",
             "収益還元・積算・取引事例法!M34": "法定耐用年数", "収益還元・積算・取引事例法!D38": "土地坪単価",
             "収益還元・積算・取引事例法!B43": "市況考慮", "収益還元・積算・取引事例法!H45": "想定売買価格",
             "収益還元・積算・取引事例法!B61": "土地固定資産税評価額"},
}


def check_anchors(bk, kind):
    """目印を確かめる。合わないものの一覧を返す（空なら様式は登録したときと同じ形）。"""
    bad = []
    cache = {}
    for full, want in ANCHORS.get(kind, {}).items():
        sh, a = sheet_addr(full)
        if sh not in bk.sheets:
            bad.append(f"{full}：シート「{sh}」がない")
            continue
        if sh not in cache:
            cache[sh] = bk.cells(sh)
        v = cache[sh].get(a, (None, None))[0]
        if not isinstance(v, str) or norm(want) not in norm(v):
            bad.append(f"{full}：「{want}」のはずが「{v if v not in (None, '') else '（空）'}」")
    return bad


# 採用する価格（どの方法の価格を査定額にするか）
ADOPT = {
    "区分MS": {"cell": f"{CALC}!B41", "取引事例": "=H36", "再調達": "=H13"},
    "収益": {"cell": "収益還元・積算・取引事例法!H46", "積算": "=ROUND(H41,-5)", "積算（調整後）": "=ROUND(H43,-5)", "収益還元": "=G29"},
}
LIFE = [("鉄骨鉄筋コンクリート", 47), ("鉄筋コンクリート", 47), ("ＲＣ", 47), ("RC", 47), ("SRC", 47), ("ブロック", 38),
        ("れんが", 38), ("軽量鉄骨", 27), ("重量鉄骨", 34), ("鉄骨", 34), ("木造", 22)]

EXAMPLE = {
    "様式": "戸建",
    "様式のファイル": "（案件フォルダにコピーした）戸建査定書（物件名）_261116.xlsx",
    "出力": "03_査定/査定書（物件名）_YYMMDD_下書き.xlsx",
    "宛名": "〇〇 〇〇 様", "物件名": "（例）○○戸建", "作成者": "（担当者）",
    "概要": {"所在地": "沖縄県○○市○○1丁目2番3号", "家屋番号": "123番4", "種類": "居宅", "構造": "木造瓦葺2階建",
           "築年月日": "1995-04-01", "延べ床面積": 98.5, "地番": "○○市○○1丁目123番4", "地目": "宅地", "土地面積": 165.3,
           "都市計画": "市街化区域", "用途地域": "第一種住居地域", "建ぺい率": "60%", "容積率": "200%",
           "接道の方位": "南側約", "接道の長さ": "10.0m", "幅員": "6.0m", "地勢": "平坦", "周辺環境": "住宅街", "その他": ""},
    "計算": {"建築坪単価": 1100000, "観察評価": 0.9, "法定耐用年数": None, "土地坪単価": 450000, "調整率": 0.95,
           "調整の理由": "※（調整の理由を1行ずつ）"},
    "セル": {},
}


# ---------------------------------------------------------------- Excel（xlsx）の中身を直接扱う
def col2n(c):
    n = 0
    for ch in c:
        n = n * 26 + ord(ch) - 64
    return n


def n2col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def split_addr(a):
    m = re.fullmatch(r"([A-Z]+)(\d+)", a)
    return m.group(1), int(m.group(2))


class Book:
    def __init__(self, path):
        self.z = zipfile.ZipFile(path)
        self.files = {n: self.z.read(n) for n in self.z.namelist()}
        wb = self.files["xl/workbook.xml"].decode("utf-8")
        rels = self.files["xl/_rels/workbook.xml.rels"].decode("utf-8")
        rid2t = {m.group(1): m.group(2) for m in re.finditer(r'<Relationship\b[^>]*\bId="([^"]+)"[^>]*\bTarget="([^"]+)"', rels)}
        rid2t.update({m.group(2): m.group(1) for m in re.finditer(r'<Relationship\b[^>]*\bTarget="([^"]+)"[^>]*\bId="([^"]+)"', rels)})
        self.sheets = {}
        for m in re.finditer(r"<sheet\b[^>]*/>", wb):
            tag = m.group(0)
            name = re.search(r'name="([^"]+)"', tag).group(1)
            rid = re.search(r'r:id="([^"]+)"', tag).group(1)
            t = rid2t[rid].lstrip("/")
            self.sheets[unesc(name)] = t if t.startswith("xl/") else "xl/" + t
        self.sst = []
        if "xl/sharedStrings.xml" in self.files:
            s = self.files["xl/sharedStrings.xml"].decode("utf-8")
            for si in re.findall(r"<si>(.*?)</si>", s, flags=re.S):
                self.sst.append(unesc("".join(re.findall(r"<t[^>]*>(.*?)</t>", si, flags=re.S))))

    def xml(self, sheet):
        return self.files[self.sheets[sheet]].decode("utf-8")

    def setxml(self, sheet, s):
        self.files[self.sheets[sheet]] = s.encode("utf-8")

    def cells(self, sheet):
        """{番地: (値, 式)} を返す（読み取り用）。"""
        out = {}
        for m in re.finditer(r'<c\b([^>]*?)(/>|>(.*?)</c>)', self.xml(sheet), flags=re.S):
            attrs, body = m.group(1), m.group(3) or ""
            r = re.search(r'\br="([A-Z]+\d+)"', attrs)
            if not r:
                continue
            t = re.search(r'\bt="([^"]+)"', attrs)
            t = t.group(1) if t else "n"
            f = re.search(r"<f[^>]*>(.*?)</f>", body, flags=re.S)
            v = re.search(r"<v>(.*?)</v>", body, flags=re.S)
            val = None
            if t == "s" and v:
                val = self.sst[int(v.group(1))]
            elif t == "inlineStr":
                val = unesc("".join(re.findall(r"<t[^>]*>(.*?)</t>", body, flags=re.S)))
            elif v:
                val = unesc(v.group(1))
            out[r.group(1)] = (val, unesc(f.group(1)) if f else None)
        return out

    def write(self, sheet, addr, value):
        """セルに値を入れる。value が '=' で始まる文字列なら式。None なら空にする。書式（s=）は残す。"""
        s = self.xml(sheet)
        col, row = split_addr(addr)
        if value is None or value == "":
            inner, tattr = "", ""
        elif isinstance(value, str) and value.startswith("="):
            inner, tattr = f"<f>{escape(value[1:])}</f>", ""
        elif isinstance(value, bool):
            inner, tattr = f"<v>{int(value)}</v>", ' t="b"'
        elif isinstance(value, (int, float)):
            inner, tattr = f"<v>{repr(float(value)) if isinstance(value, float) else value}</v>", ""
        elif isinstance(value, dt.date):
            inner, tattr = f"<v>{(value - dt.date(1899, 12, 30)).days}</v>", ""
        else:
            inner, tattr = f'<is><t xml:space="preserve">{escape(str(value))}</t></is>', ' t="inlineStr"'
        rowm = re.search(rf'<row\b[^>]*\br="{row}"[^>]*?(/>|>(.*?)</row>)', s, flags=re.S)
        if not rowm:
            # 行がない：正しい位置に行を作る
            new_row = f'<row r="{row}"><c r="{addr}"{tattr}>{inner}</c></row>'
            rows = [(int(m.group(1)), m.start()) for m in re.finditer(r'<row\b[^>]*\br="(\d+)"', s)]
            after = [p for r, p in rows if r > row]
            if after:
                s = s[:after[0]] + new_row + s[after[0]:]
            else:
                s = s.replace("</sheetData>", new_row + "</sheetData>").replace("<sheetData/>", f"<sheetData>{new_row}</sheetData>")
            self.setxml(sheet, s)
            return
        rtag = rowm.group(0)
        if rtag.endswith("/>"):
            rtag_new = rtag[:-2] + f'><c r="{addr}"{tattr}>{inner}</c></row>'
        else:
            cm = re.search(rf'<c\b[^>]*\br="{addr}"[^>]*?(/>|>.*?</c>)', rtag, flags=re.S)
            if cm:
                old = cm.group(0)
                st = re.search(r'\bs="(\d+)"', old)
                sattr = f' s="{st.group(1)}"' if st else ""
                rtag_new = rtag.replace(old, f'<c r="{addr}"{sattr}{tattr}>{inner}</c>', 1)
            else:
                # 列の順番どおりに差し込む
                pos = None
                for m in re.finditer(r'<c\b[^>]*\br="([A-Z]+)\d+"', rtag):
                    if col2n(m.group(1)) > col2n(col):
                        pos = m.start()
                        break
                newc = f'<c r="{addr}"{tattr}>{inner}</c>'
                rtag_new = rtag[:pos] + newc + rtag[pos:] if pos else rtag.replace("</row>", newc + "</row>")
        self.setxml(sheet, s.replace(rtag, rtag_new, 1))

    def hide(self, sheet):
        wb = self.files["xl/workbook.xml"].decode("utf-8")

        def fix(m):
            tag = m.group(0)
            if f'name="{escape(sheet)}"' not in tag:
                return tag
            tag = re.sub(r'\sstate="[^"]*"', "", tag)
            return tag.replace("<sheet ", '<sheet state="hidden" ', 1)
        wb = re.sub(r"<sheet\b[^>]*/>", fix, wb)
        # 隠したシートが選ばれたまま（activeTab）だと開けないことがあるので、最初のシートを選ぶ
        wb = re.sub(r'\bactiveTab="\d+"', 'activeTab="0"', wb)
        self.files["xl/workbook.xml"] = wb.encode("utf-8")

    def drop_cached_results(self):
        """式の計算結果（前の案件の数字）を消し、開いたときに計算し直すようにする。"""
        for name, path in self.sheets.items():
            s = self.files[path].decode("utf-8")
            s = re.sub(r'(<c\b[^>]*>)(<f\b[^>]*(?:/>|>.*?</f>))<v>.*?</v>', r"\1\2", s, flags=re.S)
            # 式のセルが文字の型（t="str" など）のままだと計算し直しで困るので、型を外す
            s = re.sub(r'(<c\b[^>]*?)\s+t="(?:str|e|s)"([^>]*>)(?=<f\b)', r"\1\2", s)
            self.files[path] = s.encode("utf-8")
        wb = self.files["xl/workbook.xml"].decode("utf-8")
        if "<calcPr" in wb:
            wb = re.sub(r"<calcPr\b([^>]*)/>", lambda m: "<calcPr" + re.sub(r'\s(fullCalcOnLoad)="[^"]*"', "", m.group(1)) + ' fullCalcOnLoad="1"/>', wb)
        else:
            wb = wb.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>')
        self.files["xl/workbook.xml"] = wb.encode("utf-8")
        # 計算の順番の記録（calcChain）は古くなるので消す（Excel が作り直す）
        if "xl/calcChain.xml" in self.files:
            del self.files["xl/calcChain.xml"]
            ct = self.files["[Content_Types].xml"].decode("utf-8")
            self.files["[Content_Types].xml"] = re.sub(r'<Override\b[^>]*calcChain[^>]*/>', "", ct).encode("utf-8")
            rels = self.files["xl/_rels/workbook.xml.rels"].decode("utf-8")
            self.files["xl/_rels/workbook.xml.rels"] = re.sub(r'<Relationship\b[^>]*calcChain[^>]*/>', "", rels).encode("utf-8")

    def save(self, path):
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for n, d in self.files.items():
                z.writestr(n, d)


def unesc(s):
    return html.unescape(s or "")  # &amp; などと、&#65288; のような文字の番号の両方を戻す


def norm(s):
    return re.sub(r"[\s　：:・]", "", str(s or ""))


def to_xlsx(path, workdir):
    if path.lower().endswith(".xlsx") or path.lower().endswith(".xlsm"):
        return path
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise SystemExit(".xls の様式を .xlsx に直すのに LibreOffice（soffice）が要る。Excel で .xlsx に保存し直してもよい。")
    subprocess.run([soffice, "--headless", "--convert-to", "xlsx", "--outdir", workdir, path], capture_output=True, timeout=180)
    out = os.path.join(workdir, os.path.splitext(os.path.basename(path))[0] + ".xlsx")
    if not os.path.exists(out):
        raise SystemExit(f".xlsx に直せなかった：{path}")
    return out


def sheet_addr(full):
    sh, a = full.rsplit("!", 1)
    return sh.strip("'"), a.replace("$", "")


def parse_date(v):
    if isinstance(v, dt.date):
        return v
    try:
        return dt.date.fromisoformat(str(v))
    except ValueError:
        return None


# ---------------------------------------------------------------- 本体
def fill(inp):
    kind = inp.get("様式", "自由")
    spec = TYPES.get(kind, {"main": None, "calc": None, "cells": {}, "keep_default": [], "hide": []})
    tmp = tempfile.mkdtemp(prefix="satei_")
    src = to_xlsx(inp["様式のファイル"], tmp)
    bk = Book(src)
    written, cleared, notes = [], [], []

    def put(full, value, why=""):
        sh, a = sheet_addr(full)
        if sh not in bk.sheets:
            notes.append(f"シート「{sh}」が様式にない（{full}）")
            return
        bk.write(sh, a, value)
        (cleared if value in (None, "") else written).append(f"{sh}!{a}" + (f"（{why}）" if why else ""))

    bad = check_anchors(bk, kind)
    fixed_ok = not bad
    if bad:
        notes.append("【様式が変わった可能性】登録したときと見出しの位置が違うため、決まったセル（計算用紙の入力・物件名・宛名など）には入れなかった。"
                     "--diff で前の版と比べ、位置を直してから入れ直す：" + "／".join(bad[:8]))
        spec = dict(spec, cells={}, fix={})
    main = spec.get("main")
    ov = inp.get("概要", {})
    # 1) 物件概要（見出しを探して右の欄へ）。入力にない欄は空にする（前の案件の値を消す）
    if main and main in bk.sheets:
        cells = bk.cells(main)
        for addr, (val, f) in cells.items():
            if not isinstance(val, str) or not val.strip().startswith("・"):
                continue
            label = norm(val)
            for key, ikey, offs in LABELS:
                if not label.startswith(norm(key)):
                    continue
                if key == "地番" and label.startswith(norm("地番")) and "所在地" in label:
                    continue
                col, row = split_addr(addr)
                ikeys = ikey if isinstance(ikey, tuple) else (ikey,)
                for k, off in zip(ikeys, offs):
                    target = f"{n2col(col2n(col) + off)}{row}"
                    cur = cells.get(target, (None, None))
                    # 式のセル（物件名 =B3、幅員の方位 =接道の方位 など）は触らない。
                    # ただし数字だけの式（=117.27+115.06+53.06 のような階ごとの床面積の足し算）は入力の欄として扱う
                    if cur[1] and not re.fullmatch(r"[\d.+\-*/() ]+", cur[1]):
                        continue
                    v = ov.get(k)
                    if k in ("築年月日",):
                        v = parse_date(v) or v
                    if k in ("延べ床面積",) and isinstance(v, list):
                        v = "=" + "+".join(str(x) for x in v)  # 階ごとの床面積の合計（様式と同じ書き方）
                    put(f"{main}!{target}", v if v not in (None,) else None, key if v in (None, "") else "")
                # 区分MS：築年数の文字（式ではない）
                if key == "築年月日" and kind == "区分MS":
                    d = parse_date(ov.get("築年月日"))
                    put(f"{main}!{n2col(col2n(col) + 2)}{row}", f"(築{age(d)}年)" if d else None)
                break
    # 2) 決まったセル（物件名・宛名・作成者・計算の入力）
    calc_in = dict(inp.get("計算", {}))
    for k in ("物件名", "宛名", "作成者", "備考", "査定額"):
        if k in inp:
            calc_in[k] = inp[k]
    struct = ov.get("構造", "")
    if spec.get("cells", {}).get("法定耐用年数") and not calc_in.get("法定耐用年数"):
        guess = next((y for w, y in LIFE if w in struct), None)
        if guess:
            calc_in["法定耐用年数"] = guess
            notes.append(f"法定耐用年数は構造（{struct}）から {guess}年 とした。違えば入力で直す")
    # 作成者：見出し「作成者：」の右の名前の欄を探す（位置を決め打ちしない）
    if spec.get("calc") in bk.sheets and "作成者" in spec.get("cells", {}):
        cc = bk.cells(spec["calc"])
        lab = next((a for a, (v, f) in cc.items() if norm(v) == "作成者"), None)
        if lab:
            col, row = split_addr(lab)
            right = [f"{n2col(col2n(col) + i)}{row}" for i in (1, 2, 3)]
            tgt = next((a for a in right if cc.get(a, (None, None))[0] not in (None, "")), right[1])
            spec = dict(spec, cells=dict(spec["cells"], 作成者=f"{spec['calc']}!{tgt}"))
    for k, full in spec.get("cells", {}).items():
        if k in calc_in and calc_in[k] not in (None,):
            put(full, calc_in[k])
        elif k not in spec.get("keep_default", []):
            put(full, None, k)  # 前の案件の値を消す
    for full, f in spec.get("fix", {}).items():
        put(full, f, "様式の壊れた式を直した")
        notes.append(f"様式の壊れた式（#REF!）を直した：{full} → {f}")
    if kind == "収益" and fixed_ok:
        # 賃貸坪単価・駐車場が空のときは 0 にして #REF! を出さない
        for k in ("賃貸坪単価", "駐車場の単価", "駐車場の台数"):
            if calc_in.get(k) in (None, ""):
                put(spec["cells"][k], 0, f"{k}（未入力のため0）")
    # 区分MS：残存割合（様式は築年数を式に直接書いてある）・取引事例
    if kind == "区分MS" and fixed_ok:
        d = parse_date(ov.get("築年月日"))
        life = calc_in.get("法定耐用年数") or 47
        if d:
            put(f"{CALC}!F7", f"=({life}-{age(d)})/{life}", "残存割合")
        ex = spec["examples"]
        rows = calc_in.get("取引事例", [])
        for i, (r0, r1) in enumerate(ex["rows"]):
            e = rows[i] if i < len(rows) else {}
            put(f"{CALC}!{ex['name_col']}{r0}", e.get("名前"))
            for key, col in ex["cols"].items():
                put(f"{CALC}!{col}{r1}", e.get(key))
            if not e:
                put(f"{CALC}!J{r1}", None, "事例なし")
        if len(rows) < 4:
            notes.append(f"取引事例は{len(rows)}件。様式の平均（J29）は空の事例を除いて計算される")
    # 採用する価格
    if kind in ADOPT and calc_in.get("採用") and fixed_ok:
        a = ADOPT[kind]
        if calc_in["採用"] in a:
            put(a["cell"], a[calc_in["採用"]], f"採用：{calc_in['採用']}")
        else:
            notes.append(f"採用「{calc_in['採用']}」は選べない（{', '.join(k for k in a if k != 'cell')}）")
    # 2-2) 様式の隠しシート「_入力セル」に位置が書いてある様式（AI売買部が作った一般媒介契約書など）は、項目名で入れる
    if "_入力セル" in bk.sheets:
        pos = {v: f for a, (v, f) in bk.cells("_入力セル").items() if a.startswith("A") and v not in (None, "項目")}
        mp = {}
        for a, (v, f) in bk.cells("_入力セル").items():
            if a.startswith("A") and v not in (None, "項目"):
                b = bk.cells("_入力セル").get("B" + a[1:], (None, None))[0]
                if b:
                    mp[v] = b
        for k, v in (inp.get("入力") or {}).items():
            if k in mp:
                put(mp[k], v, k)
            else:
                notes.append(f"「{k}」は、この様式の入力の項目にない（使える項目：{'、'.join(mp)}）")
        bk.hide("_入力セル")
    # 3) 直接のセル指定（土地・古家付土地・媒介契約書の様式、または上書き）
    for full, v in (inp.get("セル") or {}).items():
        put(full, v, "指定")
    # 3-2) 見出しの文字からの位置で入れる
    for h in inp.get("見出し") or []:
        want = norm(h["文字"])
        sheets = [h["シート"]] if h.get("シート") else list(bk.sheets)
        found = []
        for sh in sheets:
            if sh not in bk.sheets:
                continue
            for a, (v, f) in sorted(bk.cells(sh).items(), key=lambda x: (split_addr(x[0])[1], col2n(split_addr(x[0])[0]))):
                if isinstance(v, str) and want and want in norm(v):
                    found.append((sh, a))
        n = int(h.get("何番目", 1))
        if len(found) < n:
            notes.append(f"見出し「{h['文字']}」が見つからない（{n}番目）。--inspect で位置を確かめ、\"セル\" で指定する")
            continue
        sh, a = found[n - 1]
        col, row = split_addr(a)
        tgt = f"{n2col(col2n(col) + int(h.get('右', 1)))}{row + int(h.get('下', 0))}"
        put(f"{sh}!{tgt}", h.get("値"), f"見出し「{h['文字']}」から")
    # 4) 社内のシート・別の物件のシートを隠す
    for sh in set(spec.get("hide", []) + ["Sheet1"] + list(inp.get("隠すシート", []))):
        if sh in bk.sheets:
            bk.hide(sh)
    # 5) 計算し直し
    bk.drop_cached_results()
    out = inp["出力"]
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    bk.save(out)
    # 注意
    d = parse_date(ov.get("築年月日"))
    life = calc_in.get("法定耐用年数")
    if d and life and age(d) >= int(life):
        notes.append(f"築{age(d)}年で法定耐用年数（{life}年）を超えている。様式の式では建物の価格がマイナスになる。"
                     "判断基準（会社で決めること：残存0＋観察評価で加算、または解体費を控除）に従って直す")
    shutil.rmtree(tmp, ignore_errors=True)
    return {"出力": out, "様式の形": "登録したときと同じ" if fixed_ok else "変わった可能性（決まったセルには入れていない）",
            "入れたセル": written, "空にした欄（入力なし・前の案件の値を消した）": cleared, "注意": notes}


def age(d):
    t = dt.date.today()
    return t.year - d.year - ((t.month, t.day) < (d.month, d.day))


def inspect(path):
    tmp = tempfile.mkdtemp(prefix="satei_")
    bk = Book(to_xlsx(path, tmp))
    out = {}
    for sh in bk.sheets:
        out[sh] = {a: {"値": v, "式": f} for a, (v, f) in sorted(bk.cells(sh).items(), key=lambda x: (split_addr(x[0])[1], col2n(split_addr(x[0])[0])))
                   if v not in (None, "") or f}
    shutil.rmtree(tmp, ignore_errors=True)
    return out


def diff(old_path, new_path):
    """前の版と新しい版の様式を比べる（シートの増減・見出しの文字・式の違い）。"""
    tmp = tempfile.mkdtemp(prefix="satei_")
    a, b = Book(to_xlsx(old_path, tmp)), Book(to_xlsx(new_path, tmp))
    out = {"シートの増えた": [x for x in b.sheets if x not in a.sheets], "シートの減った": [x for x in a.sheets if x not in b.sheets], "変わったセル": {}}
    for sh in [x for x in a.sheets if x in b.sheets]:
        ca, cb = a.cells(sh), b.cells(sh)
        ch = []
        for addr in sorted(set(ca) | set(cb), key=lambda x: (split_addr(x)[1], col2n(split_addr(x)[0]))):
            va, fa = ca.get(addr, (None, None))
            vb, fb = cb.get(addr, (None, None))
            # 見出し（文字）と式の違いだけを見る（数字の値は案件ごとに変わるので見ない）
            ta = va if isinstance(va, str) and not re.fullmatch(r"[\d.,\-]+", va or "") else None
            tb = vb if isinstance(vb, str) and not re.fullmatch(r"[\d.,\-]+", vb or "") else None
            if (ta or None) != (tb or None) or (fa or None) != (fb or None):
                ch.append({"セル": addr, "前": fa and f"={fa}" or ta, "新": fb and f"={fb}" or tb})
        if ch:
            out["変わったセル"][sh] = ch
    shutil.rmtree(tmp, ignore_errors=True)
    return out


def newest(folder, part):
    """フォルダの中から、名前に part を含み、ファイル名の日付（_YYMMDD）が一番新しい様式を選ぶ。"""
    cands = []
    for f in os.listdir(folder):
        if part in f and not f.startswith("~$"):
            m = re.search(r"_(\d{6})(?:\D|$)", f)
            cands.append((m.group(1) if m else "000000", os.path.getmtime(os.path.join(folder, f)), f))
    if not cands:
        return None
    cands.sort(reverse=True)
    return {"使う様式": os.path.join(folder, cands[0][2]), "ほかの版": [c[2] for c in cands[1:]]}


def main(argv):
    if len(argv) >= 4 and argv[1] == "--check":
        tmp = tempfile.mkdtemp(prefix="satei_")
        bad = check_anchors(Book(to_xlsx(argv[2], tmp)), argv[3])
        print(json.dumps({"様式": argv[2], "種類": argv[3], "形": "登録したときと同じ" if not bad else "変わった可能性", "合わない目印": bad},
                         ensure_ascii=False, indent=1))
        return 0 if not bad else 1
    if len(argv) >= 4 and argv[1] == "--diff":
        print(json.dumps(diff(argv[2], argv[3]), ensure_ascii=False, indent=1))
        return 0
    if len(argv) >= 4 and argv[1] == "--newest":
        print(json.dumps(newest(argv[2], argv[3]), ensure_ascii=False, indent=1))
        return 0
    if len(argv) >= 3 and argv[1] == "--inspect":
        print(json.dumps(inspect(argv[2]), ensure_ascii=False, indent=1))
        return 0
    if len(argv) < 2:
        print(__doc__)
        print("EXAMPLE =", json.dumps(EXAMPLE, ensure_ascii=False, indent=1))
        return 2
    inp = json.load(open(argv[1], encoding="utf-8"))
    base = os.path.dirname(os.path.abspath(argv[1]))
    for k in ("様式のファイル", "出力"):
        if not os.path.isabs(inp[k]):
            inp[k] = os.path.join(base, inp[k])
    res = fill(inp)
    with open(os.path.splitext(inp["出力"])[0] + ".json", "w", encoding="utf-8") as f:
        json.dump(res, f, ensure_ascii=False, indent=1)
    print(json.dumps(res, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
