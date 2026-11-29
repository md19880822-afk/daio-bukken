#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""【下書き用】査定書は 00_フォーマット/01_査定書 の会社の様式が基本（fill_satei_template.py）。この道具は、様式のファイルが手に入らないときの土地の下書きだけに使う。

土地査定書の Excel を作る道具（石垣支店の土地査定書の並びを再現。A4縦1枚）。

会社の様式ファイルをそのまま使えないとき（クラウドで動かすときなど）に、同じ項目・同じ並びで作る。
会社のパソコンで動かすときは、会社の様式にそのまま値を入れるほうを優先する。

シート：
  1. 土地査定書 … 物件概要・査定価格・3つの価格（冊子の「査定金額」）
  2. 計算用紙   … 事例・補正・計算の明細と、本社の式での3つの価格（冊子の「査定計算」）
  3. 写真       … 「物件状況画像①②」の枠（写真は担当者が貼る。images を渡せば貼る）

使い方:
  python3 make_satei_xlsx.py 入力.json 出力.xlsx
入力の例は、このファイルの末尾の EXAMPLE を参照。数字の計算（坪・査定額・丸め）はこの道具が行う。
"""
import json
import math
import sys
from decimal import Decimal, ROUND_HALF_UP

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.page import PageMargins

FONT = "游ゴシック"
NAVY = "1F3A5F"
THIN = Side(style="thin", color="7F8C99")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def f(size=10.5, bold=False, color=None):
    return Font(name=FONT, size=size, bold=bold, color=color)


def tsubo(m2):
    """坪＝㎡×0.3025、小数点以下2桁で切り捨て（会社の様式の式）"""
    return math.floor(m2 * 0.3025 * 100 + 1e-9) / 100


def man(yen_man, unit=10):
    """万円を unit 万円単位で四捨五入（≒の表示用）"""
    return int(round(yen_man / unit) * unit)


def a4(ws, landscape=False):
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins = PageMargins(left=0.6, right=0.5, top=0.6, bottom=0.6)
    ws.sheet_view.showGridLines = False


def build(d, out):
    wb = Workbook()
    # ------------------------------------------------------------ 土地査定書
    ws = wb.active
    ws.title = "土地査定書"
    a4(ws)
    for col, w in zip("ABCDEFGHIJ", [3, 14, 11, 12, 10, 12, 10, 12, 12, 3]):
        ws.column_dimensions[col].width = w
    r = 1
    ws.cell(row=r, column=8, value=d["date"]).font = f(10)
    ws.merge_cells(start_row=r, start_column=8, end_row=r, end_column=9)
    ws.cell(row=r, column=8).alignment = Alignment(horizontal="right")
    r = 3
    ws.cell(row=r, column=2, value=d["addressee"]).font = f(12)
    r = 5
    ws.cell(row=r, column=2, value=d.get("title", "土地価格査定書")).font = f(18, True, NAVY)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=9)
    ws.cell(row=r, column=2).alignment = Alignment(horizontal="center")
    r = 7
    for line in d["sender"]:
        c = ws.cell(row=r, column=6, value=line)
        c.font = f(10)
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=9)
        c.alignment = Alignment(horizontal="right")
        r += 1
    r += 1
    ws.cell(row=r, column=2, value="物件概要").font = f(12, True, NAVY)
    r += 1
    area = float(d["land_m2"])
    tb = tsubo(area)
    rows = [("所在地", d["location"]), ("地番", d["lot"]), ("地積", f"{area:,.2f} ㎡ ≒ {tb:,.2f} 坪")]
    rows += [(k, d["overview"].get(k, "")) for k in ("都市計画", "用途地域", "建ぺい率", "容積率", "地目", "現況", "接道", "幅員", "環境")]
    for k, v in rows:
        ws.cell(row=r, column=2, value=k).font = f(10.5)
        ws.cell(row=r, column=3, value="―").font = f(10.5)
        c = ws.cell(row=r, column=4, value=v)
        c.font = f(10.5)
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        r += 1
    notes = d["overview"].get("備考", [])
    ws.cell(row=r, column=2, value="備考").font = f(10.5)
    ws.cell(row=r, column=3, value="―").font = f(10.5)
    for n in notes or [""]:
        c = ws.cell(row=r, column=4, value=("・" + n) if n else "")
        c.font = f(10.5)
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        r += 1
    r += 1
    c = ws.cell(row=r, column=2, value=d["disclaimer"])
    c.font = f(9.5)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=r, start_column=2, end_row=r + 2, end_column=9)
    r += 4
    ws.cell(row=r, column=2, value="査　定　価　格").font = f(12, True, NAVY)
    r += 1
    unit = float(d["unit_man_per_tsubo"])
    adj = float(d.get("adjust", 1.0))
    raw = float((Decimal(str(tb)) * Decimal(str(unit)) * Decimal(str(adj))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    satei = man(raw, d.get("round_unit_man", 100))
    line = f"土地　{tb:,.2f} 坪 × {unit:g} 万円 × 調整 {adj:.2f} ＝ {raw:,.2f} 万円 ≒ {satei:,} 万円"
    c = ws.cell(row=r, column=2, value=line)
    c.font = f(12, True)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=9)
    c.alignment = Alignment(horizontal="center")
    r += 1
    if d.get("adjust_reason"):
        c = ws.cell(row=r, column=2, value="※" + d["adjust_reason"])
        c.font = f(9.5)
        c.alignment = Alignment(wrap_text=True)
        ws.merge_cells(start_row=r, start_column=2, end_row=r + 1, end_column=9)
        r += 2
    r += 1
    hdr = [("価格種類", 2, 3), ("ご説明", 4, 7), ("ご提案価格", 8, 9)]
    for txt, c1, c2 in hdr:
        c = ws.cell(row=r, column=c1, value=txt)
        c.font = f(10.5, True, "FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
        for cc in range(c1, c2 + 1):
            ws.cell(row=r, column=cc).border = BOX
    r += 1
    expl = {
        "早期売却価格": "早期に売却可能と思慮される価格です。※査定物件の状況により価格が変動する場合がございます。",
        "査定金額": "売却依頼の受諾後、所有者、依頼者、占有者のご協力を基に、あらゆる広報、販売活動を行い、売却(成約)可能であると思慮される価格です。",
        "現況での売出\nご提案価格": "値引き交渉や条件交渉を想定し、相場価格とかけ離れない範囲で設定した価格です。(※売却に長期間を要する場合もございます)",
    }
    prices = d["three_prices"]  # {"早期売却価格": [万円, 万/坪], ...}
    for k in ("早期売却価格", "査定金額", "現況での売出\nご提案価格"):
        key = k.replace("\n", "")
        v = prices[key]
        vals = [(k, 2, 3, True), (expl[k], 4, 7, False), (f"{v[0]:,}万円（{v[1]:g}万/坪）", 8, 9, True)]
        for txt, c1, c2, bold in vals:
            c = ws.cell(row=r, column=c1, value=txt)
            c.font = f(10.5 if c1 != 4 else 9, bold)
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center" if c1 != 4 else "left")
            ws.merge_cells(start_row=r, start_column=c1, end_row=r + 1, end_column=c2)
            for rr in (r, r + 1):
                for cc in range(c1, c2 + 1):
                    ws.cell(row=rr, column=cc).border = BOX
        ws.row_dimensions[r].height = 24
        ws.row_dimensions[r + 1].height = 24
        r += 2
    ws.print_area = f"A1:J{r + 1}"

    # ------------------------------------------------------------ 計算用紙
    wc = wb.create_sheet("計算用紙")
    a4(wc, landscape=True)
    widths = [4, 13, 22, 11, 10, 11, 12, 8, 8, 8, 8, 12, 30]
    for i, w in enumerate(widths, 1):
        wc.column_dimensions[chr(64 + i)].width = w
    wc["B1"] = d.get("calc_title", "査定価格の算出（取引事例比較法）")
    wc["B1"].font = f(14, True, NAVY)
    wc["B2"] = d.get("calc_note", "")
    wc["B2"].font = f(9)
    wc["B2"].alignment = Alignment(wrap_text=True, vertical="top")
    wc.merge_cells("B2:M3")
    r = 5
    head = ["No", "区分", "所在", "時期", "面積(坪)", "価格(万円)", "坪単価(万円)", "時点", "地域", "個別", "規模", "補正後(万円/坪)", "補正の理由"]
    for i, h in enumerate(head, 1):
        c = wc.cell(row=r, column=i, value=h)
        c.font = f(9.5, True, "FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BOX
    wc.row_dimensions[r].height = 30
    r += 1
    first = r
    for i, e in enumerate(d.get("comparables", []), 1):
        k = [e.get("time_adj", 1), e.get("area_adj", 1), e.get("indiv_adj", 1), e.get("size_adj", 1)]
        corrected = e["unit"] * k[0] * k[1] * k[2] * k[3]
        vals = [i, e["kind"], e["place"], e["when"], e["tsubo"], e["price"], e["unit"], *k, round(corrected, 1), e.get("reason", "")]
        for j, v in enumerate(vals, 1):
            c = wc.cell(row=r, column=j, value=v)
            c.font = f(9)
            c.border = BOX
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left" if j in (2, 3, 13) else "center")
            if j in (8, 9, 10, 11):
                c.number_format = "0.00"
            if j in (5,):
                c.number_format = "#,##0.00"
            if j in (12,):
                c.number_format = "0.0"
            if j in (6,):
                c.number_format = "#,##0"
        wc.row_dimensions[r].height = 30
        r += 1
    if d.get("comparables"):
        wc.cell(row=r, column=11, value="平均").font = f(9.5, True)
        c = wc.cell(row=r, column=12, value=f"=ROUND(AVERAGE(L{first}:L{r - 1}),1)")
        c.font = f(9.5, True)
        c.number_format = "0.0"
        c.border = BOX
        r += 2
    for label, val in d.get("calc_lines", []):
        wc.cell(row=r, column=2, value=label).font = f(10, True)
        c = wc.cell(row=r, column=4, value=val)
        c.font = f(10)
        wc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=13)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        wc.row_dimensions[r].height = 14 * max(1, math.ceil(len(str(val)) / 80))
        r += 1
    r += 1
    wc.cell(row=r, column=2, value="3つの価格（参考：本社の様式の式）").font = f(10.5, True, NAVY)
    r += 1
    up = math.ceil(satei * 1.10 / 10) * 10
    low = math.floor(satei * 0.75 / 10) * 10
    for k, v in (("6〜12か月（査定額×110%・10万円未満切り上げ）", up), ("3〜6か月（査定額）", satei), ("3か月以内（査定額×75%・10万円未満切り捨て）", low)):
        wc.cell(row=r, column=2, value=k).font = f(10)
        wc.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        c = wc.cell(row=r, column=7, value=f"{v:,}万円")
        c.font = f(10, True)
        r += 1
    r += 1
    lines = ["※上記の販売価格及び販売期間は、あくまで目安であり、それを約束するものではありません。"]
    if d.get("sources"):
        lines.append("出典：" + d["sources"])
    for txt in lines:
        c = wc.cell(row=r, column=2, value=txt)
        c.font = f(8.5)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        wc.merge_cells(start_row=r, start_column=2, end_row=r, end_column=13)
        wc.row_dimensions[r].height = 13 * max(1, math.ceil(len(txt) / 95))
        r += 1
    wc.print_area = f"A1:M{r}"

    # ------------------------------------------------------------ 写真
    wp = wb.create_sheet("写真")
    a4(wp)
    for col in "ABCDEFGH":
        wp.column_dimensions[col].width = 11
    wp["A1"] = "物件状況画像①"
    wp["A1"].font = f(11, True)
    wp["A24"] = "物件状況画像②"
    wp["A24"].font = f(11, True)
    imgs = d.get("images", [])
    if imgs:
        from openpyxl.drawing.image import Image as XLImage
        for anchor, p in zip(("A2", "A25"), imgs):
            im = XLImage(p)
            ratio = min(600 / im.width, 380 / im.height)
            im.width, im.height = int(im.width * ratio), int(im.height * ratio)
            wp.add_image(im, anchor)
    else:
        for rr in (2, 25):
            c = wp.cell(row=rr, column=1, value="（写真は担当者が貼る）")
            c.font = f(9, color="7F8C99")
    wp.print_area = "A1:H46"
    wb.save(out)
    warn = []
    if int(prices["査定金額"][0]) != satei:
        warn.append(f"表の査定金額（{int(prices['査定金額'][0]):,}万円）と計算の査定額（{satei:,}万円）が違います")
    for k, (v, u) in prices.items():
        if u and abs(v - tb * u) > max(50, v * 0.03):
            warn.append(f"{k}：{v:,}万円 と 坪単価 {u:g}万円×{tb:,.2f}坪（≒{tb * u:,.0f}万円）が合いません")
    return {"坪": tb, "計算": round(raw, 2), "査定額": satei, "本社式": {"高め": up, "査定": satei, "早め": low}, "注意": warn}


EXAMPLE = {
    "date": "令和8年11月29日",
    "addressee": "〇〇 様",
    "sender": ["石垣市字平得4番地1", "株式会社大央ハウジング", "担当 ：（石垣支店）"],
    "location": "石垣市字〇〇", "lot": "〇〇番〇", "land_m2": 1000.0,
    "overview": {"都市計画": "非線引き", "用途地域": "無し", "建ぺい率": "60%", "容積率": "200%", "地目": "雑種地",
                 "現況": "平坦", "接道": "北側 約10m", "幅員": "北側 約6m", "環境": "住宅地", "備考": ["津波災害警戒区域外（要確認）"]},
    "disclaimer": "上記の不動産を下記の通り査定致します。なお、この査定は「不動産鑑定評価に関する法律」に基づく不動産鑑定評価書に代わるものではなく、また、記載の価格での売買を保証するものではありません。予め、ご了承ください。",
    "unit_man_per_tsubo": 16, "adjust": 0.9, "adjust_reason": "土地面積が大きいことから、調整率0.9掛けといたします。", "round_unit_man": 100,
    "three_prices": {"早期売却価格": [3000, 10], "査定金額": [4300, 14], "現況での売出ご提案価格": [4800, 16]},
    "comparables": [{"kind": "成約", "place": "〇〇", "when": "2025/1", "tsubo": 500, "price": 8000, "unit": 16, "time_adj": 1.03, "area_adj": 1.0, "indiv_adj": 0.98, "size_adj": 1.0, "reason": "時点＋3%、形状−2%"}],
    "calc_lines": [["比準単価", "16.0万円/坪（事例の補正後の平均）"]],
    "sources": "物件レポート（2025/7/1）、国土交通省 不動産取引価格情報（物件レポート経由）",
}

if __name__ == "__main__":
    if len(sys.argv) != 3:
        print(__doc__)
        print(json.dumps(EXAMPLE, ensure_ascii=False, indent=2))
        sys.exit(1)
    print(json.dumps(build(json.load(open(sys.argv[1], encoding="utf-8")), sys.argv[2]), ensure_ascii=False, indent=2))
