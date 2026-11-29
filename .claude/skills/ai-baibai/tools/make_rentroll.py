#!/usr/bin/env python3
"""収益物件のレントロール（賃貸の一覧）と、収支・利回りの表を作る道具。

使い方:
  python3 make_rentroll.py 入力.json 出力フォルダ
  （引数なしで動かすと入力の例 EXAMPLE が出る）

作るもの:
  レントロール（物件名）_YYMMDD.xlsx … シート「レントロール」「収支と利回り」
  レントロール（物件名）_YYMMDD.pdf  … A4横。物件資料メーカー・査定書の冊子にそのまま綴じられる（ファイル名に「レントロール」を含む）
  結果のJSON（標準出力）            … 満室想定・現況の年間収入、空室率、経費、NOI、価格ごとの表面・実質利回り

入居者の名前は入れない（買主様に渡す資料のため）。法人・個人の別だけを書ける。
入力の元：売主様・管理会社のレントロール、賃貸借契約書、通帳の入金。分からない欄は空欄（推測で埋めない）。
"""
import datetime as dt
import json
import os
import shutil
import subprocess
import sys
import tempfile

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FONT = "游ゴシック"
THIN = Side(style="thin", color="999999")
B = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD = PatternFill("solid", fgColor="DCE6F1")
VACANT = PatternFill("solid", fgColor="FDE9E7")

EXAMPLE = {
    "物件名": "（例）○○アパート",
    "所在": "那覇市○○",
    "時点": "2026-11-30",
    "出典": "管理会社のレントロール（2026年11月分）・賃貸借契約書",
    "部屋": [
        {"号室": "101", "種別": "住居", "間取り": "2LDK", "面積_m2": 55.2, "賃料": 65000, "共益費": 3000, "駐車場": 5000,
         "敷金": 65000, "契約開始": "2023-04-01", "契約終了": "2025-03-31", "入居": "入居中", "契約者": "個人", "備考": "自動更新"},
        {"号室": "102", "種別": "住居", "間取り": "2LDK", "面積_m2": 55.2, "賃料": 0, "共益費": 0, "駐車場": 0,
         "敷金": 0, "入居": "空室", "想定賃料": 63000, "想定共益費": 3000, "備考": "2026年9月退去"},
    ],
    "その他の収入（月額）": [{"名前": "自動販売機", "月額": 3000}],
    "経費（年額）": {"固定資産税・都市計画税": 350000, "管理委託費": 0, "建物管理・清掃": 120000, "共用部の電気・水道": 60000,
                 "火災保険": 50000, "修繕費（見込み）": 150000, "その他": 0},
    "価格": {"売出しのご提案": 33000000, "査定価格": 30000000, "早期売却": 27000000},
}


def d(s):
    try:
        return dt.date.fromisoformat(str(s)) if s else None
    except ValueError:
        return None


def calc(inp):
    rows = []
    for r in inp.get("部屋", []):
        occupied = r.get("入居", "入居中") not in ("空室", "空き", "募集中")
        rent = int(r.get("賃料") or 0) if occupied else 0
        kyo = int(r.get("共益費") or 0) if occupied else 0
        park = int(r.get("駐車場") or 0) if occupied else 0
        full_rent = int(r.get("賃料") or 0) if occupied else int(r.get("想定賃料") or 0)
        full_kyo = int(r.get("共益費") or 0) if occupied else int(r.get("想定共益費") or 0)
        full_park = int(r.get("駐車場") or 0) if occupied else int(r.get("想定駐車場") or 0)
        area = r.get("面積_m2")
        rows.append({**r, "入居中": occupied, "月額（現況）": rent + kyo + park, "月額（満室想定）": full_rent + full_kyo + full_park,
                     "坪あたり賃料": round(full_rent / (area * 0.3025)) if area else None})
    other = sum(int(x.get("月額") or 0) for x in inp.get("その他の収入（月額）", []))
    now_m = sum(r["月額（現況）"] for r in rows) + other
    full_m = sum(r["月額（満室想定）"] for r in rows) + other
    n = len(rows)
    vac = sum(1 for r in rows if not r["入居中"])
    exp = sum(int(v or 0) for v in (inp.get("経費（年額）") or {}).values())
    now_y, full_y = now_m * 12, full_m * 12
    out = {"戸数": n, "空室": vac, "空室率（戸数）": round(vac / n * 100, 1) if n else 0,
           "空室率（賃料）": round((1 - now_m / full_m) * 100, 1) if full_m else 0,
           "月額（現況）": now_m, "月額（満室想定）": full_m, "年額（現況）": now_y, "年額（満室想定）": full_y,
           "経費（年額）": exp, "NOI（現況）": now_y - exp, "NOI（満室想定）": full_y - exp,
           "敷金の合計": sum(int(r.get("敷金") or 0) for r in rows if r["入居中"]), "利回り": []}
    for name, price in (inp.get("価格") or {}).items():
        if not price:
            continue
        out["利回り"].append({"価格の種類": name, "価格": price,
                            "表面（満室想定）": round(full_y / price * 100, 2), "表面（現況）": round(now_y / price * 100, 2),
                            "実質（NOI・満室想定）": round((full_y - exp) / price * 100, 2), "実質（NOI・現況）": round((now_y - exp) / price * 100, 2)})
    expired = [r["号室"] for r in rows if r["入居中"] and d(r.get("契約終了")) and d(r.get("契約終了")) < (d(inp.get("時点")) or dt.date.today())
               and "更新" not in str(r.get("備考", ""))]
    out["注意"] = []
    if expired:
        out["注意"].append(f"契約の終了日が過ぎている部屋（更新の書類を確かめる）：{', '.join(expired)}")
    if any(r.get("入居") == "空室" and not r.get("想定賃料") for r in inp.get("部屋", [])):
        out["注意"].append("空室の想定賃料が空欄の部屋がある（満室想定の収入が低く出る）。同じ間取りの賃料や募集の賃料で埋める")
    return rows, out


def cell(ws, r, c, v, bold=False, fill=None, fmt=None, align=None):
    x = ws.cell(r, c, v)
    x.font = Font(name=FONT, size=9, bold=bold)
    x.border = B
    x.alignment = Alignment(wrap_text=True, vertical="center", horizontal=align)
    if fill:
        x.fill = fill
    if fmt:
        x.number_format = fmt
    return x


def build(inp, outdir):
    rows, res = calc(inp)
    ymd = dt.date.today().strftime("%y%m%d")
    name = inp.get("物件名", "物件")
    base = os.path.join(outdir, f"レントロール（{name}）_{ymd}")
    wb = Workbook()
    ws = wb.active
    ws.title = "レントロール"
    ws["A1"] = f"レントロール　{name}"
    ws["A1"].font = Font(name=FONT, size=14, bold=True)
    ws["A2"] = f"所在：{inp.get('所在', '')}　時点：{inp.get('時点', '')}　出典：{inp.get('出典', '')}"
    ws["A2"].font = Font(name=FONT, size=9)
    heads = ["号室", "種別", "間取り", "面積（㎡）", "賃料", "共益費", "駐車場", "月額の合計", "敷金", "契約開始", "契約終了", "入居", "契約者", "備考"]
    widths = [7, 7, 8, 9, 10, 8, 8, 10, 10, 11, 11, 8, 7, 22]
    for j, (h, w) in enumerate(zip(heads, widths), 1):
        cell(ws, 4, j, h, bold=True, fill=HEAD, align="center")
        ws.column_dimensions[get_column_letter(j)].width = w
    r = 5
    for x in rows:
        vac = not x["入居中"]
        vals = [x.get("号室"), x.get("種別"), x.get("間取り"), x.get("面積_m2"),
                x.get("賃料") if not vac else f"（想定 {x.get('想定賃料'):,}）" if x.get("想定賃料") else "",
                x.get("共益費") if not vac else "", x.get("駐車場") if not vac else "",
                x["月額（現況）"] if not vac else 0, x.get("敷金") if not vac else "",
                x.get("契約開始", ""), x.get("契約終了", ""), x.get("入居", ""), x.get("契約者", ""), x.get("備考", "")]
        for j, v in enumerate(vals, 1):
            cell(ws, r, j, v, fill=VACANT if vac else None, fmt="#,##0" if j in (5, 6, 7, 8, 9) and isinstance(v, (int, float)) else ("0.00" if j == 4 else None),
                 align="right" if j in (4, 5, 6, 7, 8, 9) else None)
        r += 1
    for o in inp.get("その他の収入（月額）", []):
        vals = ["その他", o.get("名前"), "", "", "", "", "", o.get("月額"), "", "", "", "", "", ""]
        for j, v in enumerate(vals, 1):
            cell(ws, r, j, v, fmt="#,##0" if j == 8 else None, align="right" if j == 8 else None)
        r += 1
    cell(ws, r, 1, "合計", bold=True, fill=HEAD)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    cell(ws, r, 4, sum(x.get("面積_m2") or 0 for x in rows), bold=True, fmt="0.00", align="right")
    cell(ws, r, 8, res["月額（現況）"], bold=True, fmt="#,##0", align="right")
    cell(ws, r, 9, res["敷金の合計"], bold=True, fmt="#,##0", align="right")
    r += 2
    for t in [f"戸数 {res['戸数']}戸（空室 {res['空室']}戸・空室率 {res['空室率（戸数）']}%）　月額 現況 {res['月額（現況）']:,}円／満室想定 {res['月額（満室想定）']:,}円",
              "※空室の賃料は想定（同じ間取りの賃料・募集の賃料）。入居者のお名前は載せていません。賃料・契約の内容は、契約書・通帳で確かめてください。"]:
        ws.cell(r, 1, t).font = Font(name=FONT, size=9)
        r += 1
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    ws2 = wb.create_sheet("収支と利回り")
    ws2["A1"] = f"レントロール（収支と利回り・概算）　{name}"
    ws2["A1"].font = Font(name=FONT, size=14, bold=True)
    for j, w in enumerate([30, 16, 16, 16, 16], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    rr = 3
    for k in ("年額（満室想定）", "年額（現況）", "経費（年額）", "NOI（満室想定）", "NOI（現況）"):
        cell(ws2, rr, 1, k, bold=True, fill=HEAD)
        cell(ws2, rr, 2, res[k], fmt="#,##0", align="right")
        rr += 1
    rr += 1
    for j, h in enumerate(["価格の種類", "価格", "表面利回り（満室想定）", "表面利回り（現況）", "実質利回り（NOI・満室想定）"], 1):
        cell(ws2, rr, j, h, bold=True, fill=HEAD, align="center")
    rr += 1
    for y in res["利回り"]:
        for j, v in enumerate([y["価格の種類"], y["価格"], y["表面（満室想定）"] / 100, y["表面（現況）"] / 100, y["実質（NOI・満室想定）"] / 100], 1):
            cell(ws2, rr, j, v, fmt="#,##0" if j == 2 else ("0.00%" if j > 2 else None), align="right" if j > 1 else None)
        rr += 1
    rr += 1
    cell(ws2, rr, 1, "経費の内訳（年額）", bold=True, fill=HEAD)
    rr += 1
    for k, v in (inp.get("経費（年額）") or {}).items():
        # 物件資料メーカーが「固定資産税の書類」と見分けないよう、表の言葉は「公租公課」にする
        cell(ws2, rr, 1, "公租公課（土地・建物の税）" if "固定資産税" in k or "都市計画税" in k else k)
        cell(ws2, rr, 2, v, fmt="#,##0", align="right")
        rr += 1
    rr += 1
    for t in ["※表面利回り＝年間の賃料収入÷価格。実質利回り（NOI）＝（年間の賃料収入－経費）÷価格。いずれも概算で、将来の収入を約束するものではありません。"] + res["注意"]:
        ws2.cell(rr, 1, t).font = Font(name=FONT, size=9)
        rr += 1
    ws2.page_setup.paperSize = ws2.PAPERSIZE_A4
    ws2.page_setup.orientation = "landscape"
    ws2.sheet_properties.pageSetUpPr.fitToPage = True
    ws2.page_setup.fitToWidth = 1
    ws2.page_setup.fitToHeight = 0
    xlsx = base + ".xlsx"
    wb.save(xlsx)

    pdf = None
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        tmp = tempfile.mkdtemp(prefix="rr_")
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, xlsx], capture_output=True, timeout=180)
        got = [f for f in os.listdir(tmp) if f.endswith(".pdf")]
        if got:
            pdf = base + ".pdf"
            shutil.move(os.path.join(tmp, got[0]), pdf)
        shutil.rmtree(tmp, ignore_errors=True)
    res["ファイル"] = {"Excel": xlsx, "PDF": pdf}
    if not pdf:
        res["注意"].append("LibreOffice がないため PDF を作れなかった（Excel から PDF に保存する）")
    return res


def main(argv):
    if len(argv) < 3:
        print(__doc__)
        print("EXAMPLE =", json.dumps(EXAMPLE, ensure_ascii=False, indent=1))
        return 2
    inp = json.load(open(argv[1], encoding="utf-8"))
    os.makedirs(argv[2], exist_ok=True)
    print(json.dumps(build(inp, argv[2]), ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
