#!/usr/bin/env python3
"""相続と売却にかかる費用・税金の概算（Excel）を作る道具。相続・税金AIが使う。

使い方:
  python3 souzoku_zei.py 入力.json "相続と売却の費用・税金の試算（物件名）_YYMMDD_下書き.xlsx"
  （引数なしで動かすと入力の例 EXAMPLE が出る）

出すもの（どれも「概算」。確定は税理士・税務署・司法書士）:
  まとめ           … お客様に見せる1枚（相続税・相続登記・売却の3つの価格ごとの手取り・使えそうな特例・期限）
  相続税の計算     … 基礎控除・法定相続分・速算表・配偶者の軽減・2割加算・小規模宅地等の特例
  相続登記の費用   … 登録免許税（0.4%、100万円以下の土地の免税）・司法書士報酬・実費
  売却の費用と税金 … 仲介手数料・印紙税・抹消・譲渡所得税等（長期/短期）・空き家特例と取得費加算の比べ
  期限             … 3か月・4か月・10か月・3年（相続登記）・空き家特例・取得費加算の期限
  根拠と出典       … 国税庁タックスアンサーの番号と時点

税率・期限は 2026年11月 に国税庁のページ（令和8年4月1日現在法令等）で確かめたもの。年が変わったら RULES を見直す。
"""
import datetime as dt
import json
import math
import sys
from fractions import Fraction

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

RULES = {
    "確認日": "2026年11月29日",
    "時点": "令和8年4月1日現在法令等（国税庁タックスアンサー）",
    "基礎控除": (30_000_000, 6_000_000),
    "速算表": [(10_000_000, 0.10, 0), (30_000_000, 0.15, 500_000), (50_000_000, 0.20, 2_000_000),
              (100_000_000, 0.30, 7_000_000), (200_000_000, 0.40, 17_000_000), (300_000_000, 0.45, 27_000_000),
              (600_000_000, 0.50, 42_000_000), (math.inf, 0.55, 72_000_000)],
    "配偶者軽減の下限": 160_000_000,
    "生命保険の非課税": 5_000_000,  # × 法定相続人の数
    "小規模宅地": {"特定居住用": (330, 0.8), "特定事業用": (400, 0.8), "特定同族会社事業用": (400, 0.8), "貸付事業用": (200, 0.5)},
    "長期": {"所得税": 0.15, "復興": 0.021, "住民税": 0.05},
    "短期": {"所得税": 0.30, "復興": 0.021, "住民税": 0.09},
    "概算取得費": 0.05,
    "空き家特例": {"期限": dt.date(2027, 12, 31), "控除": 30_000_000, "3人以上": 20_000_000, "上限価格": 100_000_000,
                "建築日": dt.date(1981, 5, 31)},
    "低未利用土地": {"期限": dt.date(2028, 12, 31), "控除": 1_000_000, "価格": 5_000_000, "価格（市街化区域等）": 8_000_000},
    "居住用3000万": 30_000_000,
    "印紙税（軽減。2027年3月31日まで）": [(500_000, 200), (1_000_000, 500), (5_000_000, 1_000), (10_000_000, 5_000),
                                     (50_000_000, 10_000), (100_000_000, 30_000), (500_000_000, 60_000),
                                     (1_000_000_000, 160_000), (5_000_000_000, 320_000), (math.inf, 480_000)],
    "印紙税の軽減の期限": dt.date(2027, 3, 31),
    "登録免許税（相続）": 0.004,
    "相続登記の免税（土地100万円以下。2027年3月31日まで）": (1_000_000, dt.date(2027, 3, 31)),
    "抵当権抹消（1件・1つの不動産）": 1_000,
    "消費税": 0.10,
    "低廉空家の報酬上限（税抜）": 300_000,  # 800万円以下の宅地建物。依頼者との事前の合意が必要（国交省告示 2024年7月1日施行）
}
SOURCES = [
    ("相続税の計算・基礎控除", "国税庁 No.4152", "https://www.nta.go.jp/taxes/shiraberu/taxanswer/sozoku/4152.htm"),
    ("相続税の税率（速算表）", "国税庁 No.4155", "https://www.nta.go.jp/taxes/shiraberu/taxanswer/sozoku/4155.htm"),
    ("配偶者の税額の軽減", "国税庁 No.4158", "https://www.nta.go.jp/taxes/shiraberu/taxanswer/sozoku/4158.htm"),
    ("小規模宅地等の特例", "国税庁 No.4124", "https://www.nta.go.jp/taxes/shiraberu/taxanswer/sozoku/4124.htm"),
    ("長期譲渡所得の税額", "国税庁 No.3208", "https://www.nta.go.jp/taxes/shiraberu/taxanswer/joto/3208.htm"),
    ("短期譲渡所得の税額", "国税庁 No.3211", "https://www.nta.go.jp/taxes/shiraberu/taxanswer/joto/3211.htm"),
    ("取得費が分からないとき（5%）", "国税庁 No.3258", "https://www.nta.go.jp/taxes/shiraberu/taxanswer/joto/3258.htm"),
    ("相続で取得した資産の取得費・取得時期", "国税庁 No.3270", "https://www.nta.go.jp/taxes/shiraberu/taxanswer/joto/3270.htm"),
    ("相続財産を譲渡した場合の取得費の特例", "国税庁 No.3267", "https://www.nta.go.jp/taxes/shiraberu/taxanswer/joto/3267.htm"),
    ("被相続人の居住用財産（空き家）の3,000万円控除", "国税庁 No.3306", "https://www.nta.go.jp/taxes/shiraberu/taxanswer/joto/3306.htm"),
    ("マイホームを売ったときの3,000万円控除", "国税庁 No.3302", "https://www.nta.go.jp/taxes/shiraberu/taxanswer/joto/3302.htm"),
    ("低未利用土地等の100万円控除", "国税庁 No.3226", "https://www.nta.go.jp/taxes/shiraberu/taxanswer/joto/3226.htm"),
    ("印紙税の軽減措置", "国税庁 No.7108", "https://www.nta.go.jp/taxes/shiraberu/taxanswer/inshi/7108.htm"),
    ("登録免許税の税額表（相続0.4%・免税措置）", "国税庁 No.7191", "https://www.nta.go.jp/taxes/shiraberu/taxanswer/inshi/7191.htm"),
    ("仲介手数料の上限（低廉な空家等の特例を含む）", "国土交通省告示（宅建業者の報酬）", "https://www.mlit.go.jp/"),
]

EXAMPLE = {
    "案件名": "（例）○○様 相続（○○の土地）",
    "相続": {
        "相続開始日": "2026-06-10",
        "相続人": [
            {"名前": "配偶者A", "続柄": "配偶者", "取得割合": 0.5},
            {"名前": "長男B", "続柄": "子", "取得割合": 0.25},
            {"名前": "長女C", "続柄": "子", "取得割合": 0.25},
        ],
        "財産": [
            {"種類": "土地", "名前": "○○の土地", "面積_m2": 330.0, "固定資産税評価額": 12_000_000, "倍率": 1.1,
             "小規模宅地": None},
            {"種類": "預貯金", "名前": "預貯金", "金額": 20_000_000},
        ],
        "生命保険金": 0,
        "生前贈与の加算": 0,
        "債務・葬式費用": 1_500_000,
    },
    "相続登記": {"司法書士報酬": 110_000, "実費（戸籍・登記事項証明など）": 20_000},
    "売却": {
        "対象の財産": "○○の土地",
        "価格": {"売出しのご提案": 33_000_000, "査定価格": 30_000_000, "早期売却": 22_500_000},
        "売る予定日": "2027-03-31",
        "被相続人の取得日": "1990-04-01",
        "取得費の実額": None,
        "譲渡費用": {"測量": 400_000, "解体": 0, "残置物の処分": 0, "その他": 0},
        "抵当権の抹消（件数×不動産の数）": 0,
        "売る人": [{"名前": "配偶者A", "持分": 0.5}, {"名前": "長男B", "持分": 0.25}, {"名前": "長女C", "持分": 0.25}],
        "空き家特例": {"候補": False, "建物の建築日": None, "区分所有": False, "被相続人ひとりで住んでいた": None,
                    "家屋と敷地を相続した人の数": 3},
        "居住用3000万の人": [],
        "低未利用土地": {"候補": False, "市街化区域等": False},
        "低廉空家の報酬特例（合意済み）": False,
    },
}


# ---------------------------------------------------------------- 計算
def floor_to(v, unit):
    return int(v // unit * unit)


def d(s):
    return dt.date.fromisoformat(s) if isinstance(s, str) and s else s


def add_months(day, n):
    y, m = divmod(day.month - 1 + n, 12)
    y += day.year
    m += 1
    last = [31, 29 if (y % 4 == 0 and (y % 100 != 0 or y % 400 == 0)) else 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][m - 1]
    return dt.date(y, m, min(day.day, last))


def legal_shares(heirs):
    """続柄から法定相続分（民法900条）。配偶者・子・父母・兄弟姉妹の順位。手で入れた値を優先する。"""
    if all(h.get("法定相続分") for h in heirs):
        return [Fraction(str(h["法定相続分"])) for h in heirs]
    groups = {"配偶者": [], "子": [], "父母": [], "兄弟姉妹": []}
    for i, h in enumerate(heirs):
        r = h.get("続柄", "")
        key = "配偶者" if "配偶者" in r or r in ("妻", "夫") else "子" if r in ("子", "長男", "長女", "次男", "次女", "養子") or "孫" in r \
            else "父母" if r in ("父", "母", "父母", "祖父", "祖母") else "兄弟姉妹" if any(x in r for x in ("兄", "弟", "姉", "妹", "甥", "姪")) else "子"
        groups[key].append(i)
    out = [Fraction(0)] * len(heirs)
    sp = groups["配偶者"]
    for rank, sp_share in (("子", Fraction(1, 2)), ("父母", Fraction(2, 3)), ("兄弟姉妹", Fraction(3, 4))):
        if groups[rank]:
            rest = (1 - sp_share) if sp else Fraction(1)
            for i in sp:
                out[i] = sp_share
            for i in groups[rank]:
                out[i] = rest / len(groups[rank])
            return out
    for i in sp:
        out[i] = Fraction(1)
    return out


def sokusan(x):
    for lim, rate, ded in RULES["速算表"]:
        if x <= lim:
            return max(0, x * rate - ded), rate, ded
    return 0, 0, 0


def asset_value(a):
    if a.get("相続税評価額"):
        return int(a["相続税評価額"]), "相続税評価額（入力）"
    if a.get("金額") is not None:
        return int(a["金額"]), "金額"
    if a.get("固定資産税評価額") and a.get("倍率"):
        return int(a["固定資産税評価額"] * a["倍率"]), f"固定資産税評価額×倍率{a['倍率']}"
    if a.get("路線価") and a.get("面積_m2"):
        return int(a["路線価"] * a["面積_m2"] * a.get("補正率", 1.0)), "路線価×面積×補正率"
    if a.get("固定資産税評価額"):
        return int(a["固定資産税評価額"]), "固定資産税評価額（建物は1.0倍）"
    return 0, "評価額なし（要入力）"


def inheritance_tax(inp):
    s = inp["相続"]
    heirs = s["相続人"]
    n_legal = s.get("法定相続人の数") or len([h for h in heirs if not h.get("相続人ではない")])
    shares = legal_shares(heirs)
    assets = []
    for a in s.get("財産", []):
        v, how = asset_value(a)
        red = 0
        sk = a.get("小規模宅地")
        if sk:
            lim, rate = RULES["小規模宅地"][sk["区分"]]
            area = a.get("面積_m2") or sk.get("面積_m2") or lim
            red = int(v * min(1, lim / area) * rate)
        assets.append({"名前": a.get("名前", a.get("種類")), "種類": a.get("種類"), "評価額": v, "評価の方法": how,
                       "小規模宅地の減額": red, "課税価格に入る額": v - red})
    ins = s.get("生命保険金", 0) or 0
    ins_taxable = max(0, ins - RULES["生命保険の非課税"] * n_legal)
    gift = s.get("生前贈与の加算", 0) or 0
    debt = s.get("債務・葬式費用", 0) or 0
    total = sum(a["課税価格に入る額"] for a in assets) + ins_taxable + gift - debt
    total = floor_to(max(0, total), 1000)
    basic = RULES["基礎控除"][0] + RULES["基礎控除"][1] * n_legal
    taxable = max(0, total - basic)
    rows, sum_tax = [], 0
    for h, sh in zip(heirs, shares):
        amt = floor_to(taxable * sh, 1000)
        t, rate, ded = sokusan(amt)
        rows.append({"名前": h["名前"], "続柄": h.get("続柄", ""), "法定相続分": str(sh), "法定相続分に応ずる取得金額": amt,
                     "税率": rate, "控除額": ded, "算出税額": int(t)})
        sum_tax += t
    sum_tax = floor_to(sum_tax, 100)
    per = []
    for h, sh in zip(heirs, shares):
        r = h.get("取得割合", float(sh))
        base = sum_tax * r
        plus = base * 0.2 if h.get("2割加算") or any(x in h.get("続柄", "") for x in ("兄", "弟", "姉", "妹", "甥", "姪")) else 0
        spouse = 0
        if "配偶者" in h.get("続柄", "") or h.get("続柄") in ("妻", "夫"):
            cap = max(RULES["配偶者軽減の下限"], total * sh)
            spouse = sum_tax * min(total * r, cap) / total if total else 0
        pay = floor_to(max(0, base + plus - spouse), 100)
        per.append({"名前": h["名前"], "取得割合": r, "課税価格（按分）": int(total * r), "あん分した税額": int(base),
                    "2割加算": int(plus), "配偶者の税額軽減": int(spouse), "納める税額（概算）": pay})
    return {"法定相続人の数": n_legal, "財産": assets, "生命保険金（課税分）": ins_taxable, "生前贈与の加算": gift,
            "債務・葬式費用": debt, "課税価格の合計": total, "基礎控除": basic, "課税遺産総額": taxable,
            "法定相続分ごと": rows, "相続税の総額": sum_tax, "各人": per,
            "納める税額の合計（概算）": sum(p["納める税額（概算）"] for p in per)}


def registration(inp):
    s = inp["相続"]
    r = inp.get("相続登記", {})
    lim, until = RULES["相続登記の免税（土地100万円以下。2027年3月31日まで）"]
    items = []
    for a in s.get("財産", []):
        if a.get("種類") not in ("土地", "建物"):
            continue
        base = floor_to(a.get("固定資産税評価額") or 0, 1000)
        exempt = a.get("種類") == "土地" and base <= lim and dt.date.today() <= until
        tax = 0 if exempt else floor_to(base * RULES["登録免許税（相続）"], 100)
        items.append({"不動産": a.get("名前"), "種類": a.get("種類"), "課税標準（固定資産税評価額）": base,
                      "登録免許税": tax, "免税": "100万円以下の土地の免税（2027年3月31日まで）" if exempt else ""})
    fee = r.get("司法書士報酬", 0) or 0
    jippi = r.get("実費（戸籍・登記事項証明など）", 0) or 0
    return {"明細": items, "登録免許税の合計": sum(i["登録免許税"] for i in items), "司法書士報酬（目安）": fee,
            "実費": jippi, "合計": sum(i["登録免許税"] for i in items) + fee + jippi}


def brokerage(price, low_cost_ok):
    if price <= 2_000_000:
        fee = price * 0.05
    elif price <= 4_000_000:
        fee = price * 0.04 + 20_000
    else:
        fee = price * 0.03 + 60_000
    if low_cost_ok and price <= 8_000_000:
        fee = max(fee, RULES["低廉空家の報酬上限（税抜）"])
    return int(fee * (1 + RULES["消費税"]))


def stamp(price):
    for lim, tax in RULES["印紙税（軽減。2027年3月31日まで）"]:
        if price <= lim:
            return tax
    return 0


def sale(inp, itax, reg):
    s = inp["売却"]
    heirs = {h["名前"]: h for h in inp["相続"]["相続人"]}
    per_heir_tax = {p["名前"]: p for p in itax["各人"]}
    target = next((a for a in itax["財産"] if a["名前"] == s.get("対象の財産")), None)
    sell_day = d(s.get("売る予定日")) or add_months(dt.date.today(), 4)
    acq = d(s.get("被相続人の取得日"))
    long_term = acq is None or (dt.date(sell_day.year, 1, 1) - acq).days > 365.25 * 5
    rate = RULES["長期" if long_term else "短期"]
    start = d(inp["相続"]["相続開始日"])
    akiya = s.get("空き家特例") or {}
    akiya_deadline = min(dt.date(start.year + 3, 12, 31) if start else RULES["空き家特例"]["期限"], RULES["空き家特例"]["期限"])
    kasan_deadline = add_months(start, 10 + 36) if start else None
    out = {"長期・短期": ("長期（5年超）" if long_term else "短期（5年以下）"), "税率": rate, "売る予定日": sell_day.isoformat(),
           "空き家特例の期限": akiya_deadline.isoformat(), "取得費加算の期限": kasan_deadline.isoformat() if kasan_deadline else "",
           "シナリオ": []}
    notes = []
    akiya_ok_base = bool(akiya.get("候補"))
    if akiya_ok_base:
        built = d(akiya.get("建物の建築日"))
        if built and built > RULES["空き家特例"]["建築日"]:
            akiya_ok_base = False
            notes.append("空き家特例：建物が1981年6月1日以後の建築のため使えない。")
        if akiya.get("区分所有"):
            akiya_ok_base = False
            notes.append("空き家特例：区分所有の建物（マンション等）は使えない。")
        if akiya.get("被相続人ひとりで住んでいた") is False:
            akiya_ok_base = False
            notes.append("空き家特例：相続の直前に被相続人以外の人が住んでいたため使えない。")
        if sell_day > akiya_deadline:
            akiya_ok_base = False
            notes.append(f"空き家特例：売る予定日が期限（{akiya_deadline}）を過ぎている。")
    akiya_amt = RULES["空き家特例"]["3人以上"] if (akiya.get("家屋と敷地を相続した人の数") or 0) >= 3 else RULES["空き家特例"]["控除"]
    for label, price in s["価格"].items():
        fee = brokerage(price, s.get("低廉空家の報酬特例（合意済み）"))
        st = stamp(price)
        hiyou = s.get("譲渡費用", {})
        extra = sum(v or 0 for v in hiyou.values())
        teito = (s.get("抵当権の抹消（件数×不動産の数）") or 0) * RULES["抵当権抹消（1件・1つの不動産）"]
        sellers = []
        akiya_ok = akiya_ok_base and price <= RULES["空き家特例"]["上限価格"]
        for sp in s["売る人"]:
            sh = sp["持分"]
            jouto = price * sh
            cost_fee = (fee + st + extra) * sh
            acq_real = s.get("取得費の実額")
            reg_share = reg["合計"] * sh if acq_real else 0
            gaisan = jouto * RULES["概算取得費"]
            shutoku = max((acq_real or 0) * sh + reg_share, gaisan)
            gain = max(0, jouto - shutoku - cost_fee)
            options = {"特例なし": gain}
            if akiya_ok:
                options["空き家特例（3,000万円控除）" if akiya_amt == 30_000_000 else "空き家特例（2,000万円控除）"] = max(0, gain - akiya_amt)
            if sp["名前"] in (s.get("居住用3000万の人") or []):
                options["居住用財産の3,000万円控除"] = max(0, gain - RULES["居住用3000万"])
            low = s.get("低未利用土地") or {}
            if low.get("候補") and long_term and price <= (RULES["低未利用土地"]["価格（市街化区域等）"] if low.get("市街化区域等") else RULES["低未利用土地"]["価格"]):
                options["低未利用土地等の100万円控除"] = max(0, gain - RULES["低未利用土地"]["控除"])
            ht = per_heir_tax.get(sp["名前"])
            if ht and ht["納める税額（概算）"] > 0 and target and kasan_deadline and sell_day <= kasan_deadline:
                denom = ht["課税価格（按分）"] + itax["債務・葬式費用"] * ht["取得割合"]
                kasan = ht["納める税額（概算）"] * (target["評価額"] * sh) / denom if denom else 0
                kasan = min(kasan, gain)
                options["取得費加算の特例"] = max(0, gain - kasan)
            best = min(options, key=lambda k: options[k])
            taxable = floor_to(options[best], 1000)
            shotoku = floor_to(taxable * rate["所得税"] * (1 + rate["復興"]), 100)
            jumin = floor_to(taxable * rate["住民税"], 100)
            sellers.append({"名前": sp["名前"], "持分": sh, "譲渡価額": int(jouto), "取得費": int(shutoku),
                            "取得費の考え方": "実額＋相続登記費用" if acq_real and shutoku > gaisan else "概算（売った金額の5%）",
                            "譲渡費用": int(cost_fee), "譲渡益": int(gain), "使う特例（一番税が少ないもの）": best,
                            "比べた特例": {k: int(v) for k, v in options.items()}, "課税譲渡所得": taxable,
                            "所得税（復興特別所得税を含む）": shotoku, "住民税": jumin, "税の合計": shotoku + jumin})
        taxes = sum(x["税の合計"] for x in sellers)
        costs = fee + st + extra + teito
        out["シナリオ"].append({"名前": label, "売却価格": price, "仲介手数料（税込）": fee, "印紙税（売主の1通）": st,
                              "測量・解体などの費用": extra, "抵当権抹消の登録免許税": teito, "譲渡所得税等": taxes,
                              "諸費用と税の合計": costs + taxes, "手取り（概算）": price - costs - taxes, "売る人ごと": sellers})
    out["注意"] = notes
    if dt.date.today() > RULES["印紙税の軽減の期限"] or sell_day > RULES["印紙税の軽減の期限"]:
        out["注意"].append("印紙税の軽減措置は2027年3月31日まで（その後の延長は国税庁で確かめる）。")
    return out


def deadlines(inp, sl):
    start = d(inp["相続"]["相続開始日"])
    if not start:
        return []
    return [
        ("相続の放棄・限定承認", add_months(start, 3), "家庭裁判所。相続を知った日から3か月（借金が多いときなど）"),
        ("準確定申告（亡くなった方の所得税）", add_months(start, 4), "相続の開始を知った日の翌日から4か月"),
        ("相続税の申告・納付", add_months(start, 10), "相続の開始を知った日の翌日から10か月。配偶者の軽減・小規模宅地の特例も申告が必要"),
        ("相続登記（義務）", add_months(start, 36), "相続で取得したことを知った日から3年以内（2024年4月1日から義務。正当な理由なく怠ると過料）"),
        ("空き家特例の売却期限", d(sl["空き家特例の期限"]), "相続開始から3年を経過する日の属する年の12月31日／特例は2027年12月31日までの売却"),
        ("取得費加算の特例の売却期限", d(sl["取得費加算の期限"]) if sl["取得費加算の期限"] else None, "相続税の申告期限の翌日以後3年を経過する日まで"),
    ]


# ---------------------------------------------------------------- Excel
THIN = Side(style="thin", color="999999")
B = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD = PatternFill("solid", fgColor="DCE6F1")
FONT = "游ゴシック"


def ws_table(ws, r, headers, rows, widths=None, money_cols=()):
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h)
        c.font = Font(name=FONT, bold=True, size=10)
        c.fill = HEAD
        c.border = B
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(rows, 1):
        for j, v in enumerate(row, 1):
            c = ws.cell(r + i, j, v)
            c.font = Font(name=FONT, size=10)
            c.border = B
            c.alignment = Alignment(wrap_text=True, vertical="center")
            if j in money_cols and isinstance(v, (int, float)):
                c.number_format = "#,##0"
    return r + len(rows) + 2


def merge_right(ws, r1, r2, c1, c2):
    for rr in range(r1, r2 + 1):
        ws.merge_cells(start_row=rr, start_column=c1, end_row=rr, end_column=c2)


def title(ws, text, sub=None):
    ws["A1"] = text
    ws["A1"].font = Font(name=FONT, bold=True, size=14)
    if sub:
        ws["A2"] = sub
        ws["A2"].font = Font(name=FONT, size=9, color="555555")
    return 4


def setup(ws, widths, landscape=False):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def yen(v):
    return f"{int(round(v)):,}円"


def build(inp, path):
    itax = inheritance_tax(inp)
    reg = registration(inp)
    sl = sale(inp, itax, reg)
    dl = deadlines(inp, sl)
    today = dt.date.today()
    wb = Workbook()
    disclaimer = ("この試算は、ご相談の内容と公開されている税制（" + RULES["時点"] + "）をもとにした概算です。"
                  "実際の税額・特例が使えるかどうかは、税理士・税務署に、登記は司法書士にご確認ください。"
                  "当社は宅地建物取引業者であり、個別の税務の判断・申告の代理は行いません。")

    # まとめ
    ws = wb.active
    ws.title = "まとめ"
    setup(ws, [30, 18, 18, 18, 18])
    r = title(ws, f"相続と売却の費用・税金の試算（概算）　{inp.get('案件名', '')}", f"作成：株式会社大央ハウジング　{today:%Y年%m月%d日}")
    r0 = r
    r = ws_table(ws, r, ["項目", "金額（概算）", "説明", "", ""], [
        ["相続税（全員の合計）", itax["納める税額の合計（概算）"], "配偶者の税額軽減などを使ったあと", "", ""],
        ["　課税価格の合計", itax["課税価格の合計"], "財産の評価額－債務・葬式費用など", "", ""],
        ["　基礎控除", itax["基礎控除"], f"3,000万円＋600万円×{itax['法定相続人の数']}人", "", ""],
        ["相続登記の費用", reg["合計"], "登録免許税・司法書士報酬（目安）・実費", "", ""],
    ], money_cols=(2,))
    merge_right(ws, r0, r - 2, 3, 5)
    names = [x["名前"] for x in sl["シナリオ"]]
    rows = []
    for key in ("売却価格", "仲介手数料（税込）", "印紙税（売主の1通）", "測量・解体などの費用", "抵当権抹消の登録免許税", "譲渡所得税等", "手取り（概算）"):
        rows.append([key] + [x[key] for x in sl["シナリオ"]])
    rows.append(["使う特例（税が一番少ないもの）"] + [" / ".join(sorted({p["使う特例（一番税が少ないもの）"] for p in x["売る人ごと"]})) for x in sl["シナリオ"]])
    r = ws_table(ws, r, ["売却の3つの価格"] + names, rows, money_cols=(2, 3, 4, 5))
    r0 = r
    r = ws_table(ws, r, ["期限", "日付", "内容", "", ""], [[a, b.strftime("%Y年%m月%d日") if b else "", c, "", ""] for a, b, c in dl])
    merge_right(ws, r0, r - 2, 3, 5)
    for rr in range(r0 + 1, r - 1):
        ws.row_dimensions[rr].height = 30
    ws.cell(r, 1, f"所有期間の判定：{sl['長期・短期']}（売る年の1月1日時点。相続した土地建物は亡くなった方の取得日を引き継ぐ）").font = Font(name=FONT, size=9)
    r += 1
    for n in sl["注意"]:
        ws.cell(r, 1, "注意：" + n).font = Font(name=FONT, size=9, color="C00000"); r += 1
    ws.cell(r + 1, 1, disclaimer).font = Font(name=FONT, size=9)
    ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 3, end_column=5)
    ws.cell(r + 1, 1).alignment = Alignment(wrap_text=True, vertical="top")

    # 相続税の計算
    ws = wb.create_sheet("相続税の計算")
    setup(ws, [24, 16, 22, 18, 16, 16, 18], landscape=True)
    r = title(ws, "相続税の計算（概算）", RULES["時点"])
    r = ws_table(ws, r, ["財産", "種類", "評価の方法", "評価額", "小規模宅地の減額", "課税価格に入る額"],
                 [[a["名前"], a["種類"], a["評価の方法"], a["評価額"], a["小規模宅地の減額"], a["課税価格に入る額"]] for a in itax["財産"]],
                 money_cols=(4, 5, 6))
    r = ws_table(ws, r, ["項目", "金額"], [
        ["生命保険金（非課税枠を超える分）", itax["生命保険金（課税分）"]], ["生前贈与の加算", itax["生前贈与の加算"]],
        ["債務・葬式費用（差し引く）", -itax["債務・葬式費用"]], ["課税価格の合計（千円未満切捨て）", itax["課税価格の合計"]],
        ["基礎控除", itax["基礎控除"]], ["課税遺産総額", itax["課税遺産総額"]]], money_cols=(2,))
    r = ws_table(ws, r, ["法定相続人", "続柄", "法定相続分", "法定相続分に応ずる取得金額", "税率", "控除額", "算出税額"],
                 [[x["名前"], x["続柄"], x["法定相続分"], x["法定相続分に応ずる取得金額"], f"{x['税率']:.0%}", x["控除額"], x["算出税額"]]
                  for x in itax["法定相続分ごと"]] + [["相続税の総額（百円未満切捨て）", "", "", "", "", "", itax["相続税の総額"]]],
                 money_cols=(4, 6, 7))
    r = ws_table(ws, r, ["相続人", "実際の取得割合", "課税価格（按分）", "あん分した税額", "2割加算", "配偶者の税額軽減", "納める税額（概算）"],
                 [[x["名前"], f"{x['取得割合']:.1%}", x["課税価格（按分）"], x["あん分した税額"], x["2割加算"], -x["配偶者の税額軽減"], x["納める税額（概算）"]]
                  for x in itax["各人"]], money_cols=(3, 4, 5, 6, 7))
    ws.cell(r, 1, "※ 小規模宅地等の特例・配偶者の税額軽減は、申告期限までの遺産分割と申告が必要。相続税評価額は路線価・倍率表（国税庁）で確かめる。").font = Font(name=FONT, size=9)

    # 相続登記
    ws = wb.create_sheet("相続登記の費用")
    setup(ws, [24, 10, 22, 16, 40])
    r = title(ws, "相続登記の費用（概算）", "登録免許税：固定資産税評価額（千円未満切捨て）×0.4%（百円未満切捨て）")
    r = ws_table(ws, r, ["不動産", "種類", "課税標準（固定資産税評価額）", "登録免許税", "免税"],
                 [[i["不動産"], i["種類"], i["課税標準（固定資産税評価額）"], i["登録免許税"], i["免税"]] for i in reg["明細"]], money_cols=(3, 4))
    ws_table(ws, r, ["項目", "金額"], [["登録免許税の合計", reg["登録免許税の合計"]], ["司法書士報酬（目安。見積りで確かめる）", reg["司法書士報酬（目安）"]],
                                    ["実費（戸籍・登記事項証明など）", reg["実費"]], ["合計", reg["合計"]]], money_cols=(2,))

    # 売却
    ws = wb.create_sheet("売却の費用と税金")
    setup(ws, [16, 9, 14, 14, 16, 14, 14, 30, 14, 14, 12, 14], landscape=True)
    r = title(ws, "売却の費用と税金（概算）", f"{sl['長期・短期']}　税率：所得税{sl['税率']['所得税']:.0%}（＋復興特別所得税2.1%）・住民税{sl['税率']['住民税']:.0%}")
    for sc in sl["シナリオ"]:
        ws.cell(r, 1, f"■ {sc['名前']}：{yen(sc['売却価格'])}　手取り（概算）{yen(sc['手取り（概算）'])}").font = Font(name=FONT, bold=True, size=11)
        r += 1
        r = ws_table(ws, r, ["売る人", "持分", "譲渡価額", "取得費", "取得費の考え方", "譲渡費用", "譲渡益", "使う特例", "課税譲渡所得", "所得税等", "住民税", "税の合計"],
                     [[p["名前"], f"{p['持分']:.0%}", p["譲渡価額"], p["取得費"], p["取得費の考え方"], p["譲渡費用"], p["譲渡益"],
                       p["使う特例（一番税が少ないもの）"], p["課税譲渡所得"], p["所得税（復興特別所得税を含む）"], p["住民税"], p["税の合計"]]
                      for p in sc["売る人ごと"]], money_cols=(3, 4, 6, 7, 9, 10, 11, 12))
        comp = []
        for p in sc["売る人ごと"]:
            for k, v in p["比べた特例"].items():
                comp.append([p["名前"], k, v])
        r = ws_table(ws, r, ["売る人", "比べた特例", "特例を使ったあとの譲渡益"], comp, money_cols=(3,))
    ws.cell(r, 1, "※ 空き家特例と取得費加算の特例は一緒には使えない。一番税が少ないものを選んで表示（要件は国税庁 No.3306・No.3267）。").font = Font(name=FONT, size=9)

    # 期限
    ws = wb.create_sheet("期限")
    setup(ws, [32, 16, 60])
    r = title(ws, "相続と売却の期限", f"相続開始日：{inp['相続']['相続開始日']}")
    ws_table(ws, r, ["期限", "日付", "内容"], [[a, b.strftime("%Y年%m月%d日") if b else "", c] for a, b, c in dl])

    # 根拠
    ws = wb.create_sheet("根拠と出典")
    setup(ws, [40, 22, 70])
    r = title(ws, "根拠と出典", f"確認日：{RULES['確認日']}　{RULES['時点']}")
    r = ws_table(ws, r, ["内容", "出典", "URL"], [list(x) for x in SOURCES])
    ws.cell(r, 1, disclaimer).font = Font(name=FONT, size=9)

    # 入力
    ws = wb.create_sheet("入力")
    ws.sheet_state = "hidden"  # 冊子・印刷には入れない
    ws["A1"] = json.dumps(inp, ensure_ascii=False, indent=1)
    wb.save(path)
    return {"相続税": itax, "相続登記": reg, "売却": sl, "期限": [(a, b.isoformat() if b else "", c) for a, b, c in dl]}


def main(argv):
    if len(argv) < 3:
        print(__doc__)
        print("EXAMPLE =", json.dumps(EXAMPLE, ensure_ascii=False, indent=1))
        return 2
    inp = json.load(open(argv[1], encoding="utf-8"))
    res = build(inp, argv[2])
    short = {"相続税の合計": res["相続税"]["納める税額の合計（概算）"], "相続登記の費用": res["相続登記"]["合計"],
             "長期短期": res["売却"]["長期・短期"],
             "手取り": {s["名前"]: s["手取り（概算）"] for s in res["売却"]["シナリオ"]},
             "使う特例": {s["名前"]: sorted({p["使う特例（一番税が少ないもの）"] for p in s["売る人ごと"]}) for s in res["売却"]["シナリオ"]},
             "注意": res["売却"]["注意"], "期限": res["期限"]}
    print(json.dumps(short, ensure_ascii=False, indent=1, default=str))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
