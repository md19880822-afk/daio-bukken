#!/usr/bin/env python3
"""登記簿（全部事項証明書）だけの相談から、場所の特定・地図・面積の照合・調べることの一覧までを一度に作る道具。

使い方:
  python3 from_touki.py 登記の読み取り.json 案件フォルダ [--cache キャッシュのフォルダ] [--no-maps]

登記の読み取り.json（担当AIが登記簿のPDF・写真を読んで作る。形は引数なしで動かすと出る EXAMPLE）:
  土地（所在・地番・地目・地積）は必須。建物・所有者・乙区（抵当権など）はあれば。

作るもの（案件フォルダ/02_調査/）:
  場所/土地1_場所.json …      locate_parcel.py の結果（筆の形・図上面積・まわりの筆）
  地図/*.pdf                  make_maps.py の地図（広域・拡大・航空写真・重ね図・公図の参考図・用途地域・ハザード）
  場所/近くの地価公示・地価調査.json … chika_points.py の結果（査定の規準の確認）
  場所と地図の自動調査（物件名）_YYMMDD.md   … 調査AIが物件調査報告書に使う下書き
"""
import json
import math
import os
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import chika_points as CP  # noqa: E402
import locate_parcel as LP  # noqa: E402
import make_maps as MM  # noqa: E402

EXAMPLE = {
    "物件名": "（例）○○の土地",
    "読み取りの元": "登記事項証明書（土地）○年○月○日発行",
    "土地": [
        {"所在": "石垣市字○○", "地番": "123番4", "地目": "宅地", "地積_m2": 330.00,
         "所有者": "（案件フォルダの中だけで扱う）", "持分": "", "所有権の原因": "相続（○年○月○日）", "乙区": []}
    ],
    "建物": [],
}

TODAY = time.strftime("%Y年%m月%d日")
YYMMDD = time.strftime("%y%m%d")


def _m2(v):
    return f"{v:,.2f}㎡" if isinstance(v, (int, float)) else (f"{v}㎡" if v else "")


def local_xy(lon, lat, lat0, lon0):
    return ((lon - lon0) * 111320 * math.cos(math.radians(lat0)), (lat - lat0) * 110574)


def seg_dist(p, a, b):
    (px, py), (ax, ay), (bx, by) = p, a, b
    dx, dy = bx - ax, by - ay
    L = dx * dx + dy * dy
    t = 0 if L == 0 else max(0, min(1, ((px - ax) * dx + (py - ay) * dy) / L))
    return math.hypot(px - ax - t * dx, py - ay - t * dy)


def touching(target_rings, other_rings, lat0, lon0, tol=0.6):
    """2つの筆が境界を接しているか（どちらかの頂点が相手の辺から tol m 以内）。"""
    T = [[local_xy(x, y, lat0, lon0) for x, y in r] for r in target_rings]
    O = [[local_xy(x, y, lat0, lon0) for x, y in r] for r in other_rings]
    hits = 0
    for A, B in ((T, O), (O, T)):
        for ring in A:
            for p in ring:
                for r2 in B:
                    if any(seg_dist(p, a, b) < tol for a, b in zip(r2, r2[1:])):
                        hits += 1
                        break
                if hits >= 2:
                    return True
    return False


def merge_locs(locs):
    """複数の筆の結果を、地図を作るために1つにまとめる。"""
    ok = [l for l in locs if l.get("見つかった")]
    base = dict(ok[0] if ok else locs[0])
    if len(ok) > 1:
        base["外形"] = sum((l["外形"] for l in ok), [])
        tot = sum(l["図上面積_m2"] for l in ok)
        base["中心"] = {"lat": sum(l["中心"]["lat"] * l["図上面積_m2"] for l in ok) / tot,
                      "lon": sum(l["中心"]["lon"] * l["図上面積_m2"] for l in ok) / tot}
        seen, nbs = {}, []
        targets = {(n["大字名"], n["地番"]) for l in ok for n in l.get("近くの筆", []) if n["対象"]}
        for l in ok:
            for n in l.get("近くの筆", []):
                k = (n["大字名"], n["地番"])
                if k in seen:
                    continue
                n = dict(n)
                n["対象"] = k in targets
                seen[k] = True
                nbs.append(n)
        base["近くの筆"] = nbs
        ns = [l.get("大きさ_m", {}) for l in ok]
        base["大きさ_m"] = {"南北": max(x.get("南北", 0) for x in ns) * 1.5, "東西": max(x.get("東西", 0) for x in ns) * 1.5}
    return base


def area_check(touki, zujo, seido):
    if not touki or not zujo:
        return "比べられない（どちらかがない）", ""
    diff = (zujo - touki) / touki * 100
    lim = 3 if seido.startswith("甲") else 5 if seido.startswith("乙一") else 10
    if abs(diff) <= lim:
        return f"おおむね一致（差 {diff:+.1f}％）", "ok"
    return f"差が大きい（差 {diff:+.1f}％。目安 ±{lim}％）。地積測量図・地積更正の有無・分筆の経緯を確かめる", "ng"


def checklist(land, loc, maps):
    """法令・条例・役所で確かめることの一覧（当てはまりそうなものに★）。"""
    chimoku = land.get("地目", "")
    area = land.get("地積_m2") or loc.get("図上面積_m2") or 0
    hz = maps.get("ハザード", {}) if maps else {}
    yz = (maps.get("用途地域") or {}).get("判定") if maps else None
    rows = []

    def add(star, item, why, where):
        rows.append(("★" if star else "", item, why, where))

    add(True, "都市計画区域・区域区分・用途地域・建ぺい率・容積率", f"AIの判定：{yz if isinstance(yz, str) else (yz or {}).get('用途地域', '要確認')}",
        "市の都市計画の窓口・都市計画図")
    add(True, "接道（建築基準法の道路か・道路の幅・接している長さ）", "建築できるかに直結。地図で道に面しているかは目安だけ",
        "市の道路の管理の窓口（認定道路・道路台帳）／建築確認の窓口（42条の道路の種別）")
    add(chimoku in ("田", "畑"), "農地法（3条・5条の許可・届出）・農業振興地域（農用地区域か）",
        f"登記の地目：{chimoku or '不明'}", "農業委員会・市の農政の窓口")
    add(area >= 1000, "沖縄県赤土等流出防止条例（1,000㎡以上の土地の造成などは届出・通知）", f"面積：{area:,.2f}㎡",
        "沖縄県の担当（保健所など）・市")
    add(area >= 2000, "国土利用計画法の事後届出（買主が契約から2週間以内）",
        "市街化区域2,000㎡以上／ほかの都市計画区域5,000㎡以上／都市計画区域外10,000㎡以上", "市の企画の窓口")
    add(area >= 200, "公有地の拡大の推進に関する法律（届出が要るか）",
        "都市計画施設（道路の予定地など）の区域内なら200㎡以上で届出。ほかにも面積の条件がある（法令と期限の早見表）",
        "市の都市計画の窓口")
    add(True, "景観（景観計画・景観地区・風景づくりの届出）", "沖縄の市町村は景観計画のある所が多い", "市の景観の窓口")
    add(True, "埋蔵文化財の包蔵地か", "包蔵地なら工事前の届出・試掘", "市の教育委員会（文化財）")
    add(chimoku in ("雑種地", "宅地") , "土壌汚染のおそれ（地歴：工場・資材置場・ガソリンスタンドなど）",
        f"登記の地目：{chimoku}。航空写真で現況を見る", "航空写真・古い写真・売主様への聞き取り・市の環境の窓口")
    add(True, "宅地造成及び特定盛土等規制法（規制区域か）", "", "沖縄県・市の担当")
    for k, v in (hz or {}).items():
        if v.get("判定") == "区域にかかる":
            add(True, f"ハザード：{k}", f"{v['判定']} {v.get('目安', '')}", "市町村のハザードマップ（重説で説明）")
    add(any(v.get("判定") == "この地域はデータの配信なし" for v in (hz or {}).values()),
        "ハザードマップポータルに載っていない災害の想定（洪水・高潮など）", "データがないことは安全という意味ではない",
        "市町村のハザードマップ")
    if loc.get("筆界未定地"):
        add(True, "筆界未定地の解消（隣地との境界の確定・地図訂正）", "登記所備付地図で筆界未定地", "法務局・土地家屋調査士")
    k = loc.get("公図の種類") or {}
    add(k.get("地図分類") == "地図に準ずる図面", "境界の確認（確定測量の要否）",
        f"公図は「地図に準ずる図面」（{k.get('地図種類', '')}、{k.get('作成年月', '')}作成）。位置・形の精度が低いことがある",
        "土地家屋調査士・隣地の方")
    return rows


def run(spec, case_dir, cache=None, with_maps=True):
    out_dir = os.path.join(case_dir, "02_調査")
    os.makedirs(os.path.join(out_dir, "場所"), exist_ok=True)
    name = spec.get("物件名") or "物件"
    locs = []
    for i, land in enumerate(spec.get("土地", []), 1):
        loc = LP.locate(land["所在"], land["地番"], cache=cache)
        loc["登記の地積_m2"] = land.get("地積_m2")
        with open(os.path.join(out_dir, "場所", f"土地{i}_場所.json"), "w", encoding="utf-8") as f:
            json.dump(loc, f, ensure_ascii=False, indent=1)
        locs.append(loc)
    if not locs:
        raise SystemExit("登記の読み取りに「土地」がない。")
    merged = merge_locs(locs)
    maps = None
    if with_maps and "中心" in merged:
        disp = "、".join(f"{l['所在']}{l['地番']}" for l in spec["土地"])
        maps = MM.make(merged, os.path.join(out_dir, "地図"), name=LP.norm(disp), cache=cache)

    # 報告の下書き
    L = [f"# 場所と地図の自動調査（{name}）_{YYMMDD}", "",
         f"作成：調査AI（道具 from_touki.py）／{TODAY}　もとにした資料：{spec.get('読み取りの元', '登記簿')}", "",
         "この下書きは、登記簿の所在・地番から公開データで自動的に調べた結果です。**役所・法務局・現地で確かめるまで「AIの推定」** として扱います。", ""]
    L += ["## 1. 登記から読んだこと", "", "| 区分 | 所在 | 地番・家屋番号 | 地目・種類 | 地積・床面積 | 所有権の原因 | 乙区 |", "|---|---|---|---|---|---|---|"]
    for land in spec.get("土地", []):
        otsu = "、".join(f"{o.get('種類', '')}{(' ' + str(o.get('債権額'))) if o.get('債権額') else ''}" for o in land.get("乙区", [])) or "なし／未読"
        L.append(f"| 土地 | {land['所在']} | {land['地番']} | {land.get('地目', '')} | {_m2(land.get('地積_m2'))} | {land.get('所有権の原因', '')} | {otsu} |")
    for b in spec.get("建物", []):
        fl = b.get("床面積_m2")
        fl = "・".join(f"{x}" for x in fl) if isinstance(fl, list) else fl
        L.append(f"| 建物 | {b.get('所在', '')} | {b.get('家屋番号', '')} | {b.get('種類', '')} {b.get('構造', '')} | {fl}㎡ | {b.get('新築', '')} | |")
    L += ["", "## 2. 場所の特定と面積の照合", ""]
    L += ["| 土地 | 見つかったか | 中心（緯度・経度） | 地図で見る | 登記の地積 | 図上の面積 | 照合 | 公図の種類 | 精度 |", "|---|---|---|---|---|---|---|---|---|"]
    ng = []
    for land, loc in zip(spec["土地"], locs):
        c = loc.get("中心", {})
        link = f"https://maps.gsi.go.jp/#18/{c.get('lat', 0):.6f}/{c.get('lon', 0):.6f}/" if c else ""
        res, flag = area_check(land.get("地積_m2"), loc.get("図上面積_m2"), loc.get("精度区分", ""))
        if flag == "ng":
            ng.append(f"{land['地番']}：{res}")
        k = loc.get("公図の種類") or {}
        L.append(f"| {land['地番']} | {'はい' if loc.get('見つかった') else 'いいえ（' + (loc.get('中心の精度') or '場所不明') + '）'} | "
                 f"{c.get('lat', '')}, {c.get('lon', '')} | {link} | {_m2(land.get('地積_m2'))} | {_m2(loc.get('図上面積_m2'))} | {res} | "
                 f"{k.get('地図分類', '')} {k.get('地図種類', '')} {k.get('縮尺', '')} {k.get('作成年月', '')} | {loc.get('精度区分', '')}・{loc.get('座標値種別', '')} |")
    L.append("")
    for loc in locs:
        if loc.get("中心の住所（国土地理院）"):
            r = loc["中心の住所（国土地理院）"]
            L.append(f"- 中心の住所（国土地理院）：市区町村コード {r.get('muniCd')}／{r.get('lv01Nm')}")
        if loc.get("中心の標高"):
            L.append(f"- 中心の標高：{loc['中心の標高'].get('標高_m')}m（{loc['中心の標高'].get('データ')}）")
    if ng:
        L += ["", "**面積の食い違い**：" + "／".join(ng)]

    L += ["", "## 3. まわりの筆（境界を接している土地）", "",
          "隣地の所有者の確認（境界の立会い・越境・通行）に使う。登記は担当者が取得する。", ""]
    for land, loc in zip(spec["土地"], locs):
        tgt = [n for n in loc.get("近くの筆", []) if n["対象"]]
        if not tgt:
            continue
        c = loc["中心"]
        adj = sorted({n["地番"] for n in loc.get("近くの筆", []) if not n["対象"]
                      and any(touching(t["外形"], n["外形"], c["lat"], c["lon"]) for t in tgt)},
                     key=lambda s: [int(x) if x.isdigit() else 0 for x in s.replace("-", " ").split()])
        L.append(f"- {land['地番']} に接する筆：{'、'.join(adj) if adj else '見つからない（道路・水路だけ、または地図の外）'}")
        L.append("  - 地番のない部分（道路・水路など）に接している辺は、道路・水路の可能性が高い。公図と現地で確かめる。")

    if maps:
        L += ["", "## 4. 用途地域・ハザード（公開データからの判定）", ""]
        yz = maps.get("用途地域") or {}
        hit = yz.get("判定")
        L.append(f"- 用途地域：{hit if isinstance(hit, str) else hit.get('用途地域') + '（建ぺい率' + str(hit.get('建ぺい率')) + '%・容積率' + str(hit.get('容積率')) + '%）'}")
        for n in yz.get("注意", []):
            L.append(f"  - {n}")
        for k, v in (maps.get("ハザード") or {}).items():
            L.append(f"- {k}：{v['判定']} {v.get('目安', '')} {v.get('場所', '')}".rstrip())
        L += ["", "## 5. 作った地図（冊子に入る）", "", "| 種類 | 用紙 | ファイル |", "|---|---|---|"]
        for f in maps.get("ファイル", []):
            L.append(f"| {f['種類']} | {f['用紙']} | 02_調査/地図/{os.path.basename(f['PDF'])} |")
        L += ["", "冊子の構成表は、担当者の地図・公図・航空写真がないときだけ、これらを使う（fallback_files）。"]

    # 近くの地価公示・地価調査（査定の規準の確認）
    chika = None
    if "中心" in merged:
        try:
            pref = ((locs[0].get("中心の住所（国土地理院）") or {}).get("muniCd") or "47")[:2]
            chika = CP.points(merged["中心"]["lat"], merged["中心"]["lon"], pref=pref, n=8, cache=cache)
        except Exception as e:  # noqa: BLE001
            chika = {"エラー": str(e)}
    if chika and "近い地点" in chika:
        with open(os.path.join(out_dir, "場所", "近くの地価公示・地価調査.json"), "w", encoding="utf-8") as f:
            json.dump(chika, f, ensure_ascii=False, indent=1)
        L += ["", "## 4-2. 近くの地価公示・地価調査（査定の規準の確認）", "",
              "査定AIは、取引事例から出した単価を、この表の **同じ用途の近い地点** と比べ、規模・地域・個別の違いで説明する。差が大きい（目安±15%超）ときは理由を書く。", "",
              CP.table_md(chika), ""]
        for key in ("住宅地の近い3地点", "商業地の近い3地点"):
            a = chika.get(key)
            if a:
                L.append(f"- {key}の平均：{a['平均_円㎡']:,}円/㎡（{a['平均_坪単価_万円']}万円/坪、平均の距離 {a['平均の距離_km']}km）")
        L += [f"- {n}" for n in chika["注意"]]
    L += ["", "## 6. 役所・法務局・現地で確かめること（★は当てはまりそうなもの）", "",
          "| | 確かめること | 理由・AIの見立て | どこで |", "|---|---|---|---|"]
    for row in checklist(spec["土地"][0], locs[0], maps):
        L.append("| " + " | ".join(row) + " |")
    L += ["", "## 7. 出典と注意", ""]
    srcs = sorted({l.get("出典") for l in locs if l.get("出典")} | set((maps or {}).get("出典", [])) | set((chika or {}).get("出典", [])))
    for s in srcs:
        L.append(f"- {s}")
    notes = sorted({n for l in locs for n in l.get("注意", [])} | set((maps or {}).get("注意", [])))
    for n in notes:
        L.append(f"- {n}")
    md = os.path.join(out_dir, f"場所と地図の自動調査（{name}）_{YYMMDD}.md")
    with open(md, "w", encoding="utf-8") as f:
        f.write("\n".join(L) + "\n")
    return {"報告の下書き": md, "見つかった": [l.get("見つかった") for l in locs], "面積の食い違い": ng,
            "地図": [f["PDF"] for f in (maps or {}).get("ファイル", [])],
            "用途地域": (maps or {}).get("用途地域", {}).get("判定"),
            "近くの地価（住宅地3地点の平均）": ((chika or {}).get("住宅地の近い3地点") or {}).get("平均_坪単価_万円"),
            "ハザード": {k: v["判定"] for k, v in ((maps or {}).get("ハザード") or {}).items()}}


def main(argv):
    if len(argv) < 3:
        print(__doc__)
        print("EXAMPLE =", json.dumps(EXAMPLE, ensure_ascii=False, indent=1))
        return 2
    args = argv[1:]
    cache = None
    if "--cache" in args:
        i = args.index("--cache"); cache = args[i + 1]; del args[i:i + 2]
    with_maps = "--no-maps" not in args
    args = [a for a in args if a != "--no-maps"]
    spec = json.load(open(args[0], encoding="utf-8"))
    print(json.dumps(run(spec, args[1], cache=cache, with_maps=with_maps), ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
