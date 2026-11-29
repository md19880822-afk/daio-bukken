#!/usr/bin/env python3
"""土地の場所の近くの「地価公示」「都道府県地価調査」の地点を一覧にする道具（査定の規準の確認に使う）。

使い方:
  python3 chika_points.py 緯度 経度 [--pref 47] [--n 10] [--cache キャッシュのフォルダ]
  python3 chika_points.py 場所.json            （locate_parcel.py の結果を渡してもよい）

データ：国土交通省 国土数値情報「地価公示」（L01）・「都道府県地価調査」（L02）。最新の年から探す。
        地価公示は毎年1月1日時点（3月公表）、地価調査は毎年7月1日時点（9月公表）。
出すもの：地点ごとに 距離・所在・価格（円/㎡と万円/坪）・前年からの変動率・地積・利用の現況・用途地域・区域区分・
         前面道路と幅員・周辺の様子。あわせて「住宅地の近い3地点」「商業地の近い3地点」の平均。
ネットワーク：nlftp.mlit.go.jp
"""
import io
import json
import math
import os
import sys
import time
import urllib.request
import zipfile

UA = "daio-ai-baibai/1.0 (land price points)"
URL = "https://nlftp.mlit.go.jp/ksj/gml/data/{k}/{k}-{yy}/{k}-{yy}_{pref}_GML.zip"
PAGE = {"L01": "https://nlftp.mlit.go.jp/ksj/gml/datalist/KsjTmplt-L01-2026.html",
        "L02": "https://nlftp.mlit.go.jp/ksj/gml/datalist/KsjTmplt-L02-2026.html"}
FIELDS = {
    "L01": dict(name="地価公示", time="1月1日", year="L01_007", price="L01_008", chg="L01_009", addr="L01_025", area="L01_027",
                use="L01_028", env="L01_047", zone="L01_051", kubun="L01_053", road="L01_040", width="L01_042",
                kenpei="L01_057", youseki="L01_058"),
    "L02": dict(name="地価調査", time="7月1日", year="L02_005", price="L02_006", chg="L02_007", addr="L02_022", area="L02_024",
                use="L02_025", env="L02_044", zone="L02_047", kubun="L02_049", road="L02_037", width="L02_039",
                kenpei="L02_051", youseki="L02_052"),
}
COMMERCIAL = ("商業", "近商")


def fetch(k, pref, cache):
    os.makedirs(os.path.join(cache, "ksj"), exist_ok=True)
    this = time.localtime().tm_year % 100
    for yy in range(this, this - 4, -1):
        path = os.path.join(cache, "ksj", f"{k}-{yy:02d}_{pref}_GML.zip")
        if not os.path.exists(path):
            try:
                req = urllib.request.Request(URL.format(k=k, yy=f"{yy:02d}", pref=pref), headers={"User-Agent": UA})
                with urllib.request.urlopen(req, timeout=120) as r:
                    data = r.read()
                with open(path, "wb") as f:
                    f.write(data)
            except Exception:  # noqa: BLE001  まだ公表されていない年は飛ばす
                continue
        z = zipfile.ZipFile(path)
        gj = [n for n in z.namelist() if n.endswith(".geojson")]
        if gj:
            return json.loads(z.read(gj[0]).decode("utf-8")), 2000 + yy
    return None, None


def dist_m(lat0, lon0, lat, lon):
    return math.hypot((lon - lon0) * 111320 * math.cos(math.radians(lat0)), (lat - lat0) * 110574)


def points(lat, lon, pref="47", n=10, cache=None, radius_m=None):
    cache = cache or os.environ.get("DAIO_CACHE") or os.path.join(os.path.expanduser("~"), ".cache", "daio-ai-baibai")
    out, sources = [], []
    for k, m in FIELDS.items():
        gj, year = fetch(k, pref, cache)
        if not gj:
            continue
        sources.append(f"出典：国土交通省 国土数値情報（{m['name']} {year}年）{PAGE[k]} を加工して作成（{time.strftime('%Y年%m月%d日')}に利用）")
        for ft in gj["features"]:
            p = ft["properties"]
            x, y = ft["geometry"]["coordinates"]
            d = dist_m(lat, lon, y, x)
            if radius_m and d > radius_m:
                continue
            pr = p.get(m["price"]) or 0
            out.append({
                "種類": f"{m['name']}（{year}年{m['time']}時点）", "距離_km": round(d / 1000, 2),
                "所在": str(p.get(m["addr"], "")).replace("　", " "), "価格_円㎡": pr, "坪単価_万円": round(pr * 3.30579 / 10000, 1),
                "変動率_%": p.get(m["chg"]), "地積_㎡": p.get(m["area"]), "利用の現況": p.get(m["use"]),
                "用途地域": p.get(m["zone"]), "区域区分": p.get(m["kubun"]), "建ぺい率": p.get(m["kenpei"]), "容積率": p.get(m["youseki"]),
                "前面道路": f"{p.get(m['road'])} {p.get(m['width'])}m", "周辺の様子": p.get(m["env"]),
                "lat": y, "lon": x,
            })
    out.sort(key=lambda r: r["距離_km"])
    near = out[:n]

    def avg(rows):
        rows = rows[:3]
        if not rows:
            return None
        v = sum(r["価格_円㎡"] for r in rows) / len(rows)
        return {"地点": [r["所在"] for r in rows], "平均_円㎡": round(v), "平均_坪単価_万円": round(v * 3.30579 / 10000, 1),
                "平均の距離_km": round(sum(r["距離_km"] for r in rows) / len(rows), 2)}

    res = [r for r in out if r["用途地域"] not in COMMERCIAL and "住宅" in str(r["利用の現況"])]
    com = [r for r in out if r["用途地域"] in COMMERCIAL]
    return {"近い地点": near, "住宅地の近い3地点": avg(res), "商業地の近い3地点": avg(com), "出典": sources,
            "注意": ["地価公示・地価調査は、標準的な広さ・形の土地（多くは100〜300㎡）の価格。広い土地・形の悪い土地・用途の違う土地は、規模・個別・地域の違いを補正して比べる。",
                    "取引事例から出した単価が、近い同じ用途の地点の価格から大きく離れる（目安±15%超）ときは、理由を書き、人に確かめてもらう。"]}


def table_md(res):
    L = ["| 種類 | 距離 | 所在 | 価格 | 坪単価 | 変動率 | 地積 | 現況 | 用途地域 | 前面道路 | 周辺の様子 |", "|---|--:|---|--:|--:|--:|--:|---|---|---|---|"]
    for r in res["近い地点"]:
        L.append(f"| {r['種類']} | {r['距離_km']}km | {r['所在']} | {r['価格_円㎡']:,}円/㎡ | {r['坪単価_万円']}万円 | {r['変動率_%']:+}% | {r['地積_㎡']}㎡ | "
                 f"{r['利用の現況']} | {r['用途地域']}・{r['区域区分']} | {r['前面道路']} | {r['周辺の様子']} |")
    return "\n".join(L)


def main(argv):
    args = argv[1:]
    if not args:
        print(__doc__)
        return 2
    opts = {}
    for k in ("--pref", "--n", "--cache"):
        if k in args:
            i = args.index(k); opts[k] = args[i + 1]; del args[i:i + 2]
    if args[0].endswith(".json"):
        loc = json.load(open(args[0], encoding="utf-8"))
        lat, lon = loc["中心"]["lat"], loc["中心"]["lon"]
        pref = opts.get("--pref") or (loc.get("中心の住所（国土地理院）") or {}).get("muniCd", "47")[:2]
    else:
        lat, lon = float(args[0]), float(args[1])
        pref = opts.get("--pref", "47")
    res = points(lat, lon, pref=pref, n=int(opts.get("--n", 10)), cache=opts.get("--cache"))
    print(table_md(res))
    print(json.dumps({k: res[k] for k in ("住宅地の近い3地点", "商業地の近い3地点", "出典", "注意")}, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
