#!/usr/bin/env python3
"""登記の「所在」と「地番」から、土地の場所と形を割り出す道具。

使い方:
  python3 locate_parcel.py "石垣市字○○" "123-4" 結果.json [--cache キャッシュのフォルダ]
  python3 locate_parcel.py "沖縄県那覇市○○二丁目" "56番7" 結果.json

しくみ:
  1. 法務省「登記所備付地図データ」（G空間情報センターで公開。地図XML）から、
     その市町村の最新のデータを探して取ってくる（キャッシュに保存し、2回目からは使い回す）。
  2. データの中から地番区域と地番が一致する「筆」を探し、筆の形（座標）を緯度経度に直す。
  3. 図上の面積、まわりの筆（公図の重ね図に使う）、公図の種類・縮尺・作成年を返す。
  4. 見つからないとき・任意座標（場所が決まっていない図面）のときは、
     国土地理院の住所検索で「大字」の代表点だけを返し、注意に書く。

結果のJSONは make_maps.py（地図・航空写真・重ね図・用途地域・ハザード）に渡す。
ネットワーク：www.geospatial.jp、msearch.gsi.go.jp、mreversegeocoder.gsi.go.jp、cyberjapandata2.gsi.go.jp
"""
import csv
import io
import json
import math
import os
import re
import sys
import time
import unicodedata
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
import zipfile

UA = "daio-ai-baibai/1.0 (parcel locator)"
CKAN = "https://www.geospatial.jp/ckan/api/3/action/"
NS = {"t": "http://www.moj.go.jp/MINJI/tizuxml", "z": "http://www.moj.go.jp/MINJI/tizuzumen"}
T = "{http://www.moj.go.jp/MINJI/tizuxml}"
Z = "{http://www.moj.go.jp/MINJI/tizuzumen}"

# 平面直角座標系の原点（緯度, 経度）。国土交通省告示
ORIGINS = {
    1: (33.0, 129.5), 2: (33.0, 131.0), 3: (36.0, 132 + 1 / 6), 4: (33.0, 133.5),
    5: (36.0, 134 + 1 / 3), 6: (36.0, 136.0), 7: (36.0, 137 + 1 / 6), 8: (36.0, 138.5),
    9: (36.0, 139 + 5 / 6), 10: (40.0, 140 + 5 / 6), 11: (44.0, 140.25), 12: (44.0, 142.25),
    13: (44.0, 144.25), 14: (26.0, 142.0), 15: (26.0, 127.5), 16: (26.0, 124.0),
    17: (26.0, 131.0), 18: (20.0, 136.0), 19: (26.0, 154.0),
}


# ---------------------------------------------------------------- 座標の変換
def plane_to_latlon(x, y, zone):
    """平面直角座標（X=北向き, Y=東向き, m）→ 緯度経度（度）。国土地理院の計算式（GRS80）。"""
    phi0, lam0 = (math.radians(v) for v in ORIGINS[zone])
    m0, a, F = 0.9999, 6378137.0, 298.257222101
    n = 1 / (2 * F - 1)
    A = [1 + n**2 / 4 + n**4 / 64,
         -3 / 2 * (n - n**3 / 8 - n**5 / 64),
         15 / 16 * (n**2 - n**4 / 4),
         -35 / 48 * (n**3 - 5 / 16 * n**5),
         315 / 512 * n**4,
         -693 / 1280 * n**5]
    beta = [None,
            n / 2 - 2 / 3 * n**2 + 37 / 96 * n**3 - n**4 / 360 - 81 / 512 * n**5,
            n**2 / 48 + n**3 / 15 - 437 / 1440 * n**4 + 46 / 105 * n**5,
            17 / 480 * n**3 - 37 / 840 * n**4 - 209 / 4480 * n**5,
            4397 / 161280 * n**4 - 11 / 504 * n**5,
            4583 / 161280 * n**5]
    delta = [None,
             2 * n - 2 / 3 * n**2 - 2 * n**3 + 116 / 45 * n**4 + 26 / 45 * n**5 - 2854 / 675 * n**6,
             7 / 3 * n**2 - 8 / 5 * n**3 - 227 / 45 * n**4 + 2704 / 315 * n**5 + 2323 / 945 * n**6,
             56 / 15 * n**3 - 136 / 35 * n**4 - 1262 / 105 * n**5 + 73814 / 2835 * n**6,
             4279 / 630 * n**4 - 332 / 35 * n**5 - 399572 / 14175 * n**6,
             4174 / 315 * n**5 - 144838 / 6237 * n**6,
             601676 / 22275 * n**6]
    abar = m0 * a / (1 + n) * A[0]
    sbar = m0 * a / (1 + n) * (A[0] * phi0 + sum(A[j] * math.sin(2 * j * phi0) for j in range(1, 6)))
    xi = (x + sbar) / abar
    eta = y / abar
    xi2 = xi - sum(beta[j] * math.sin(2 * j * xi) * math.cosh(2 * j * eta) for j in range(1, 6))
    eta2 = eta - sum(beta[j] * math.cos(2 * j * xi) * math.sinh(2 * j * eta) for j in range(1, 6))
    chi = math.asin(math.sin(xi2) / math.cosh(eta2))
    lat = chi + sum(delta[j] * math.sin(2 * j * chi) for j in range(1, 7))
    lon = lam0 + math.atan2(math.sinh(eta2), math.cos(xi2))
    return math.degrees(lat), math.degrees(lon)


# ---------------------------------------------------------------- 文字の整え
KAN = {"〇": 0, "一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}


def kan2num(s):
    """漢数字（十・百・千を含む）を数字に。「七一九」「七百十九」のどちらも読む。"""
    if not any(c in "十百千" for c in s):
        return int("".join(str(KAN[c]) for c in s))
    total, cur = 0, 0
    for ch in s:
        if ch in KAN:
            cur = KAN[ch]
        else:
            total += (cur or 1) * {"十": 10, "百": 100, "千": 1000}[ch]
            cur = 0
    return total + cur


def norm(s):
    s = unicodedata.normalize("NFKC", str(s or "")).strip()
    s = re.sub(r"\s+", "", s)
    s = s.replace("ヶ", "ケ").replace("ｹ", "ケ")
    return s


def norm_area(s):
    """地番区域を比べやすくする（県名を外し、丁目の漢数字を数字に）。"""
    s = norm(s)
    s = re.sub(r"^(北海道|東京都|京都府|大阪府|.{2,3}県)", "", s)
    s = re.sub(r"([〇一二三四五六七八九十百]+)丁目", lambda m: f"{kan2num(m.group(1))}丁目", s)
    return s


def norm_chiban(s):
    """「123番4」「百二十三番の四」「123-4」→「123-4」。"""
    s = norm(s)
    s = re.sub(r"[〇一二三四五六七八九十百千]+", lambda m: str(kan2num(m.group(0))), s)
    s = s.replace("番地の", "-").replace("番地", "-").replace("番の", "-").replace("番", "-").replace("の", "-")
    s = re.sub(r"[‐－―ー−]", "-", s)
    s = s.strip("-")
    return s


def split_area(shozai):
    """所在から市区町村名の候補（郡を含む）を返す。長いものから。"""
    s = norm(shozai)
    s = re.sub(r"^(北海道|東京都|京都府|大阪府|.{2,3}県)", "", s)
    cands = []
    for m in re.finditer(r"[市町村区]", s):
        c = s[: m.end()]
        if len(c) >= 2:
            cands.append(c)
        if len(cands) >= 3:
            break
    return cands


# ---------------------------------------------------------------- ネットワーク
def get(url, timeout=60, tries=3):
    last = None
    for i in range(tries):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": UA})
            with urllib.request.urlopen(req, timeout=timeout) as r:
                return r.read()
        except Exception as e:  # noqa: BLE001
            last = e
            time.sleep(2 * (i + 1))
    raise RuntimeError(f"取得できない: {url} ({last})")


def get_json(url, timeout=30):
    return json.loads(get(url, timeout).decode("utf-8"))


def ckan_find(muni_cands):
    """G空間情報センターで、市町村の最新の登記所備付地図データを探す。"""
    for muni in muni_cands:
        q = urllib.parse.urlencode({"q": f"{muni} 登記所備付地図データ", "rows": 50})
        res = get_json(CKAN + "package_search?" + q)["result"]["results"]
        hits = [p for p in res if p["title"].startswith(muni + "（") and "登記所備付地図データ" in p["title"]]
        if not hits:
            # 郡を付けない名前で載っている／郡付きで載っている場合
            hits = [p for p in res if re.match(rf"^(.+郡)?{re.escape(muni.split('郡')[-1])}（", p["title"])
                    and "登記所備付地図データ" in p["title"]]
        if not hits:
            continue
        best = None
        for p in hits:
            for r in p.get("resources", []):
                m = re.search(r"(\d{5})-(\d{4})-(\d{4})\.zip$", r.get("url", ""))
                if m:
                    key = (int(m.group(3)), p.get("metadata_modified", ""))
                    if best is None or key > best[0]:
                        best = (key, p, r)
        if best:
            return {"市区町村名": muni, "データセット": best[1]["name"], "題名": best[1]["title"],
                    "URL": best[2]["url"], "年": best[0][0],
                    "ページ": "https://www.geospatial.jp/ckan/dataset/" + best[1]["name"]}
    return None


# ---------------------------------------------------------------- 地図XMLの読み取り
class MapXML:
    def __init__(self, data):
        root = ET.fromstring(data)
        self.zone = None
        cs = root.findtext(T + "座標系") or ""
        m = re.search(r"(\d+)系", unicodedata.normalize("NFKC", cs))
        if m and "任意" not in cs:
            self.zone = int(m.group(1))
        self.coord_sys = cs
        self.name = root.findtext(T + "地図名")
        self.muni_code = root.findtext(T + "市区町村コード")
        sp = root.find(T + "空間属性")
        self.points, self.curves, self.surfaces = {}, {}, {}
        for el in sp:
            tag = el.tag.replace(Z, "")
            if tag == "GM_Point":
                pos = el.find(f"{Z}GM_Point.position/{Z}DirectPosition")
                self.points[el.get("id")] = (float(pos.findtext(Z + "X")), float(pos.findtext(Z + "Y")))
        for el in sp:
            tag = el.tag.replace(Z, "")
            if tag == "GM_Curve":
                pts = []
                for col in el.iter(Z + "GM_PointArray.column"):
                    d = col.find(Z + "GM_Position.direct")
                    if d is not None:
                        pts.append((float(d.findtext(Z + "X")), float(d.findtext(Z + "Y"))))
                    else:
                        ref = col.find(f"{Z}GM_Position.indirect/{Z}GM_PointRef.point")
                        pts.append(self.points[ref.get("idref")])
                self.curves[el.get("id")] = pts
            elif tag == "GM_Surface":
                rings = []
                for ring in el.iter(Z + "GM_Ring"):
                    ids = [g.get("idref") for g in ring.findall(Z + "GM_CompositeCurve.generator")]
                    rings.append(ids)
                self.surfaces[el.get("id")] = rings
        th = root.find(T + "主題属性")
        self.sheets = []
        for z in root.findall(T + "図郭"):
            def xy(tag):
                e = z.find(T + tag)
                return (float(e.findtext(Z + "X")), float(e.findtext(Z + "Y"))) if e is not None else None
            ymd = z.find(T + "地図作成年月日")
            self.sheets.append({
                "地図番号": (z.findtext(T + "地図番号") or "").strip(),
                "縮尺": f"1/{z.findtext(T + '縮尺分母')}" if z.findtext(T + "縮尺分母") else "",
                "地図種類": z.findtext(T + "地図種類") or "",
                "地図分類": z.findtext(T + "地図分類") or "",
                "地図材質": z.findtext(T + "地図材質") or "",
                "作成年月": _ymd(ymd),
                "方位不明": (z.findtext(T + "方位不明フラグ") or "") == "true",
                "備付年月日": _ymd(z.find(T + "備付地図年月日")),
                "corners": [xy("左下座標"), xy("左上座標"), xy("右上座標"), xy("右下座標")],
                "筆": {r.get("idref") for r in z.findall(T + "筆参照")},
            })
        self.fude = []
        for f in th.findall(T + "筆"):
            fid = f.get("id")
            members = [norm(m.findtext(T + "地番")) for m in f.findall(T + "筆界未定構成筆")]
            self.fude.append({
                "id": fid,
                "大字名": f.findtext(T + "大字名") or "",
                "丁目名": f.findtext(T + "丁目名") or "",
                "小字名": f.findtext(T + "小字名") or "",
                "地番": norm(f.findtext(T + "地番")),
                "形状": (f.find(T + "形状").get("idref") if f.find(T + "形状") is not None else None),
                "精度区分": f.findtext(T + "精度区分") or "",
                "座標値種別": f.findtext(T + "座標値種別") or "",
                "筆界未定構成筆": members,
            })

    def ring_coords(self, curve_ids):
        """リングを作る線をつないで、点の並びにする。"""
        pts = []
        for cid in curve_ids:
            c = list(self.curves[cid])
            if not pts:
                pts.extend(c)
                continue
            if _close(pts[-1], c[0]):
                pts.extend(c[1:])
            elif _close(pts[-1], c[-1]):
                pts.extend(list(reversed(c))[1:])
            elif len(pts) == len(self.curves[curve_ids[0]]) and _close(pts[0], c[0]):
                pts.reverse(); pts.extend(c[1:])
            elif len(pts) == len(self.curves[curve_ids[0]]) and _close(pts[0], c[-1]):
                pts.reverse(); pts.extend(list(reversed(c))[1:])
            else:
                pts.extend(c)
        if pts and not _close(pts[0], pts[-1]):
            pts.append(pts[0])
        return pts

    def polygon(self, surface_id):
        return [self.ring_coords(r) for r in self.surfaces.get(surface_id, [])]


def same_area(f, area, muni):
    """筆の大字名・丁目名が、探している地番区域と同じか（「字」「大字」の有無は問わない）。"""
    if not f["大字名"] and not f["丁目名"]:
        return True
    tail = norm_area(area)
    m = norm_area(muni)
    tail = tail[len(m):] if tail.startswith(m) else tail
    mine = norm_area(f["大字名"] + f["丁目名"])
    strip = lambda x: x.replace("大字", "").replace("字", "")
    return strip(mine) == strip(tail)


def _ymd(e):
    if e is None:
        return ""
    y, m, d = (e.findtext(T + k) for k in ("年", "月", "日"))
    return "".join(x for x in (f"{y}年" if y else "", f"{m}月" if m else "", f"{d}日" if d else ""))


def _close(a, b, tol=0.01):
    return abs(a[0] - b[0]) < tol and abs(a[1] - b[1]) < tol


def shoelace(ring):
    s = 0.0
    for (x1, y1), (x2, y2) in zip(ring, ring[1:]):
        s += x1 * y2 - x2 * y1
    return abs(s) / 2


def poly_area(rings):
    if not rings:
        return 0.0
    return shoelace(rings[0]) - sum(shoelace(r) for r in rings[1:])


def centroid(ring):
    a = cx = cy = 0.0
    for (x1, y1), (x2, y2) in zip(ring, ring[1:]):
        c = x1 * y2 - x2 * y1
        a += c; cx += (x1 + x2) * c; cy += (y1 + y2) * c
    if abs(a) < 1e-9:
        xs, ys = zip(*ring)
        return sum(xs) / len(xs), sum(ys) / len(ys)
    return cx / (3 * a), cy / (3 * a)


def point_in_ring(pt, ring):
    x, y = pt
    inside = False
    for (x1, y1), (x2, y2) in zip(ring, ring[1:]):
        if (y1 > y) != (y2 > y):
            xi = x1 + (y - y1) * (x2 - x1) / (y2 - y1)
            if xi > x:
                inside = not inside
    return inside


def bbox(rings):
    xs = [p[0] for r in rings for p in r]
    ys = [p[1] for r in rings for p in r]
    return min(xs), min(ys), max(xs), max(ys)


# ---------------------------------------------------------------- 国土地理院
def gsi_address(q):
    try:
        a = get_json("https://msearch.gsi.go.jp/address-search/AddressSearch?q=" + urllib.parse.quote(q), 15)
        if a:
            lon, lat = a[0]["geometry"]["coordinates"]
            return {"lat": lat, "lon": lon, "名前": a[0]["properties"].get("title")}
    except Exception:  # noqa: BLE001
        pass
    return None


def gsi_reverse(lat, lon):
    try:
        r = get_json(f"https://mreversegeocoder.gsi.go.jp/reverse-geocoder/LonLatToAddress?lat={lat}&lon={lon}", 15)
        return r.get("results")
    except Exception:  # noqa: BLE001
        return None


def gsi_elevation(lat, lon):
    try:
        r = get_json(f"https://cyberjapandata2.gsi.go.jp/general/dem/scripts/getelevation.php?lon={lon}&lat={lat}&outtype=JSON", 15)
        e = r.get("elevation")
        return {"標高_m": e if isinstance(e, (int, float)) else None, "データ": r.get("hsrc")}
    except Exception:  # noqa: BLE001
        return None


# ---------------------------------------------------------------- 本体
def locate(shozai, chiban, cache=None, neighbor_m=80):
    cache = cache or os.environ.get("DAIO_CACHE") or os.path.join(os.path.expanduser("~"), ".cache", "daio-ai-baibai")
    os.makedirs(os.path.join(cache, "mojmap"), exist_ok=True)
    out = {"入力": {"所在": shozai, "地番": chiban}, "見つかった": False, "注意": []}
    want_area = norm_area(shozai)
    want_no = norm_chiban(chiban)
    out["地番（整えたもの）"] = want_no

    ds = ckan_find(split_area(shozai))
    if not ds:
        out["注意"].append("G空間情報センターに、この市町村の登記所備付地図データが見つからない。")
        return _fallback(out, shozai)
    out["データ"] = ds
    zpath = os.path.join(cache, "mojmap", os.path.basename(urllib.parse.urlparse(ds["URL"]).path))
    if not os.path.exists(zpath):
        data = get(ds["URL"], timeout=600)
        with open(zpath, "wb") as f:
            f.write(data)
    outer = zipfile.ZipFile(zpath)
    lst = [n for n in outer.namelist() if n.endswith("search-list.csv")]
    rows = list(csv.reader(io.StringIO(outer.read(lst[0]).decode("cp932", errors="replace"))))[1:]

    # 地番区域：所在の頭と一番長く一致するもの（「字」のある・なしも見る）
    areas = sorted({r[2] for r in rows}, key=len, reverse=True)

    def area_match(a):
        na = norm_area(a)
        variants = {na, na.replace("字", ""), na.replace("大字", "")}
        w = {want_area, want_area.replace("字", ""), want_area.replace("大字", "")}
        return any(x.startswith(v) for v in variants for x in w)

    cand_areas = [a for a in areas if area_match(a)]
    if not cand_areas:
        out["注意"].append(f"地番区域「{shozai}」がデータの地番区域と一致しない。候補の例：{', '.join(areas[:8])}")
        return _fallback(out, shozai)
    area = cand_areas[0]
    out["地番区域"] = area

    def no_match(n):
        n = norm(n)
        return n == want_no or re.fullmatch(re.escape(want_no) + r"X\(\d+/\d+\)", n)

    hits = [r for r in rows if r[2] == area and no_match(r[3])]
    mitei = [r for r in rows if len(r) > 5 and r[4] == area and norm(r[5]) == want_no]
    if not hits and not mitei:
        near = sorted({r[3] for r in rows if r[2] == area and norm(r[3]).split("-")[0] == want_no.split("-")[0]})
        out["注意"].append(f"{area} {want_no} がデータにない（登記所備付地図に載っていない・地番が変わった・別図の可能性）。"
                         + (f"同じ本番の地番：{', '.join(near[:20])}" if near else ""))
        return _fallback(out, shozai)
    if mitei:
        out["筆界未定地"] = True
        out["注意"].append(f"この土地は「筆界未定地」（{mitei[0][3]}）の一部。ほかの筆との境界が決まっていない。売却前に境界の確認・地籍の修正が必要になることがある。")
        hits = hits or [[mitei[0][0], mitei[0][1], area, mitei[0][3]]]

    target_zips = sorted({r[0] for r in hits})
    parts, attrs, sheet_info, zone, maps_used, parsed = [], [], None, None, [], {}
    for zn in target_zips:
        inner = zipfile.ZipFile(io.BytesIO(outer.read(zn)))
        xmln = [n for n in inner.namelist() if n.endswith(".xml")][0]
        mx = MapXML(inner.read(xmln))
        maps_used.append({"地図名": mx.name, "座標系": mx.coord_sys, "ファイル": xmln})
        if mx.zone is None:
            out["注意"].append(f"{xmln} は任意座標系（場所が地球上に決まっていない図面）。形は分かるが、地図の上の位置は分からない。")
            continue
        zone = mx.zone
        parsed[zn] = mx
        for f in mx.fude:
            if not f["形状"] or not same_area(f, area, ds["市区町村名"]):
                continue
            if (f["地番"] == want_no or re.fullmatch(re.escape(want_no) + r"X\(\d+/\d+\)", f["地番"])
                    or want_no in f["筆界未定構成筆"]):
                rings = mx.polygon(f["形状"])
                if rings:
                    parts.append(rings)
                    attrs.append(f)
                    c = centroid(rings[0])
                    for s in mx.sheets:
                        if f["id"] in s["筆"] or (all(s["corners"]) and point_in_ring(c, s["corners"] + [s["corners"][0]])):
                            sheet_info = {k: v for k, v in s.items() if k not in ("corners", "筆")}
                            break
    out["地図XML"] = maps_used
    if not parts:
        return _fallback(out, shozai)

    out["見つかった"] = True
    out["座標系"] = f"平面直角座標系 第{zone}系（JGD2000/2011相当。地図XMLの表記：{maps_used[0]['座標系']}）"
    out["精度区分"] = attrs[0]["精度区分"]
    out["座標値種別"] = attrs[0]["座標値種別"]
    if sheet_info:
        out["公図の種類"] = sheet_info
    area_m2 = sum(poly_area(p) for p in parts)
    out["図上面積_m2"] = round(area_m2, 2)
    out["図上面積_坪"] = math.floor(area_m2 * 0.3025 * 100) / 100
    if len(parts) > 1:
        out["注意"].append(f"この地番は {len(parts)} つの区画に分かれて描かれている（分筆前の飛び地・図郭をまたぐなど）。面積は合計。")

    def to_ll(ring):
        return [[round(lon, 8), round(lat, 8)] for lat, lon in (plane_to_latlon(x, y, zone) for x, y in ring)]

    out["外形"] = [[to_ll(r) for r in p] for p in parts]
    big = max(parts, key=poly_area)
    cx, cy = centroid(big[0])
    lat, lon = plane_to_latlon(cx, cy, zone)
    out["中心"] = {"lat": round(lat, 7), "lon": round(lon, 7)}
    bx = [bbox(p) for p in parts]
    x0, y0 = min(b[0] for b in bx), min(b[1] for b in bx)
    x1, y1 = max(b[2] for b in bx), max(b[3] for b in bx)
    out["大きさ_m"] = {"南北": round(x1 - x0, 1), "東西": round(y1 - y0, 1)}

    # まわりの筆（公図の重ね図用）。図郭が近い地図XMLも読む
    win = (x0 - neighbor_m, y0 - neighbor_m, x1 + neighbor_m, y1 + neighbor_m)
    neighbors, seen = [], set()
    for zn in [n for n in outer.namelist() if n.endswith(".zip")]:
        inner = zipfile.ZipFile(io.BytesIO(outer.read(zn)))
        xmln = [n for n in inner.namelist() if n.endswith(".xml")][0]
        if zn in parsed:
            mx = parsed[zn]
        else:
            raw = inner.read(xmln)
            if not _sheet_near(raw, win):
                continue
            mx = MapXML(raw)
        if mx.zone != zone:
            continue
        for f in mx.fude:
            if not f["形状"]:
                continue
            rings = mx.polygon(f["形状"])
            if not rings:
                continue
            b = bbox(rings)
            if b[2] < win[0] or b[0] > win[2] or b[3] < win[1] or b[1] > win[3]:
                continue
            key = (f["大字名"], f["丁目名"], f["地番"], round(b[0], 1), round(b[1], 1))
            if key in seen:
                continue
            seen.add(key)
            is_target = zn in target_zips and any(f["地番"] == a["地番"] and f["大字名"] == a["大字名"]
                                                  and f["丁目名"] == a["丁目名"] for a in attrs)
            c = centroid(rings[0])
            clat, clon = plane_to_latlon(c[0], c[1], zone)
            neighbors.append({"地番": f["地番"], "大字名": f["大字名"] + f["丁目名"], "対象": is_target,
                              "外形": [to_ll(r) for r in rings],
                              "中心": {"lat": round(clat, 7), "lon": round(clon, 7)},
                              "図上面積_m2": round(poly_area(rings), 1)})
    out["近くの筆"] = neighbors

    rev = gsi_reverse(lat, lon)
    if rev:
        out["中心の住所（国土地理院）"] = rev
    el = gsi_elevation(lat, lon)
    if el:
        out["中心の標高"] = el

    yr = ds.get("年")
    out["出典"] = (f"「登記所備付地図データ {ds['市区町村名']}」（法務省）{ds['ページ']}（{time.strftime('%Y年%m月%d日')}に利用）"
                 f"をもとに株式会社大央ハウジング作成")
    out["注意"] += [
        f"登記所備付地図データ（{yr}年版）の座標値種別は「{out['座標値種別'] or '記載なし'}」、精度区分は「{out['精度区分'] or '記載なし'}」。"
        "位置・形・面積には誤差がある。境界は確定測量・現地で確かめる。",
        "図上面積は地図の座標から計算した参考の値で、登記の地積とは一致しないことがある。登記の地積と比べ、差が大きければ調べる。",
    ]
    if sheet_info and sheet_info.get("地図分類") == "地図に準ずる図面":
        out["注意"].append("この場所の地図は「地図に準ずる図面」（いわゆる公図）。不動産登記法14条1項の地図ではないため、形・位置の精度は低いことがある。")
    return out


def _sheet_near(raw, win):
    """地図XMLの図郭の座標だけを読み、範囲と重なるかを見る。"""
    txt = raw.decode("utf-8", errors="ignore")
    for blk in re.findall(r"<図郭>(.*?)</図郭>", txt, flags=re.S):
        X = [float(v) for v in re.findall(r"<zmn:X>(-?[\d.]+)</zmn:X>", blk)]
        Y = [float(v) for v in re.findall(r"<zmn:Y>(-?[\d.]+)</zmn:Y>", blk)]
        if X and Y and not (max(X) < win[0] or min(X) > win[2] or max(Y) < win[1] or min(Y) > win[3]):
            return True
    return False


def _fallback(out, shozai):
    g = gsi_address(norm(shozai))
    if g:
        out["中心"] = {"lat": g["lat"], "lon": g["lon"]}
        out["中心の精度"] = f"大字・町名の代表点（国土地理院の住所検索「{g['名前']}」）。筆の場所ではない。"
        out["注意"].append("筆の場所は特定できていない。地図は大字の代表点で作るため、担当者が公図・現地で場所を確かめる。")
    return out


def main(argv):
    if len(argv) < 4:
        print(__doc__)
        return 2
    cache = None
    if "--cache" in argv:
        i = argv.index("--cache")
        cache = argv[i + 1]
        argv = argv[:i] + argv[i + 2:]
    res = locate(argv[1], argv[2], cache=cache)
    with open(argv[3], "w", encoding="utf-8") as f:
        json.dump(res, f, ensure_ascii=False, indent=1)
    gj = os.path.splitext(argv[3])[0] + ".geojson"
    feats = []
    for nb in res.get("近くの筆", []):
        feats.append({"type": "Feature", "properties": {"地番": nb["地番"], "対象": nb["対象"]},
                      "geometry": {"type": "Polygon", "coordinates": nb["外形"]}})
    if feats:
        with open(gj, "w", encoding="utf-8") as f:
            json.dump({"type": "FeatureCollection", "features": feats}, f, ensure_ascii=False)
    summary = {k: res.get(k) for k in ("見つかった", "地番区域", "地番（整えたもの）", "中心", "図上面積_m2", "図上面積_坪",
                                       "大きさ_m", "公図の種類", "精度区分", "座標値種別", "筆界未定地", "中心の標高", "注意")}
    summary["近くの筆の数"] = len(res.get("近くの筆", []))
    print(json.dumps(summary, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
