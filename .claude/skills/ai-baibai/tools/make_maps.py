#!/usr/bin/env python3
"""土地の場所（locate_parcel.py の結果）から、冊子と調査に使う地図を作る道具。

使い方:
  python3 make_maps.py 場所.json 出力フォルダ [--name "表示する物件名"] [--only 広域,拡大,航空,重ね図,公図,用途,ハザード]
                       [--cache キャッシュのフォルダ]

作るもの（どれもPDF。冊子の道具にそのまま綴じられる）:
  地図（広域）         A4 縦  国土地理院 標準地図。場所に印
  地図（拡大）         A4 縦  国土地理院 標準地図。土地の形を赤線
  航空写真             A4 縦  国土地理院 全国最新写真（シームレス）。土地の形を赤線
  公図と航空写真の重ね図 A3 横  航空写真に、まわりの筆の線と地番。対象の土地は赤
  公図（参考図）       A4 縦  法務省の登記所備付地図データから描いた線画（登記所の公図の写しではない）
  用途地域図           A4 縦  不動産情報ライブラリ（キーがあるとき）→ 国土数値情報（公開している市町村だけ）
  ハザード             A4 縦  洪水・津波・高潮・土砂災害（ハザードマップポータルサイト）と、場所の判定
結果のまとめ：出力フォルダ/地図の結果.json（ファイル・判定・出典・注意）

ネットワーク：cyberjapandata.gsi.go.jp、disaportaldata.gsi.go.jp、nlftp.mlit.go.jp、www.reinfolib.mlit.go.jp
"""
import io
import json
import math
import os
import re
import struct
import sys
import time
import urllib.error
import urllib.request
import zipfile

from PIL import Image, ImageDraw, ImageFont

UA = "daio-ai-baibai/1.0 (map maker)"
DPI = 200
A4 = (int(210 / 25.4 * DPI), int(297 / 25.4 * DPI))
A3L = (int(420 / 25.4 * DPI), int(297 / 25.4 * DPI))
TODAY = time.strftime("%Y年%m月%d日")

GSI = "https://cyberjapandata.gsi.go.jp/xyz/{layer}/{z}/{x}/{y}.{ext}"
LAYERS = {
    "std": ("png", 18, "標準地図"),
    "pale": ("png", 18, "淡色地図"),
    "seamlessphoto": ("jpg", 18, "全国最新写真（シームレス）"),
}
HAZ = {
    "洪水（想定最大規模）": ("https://disaportaldata.gsi.go.jp/raster/01_flood_l2_shinsuishin_data/{z}/{x}/{y}.png", 17, "depth"),
    "津波浸水想定": ("https://disaportaldata.gsi.go.jp/raster/04_tsunami_newlegend_data/{z}/{x}/{y}.png", 17, "tsunami"),
    "高潮浸水想定": ("https://disaportaldata.gsi.go.jp/raster/03_hightide_l2_shinsuishin_data/{z}/{x}/{y}.png", 17, "depth"),
    "土砂災害（土石流）": ("https://disaportaldata.gsi.go.jp/raster/05_dosekiryukeikaikuiki/{z}/{x}/{y}.png", 17, "dosha"),
    "土砂災害（急傾斜地）": ("https://disaportaldata.gsi.go.jp/raster/05_kyukeishakeikaikuiki/{z}/{x}/{y}.png", 17, "dosha"),
    "土砂災害（地すべり）": ("https://disaportaldata.gsi.go.jp/raster/05_jisuberikeikaikuiki/{z}/{x}/{y}.png", 17, "dosha"),
}
# ハザードマップポータルの凡例（浸水深）。色が近いものを目安として示す
LEGEND = {
    "depth": [((247, 245, 169), "0.5m未満"), ((255, 216, 192), "0.5〜3m"), ((255, 183, 183), "3〜5m"),
              ((255, 145, 145), "5〜10m"), ((242, 133, 201), "10〜20m"), ((220, 122, 220), "20m以上")],
    "tsunami": [((255, 255, 179), "0.3m未満"), ((247, 245, 169), "0.3〜0.5m"), ((248, 225, 166), "0.5〜1m"),
                ((255, 216, 192), "1〜3m"), ((255, 183, 183), "3〜5m"), ((255, 145, 145), "5〜10m"),
                ((242, 133, 201), "10〜20m"), ((220, 122, 220), "20m以上")],
    "dosha": [],
}
ZONE_COLORS = {
    "第一種低層住居専用地域": (0, 150, 100), "第二種低層住居専用地域": (120, 200, 160),
    "第一種中高層住居専用地域": (120, 200, 80), "第二種中高層住居専用地域": (190, 230, 120),
    "第一種住居地域": (250, 240, 120), "第二種住居地域": (250, 210, 150), "準住居地域": (250, 190, 100),
    "田園住居地域": (200, 180, 120), "近隣商業地域": (250, 170, 200), "商業地域": (240, 110, 140),
    "準工業地域": (190, 150, 220), "工業地域": (150, 200, 240), "工業専用地域": (100, 150, 230),
}
KSJ_A29 = "https://nlftp.mlit.go.jp/ksj/gml/data/A29/A29-19/A29-19_{pref}_GML.zip"
KSJ_PAGE = "https://nlftp.mlit.go.jp/ksj/gml/datalist/KsjTmplt-A29-2019.html"
REINFO = "https://www.reinfolib.mlit.go.jp/ex-api/external/XKT002?response_format=geojson&z={z}&x={x}&y={y}"


# ---------------------------------------------------------------- 文字
def font(size, bold=False):
    cands = [
        "/usr/share/fonts/opentype/ipafont-gothic/ipagp.ttf", "/usr/share/fonts/opentype/ipafont-gothic/ipag.ttf",
        "/usr/share/fonts/truetype/fonts-japanese-gothic.ttf",
        "C:/Windows/Fonts/YuGothB.ttc" if bold else "C:/Windows/Fonts/YuGothM.ttc",
        "C:/Windows/Fonts/meiryo.ttc", "C:/Windows/Fonts/msgothic.ttc",
        "/System/Library/Fonts/ヒラギノ角ゴシック W6.ttc" if bold else "/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc",
        "/Library/Fonts/Osaka.ttf",
    ]
    for c in cands:
        if os.path.exists(c):
            return ImageFont.truetype(c, size)
    return ImageFont.load_default()


# ---------------------------------------------------------------- 位置の計算（Webメルカトル）
def lonlat_to_px(lon, lat, z):
    n = 256 * 2 ** z
    x = (lon + 180) / 360 * n
    s = math.sin(math.radians(lat))
    y = (0.5 - math.log((1 + s) / (1 - s)) / (4 * math.pi)) * n
    return x, y


def m_per_px(lat, z):
    return 156543.03392 * math.cos(math.radians(lat)) / 2 ** z


# ---------------------------------------------------------------- タイル
class Tiles:
    def __init__(self, cache):
        self.cache = os.path.join(cache, "tiles")

    def get(self, url, key):
        path = os.path.join(self.cache, key)
        if os.path.exists(path):
            data = open(path, "rb").read()
            return None if data == b"" else data
        os.makedirs(os.path.dirname(path), exist_ok=True)
        data = b""
        for i in range(3):
            try:
                req = urllib.request.Request(url, headers={"User-Agent": UA})
                with urllib.request.urlopen(req, timeout=30) as r:
                    data = r.read()
                break
            except urllib.error.HTTPError as e:
                if e.code == 404:
                    break
                time.sleep(1 + i)
            except Exception:  # noqa: BLE001
                time.sleep(1 + i)
        with open(path, "wb") as f:
            f.write(data)
        return data or None

    def tile(self, layer, z, x, y):
        if layer in LAYERS:
            ext = LAYERS[layer][0]
            url = GSI.format(layer=layer, z=z, x=x, y=y, ext=ext)
        else:
            url = HAZ[layer][0].format(z=z, x=x, y=y)
            ext = "png"
        data = self.get(url, f"{_safe(layer)}/{z}/{x}/{y}.{ext}")
        if not data:
            return None
        try:
            return Image.open(io.BytesIO(data)).convert("RGBA")
        except Exception:  # noqa: BLE001
            return None

    def mosaic(self, layer, z, cx, cy, w, h):
        """zの画素で中心(cx,cy)・大きさw×hの画像を作る。タイルがない所は透明。"""
        img = Image.new("RGBA", (int(w), int(h)), (0, 0, 0, 0))
        x0, y0 = cx - w / 2, cy - h / 2
        got = 0
        for tx in range(int(x0 // 256), int((x0 + w) // 256) + 1):
            for ty in range(int(y0 // 256), int((y0 + h) // 256) + 1):
                t = self.tile(layer, z, tx, ty)
                if t is not None:
                    img.paste(t, (int(tx * 256 - x0), int(ty * 256 - y0)), t)
                    got += 1
        return img, got


def _safe(s):
    return re.sub(r"[^\w\-]", "_", s)


# ---------------------------------------------------------------- 地図を描く
class MapView:
    """地図の範囲（中心・メートル幅）と出力の画素を対応させる。"""

    def __init__(self, center, width_m, out_w, out_h, zmax=18):
        self.lat, self.lon = center["lat"], center["lon"]
        self.out_w, self.out_h = out_w, out_h
        self.mpp_out = width_m / out_w
        # 出力の細かさを満たす一番小さいズーム（足りないときは最大のズームを拡大して使う）
        z = zmax
        while z > 1 and m_per_px(self.lat, z - 1) <= self.mpp_out:
            z -= 1
        self.z = z
        self.scale = m_per_px(self.lat, z) / self.mpp_out  # タイル1画素 → 出力の画素
        self.cx, self.cy = lonlat_to_px(self.lon, self.lat, z)
        self.src_w, self.src_h = out_w / self.scale, out_h / self.scale

    def px(self, lon, lat):
        x, y = lonlat_to_px(lon, lat, self.z)
        return ((x - self.cx) * self.scale + self.out_w / 2, (y - self.cy) * self.scale + self.out_h / 2)

    def base(self, tiles, layer):
        img, got = tiles.mosaic(layer, self.z, self.cx, self.cy, self.src_w + 2, self.src_h + 2)
        img = img.resize((self.out_w, self.out_h), Image.LANCZOS)
        bg = Image.new("RGB", img.size, (255, 255, 255))
        bg.paste(img, (0, 0), img)
        return bg, got  # RGBにしておく（半透明の塗りが重なって見えるように）


def draw_poly(draw, view, rings, outline, width, fill=None):
    for i, ring in enumerate(rings):
        pts = [view.px(lon, lat) for lon, lat in ring]
        if fill is not None and i == 0:
            draw.polygon(pts, fill=fill)
        draw.line(pts + [pts[0]], fill=outline, width=width, joint="curve")


def label(draw, xy, text, size, fill=(255, 255, 255), stroke=(0, 0, 0), bold=False, anchor="mm"):
    draw.text(xy, text, font=font(size, bold), fill=fill, stroke_width=max(2, size // 8), stroke_fill=stroke, anchor=anchor)


def scale_bar(draw, view, x, y, maxw):
    target = view.mpp_out * maxw
    nice = [1, 2, 5, 10, 20, 25, 50, 100, 200, 250, 500, 1000, 2000, 5000, 10000]
    L = max(v for v in nice if v <= target) if target >= 1 else 1
    w = L / view.mpp_out
    h = 14
    draw.rectangle([x, y, x + w, y + h], outline=(0, 0, 0), width=3, fill=(255, 255, 255))
    draw.rectangle([x, y, x + w / 2, y + h], fill=(0, 0, 0))
    f = font(30)
    draw.text((x, y + h + 6), "0", font=f, fill=(0, 0, 0))
    txt = f"{L/1000:g}km" if L >= 1000 else f"{L}m"
    draw.text((x + w, y + h + 6), txt, font=f, fill=(0, 0, 0), anchor="ra")


def north_arrow(draw, x, y, s=60):
    draw.polygon([(x, y - s), (x - s * 0.45, y + s * 0.5), (x, y + s * 0.2)], fill=(0, 0, 0))
    draw.polygon([(x, y - s), (x + s * 0.45, y + s * 0.5), (x, y + s * 0.2)], fill=(255, 255, 255), outline=(0, 0, 0))
    draw.text((x, y - s - 8), "N", font=font(40, True), fill=(0, 0, 0), anchor="md")


def wrap(text, f, width, draw):
    lines, cur = [], ""
    for ch in text:
        if ch == "\n":
            lines.append(cur); cur = ""; continue
        if draw.textlength(cur + ch, font=f) > width:
            lines.append(cur); cur = ch
        else:
            cur += ch
    if cur:
        lines.append(cur)
    return lines


def page(size, title, subtitle, map_img, view, credits, notes=(), legend=None):
    """用紙にタイトル・地図・縮尺・方位・凡例・出典を配置する。"""
    W, H = size
    pg = Image.new("RGB", size, (255, 255, 255))
    d = ImageDraw.Draw(pg)
    m = int(12 / 25.4 * DPI)
    d.text((m, m), title, font=font(64, True), fill=(20, 40, 90))
    if subtitle:
        d.text((m, m + 86), subtitle, font=font(34), fill=(60, 60, 60))
    top = m + 150
    fcred = font(24)
    cred_lines = []
    for c in list(credits) + list(notes):
        cred_lines += wrap(c, fcred, W - 2 * m, d)
    bottom = H - m - len(cred_lines) * 32 - 20
    mw, mh = W - 2 * m, bottom - top
    if map_img is not None:
        if map_img.size != (mw, mh):
            map_img = map_img.resize((mw, mh), Image.LANCZOS)
        pg.paste(map_img.convert("RGB"), (m, top))
        d.rectangle([m, top, m + mw, top + mh], outline=(0, 0, 0), width=3)
        # 縮尺と方位（地図の右下と右上）
        box_w = int(mw * 0.32)
        d.rectangle([m + mw - box_w - 20, top + mh - 110, m + mw - 10, top + mh - 10], fill=(255, 255, 255), outline=(120, 120, 120))
        if view is not None:
            scale_bar(d, view, m + mw - box_w, top + mh - 90, box_w - 60)
        d.ellipse([m + mw - 120, top + 20, m + mw - 20, top + 140], fill=(255, 255, 255), outline=(120, 120, 120))
        north_arrow(d, m + mw - 70, top + 90, 40)
        if legend:
            lx, ly = m + 20, top + 20
            lw = max(d.textlength(t, font=font(28)) for t, _ in legend) + 90
            d.rectangle([lx, ly, lx + lw, ly + 20 + 42 * len(legend)], fill=(255, 255, 255), outline=(120, 120, 120))
            for i, (t, col) in enumerate(legend):
                yy = ly + 14 + 42 * i
                d.rectangle([lx + 14, yy + 4, lx + 54, yy + 30], fill=col, outline=(80, 80, 80))
                d.text((lx + 66, yy), t, font=font(28), fill=(0, 0, 0))
    y = bottom + 20
    for ln in cred_lines:
        d.text((m, y), ln, font=fcred, fill=(70, 70, 70))
        y += 32
    return pg


def save_pdf(img, path):
    img.convert("RGB").save(path, "PDF", resolution=DPI)
    return path


# ---------------------------------------------------------------- 用途地域
def read_shp_polygons(shp, dbf):
    """シェープファイル（ポリゴン）とdbf（cp932）を読む。"""
    recs = []
    with io.BytesIO(dbf) as f:
        f.seek(4)
        n, hlen, rlen = struct.unpack("<IHH", f.read(8))
        f.seek(32)
        fields = []
        while True:
            b = f.read(32)
            if not b or b[0] == 0x0D:
                break
            name = b[:11].split(b"\0")[0].decode("ascii", "ignore")
            fields.append((name, b[11:12].decode(), b[16]))
        f.seek(hlen)
        for _ in range(n):
            row = f.read(rlen)
            pos, rec = 1, {}
            for name, typ, ln in fields:
                v = row[pos:pos + ln].decode("cp932", "ignore").strip()
                pos += ln
                if typ in "NF" and v:
                    try:
                        v = float(v) if "." in v else int(v)
                    except ValueError:
                        pass
                rec[name] = v
            recs.append(rec)
    polys = []
    f = io.BytesIO(shp)
    f.seek(100)
    while True:
        h = f.read(8)
        if len(h) < 8:
            break
        _, clen = struct.unpack(">II", h)
        body = f.read(clen * 2)
        st = struct.unpack("<i", body[:4])[0]
        if st != 5:
            polys.append(None)
            continue
        nparts, npts = struct.unpack("<ii", body[36:44])
        parts = list(struct.unpack(f"<{nparts}i", body[44:44 + 4 * nparts]))
        off = 44 + 4 * nparts
        pts = [struct.unpack("<dd", body[off + 16 * i: off + 16 * i + 16]) for i in range(npts)]
        rings = [pts[parts[i]: (parts[i + 1] if i + 1 < nparts else npts)] for i in range(nparts)]
        polys.append(rings)
    return list(zip(polys, recs))


def pip(pt, ring):
    x, y = pt
    inside = False
    for (x1, y1), (x2, y2) in zip(ring, ring[1:] + ring[:1]):
        if (y1 > y) != (y2 > y) and x < x1 + (y - y1) * (x2 - x1) / (y2 - y1):
            inside = not inside
    return inside


def in_rings(pt, rings):
    """外側と穴を区別しないシェープファイル向け：奇数回入れば中。"""
    return sum(pip(pt, r) for r in rings) % 2 == 1


def zoning(tiles, cache, center, muni_code):
    """用途地域を調べる。[(ポリゴン, 属性)], 判定, 出典, 注意"""
    notes = []
    lat, lon = center["lat"], center["lon"]
    # 1) 不動産情報ライブラリ（キーがこの作業環境に保存されているとき、送り先で自動的に付く）
    z = 15
    x, y = lonlat_to_px(lon, lat, z)
    feats = []
    for tx in (int(x // 256) - 1, int(x // 256), int(x // 256) + 1):
        for ty in (int(y // 256) - 1, int(y // 256), int(y // 256) + 1):
            try:
                req = urllib.request.Request(REINFO.format(z=z, x=tx, y=ty), headers={"User-Agent": UA})
                key = os.environ.get("REINFOLIB_API_KEY")
                if key:
                    req.add_header("Ocp-Apim-Subscription-Key", key)
                with urllib.request.urlopen(req, timeout=30) as r:
                    gj = json.loads(r.read().decode("utf-8"))
                feats += gj.get("features", [])
            except urllib.error.HTTPError as e:
                if e.code in (401, 403):
                    notes.append("不動産情報ライブラリのキーがないため、用途地域をAPIで取れない（07_接続の手順 §5）。")
                    feats = None
                    break
            except Exception:  # noqa: BLE001
                feats = None
                break
        if feats is None:
            break
    if feats:
        out = []
        for ft in feats:
            g = ft.get("geometry") or {}
            polys = g.get("coordinates", []) if g.get("type") == "MultiPolygon" else [g.get("coordinates", [])]
            p = ft.get("properties", {})
            attr = {"用途地域": p.get("use_area_ja") or p.get("youto_name") or "", "建ぺい率": p.get("u_building_coverage_ratio_ja", ""),
                    "容積率": p.get("u_floor_area_ratio_ja", "")}
            for rings in polys:
                out.append(([[tuple(c) for c in r] for r in rings], attr))
        hit = next((a for rings, a in out if in_rings((lon, lat), rings)), None)
        src = f"出典：国土交通省「不動産情報ライブラリ」（https://www.reinfolib.mlit.go.jp/）の用途地域を加工して作成（{TODAY}に利用）"
        return out, hit, src, notes
    # 2) 国土数値情報（2019年度。市町村が公開を認めたところだけ）
    pref = (muni_code or "")[:2]
    if not pref:
        return [], None, None, notes + ["市町村コードが分からないため、国土数値情報を探せない。"]
    zpath = os.path.join(cache, "ksj", f"A29-19_{pref}_GML.zip")
    if not os.path.exists(zpath):
        os.makedirs(os.path.dirname(zpath), exist_ok=True)
        try:
            req = urllib.request.Request(KSJ_A29.format(pref=pref), headers={"User-Agent": UA})
            with urllib.request.urlopen(req, timeout=300) as r:
                data = r.read()
        except Exception:  # noqa: BLE001
            return [], None, None, notes + ["国土数値情報（用途地域）を取得できない。"]
        with open(zpath, "wb") as f:
            f.write(data)
    zf = zipfile.ZipFile(zpath)
    names = {n.encode("cp437").decode("cp932", "ignore") if not n.isascii() else n: n for n in zf.namelist()}
    shp = [k for k in names if k.endswith(f"A29-19_{muni_code}.shp")]
    if not shp:
        notes.append(f"国土数値情報（用途地域 2019年度）に、この市町村（{muni_code}）のデータがない（市町村が公開していない）。"
                     "市の都市計画図・窓口で確かめる。")
        return [], None, None, notes
    base = shp[0][:-4]
    recs = read_shp_polygons(zf.read(names[base + ".shp"]), zf.read(names[base + ".dbf"]))
    out = []
    for rings, r in recs:
        if rings:
            out.append(([list(rr) for rr in rings], {"用途地域": r.get("A29_005", ""), "建ぺい率": r.get("A29_006", ""),
                                                      "容積率": r.get("A29_007", "")}))
    hit = next((a for rings, a in out if in_rings((lon, lat), rings)), None)
    src = f"出典：国土交通省 国土数値情報（用途地域 2019年度）{KSJ_PAGE} を加工して作成（{TODAY}に利用）"
    notes.append("国土数値情報の用途地域は2019年度の時点。その後の変更は市の都市計画図で確かめる。")
    if hit is None:
        notes.append("この場所はデータの用途地域の外（用途地域の指定のない区域、または都市計画区域外の可能性）。市で確かめる。")
    return out, hit, src, notes


# ---------------------------------------------------------------- ハザード
def nearest_legend(rgb, kind):
    leg = LEGEND.get(kind) or []
    if not leg:
        return "区域内（色つき）"
    best = min(leg, key=lambda c: sum((a - b) ** 2 for a, b in zip(c[0], rgb)))
    return best[1] + "（色からの目安）"


def hazard_check(tiles, lat, lon, rings):
    """場所（中心と土地の角）の色を読んで、区域に入っているかを見る。"""
    res = {}
    pts = [(lon, lat)] + ([tuple(p) for p in rings[0][:-1]] if rings else [])
    for name, (url, zmax, kind) in HAZ.items():
        z = zmax
        found = None
        for (plon, plat) in pts:
            x, y = lonlat_to_px(plon, plat, z)
            t = tiles.tile(name, z, int(x // 256), int(y // 256))
            if t is None:
                continue
            px = t.getpixel((int(x % 256), int(y % 256)))
            if px[3] > 30:
                found = (px[:3], (plon, plat) == (lon, lat))
                break
        if found:
            res[name] = {"判定": "区域にかかる", "目安": nearest_legend(found[0], kind),
                         "場所": "土地の中心" if found[1] else "土地の一部（角）"}
        else:
            # 広い範囲でもタイルがなければ、その地域はデータの配信がない
            x, y = lonlat_to_px(lon, lat, 10)
            wide = tiles.tile(name, 10, int(x // 256), int(y // 256))
            res[name] = {"判定": "区域外（色なし）" if wide is not None else "この地域はデータの配信なし",
                         "目安": "", "場所": ""}
    return res


# ---------------------------------------------------------------- 本体
def make(loc, outdir, name=None, only=None, cache=None):
    cache = cache or os.environ.get("DAIO_CACHE") or os.path.join(os.path.expanduser("~"), ".cache", "daio-ai-baibai")
    os.makedirs(outdir, exist_ok=True)
    tiles = Tiles(cache)
    want = set(only) if only else {"広域", "拡大", "航空", "重ね図", "公図", "用途", "ハザード"}
    if "中心" not in loc:
        raise SystemExit("場所.json に「中心」がない。locate_parcel.py の結果を渡す。")
    c = loc["中心"]
    found = loc.get("見つかった")
    rings_all = loc.get("外形") or []
    rings = rings_all[0] if rings_all else []
    nm = name or f"{loc.get('地番区域', '')}{loc.get('地番（整えたもの）', '')}".strip() or "対象地"
    nm_disp = re.sub(r"-(\d+)$", r"番\1", nm) if re.search(r"\d+-\d+$", nm) else nm
    gsi_credit = lambda layer: (f"出典：国土地理院 地理院タイル（{LAYERS[layer][2]}）https://maps.gsi.go.jp/development/ichiran.html を加工して作成"
                                f"（{TODAY}に利用）")
    moj = loc.get("出典")
    common = ["この地図は場所の目安です。境界・面積は、登記・地積測量図・現地で確かめてください。"]
    if not found:
        common.insert(0, "※ 筆の場所は特定できていません（" + (loc.get("中心の精度") or "代表点") + "）。印は目安です。")
    results = {"物件": nm_disp, "作成日": TODAY, "ファイル": [], "注意": [], "出典": []}
    size_m = max((loc.get("大きさ_m") or {}).get("南北", 40), (loc.get("大きさ_m") or {}).get("東西", 40))

    def out(fn):
        return os.path.join(outdir, fn)

    # 1. 広域
    if "広域" in want:
        v = MapView(c, 3000, A4[0] - 2 * int(12 / 25.4 * DPI), int(A4[1] * 0.74), zmax=16)
        img, _ = v.base(tiles, "std")
        d = ImageDraw.Draw(img)
        x, y = v.px(c["lon"], c["lat"])
        for r, col in ((46, (255, 255, 255)), (40, (220, 0, 0))):
            d.ellipse([x - r, y - r, x + r, y + r], outline=col, width=10)
        label(d, (x, y - 80), "対象地", 44, fill=(220, 0, 0), stroke=(255, 255, 255), bold=True)
        pg = page(A4, "位置図（広域）", nm_disp, img, v, [gsi_credit("std")], common)
        results["ファイル"].append({"種類": "地図（広域）", "PDF": save_pdf(pg, out("地図（広域）.pdf")), "用紙": "A4"})
    # 2. 拡大
    if "拡大" in want:
        v = MapView(c, max(400, size_m * 6), A4[0] - 2 * int(12 / 25.4 * DPI), int(A4[1] * 0.74), zmax=18)
        img, _ = v.base(tiles, "std")
        d = ImageDraw.Draw(img, "RGBA")
        if rings:
            for rr in rings_all:
                draw_poly(d, v, rr, (220, 0, 0, 255), 8, fill=(255, 0, 0, 60))
        else:
            x, y = v.px(c["lon"], c["lat"])
            d.ellipse([x - 30, y - 30, x + 30, y + 30], outline=(220, 0, 0), width=10)
        pg = page(A4, "位置図（拡大）", nm_disp, img, v, [gsi_credit("std")] + ([moj] if moj and rings else []), common)
        results["ファイル"].append({"種類": "地図（拡大）", "PDF": save_pdf(pg, out("地図（拡大）.pdf")), "用紙": "A4"})
    # 3. 航空写真
    if "航空" in want:
        v = MapView(c, max(250, size_m * 4), A4[0] - 2 * int(12 / 25.4 * DPI), int(A4[1] * 0.74), zmax=18)
        img, _ = v.base(tiles, "seamlessphoto")
        d = ImageDraw.Draw(img, "RGBA")
        if rings:
            for rr in rings_all:
                draw_poly(d, v, rr, (255, 255, 255, 255), 12)
                draw_poly(d, v, rr, (230, 0, 0, 255), 6)
        pg = page(A4, "航空写真", nm_disp, img, v, [gsi_credit("seamlessphoto")] + ([moj] if moj and rings else []),
                  common + ["写真の撮影時期は場所によって異なります（現況と違うことがあります）。"])
        results["ファイル"].append({"種類": "航空写真", "PDF": save_pdf(pg, out("航空写真.pdf")), "用紙": "A4"})
    # 4. 重ね図（A3横）
    nbs = loc.get("近くの筆") or []
    if "重ね図" in want and nbs:
        mw = A3L[0] - 2 * int(12 / 25.4 * DPI)
        v = MapView(c, max(220, size_m * 3.2), mw, int(A3L[1] * 0.70), zmax=18)
        img, _ = v.base(tiles, "seamlessphoto")
        d = ImageDraw.Draw(img, "RGBA")
        for nb in nbs:
            if not nb["対象"]:
                draw_poly(d, v, nb["外形"], (255, 255, 0, 255), 4)
        for nb in nbs:
            if nb["対象"]:
                draw_poly(d, v, nb["外形"], (255, 255, 255, 255), 12, fill=(255, 0, 0, 55))
                draw_poly(d, v, nb["外形"], (230, 0, 0, 255), 6)
        for nb in nbs:
            x, y = v.px(nb["中心"]["lon"], nb["中心"]["lat"])
            if not (0 < x < v.out_w and 0 < y < v.out_h):
                continue
            px_area = nb["図上面積_m2"] / (v.mpp_out ** 2)
            if nb["対象"]:
                label(d, (x, y), nb["地番"], 64, fill=(255, 255, 255), stroke=(200, 0, 0), bold=True)
            elif px_area > 2500:
                label(d, (x, y), nb["地番"], 30 if px_area < 15000 else 38)
        leg = [("対象の土地", (230, 0, 0)), ("まわりの筆の線（法務省の地図データ）", (255, 255, 0))]
        pg = page(A3L, "公図と航空写真の重ね図", nm_disp, img, v, [gsi_credit("seamlessphoto"), moj or ""],
                  common + ["地図データ（公図）と写真は作り方が違うため、線が数mずれることがあります。正式な公図は登記所で取得します。"], legend=leg)
        results["ファイル"].append({"種類": "公図と航空写真の重ね図", "PDF": save_pdf(pg, out("公図と航空写真の重ね図.pdf")), "用紙": "A3横"})
    # 5. 公図（参考図）
    if "公図" in want and nbs:
        mw = A4[0] - 2 * int(12 / 25.4 * DPI)
        v = MapView(c, max(160, size_m * 2.6), mw, int(A4[1] * 0.72), zmax=18)
        img = Image.new("RGB", (v.out_w, v.out_h), (255, 255, 255))
        d = ImageDraw.Draw(img, "RGBA")
        for nb in nbs:
            draw_poly(d, v, nb["外形"], (0, 0, 0, 255), 3, fill=(255, 220, 220, 255) if nb["対象"] else None)
        for nb in nbs:
            if nb["対象"]:
                draw_poly(d, v, nb["外形"], (220, 0, 0, 255), 7)
        for nb in nbs:
            x, y = v.px(nb["中心"]["lon"], nb["中心"]["lat"])
            if 0 < x < v.out_w and 0 < y < v.out_h and (nb["対象"] or nb["図上面積_m2"] / v.mpp_out ** 2 > 1500):
                label(d, (x, y), nb["地番"], 46 if nb["対象"] else 28, fill=(200, 0, 0) if nb["対象"] else (0, 0, 0),
                      stroke=(255, 255, 255), bold=nb["対象"])
        k = loc.get("公図の種類") or {}
        sub = f"{nm_disp}　（地図の種類：{k.get('地図分類', '')} {k.get('地図種類', '')} 縮尺{k.get('縮尺', '')} 作成{k.get('作成年月', '')}）" if k else nm_disp
        pg = page(A4, "公図（参考図）", sub, img, v, [moj or ""],
                  ["この図は、法務省の登記所備付地図データから当社が描いた参考図で、登記所が発行する公図（地図・地図に準ずる図面）の写しではありません。"]
                  + common)
        results["ファイル"].append({"種類": "公図（参考図）", "PDF": save_pdf(pg, out("公図（参考図）.pdf")), "用紙": "A4"})
    # 6. 用途地域
    if "用途" in want:
        muni = ((loc.get("中心の住所（国土地理院）") or {}).get("muniCd")) or ((loc.get("データ") or {}).get("URL", "").split("/")[-1][:5])
        polys, hit, src, notes = zoning(tiles, cache, c, muni)
        results["用途地域"] = {"判定": hit or ("データの用途地域の外" if polys else "データなし"), "出典": src, "注意": notes}
        results["注意"] += notes
        if polys:
            v = MapView(c, 1200, A4[0] - 2 * int(12 / 25.4 * DPI), int(A4[1] * 0.72), zmax=17)
            img, _ = v.base(tiles, "pale")
            img = img.convert("RGBA")
            ov = Image.new("RGBA", img.size, (0, 0, 0, 0))
            d = ImageDraw.Draw(ov, "RGBA")
            used = {}
            for prings, a in polys:
                col = ZONE_COLORS.get(a.get("用途地域"), (200, 200, 200))
                pts = [[v.px(lon, lat) for lon, lat in r] for r in prings]
                if any(-v.out_w < x < 2 * v.out_w and -v.out_h < y < 2 * v.out_h for r in pts for x, y in r[:1]):
                    for r in pts:
                        d.polygon(r, fill=col + (110,), outline=col + (255,))
                    used[a.get("用途地域")] = col
            img = Image.alpha_composite(img, ov)
            d = ImageDraw.Draw(img, "RGBA")
            if rings:
                for rr in rings_all:
                    draw_poly(d, v, rr, (230, 0, 0, 255), 6)
            x, y = v.px(c["lon"], c["lat"])
            d.ellipse([x - 26, y - 26, x + 26, y + 26], outline=(230, 0, 0), width=8)
            sub = nm_disp + "　判定：" + (f"{hit['用途地域']}（建ぺい率{hit['建ぺい率']}%・容積率{hit['容積率']}%）" if hit else "用途地域の外（要確認）")
            pg = page(A4, "用途地域図", sub, img, v, [src, gsi_credit("pale")], notes + common,
                      legend=[(k, col) for k, col in used.items() if k][:10])
            results["ファイル"].append({"種類": "用途地域図", "PDF": save_pdf(pg, out("用途地域図.pdf")), "用紙": "A4"})
    # 7. ハザード
    if "ハザード" in want:
        hz = hazard_check(tiles, c["lat"], c["lon"], rings)
        results["ハザード"] = hz
        W, H = A4
        m = int(12 / 25.4 * DPI)
        pg = Image.new("RGB", A4, (255, 255, 255))
        d = ImageDraw.Draw(pg)
        d.text((m, m), "ハザードマップ（災害の想定区域）", font=font(60, True), fill=(20, 40, 90))
        d.text((m, m + 86), nm_disp, font=font(34), fill=(60, 60, 60))
        cw, ch = (W - 3 * m) // 2, int(H * 0.27)
        panels = ["洪水（想定最大規模）", "津波浸水想定", "高潮浸水想定", "土砂災害（土石流）"]
        for i, name in enumerate(panels):
            px0, py0 = m + (i % 2) * (cw + m), m + 160 + (i // 2) * (ch + 110)
            v = MapView(c, 1500, cw, ch, zmax=16)
            img, _ = v.base(tiles, "pale")
            img = img.convert("RGBA")
            hz_img, _ = tiles.mosaic(name, v.z, v.cx, v.cy, v.src_w + 2, v.src_h + 2)
            hz_img = hz_img.resize(img.size, Image.LANCZOS)
            img = Image.alpha_composite(img, hz_img)
            if name == "土砂災害（土石流）":
                for extra in ("土砂災害（急傾斜地）", "土砂災害（地すべり）"):
                    e, _ = tiles.mosaic(extra, v.z, v.cx, v.cy, v.src_w + 2, v.src_h + 2)
                    img = Image.alpha_composite(img, e.resize(img.size, Image.LANCZOS))
            dd = ImageDraw.Draw(img)
            x, y = v.px(c["lon"], c["lat"])
            dd.ellipse([x - 18, y - 18, x + 18, y + 18], outline=(230, 0, 0), width=7)
            pg.paste(img.convert("RGB"), (px0, py0))
            d.rectangle([px0, py0, px0 + cw, py0 + ch], outline=(0, 0, 0), width=2)
            r = hz[name]
            if name.startswith("土砂"):
                hits = [k for k in HAZ if k.startswith("土砂") and hz[k]["判定"] == "区域にかかる"]
                txt = "土砂災害：" + ("区域にかかる（" + "・".join(h[5:-1] for h in hits) + "）" if hits else hz[name]["判定"])
            else:
                txt = f"{name}：{r['判定']}" + (f" {r['目安']}" if r["目安"] else "")
            for j, ln in enumerate(wrap(txt, font(28), cw, d)[:2]):
                d.text((px0, py0 + ch + 10 + 34 * j), ln, font=font(28), fill=(0, 0, 0))
        y = m + 160 + 2 * (ch + 110) + 10
        notes = [f"出典：「ハザードマップポータルサイト」（https://disaportal.gsi.go.jp/）の洪水浸水想定区域（想定最大規模）・津波浸水想定・"
                 f"高潮浸水想定区域・土砂災害警戒区域を加工して作成（{TODAY}に利用）。{gsi_credit('pale')}",
                 "判定は地図の色から読んだ目安です。「データの配信なし」はその地域のデータがポータルに載っていないという意味で、安全という意味ではありません。",
                 "重要事項説明では、市町村が作成した水害ハザードマップ（洪水・雨水出水・高潮）で物件の位置を示します。市町村の最新のハザードマップで確かめてください。"]
        for ln in sum((wrap(t, font(26), W - 2 * m, d) for t in notes), []):
            d.text((m, y), ln, font=font(26), fill=(70, 70, 70))
            y += 34
        results["ファイル"].append({"種類": "ハザード", "PDF": save_pdf(pg, out("ハザードマップ.pdf")), "用紙": "A4"})

    results["出典"] = [x for x in {gsi_credit("std"), gsi_credit("seamlessphoto"), moj} if x]
    results["注意"].append("国土地理院の地図（基本測量成果）を印刷物に載せるときは、測量法の承認申請が必要な場合がある。"
                         "会社として一度、国土地理院「地図の利用手続」で確かめる（承認が必要なら申請してから社外に出す）。")
    if not found:
        results["注意"].append("筆の場所が特定できていないため、地図の印は大字の代表点。社外に出す前に担当者が場所を直す。")
    with open(out("地図の結果.json"), "w", encoding="utf-8") as f:
        json.dump(results, f, ensure_ascii=False, indent=1)
    return results


def main(argv):
    if len(argv) < 3:
        print(__doc__)
        return 2
    args = argv[1:]
    opts = {}
    for k in ("--name", "--only", "--cache"):
        if k in args:
            i = args.index(k)
            opts[k] = args[i + 1]
            del args[i:i + 2]
    loc = json.load(open(args[0], encoding="utf-8"))
    only = opts["--only"].split(",") if "--only" in opts else None
    r = make(loc, args[1], name=opts.get("--name"), only=only, cache=opts.get("--cache"))
    print(json.dumps({k: r.get(k) for k in ("ファイル", "用途地域", "ハザード", "注意")}, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
