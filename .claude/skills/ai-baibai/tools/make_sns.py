#!/usr/bin/env python3
"""SNS投稿の素材（画像・縦動画）と投稿パックを作る道具。SNS AIが使う。

使い方:
  python3 make_sns.py 入力.json 出力フォルダ
  （引数なしで動かすと入力の例 EXAMPLE が出る）

作るもの（出力フォルダ）:
  画像/instagram_feed_01.jpg …   1080×1350（Instagram・Facebook のフィード。1枚目は表紙。複数枚投稿＝カルーセル）
  画像/story_01.jpg …            1080×1920（ストーリーズ・リール・TikTok・YouTubeショートの表紙）
  画像/x_01.jpg …                1600×900（X）
  画像/line_01.jpg …             1040×1040（LINE公式アカウント）
  動画/slideshow_1080x1920.mp4   写真のスライドショー（縦。リール・TikTok・YouTubeショート・ストーリーズ）
  投稿パック.md                  SNSごとの投稿文・ハッシュタグ・最初のコメント・代替テキスト・予約の案・使うファイル
  投稿ボード.html                ブラウザで開き、SNSごとに「文章をコピー」「投稿画面を開く」を押すだけにした画面
  表示チェック.json              必ず書くこと（価格・所在・取引態様・会社名・免許番号）、禁止用語、文字数、加工写真の表示の点検結果

写真は「家具を消した写真」（加工）を使うときは、写真ごとに "加工": true を付ける。画像の上に「家具を消した加工写真です」と入る。
文章（投稿文・ハッシュタグ）は SNS AI が書いて入力に入れる。この道具は形をそろえて点検する。
動画には ffmpeg を使う。
"""
import html
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

from PIL import Image, ImageDraw, ImageFilter, ImageOps

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from make_maps import font  # noqa: E402  日本語のフォント探しを使い回す

SIZES = {"instagram_feed": (1080, 1350), "story": (1080, 1920), "x": (1600, 900), "line": (1040, 1040)}
LIMITS = {"Instagram": 2200, "Facebook": 5000, "TikTok": 2200, "YouTubeショート（説明）": 5000, "YouTubeショート（題名）": 100,
          "X": 140, "LINE": 500}
POST_URLS = {
    "Instagram・Facebook（Meta Business Suite）": "https://business.facebook.com/latest/composer",
    "TikTok": "https://www.tiktok.com/upload",
    "YouTubeショート": "https://studio.youtube.com/",
    "X": "https://x.com/compose/post",
    "LINE公式アカウント": "https://manager.line.biz/",
}
# 不動産の表示に関する公正競争規約で、根拠なしに使えない言葉（主なもの）
BANNED = ["完全", "完ぺき", "完璧", "絶対", "万全", "日本一", "日本初", "業界一", "超", "当社だけ", "当社以外", "抜群", "特選", "厳選",
          "最高", "最高級", "最上", "最上級", "最安", "最安値", "格安", "掘出", "掘り出し", "土地値", "破格", "投売り", "投げ売り", "激安",
          "バーゲン", "安値", "No.1", "ナンバーワン", "一流", "買い得", "お買い得"]
REQUIRED = ["価格", "所在", "取引態様", "会社名", "免許番号"]

EXAMPLE = {
    "物件名": "（例）石垣市○○の土地（約100坪）",
    "種別": "土地",
    "見出し": "石垣市○○ 約100坪の土地",
    "価格": "3,000万円",
    "所在": "沖縄県石垣市字○○",
    "面積": "土地 330.00㎡（99.82坪）",
    "交通・周辺": "",
    "ポイント": ["（物件の良いところ1）", "（物件の良いところ2）", "（物件の良いところ3）"],
    "取引態様": "媒介",
    "会社": {"名前": "株式会社大央ハウジング", "免許": "沖縄県知事（9）第2427号", "店舗": "石垣支店", "電話": "0980-84-2300",
           "URL": ""},
    "写真": [
        {"file": "写真/01.jpg", "説明": "現地（南側から）", "加工": False},
    ],
    "投稿文": {
        "Instagram": "（SNS AI が書く）",
        "Facebook": "（SNS AI が書く）",
        "TikTok": "（SNS AI が書く）",
        "YouTubeショート（題名）": "（SNS AI が書く）",
        "YouTubeショート（説明）": "（SNS AI が書く）",
        "X": "（SNS AI が書く）",
        "LINE": "（SNS AI が書く）",
    },
    "ハッシュタグ": ["#石垣島", "#石垣市", "#土地", "#売地", "#沖縄不動産", "#大央ハウジング"],
    "最初のコメント": "詳しい資料はプロフィールのリンク、またはお電話でお問い合わせください。",
    "予約の案": "",
    "動画": {"1枚の秒数": 3.0, "音楽": None},
}


# ---------------------------------------------------------------- 画像
def cover_fit(img, size):
    """写真を枠いっぱいに（はみ出しは切る）。"""
    return ImageOps.fit(img, size, Image.LANCZOS, centering=(0.5, 0.5))


def contain_on_blur(img, size):
    """写真を切らずに収め、余白はぼかした同じ写真で埋める（縦長の枠に横長の写真を置くとき）。"""
    bg = cover_fit(img, size).filter(ImageFilter.GaussianBlur(40))
    bg = Image.blend(bg, Image.new("RGB", size, (0, 0, 0)), 0.25)
    fg = ImageOps.contain(img, size, Image.LANCZOS)
    bg.paste(fg, ((size[0] - fg.width) // 2, (size[1] - fg.height) // 2))
    return bg


def text_box(draw, xy, text, size, fill=(255, 255, 255), bg=(0, 0, 0, 150), pad=18, bold=True, anchor="la", maxw=None):
    f = font(size, bold)
    lines = wrap(text, f, maxw, draw) if maxw else [text]
    lh = int(size * 1.3)
    w = max(draw.textlength(l, font=f) for l in lines)
    x, y = xy
    if anchor == "ma":
        x = x - w / 2
    draw.rectangle([x - pad, y - pad, x + w + pad, y + lh * len(lines) + pad * 0.6], fill=bg)
    for i, l in enumerate(lines):
        draw.text((x, y + i * lh), l, font=f, fill=fill)
    return y + lh * len(lines) + pad


def wrap(text, f, width, draw):
    out, cur = [], ""
    for ch in text:
        if draw.textlength(cur + ch, font=f) > width:
            out.append(cur); cur = ch
        else:
            cur += ch
    if cur:
        out.append(cur)
    return out


def badge(draw, W, H, text="家具を消した加工写真です"):
    f = font(max(22, W // 40), True)
    w = draw.textlength(text, font=f)
    pad = W // 60
    draw.rectangle([W - w - 3 * pad, pad, W - pad, pad + f.size + 2 * pad // 1.2], fill=(255, 255, 255, 220))
    draw.text((W - w - 2 * pad, pad + pad // 2), text, font=f, fill=(180, 0, 0))


def footer(draw, W, H, inp):
    c = inp["会社"]
    t = f"{c['名前']} {c.get('店舗', '')}　{c['免許']}　取引態様：{inp['取引態様']}"
    f = font(max(18, W // 48))
    draw.rectangle([0, H - f.size * 2.2, W, H], fill=(10, 30, 70, 230))
    draw.text((W / 2, H - f.size * 1.1), t, font=f, fill=(255, 255, 255), anchor="mm")


def make_images(inp, base, outdir):
    os.makedirs(os.path.join(outdir, "画像"), exist_ok=True)
    photos = []
    for p in inp["写真"]:
        path = p["file"] if os.path.isabs(p["file"]) else os.path.join(base, p["file"])
        photos.append((Image.open(path).convert("RGB"), p))
    made = {k: [] for k in SIZES}
    for kind, size in SIZES.items():
        W, H = size
        for i, (img, p) in enumerate(photos, 1):
            canvas = contain_on_blur(img, size) if (kind == "story" or (img.width > img.height and kind == "instagram_feed")) else cover_fit(img, size)
            d = ImageDraw.Draw(canvas, "RGBA")
            if p.get("加工"):
                badge(d, W, H)
            if i == 1:
                # 表紙：見出し・価格・ポイント
                y = int(H * (0.08 if kind != "x" else 0.10))
                y = text_box(d, (W * 0.06, y), inp["見出し"], max(40, W // 18), maxw=W * 0.86)
                y = text_box(d, (W * 0.06, y + 10), f"価格 {inp['価格']}", max(48, W // 14), fill=(255, 230, 120), maxw=W * 0.86)
                if kind in ("instagram_feed", "story"):
                    for pt in inp.get("ポイント", [])[:3]:
                        y = text_box(d, (W * 0.06, y + 6), "・" + pt, max(30, W // 30), bold=False, maxw=W * 0.86)
            if p.get("説明"):
                text_box(d, (W * 0.06, H - max(18, W // 48) * 2.2 - max(30, W // 30) * 2.2), p["説明"], max(28, W // 32), bold=False)
            footer(d, W, H, inp)
            fn = os.path.join(outdir, "画像", f"{kind}_{i:02d}.jpg")
            canvas.save(fn, quality=92)
            made[kind].append(fn)
    return made, photos


# ---------------------------------------------------------------- 動画
def make_video(inp, photos, outdir):
    ff = shutil.which("ffmpeg")
    if not ff:
        return None, "ffmpeg がないため動画を作れない（会社のパソコンに ffmpeg を入れる）。"
    os.makedirs(os.path.join(outdir, "動画"), exist_ok=True)
    W, H = SIZES["story"]
    sec = float((inp.get("動画") or {}).get("1枚の秒数", 3.0))
    fade = 0.5
    tmp = tempfile.mkdtemp(prefix="sns_")
    slides = []
    # 写真のスライド（写真だけ。文字は別の透明な画像で重ねる）
    for i, (img, p) in enumerate(photos, 1):
        bg = contain_on_blur(img, (W, H))
        fn = os.path.join(tmp, f"bg{i:02d}.png"); bg.save(fn)
        ov = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        d = ImageDraw.Draw(ov, "RGBA")
        if p.get("加工"):
            badge(d, W, H)
        if i == 1:
            y = text_box(d, (W * 0.06, H * 0.10), inp["見出し"], 60, maxw=W * 0.86)
            text_box(d, (W * 0.06, y + 10), f"価格 {inp['価格']}", 72, fill=(255, 230, 120), maxw=W * 0.86)
        if p.get("説明"):
            text_box(d, (W * 0.06, H * 0.80), p["説明"], 44, bold=False)
        footer(d, W, H, inp)
        on = os.path.join(tmp, f"ov{i:02d}.png"); ov.save(on)
        slides.append((fn, on))
    # 最後のカード（問い合わせ先）
    end = Image.new("RGB", (W, H), (10, 30, 70))
    d = ImageDraw.Draw(end)
    c = inp["会社"]
    lines = [(inp["物件名"], 52, True), (f"価格 {inp['価格']}", 64, True), ("", 30, False), ("お問い合わせ", 44, True),
             (c["名前"] + " " + c.get("店舗", ""), 44, False), (c.get("電話", ""), 60, True), (c["免許"], 32, False),
             (f"取引態様：{inp['取引態様']}", 32, False)]
    y = H * 0.25
    for t, s, b in lines:
        for ln in wrap(t, font(s, b), W * 0.85, d) or [""]:
            d.text((W / 2, y), ln, font=font(s, b), fill=(255, 255, 255), anchor="ma")
            y += s * 1.5
    fn = os.path.join(tmp, "end.png"); end.save(fn)
    on = os.path.join(tmp, "end_ov.png"); Image.new("RGBA", (W, H), (0, 0, 0, 0)).save(on)
    slides.append((fn, on))

    args = [ff, "-y", "-loglevel", "error"]
    for bg, ov in slides:
        args += ["-loop", "1", "-t", f"{sec + fade:.2f}", "-i", bg]
    for bg, ov in slides:
        args += ["-loop", "1", "-t", f"{sec + fade:.2f}", "-i", ov]
    n = len(slides)
    frames = int((sec + fade) * 30)
    fc = []
    for i in range(n):
        zoom = "zoompan=z='min(zoom+0.0006,1.06)':x='iw/2-(iw/zoom/2)':y='ih/2-(ih/zoom/2)'" if i < n - 1 else "zoompan=z=1"
        fc.append(f"[{i}:v]scale={W * 2}:{H * 2},{zoom}:d={frames}:s={W}x{H}:fps=30,setsar=1[z{i}]")
        fc.append(f"[z{i}][{n + i}:v]overlay=0:0,format=yuv420p[s{i}]")
    prev = "s0"
    for i in range(1, n):
        off = i * sec
        fc.append(f"[{prev}][s{i}]xfade=transition=fade:duration={fade}:offset={off:.2f}[x{i}]")
        prev = f"x{i}"
    total = n * sec + fade
    music = (inp.get("動画") or {}).get("音楽")
    if music and os.path.exists(music):
        args += ["-i", music]
        audio = ["-map", f"{2 * n}:a", "-af", f"afade=t=out:st={total - 1.5:.2f}:d=1.5", "-shortest"]
    else:
        args += ["-f", "lavfi", "-t", f"{total:.2f}", "-i", "anullsrc=r=44100:cl=stereo"]
        audio = ["-map", f"{2 * n}:a", "-shortest"]
    out = os.path.join(outdir, "動画", "slideshow_1080x1920.mp4")
    args += ["-filter_complex", ";".join(fc), "-map", f"[{prev}]"] + audio + [
        "-c:v", "libx264", "-preset", "medium", "-crf", "20", "-pix_fmt", "yuv420p", "-r", "30",
        "-c:a", "aac", "-b:a", "128k", "-movflags", "+faststart", out]
    r = subprocess.run(args, capture_output=True, text=True)
    shutil.rmtree(tmp, ignore_errors=True)
    if r.returncode != 0:
        return None, "動画を作れなかった：" + r.stderr[-500:]
    return out, f"{total:.1f}秒"


# ---------------------------------------------------------------- 文章の点検
def x_weight(s):
    """Xの文字数（全角は2、半角は1。上限280＝全角140字）。"""
    return sum(1 if ord(c) < 0x1100 else 2 for c in s)


def check(inp):
    res = {"必ず書くこと": {}, "禁止用語": {}, "文字数": {}, "加工写真": {}, "そのほか": []}
    texts = inp.get("投稿文", {})
    tags = " ".join(inp.get("ハッシュタグ", []))
    c = inp["会社"]
    for name, t in texts.items():
        body = t
        miss = []
        if "題名" in name:  # 題名は説明文とセットで見る。ここでは禁止用語と文字数だけ
            res["必ず書くこと"][name] = "OK（説明文で見る）"
            res["禁止用語"][name] = [w for w in BANNED if w in body] or "OK"
            res["文字数"][name] = {"文字数": len(body), "上限": LIMITS[name], "判定": "OK" if len(body) <= LIMITS[name] else "超えている"}
            res["加工写真"][name] = "OK（説明文で見る）"
            continue
        if inp["価格"].replace(",", "") not in body.replace(",", ""):
            miss.append("価格")
        if not any(k in body for k in (inp["所在"], inp["所在"].replace("沖縄県", ""), re.sub(r"^.*?[市町村]", "", inp["所在"]))):
            miss.append("所在（町名まで）")
        if "題名" not in name:
            if inp["取引態様"] not in body:
                miss.append("取引態様")
            if c["名前"].replace("株式会社", "") not in body:
                miss.append("会社名")
            if c["免許"].replace("（", "(").replace("）", ")") not in body.replace("（", "(").replace("）", ")") and name not in ("X",):
                miss.append("免許番号")
        res["必ず書くこと"][name] = miss or "OK"
        bad = [w for w in BANNED if w in body]
        res["禁止用語"][name] = bad or "OK"
        n = x_weight(body + " " + tags) if name == "X" else len(body) + (len(tags) + 1 if "題名" not in name else 0)
        lim = LIMITS.get(name)
        res["文字数"][name] = {"文字数": n if name != "X" else f"{n}（Xの数え方。上限280）", "上限": lim if name != "X" else 280,
                            "判定": "OK" if (lim is None or n <= (280 if name == "X" else lim)) else "超えている"}
        if any(p.get("加工") for p in inp["写真"]) and "加工" not in body:
            res["加工写真"][name] = "本文に「家具を消した加工写真を含みます」を入れる"
        else:
            res["加工写真"][name] = "OK"
    if len(inp.get("ハッシュタグ", [])) > 30:
        res["そのほか"].append("Instagram のハッシュタグは30個まで")
    if "X" in texts and any(v != "OK" for v in [res["必ず書くこと"]["X"]]):
        res["そのほか"].append("X は文字数が少ないため、免許番号などは画像（下の帯）に入れ、本文は価格・所在・取引態様・会社名を優先")
    res["そのほか"].append("投稿は、媒介契約と売主様のSNS掲載の同意のあと・水面下の期間が終わってから（判断基準 K1）")
    res["そのほか"].append("成約・取下げの日に投稿を直すか消す（判断基準 K5）")
    return res


# ---------------------------------------------------------------- 投稿パック・ボード
PLATFORMS = [
    ("Instagram・Facebook（Meta Business Suite）", ["Instagram", "Facebook"], ["instagram_feed", "story"], True),
    ("TikTok", ["TikTok"], ["story"], True),
    ("YouTubeショート", ["YouTubeショート（題名）", "YouTubeショート（説明）"], ["story"], True),
    ("X", ["X"], ["x"], False),
    ("LINE公式アカウント", ["LINE"], ["line"], False),
]


def pack(inp, outdir, images, video, chk):
    tags = " ".join(inp.get("ハッシュタグ", []))
    L = [f"# SNS投稿パック（{inp['物件名']}）", "",
         "投稿は担当者が行う。下の順に、ファイルをアップロードして文章を貼り、予約（または投稿）する。",
         "投稿の前に：媒介契約・売主様のSNS掲載の同意・水面下の期間の終了・監査AIの表示チェック（表示チェック.json）を確かめる。", ""]
    for title, keys, kinds, vid in PLATFORMS:
        L += [f"## {title}", "", f"投稿画面：{POST_URLS[title]}", ""]
        files = []
        for k in kinds:
            files += [os.path.relpath(f, outdir) for f in images.get(k, [])]
        if vid and video:
            files.append(os.path.relpath(video, outdir))
        L.append("使うファイル：" + "、".join(files))
        for k in keys:
            t = inp.get("投稿文", {}).get(k, "")
            add_tags = "題名" not in k
            L += ["", f"### {k}", "", "```", t + (("\n\n" + tags) if add_tags and tags else ""), "```"]
        if title.startswith("Instagram"):
            L += ["", "最初のコメント：", "```", inp.get("最初のコメント", ""), "```"]
            L += ["", "代替テキスト（画像の説明）："]
            for i, p in enumerate(inp["写真"], 1):
                L.append(f"- {i}枚目：{inp['物件名']}の{p.get('説明', '写真')}" + ("（家具を消した加工写真）" if p.get("加工") else ""))
        L.append("")
    L += ["## 予約の案", "", inp.get("予約の案") or "（SNS AI が、反響の多い曜日・時間帯の案を書く。例：平日の昼12時台・夜20〜21時台、土日の朝）", ""]
    with open(os.path.join(outdir, "投稿パック.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(L))

    # 投稿ボード（HTML）：文章のコピーと投稿画面へのリンク
    cards = []
    for title, keys, kinds, vid in PLATFORMS:
        imgs = "".join(f'<img src="{html.escape(os.path.relpath(f, outdir))}" alt="">' for k in kinds for f in images.get(k, [])[:4])
        vids = f'<video src="{html.escape(os.path.relpath(video, outdir))}" controls muted playsinline></video>' if (vid and video) else ""
        texts = ""
        for k in keys:
            t = inp.get("投稿文", {}).get(k, "") + (("\n\n" + tags) if "題名" not in k and tags else "")
            cid = f"t{abs(hash(title + k)) % 10**8}"
            texts += (f'<div class="txt"><div class="lbl">{html.escape(k)}</div><textarea id="{cid}" readonly>{html.escape(t)}</textarea>'
                      f'<button onclick="cp(\'{cid}\', this)">文章をコピー</button></div>')
        if title.startswith("Instagram"):
            cid = "first_comment"
            texts += (f'<div class="txt"><div class="lbl">最初のコメント</div><textarea id="{cid}" readonly>{html.escape(inp.get("最初のコメント", ""))}</textarea>'
                      f'<button onclick="cp(\'{cid}\', this)">コピー</button></div>')
        cards.append(f'<section><h2>{html.escape(title)}</h2><div class="media">{vids}{imgs}</div>{texts}'
                     f'<a class="go" href="{POST_URLS[title]}" target="_blank" rel="noopener">投稿画面を開く</a></section>')
    ok_all = all(str(v).startswith("OK") for v in chk["必ず書くこと"].values()) and all(v == "OK" for v in chk["禁止用語"].values())
    warn = "" if ok_all else '<p class="warn">表示チェックに直すところがあります（表示チェック.json）。直してから投稿してください。</p>'
    page = f"""<!doctype html><html lang="ja"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>SNS投稿ボード</title><style>
:root{{--bg:#f6f7f9;--fg:#1b1f24;--card:#fff;--line:#d9dde3;--accent:#0a3a7a}}
@media (prefers-color-scheme:dark){{:root{{--bg:#15181c;--fg:#e8eaed;--card:#1f2328;--line:#353a40;--accent:#8ab4f8}}}}
body{{margin:0;padding:16px;background:var(--bg);color:var(--fg);font-family:system-ui,"Hiragino Sans","Yu Gothic",sans-serif}}
h1{{font-size:20px}} section{{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px;margin:14px 0}}
h2{{font-size:17px;margin:0 0 8px}} .media{{display:flex;gap:8px;overflow-x:auto}} .media img,.media video{{height:180px;border-radius:6px}}
.txt{{margin-top:10px}} .lbl{{font-size:13px;opacity:.8}} textarea{{width:100%;box-sizing:border-box;min-height:110px;font:inherit;background:transparent;color:inherit;border:1px solid var(--line);border-radius:6px;padding:8px}}
button,.go{{display:inline-block;margin-top:6px;padding:8px 14px;border-radius:6px;border:0;background:var(--accent);color:#fff;text-decoration:none;font-size:14px;cursor:pointer}}
.warn{{background:#fde8e8;color:#8a1111;padding:10px;border-radius:6px}}
</style></head><body><h1>SNS投稿ボード：{html.escape(inp['物件名'])}</h1>
<p>手順：①投稿画面を開く ②ファイル（このフォルダの 画像・動画）をアップロード ③「文章をコピー」して貼る ④予約・投稿。投稿の前に、売主様の同意と表示チェックを確かめる。</p>{warn}
{''.join(cards)}
<script>function cp(id,b){{const t=document.getElementById(id);t.select();(navigator.clipboard?navigator.clipboard.writeText(t.value):Promise.reject()).catch(()=>document.execCommand('copy'));b.textContent='コピーしました';setTimeout(()=>b.textContent='文章をコピー',1500)}}</script>
</body></html>"""
    with open(os.path.join(outdir, "投稿ボード.html"), "w", encoding="utf-8") as f:
        f.write(page)


def main(argv):
    if len(argv) < 3:
        print(__doc__)
        print("EXAMPLE =", json.dumps(EXAMPLE, ensure_ascii=False, indent=1))
        return 2
    inp = json.load(open(argv[1], encoding="utf-8"))
    base = os.path.dirname(os.path.abspath(argv[1]))
    outdir = argv[2]
    os.makedirs(outdir, exist_ok=True)
    images, photos = make_images(inp, base, outdir)
    video, vnote = make_video(inp, photos, outdir)
    chk = check(inp)
    with open(os.path.join(outdir, "表示チェック.json"), "w", encoding="utf-8") as f:
        json.dump(chk, f, ensure_ascii=False, indent=1)
    pack(inp, outdir, images, video, chk)
    print(json.dumps({"画像": {k: len(v) for k, v in images.items()}, "動画": video, "動画の長さ・注意": vnote,
                      "必ず書くこと": chk["必ず書くこと"], "禁止用語": chk["禁止用語"],
                      "文字数": {k: v["判定"] for k, v in chk["文字数"].items()}, "加工写真": chk["加工写真"]},
                     ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
