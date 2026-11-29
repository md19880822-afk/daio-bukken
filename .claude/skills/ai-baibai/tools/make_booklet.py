#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
査定書の冊子（製本用PDF）を組み立てる道具。

構成表（JSON）に書いた順番で、Excel・Word・PDF・写真を1つのPDFにまとめる。
- A4はA4のまま。A3（地図・公図・航空写真など）はA3のまま残し、「A3折り込みページ」の一覧を出す。
- Excel・Word は LibreOffice（soffice）でPDFにしてから入れる。
- 写真（JPG・PNG）はA4に収まるように置く（1ページに1枚、または2枚）。
- 表紙・目次・仕切り・ページ番号は、構成表の options で付けるかどうかを選ぶ。
- 必須の資料が見つからないときは止めずに「足りない資料」の一覧に入れる（冊子は下書きとして作る）。

会社のノウハウ（順番・資料の名前）はこのファイルに書かない。構成表は SharePoint の
90_AI売買部/06_案件のひな形/冊子の構成表（ひな形）.json を案件ごとにコピーして使う。

使い方:
  python3 make_booklet.py 構成表.json 出力.pdf
構成表の例は、このファイルの末尾の EXAMPLE を参照。
"""
import fnmatch
import glob
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

from pypdf import PdfReader, PdfWriter, Transformation
from pypdf.generic import RectangleObject
from reportlab.lib.pagesizes import A4, A3, landscape
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from PIL import Image, ImageOps

A4W, A4H = A4          # 595.3 x 841.9 pt
A3W, A3H = A3          # 841.9 x 1190.6 pt
TOL = 25               # 用紙の大きさの判定のゆとり（pt）
IMG_EXT = {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tif", ".tiff", ".webp", ".heic"}
OFFICE_EXT = {".xlsx", ".xls", ".xlsm", ".docx", ".doc", ".pptx", ".ppt", ".odt", ".ods"}

# ---------------------------------------------------------------- 日本語フォント
FONT = None


def font():
    global FONT
    if FONT:
        return FONT
    for path in ("/usr/share/fonts/opentype/ipafont-gothic/ipagp.ttf", "/usr/share/fonts/opentype/ipafont-gothic/ipag.ttf",
                 "/usr/share/fonts/truetype/fonts-japanese-gothic.ttf", "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
                 "C:/Windows/Fonts/YuGothM.ttc", "C:/Windows/Fonts/msgothic.ttc", "/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc"):
        if os.path.exists(path):
            try:
                pdfmetrics.registerFont(TTFont("JP", path, subfontIndex=0))
                FONT = "JP"
                return FONT
            except Exception:
                pass
    pdfmetrics.registerFont(UnicodeCIDFont("HeiseiKakuGo-W5"))
    FONT = "HeiseiKakuGo-W5"
    return FONT


# ---------------------------------------------------------------- 部品
def size_kind(w, h):
    """ページの大きさを A4 / A3 / その他 に分ける（縦横どちらでも）"""
    s, l = sorted((float(w), float(h)))
    if abs(s - A4W) < TOL and abs(l - A4H) < TOL:
        return "A4"
    if abs(s - A3W) < TOL and abs(l - A3H) < TOL:
        return "A3"
    return "other"


def office_to_pdf(path, workdir):
    """Excel・Word を PDF にする（LibreOffice）"""
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        raise RuntimeError("LibreOffice（soffice）が見つからないため、Excel・Wordを入れられません: " + os.path.basename(path))
    out = os.path.join(workdir, "conv")
    os.makedirs(out, exist_ok=True)
    subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", out, path], check=True,
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
    pdf = os.path.join(out, os.path.splitext(os.path.basename(path))[0] + ".pdf")
    if not os.path.exists(pdf):
        raise RuntimeError("PDFにできませんでした: " + os.path.basename(path))
    return pdf


def _sheet_names(xml):
    return re.findall(r'<sheet\b[^>]*\bname="([^"]*)"', xml)


def visible_sheets(path, workdir):
    """ブックの中で、隠されていないシートの名前（そのまま一致させるため [ ] などを逃がす）"""
    src = path
    if os.path.splitext(path)[1].lower() in (".xls", ".ods"):
        exe = shutil.which("soffice") or shutil.which("libreoffice")
        out = os.path.join(workdir, "xlsx")
        os.makedirs(out, exist_ok=True)
        subprocess.run([exe, "--headless", "--convert-to", "xlsx", "--outdir", out, path], check=True,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
        src = os.path.join(out, os.path.splitext(os.path.basename(path))[0] + ".xlsx")
    with zipfile.ZipFile(src) as z:
        xml = z.read("xl/workbook.xml").decode("utf-8")
    names = []
    for tag in re.findall(r"<sheet\b[^>]*/>", xml):
        st = re.search(r'\bstate="([^"]*)"', tag)
        if st and st.group(1) in ("hidden", "veryHidden"):
            continue
        names.append(re.sub(r"([\[\]*?])", r"[\1]", re.search(r'\bname="([^"]*)"', tag).group(1)))
    return names


def excel_sheets_to_pdf(path, patterns, workdir):
    """Excel のうち、patterns（例：["*査定書*"]）に合うシートだけを PDF にする。
    ほかのシート（社内用の注意点・隠しシートなど）は非表示にしてから変換する。元のファイルは変えない。"""
    ext = os.path.splitext(path)[1].lower()
    src = path
    if ext in (".xls", ".ods"):  # 古い形式は一度 xlsx にする
        exe = shutil.which("soffice") or shutil.which("libreoffice")
        out = os.path.join(workdir, "xlsx")
        os.makedirs(out, exist_ok=True)
        subprocess.run([exe, "--headless", "--convert-to", "xlsx", "--outdir", out, path], check=True,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
        src = os.path.join(out, os.path.splitext(os.path.basename(path))[0] + ".xlsx")
    zin = zipfile.ZipFile(src)
    wbxml = zin.read("xl/workbook.xml").decode("utf-8")
    names = _sheet_names(wbxml)
    keep = [n for n in names if any(fnmatch.fnmatch(n, p) for p in patterns)]
    if not keep:
        zin.close()
        return None  # このブックには該当のシートがない（例：計算用紙のない様式）

    def fix(m):
        tag = re.sub(r'\sstate="[^"]*"', "", m.group(0))
        name = re.search(r'\bname="([^"]*)"', tag).group(1)
        return tag.replace("<sheet ", '<sheet state="%s" ' % ("visible" if name in keep else "hidden"), 1)

    wbxml = re.sub(r"<sheet\b[^>]*/>", fix, wbxml)
    # 印刷範囲（Print_Area）が決めてあるシートは、隠しても印刷されるため、隠すシートの印刷範囲を外す
    hidden_idx = {str(i) for i, n in enumerate(names) if n not in keep}

    def drop_print_area(m):
        tag = m.group(0)
        lid = re.search(r'\blocalSheetId="(\d+)"', tag)
        if "_xlnm.Print_Area" in tag or "_xlnm.Print_Titles" in tag:
            if lid and lid.group(1) in hidden_idx:
                return ""
        return tag

    wbxml = re.sub(r"<definedName\b[^>]*>.*?</definedName>", drop_print_area, wbxml, flags=re.S)
    wbxml = re.sub(r"<definedNames>\s*</definedNames>", "", wbxml)
    first = names.index(keep[0])
    wbxml = re.sub(r'activeTab="\d+"', f'activeTab="{first}"', wbxml)
    wbxml = re.sub(r'firstSheet="\d+"', f'firstSheet="{first}"', wbxml)
    tmp = os.path.join(workdir, f"sheets_{abs(hash((path, tuple(patterns))))}.xlsx")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            data = wbxml.encode("utf-8") if it.filename == "xl/workbook.xml" else zin.read(it.filename)
            zout.writestr(it, data)
    zin.close()
    return office_to_pdf(tmp, workdir)


def images_to_pdf(paths, per_page, size, caption=None):
    """写真を A4（または A3 横）のページに並べる。per_page=1 か 2"""
    buf = io.BytesIO()
    if size == "A3":
        pw, ph = landscape(A3)
    else:
        pw, ph = A4
    c = canvas.Canvas(buf, pagesize=(pw, ph))
    f = font()
    margin = 28
    slots = []
    if per_page == 2 and size != "A3":
        hh = (ph - margin * 3 - 20) / 2
        slots = [(margin, ph - margin - 20 - hh, pw - 2 * margin, hh), (margin, margin, pw - 2 * margin, hh)]
    else:
        slots = [(margin, margin, pw - 2 * margin, ph - 2 * margin - 20)]
    for i in range(0, len(paths), len(slots)):
        if caption:
            c.setFont(f, 11)
            c.drawString(margin, ph - margin - 6, caption)
        for (x, y, w, h), p in zip(slots, paths[i:i + len(slots)]):
            im = ImageOps.exif_transpose(Image.open(p)).convert("RGB")
            iw, ih = im.size
            r = min(w / iw, h / ih)
            dw, dh = iw * r, ih * r
            tmp = io.BytesIO()
            im.save(tmp, "JPEG", quality=85)
            tmp.seek(0)
            from reportlab.lib.utils import ImageReader
            c.drawImage(ImageReader(tmp), x + (w - dw) / 2, y + (h - dh) / 2, dw, dh)
        c.showPage()
    c.save()
    buf.seek(0)
    return PdfReader(buf)


def fit_page(page, target):
    """ページを target（"A4" か "A3"）の大きさに合わせる（縦横の向きはそのまま）"""
    w, h = float(page.mediabox.width), float(page.mediabox.height)
    if target == "A3":
        tw, th = (A3W, A3H) if h >= w else (A3H, A3W)
    else:
        tw, th = (A4W, A4H) if h >= w else (A4H, A4W)
    r = min(tw / w, th / h)
    page.add_transformation(Transformation().translate(-float(page.mediabox.left), -float(page.mediabox.bottom))
                            .scale(r, r).translate((tw - w * r) / 2, (th - h * r) / 2))
    page.mediabox = RectangleObject([0, 0, tw, th])
    page.cropbox = RectangleObject([0, 0, tw, th])
    return page


def text_page(lines, title=None, size=A4):
    """表紙・仕切り・目次などの文字だけのページ"""
    buf = io.BytesIO()
    pw, ph = size
    c = canvas.Canvas(buf, pagesize=size)
    f = font()
    y = ph - 120
    if title:
        c.setFont(f, 26)
        c.drawCentredString(pw / 2, ph * 0.62, title)
        y = ph * 0.62 - 60
    for ln in lines:
        if isinstance(ln, tuple):
            txt, fs, align = ln
        else:
            txt, fs, align = ln, 12, "center"
        c.setFont(f, fs)
        if align == "center":
            c.drawCentredString(pw / 2, y, txt)
        elif align == "right":
            c.drawRightString(pw - 70, y, txt)
        else:
            c.drawString(70, y, txt)
        y -= fs * 1.9
    c.showPage()
    c.save()
    buf.seek(0)
    return PdfReader(buf).pages[0]


def toc_page(entries, title="目次"):
    """目次：資料の名前（左）とページ（右）を点線でつなぐ"""
    buf = io.BytesIO()
    pw, ph = A4
    c = canvas.Canvas(buf, pagesize=A4)
    f = font()
    c.setFont(f, 22)
    c.drawCentredString(pw / 2, ph - 110, title)
    y = ph - 170
    left, right = 80, pw - 80
    for i, (name, page) in enumerate(entries, 1):
        label = f"{i}．{name}"
        c.setFont(f, 12)
        c.drawString(left, y, label)
        c.drawRightString(right, y, str(page))
        lw = pdfmetrics.stringWidth(label, f, 12)
        pw_ = pdfmetrics.stringWidth(str(page), f, 12)
        c.setDash(1, 3)
        c.line(left + lw + 6, y + 3, right - pw_ - 6, y + 3)
        c.setDash()
        y -= 26
    c.showPage()
    c.save()
    buf.seek(0)
    return PdfReader(buf).pages[0]


def stamp_number(page, n, total):
    w, h = float(page.mediabox.width), float(page.mediabox.height)
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(w, h))
    c.setFont(font(), 9)
    c.drawCentredString(w / 2, 16, f"- {n} / {total} -")
    c.save()
    buf.seek(0)
    page.merge_page(PdfReader(buf).pages[0])


# ---------------------------------------------------------------- 本体
def _resolve(patterns, base):
    files = []
    for f in patterns:
        p = f if os.path.isabs(f) else os.path.join(base, f)
        if any(ch in f for ch in "*?["):  # パターン（例：写真/*.jpg）
            hit = sorted(glob.glob(p))
            files.extend(h for h in hit if os.path.isfile(h) and h not in files)
        elif os.path.exists(p) and p not in files:
            files.append(p)
    return files


def build(spec_path, out_path):
    spec = json.load(open(spec_path, encoding="utf-8"))
    base = spec.get("base_dir") or os.path.dirname(os.path.abspath(spec_path))
    opt = {"cover": True, "toc": False, "dividers": False, "page_numbers": False}
    opt.update(spec.get("options", {}))
    work = tempfile.mkdtemp(prefix="booklet_")
    missing, a3_pages, notes = [], [], []
    sections = []  # (name, [pages])

    for sec in spec["sections"]:
        name = sec["name"]
        target = sec.get("size", "auto")
        files = _resolve(sec.get("files", []), base)
        for f in sec.get("files", []):
            if not any(ch in f for ch in "*?[") and not os.path.exists(f if os.path.isabs(f) else os.path.join(base, f)) \
                    and sec.get("required", False) and not sec.get("fallback_files"):
                notes.append(f"見つからないファイル：{name}／{f}")
        if not files and sec.get("fallback_files"):
            # 人が入れた資料がないときだけ、AIが作った資料（地図など）を使う
            files = _resolve(sec["fallback_files"], base)
            if files:
                target = sec.get("fallback_size", target)
                notes.append(f"{name}：担当者の資料がないため、AIが作った資料を入れました（{', '.join(os.path.basename(f) for f in files)}）。"
                             "社外に出す前に、担当者が中身と出典の表示を確かめる。")
        if not files:
            if sec.get("required", False):
                missing.append(f"{name}" + (f"（{sec['how']}）" if sec.get("how") else ""))
            continue
        pages = []
        imgs = [p for p in files if os.path.splitext(p)[1].lower() in IMG_EXT]
        others = [p for p in files if p not in imgs]
        for p in others:
            ext = os.path.splitext(p)[1].lower()
            try:
                if ext in (".xlsx", ".xlsm", ".xls", ".ods"):
                    # シートの指定がなくても、隠しシート（社内用のメモなど）は入れない
                    pats = sec.get("sheets") or visible_sheets(p, work)
                    pdf = excel_sheets_to_pdf(p, pats, work)
                    if pdf is None:
                        continue
                else:
                    pdf = office_to_pdf(p, work) if ext in OFFICE_EXT else p
                rd = PdfReader(pdf)
                for pg in rd.pages:
                    pages.append(pg)
            except Exception as e:  # 1つ壊れていても冊子は作る
                notes.append(f"入れられなかったファイル：{name}／{os.path.basename(p)}（{e}）")
        if imgs:
            rd = images_to_pdf(imgs, sec.get("photos_per_page", 1), "A3" if target == "A3" else "A4", sec.get("caption"))
            pages.extend(rd.pages)
        fixed = []
        for pg in pages:
            k = size_kind(pg.mediabox.width, pg.mediabox.height)
            want = target if target in ("A4", "A3") else ("A3" if k == "A3" else "A4")
            if k != want:
                pg = fit_page(pg, want)
            fixed.append(pg)
        if not fixed:
            if sec.get("required", False):
                missing.append(f"{name}" + (f"（{sec['how']}）" if sec.get("how") else ""))
            continue
        sections.append((name, fixed))

    # 表紙
    out_pages = []
    if opt.get("cover"):
        cov = spec.get("cover", {})
        if cov.get("file"):
            p = cov["file"] if os.path.isabs(cov["file"]) else os.path.join(base, cov["file"])
            if any(ch in cov["file"] for ch in "*?["):
                hit = sorted(glob.glob(p))
                p = hit[0] if hit else p
            if os.path.exists(p):
                pdf = office_to_pdf(p, work) if os.path.splitext(p)[1].lower() in OFFICE_EXT else p
                out_pages.extend([fit_page(pg, "A4") if size_kind(pg.mediabox.width, pg.mediabox.height) != "A4" else pg
                                  for pg in PdfReader(pdf).pages])
            else:
                notes.append("表紙のファイルが見つからないため、文字だけの表紙にしました")
                cov = {k: v for k, v in cov.items() if k != "file"}
        if not cov.get("file"):
            lines = []
            for k in ("addressee", "property", "date", "company", "staff"):
                if cov.get(k):
                    lines.append((cov[k], 14 if k != "addressee" else 16, "center"))
            out_pages.append(text_page(lines, title=cov.get("title", "価格査定書")))

    # 目次（2回目の通しで正しいページを入れる）
    toc_index = len(out_pages)
    if opt.get("toc"):
        out_pages.append(None)

    starts = []
    for name, pgs in sections:
        if opt.get("dividers"):
            starts.append((name, len(out_pages) + 1))
            out_pages.append(text_page([], title=name))
        else:
            starts.append((name, len(out_pages) + 1))
        out_pages.extend(pgs)

    if opt.get("toc"):
        out_pages[toc_index] = toc_page(starts)

    total = len(out_pages)
    w = PdfWriter()
    for i, pg in enumerate(out_pages, 1):
        if opt.get("page_numbers") and not (i == 1 and opt.get("cover")):
            stamp_number(pg, i, total)
        w.add_page(pg)
        if size_kind(pg.mediabox.width, pg.mediabox.height) == "A3":
            a3_pages.append(i)
    meta_title = spec.get("cover", {}).get("title", "価格査定書") + "（" + spec.get("cover", {}).get("property", "") + "）"
    w.add_metadata({"/Title": meta_title, "/Producer": "AI売買部 冊子の組み立て"})
    with open(out_path, "wb") as fo:
        w.write(fo)

    # A3だけのPDF（折り込み用に別に印刷するとき）
    a3_path = None
    if a3_pages:
        a3_path = os.path.splitext(out_path)[0] + "_A3折り込み.pdf"
        w3 = PdfWriter()
        rd = PdfReader(out_path)
        for i in a3_pages:
            w3.add_page(rd.pages[i - 1])
        with open(a3_path, "wb") as fo:
            w3.write(fo)

    shutil.rmtree(work, ignore_errors=True)
    report = {
        "冊子": out_path,
        "ページ数": total,
        "A3折り込みのページ": a3_pages,
        "A3だけのPDF": a3_path,
        "資料の始まりのページ": [{"資料": n, "ページ": s} for n, s in starts],
        "足りない資料": missing,
        "注意": notes,
        "状態": "下書き（足りない資料あり）" if missing else "そろっています（人の確認のあと印刷）",
    }
    return report


EXAMPLE = {
    "base_dir": "（案件フォルダの場所。空なら構成表のある場所）",
    "options": {"cover": True, "toc": False, "dividers": False, "page_numbers": False},
    "cover": {"title": "土地価格査定書", "addressee": "〇〇 〇〇 様", "property": "石垣市〇〇 土地",
              "date": "2026年12月1日", "company": "株式会社大央ハウジング", "staff": "担当：〇〇"},
    "sections": [
        {"name": "査定書", "files": ["03_査定/査定書（〇〇土地）_261201.xlsx"], "size": "A4", "required": True, "how": "査定AIが作る"},
        {"name": "物件の写真", "files": ["00_お預かり資料/写真/1.jpg", "00_お預かり資料/写真/2.jpg"], "photos_per_page": 2, "required": True, "how": "担当者が撮影"},
        {"name": "航空写真", "files": ["00_お預かり資料/航空写真.pdf"], "size": "A3", "required": True, "how": "担当者が取得"},
    ],
}

if __name__ == "__main__":
    if len(sys.argv) != 3:
        print(__doc__)
        print("構成表の例：")
        print(json.dumps(EXAMPLE, ensure_ascii=False, indent=2))
        sys.exit(1)
    r = build(sys.argv[1], sys.argv[2])
    print(json.dumps(r, ensure_ascii=False, indent=2))
