#!/usr/bin/env python3
"""重要事項説明書・売買契約書の「書式の選定」と「記入の材料」を作る道具。

会社が使う書式は、全宅連（公益社団法人 全国宅地建物取引業協会連合会）の様式 18点
（売買契約書 12点 '24.04 版・重要事項説明書 6点 '26.04 版）。書式の原本と、Word の入力欄に値を入れる道具
（fill_form.py・check_forms.py・00_書式ガイド.md）は、代表の OneDrive の
「02.AI作業場/AIデモ用/AI売却推進室_スターターキット_v1.2/AI売却推進室/04_契約書類の書式/」にある。
この道具は、その手前を受け持つ：AI売買部の調査結果（登記の読み取り・地図の結果）と、契約の条件から、
  1. 書式の選定（書式ガイド 4節の選定表と同じ決め方。選べないときは理由）
  2. 記入の材料（重説・契約書の欄ごとに：値・出典・状態）
  3. 役所・現地・売主に確かめること（照会先ごと）
  4. 数字と日付の点検（残代金・違約金・手付の上限・保全措置・日付の順・印紙税）
を作る。材料は欄の「名前」（例：重説 Ⅰ-4(1)③ 用途地域）で書くので、様式の版が変わっても使える。
Word の書式への入力は、パソコンで fill_form.py を使う（書式ガイド 6節。欄の番号は書式の版ごとに出し直す）。

使い方:
  python3 make_keiyaku_zairyo.py 案件フォルダ 契約の条件.json [--書式 原本のフォルダ] [--出力 フォルダ]
  （引数なしで動かすと、契約の条件の例が出る）

読むもの（案件フォルダ）:
  00_お預かり資料/登記/登記の読み取り.json   … 必須（from_touki.py と同じ形）
  02_調査/地図/地図の結果.json               … あれば（用途地域・ハザードの目安）
  02_調査/場所/土地*_場所.json               … あれば（図上面積の参考）
--書式（原本のフォルダ）を渡すと、18点がそろっているか・様式の版（'26.04 など）が変わっていないかを点検する
（Word の中の文字を読むだけで、書き換えない）。

作るもの（--出力。既定は 案件フォルダ/08_契約/）:
  重説・契約書の材料（物件名）_YYMMDD.md   … 人と担当AIが読む
  重説・契約書の材料（物件名）_YYMMDD.json … 担当AIが fill_form.py の値のファイルを作るときに使う

状態の意味:
  登記       … 登記の読み取りから（登記事項証明書で最後に確かめる）
  合意条件   … 契約の条件.json から（売主・買主の合意を人が確かめたもの）
  会社の情報 … 会社の基本情報から
  計算       … 上の値から計算した
  公開データの目安 … 国の公開データから読んだ目安。重説には役所で確かめた値を書く（このままは書かない）
  要確認     … 資料がない。照会先で確かめてから人が書く（推測で書かない・チェックを入れない）
  人が記入   … 氏名・住所・押印・宅地建物取引士の記名など。AIは書かない
  記入しない … 参考の情報
AIは使わない。個人情報（氏名・住所）は材料に書かない（案件フォルダの登記事項証明書を人が見て書く）。
"""
import datetime as dt
import glob
import json
import os
import re
import sys
import time
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

TODAY = time.strftime("%Y年%m月%d日")
YYMMDD = time.strftime("%y%m%d")

# ---------------------------------------------------------------- 書式（全宅連の様式 18点）
KEIYAKU = ["契約書_一般用_土地", "契約書_一般用_土地建物", "契約書_一般用_区分所有_敷地権", "契約書_一般用_区分所有_非敷地権",
           "契約書_一般用_借地権付建物", "契約書_一般用_定期借地権付建物", "契約書_一般用_定期借地権付区分所有",
           "契約書_業者売主用_土地", "契約書_業者売主用_土地建物", "契約書_業者売主用_区分所有_敷地権",
           "契約書_業者売主用_区分所有_非敷地権", "契約書_業者売主用_借地権付建物"]
JUUSETSU = ["重説_媒介用_土地", "重説_媒介用_土地建物", "重説_媒介用_区分所有",
            "重説_自ら売主用_土地", "重説_自ら売主用_土地建物", "重説_自ら売主用_区分所有"]
# 今の版（2026.12.01 に原本の文字で確かめた）。協会が改訂したら --書式 の点検で知らせる
KNOWN_VERSION = {"契約書": "'24.04", "重説": "'26.04"}
# 契約書の条番号（2026.12.01 に原本の条項で確かめたもの）。「推定」は前後の条から決めたもので、表の条番号で確かめる。
# ここにない書式は、選んだ書式の条項で確かめる（版が変わったら確かめ直す）
ARTICLES = {
    "契約書_一般用_土地建物": {"版": "'24.04", "公租公課": 13, "手付解除": 15, "引渡前の滅失・損傷": 16, "契約違反": 17,
                           "反社会的勢力": 18, "融資利用": 19, "契約不適合": 20, "推定": []},
    "契約書_一般用_土地": {"版": "'24.04", "公租公課": 12, "手付解除": 14, "引渡前の滅失・損傷": 15, "契約違反": 16,
                        "反社会的勢力": 17, "融資利用": 18, "契約不適合": 19, "推定": ["融資利用"]},
}

COMPANY = {  # 01_頭脳/会社の基本情報.md
    "商号": "株式会社大央ハウジング",
    "代表者": "代表取締役社長　前盛大旗",
    "免許": {"表示": "沖縄県知事（9）第2427号", "分け方": ["沖縄県", "知事", "(9)", "002427"]},
    "本社": {"名称": "那覇本社", "所在地": "沖縄県那覇市泊2丁目16番地1", "TEL": "098-866-8285"},
    "店舗": {
        "honsha": {"名称": "那覇本社", "所在地": "沖縄県那覇市泊2丁目16番地1", "TEL": "098-866-8285"},
        "ishigaki": {"名称": "石垣支店", "所在地": "沖縄県石垣市字平得4-1 オーシャンパレスやいま1階", "TEL": "0980-84-2300"},
    },
}

EXAMPLE = {
    "物件名": "（例）○○の土地",
    "店舗": "ishigaki",
    "書式の選択": {"取引の形": "媒介（売主は宅建業者でない）", "不動産の種類": "土地のみ", "面積の扱い": "公簿売買",
               "敷地権の登記": "", "借地権の種類": "", "建物の形": ""},
    "契約日": "2027-01-15",
    "代金": {"総額": 30000000, "土地": None, "建物": None, "建物の消費税": None},
    "手付金": 1500000,
    "中間金": [],
    "残代金の支払日": "2027-02-26",
    "引渡日": "2027-02-26",
    "公租公課の起算日": "2027-01-01",
    "手付解除の期限": "2027-02-05",
    "違約金の割合": 10,
    "融資": [{"申込先": "○○銀行", "承認予定日": "2027-02-10", "金額": 24000000}],
    "融資未承認の解除期限": "2027-02-12",
    "契約不適合の通知期間": "3か月",
    "建物状況調査": "",
    "相手方の業者": "",
    "賃貸中": False,
    "特約": ["（例）本物件は現況有姿で引き渡す。"],
    "メモ": "合意していない条件は空にする（要確認になる）",
}


# ---------------------------------------------------------------- 小さな道具
def wareki(s):
    """'2027-02-26' → ('令和9年2月26日', {'年': '9', '月': '2', '日': '26'})"""
    if not s:
        return "", {}
    d = dt.date.fromisoformat(str(s)[:10])
    if d < dt.date(2019, 5, 1):
        y, era = d.year - 1988, "平成"
    else:
        y, era = d.year - 2018, "令和"
    return f"{era}{y}年{d.month}月{d.day}日", {"年": str(y), "月": str(d.month), "日": str(d.day)}


def yen(v):
    return f"{int(round(v)):,}" if isinstance(v, (int, float)) else ""


def m2(v):
    return f"{v:,.2f}" if isinstance(v, (int, float)) else (str(v) if v else "")


def date_of(s):
    try:
        return dt.date.fromisoformat(str(s)[:10]) if s else None
    except ValueError:
        return None


def parse_build_date(s):
    """登記の「新築」の日付（'昭和55年3月10日新築' '1980-03-10' など）→ date。日がなければ月末、月もなければ年末。"""
    if not s:
        return None
    s = str(s)
    m = re.search(r"(\d{4})-(\d{1,2})(?:-(\d{1,2}))?", s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), m.group(3)
    else:
        era = {"明治": 1867, "大正": 1911, "昭和": 1925, "平成": 1988, "令和": 2018}
        m = re.search(r"(明治|大正|昭和|平成|令和)\s*(元|\d+)年\s*(?:(\d+)月)?\s*(?:(\d+)日)?", s)
        if not m:
            return None
        y = era[m.group(1)] + (1 if m.group(2) == "元" else int(m.group(2)))
        mo = int(m.group(3)) if m.group(3) else 12
        d = m.group(4)
    if d:
        return dt.date(y, mo, int(d))
    nxt = dt.date(y + (mo == 12), mo % 12 + 1, 1)
    return nxt - dt.timedelta(days=1)


# ---------------------------------------------------------------- 書式の選定（書式ガイド 4節）
def select_forms(ans, touki):
    a = {k: (v or "").strip() for k, v in (ans or {}).items()}
    katachi, shurui, menseki = a.get("取引の形", ""), a.get("不動産の種類", ""), a.get("面積の扱い", "")
    out = {"答え": a, "契約書": None, "契約書の理由": "", "重説": None, "重説の理由": "", "食い違い": [], "注意": []}
    # 取引の形
    if "自ら売主" in katachi:
        k_kei, j_kei, gyosha = "業者売主用", "自ら売主用", True
    elif "媒介" in katachi and "業者" in katachi and "でない" not in katachi:
        k_kei, j_kei, gyosha = "業者売主用", "媒介用", True
    elif "媒介" in katachi:
        k_kei, j_kei, gyosha = "一般用", "媒介用", False
    else:
        why = f"取引の形「{katachi or '（答えなし）'}」は、18点の対象（媒介・当社が自ら売主）ではない、または答えが足りない。" \
              "交換・代理・当社が買主などは、宅地建物取引士が別の書式で作る"
        out["契約書の理由"] = out["重説の理由"] = why
        return out
    out["売主が宅建業者"] = gyosha
    out["当社の立場"] = "売主" if j_kei == "自ら売主用" else "媒介"
    # 登記との食い違い
    has_bldg = bool(touki.get("建物"))
    kubun = any(b.get("区分所有") or b.get("敷地権") or b.get("一棟の建物") for b in touki.get("建物", []))
    if shurui == "土地のみ" and has_bldg:
        out["食い違い"].append("答えは「土地のみ」だが、登記の読み取りに建物がある（建物を壊して売る・未登記の取り壊し済みなどを確かめる）")
    if shurui in ("土地と建物", "区分所有建物") and not has_bldg:
        out["食い違い"].append(f"答えは「{shurui}」だが、登記の読み取りに建物がない（建物の登記事項証明書を読む）")
    if shurui == "土地と建物" and kubun:
        out["食い違い"].append("答えは「土地と建物」だが、登記は区分所有建物（敷地権・一棟の建物の表示がある）")
    if shurui == "区分所有建物" and has_bldg and not kubun:
        out["注意"].append("登記の読み取りに区分所有の印（敷地権・一棟の建物）がない。登記事項証明書で確かめる")
    # 重説
    shiki, shakuchi, katachi_b = a.get("敷地権の登記", ""), a.get("借地権の種類", ""), a.get("建物の形", "")
    if shurui == "土地のみ":
        out["重説"] = f"重説_{j_kei}_土地"
    elif shurui == "土地と建物":
        out["重説"] = f"重説_{j_kei}_土地建物"
    elif shurui == "区分所有建物":
        out["重説"] = f"重説_{j_kei}_区分所有"
    elif shurui.startswith("借地権"):
        if "区分" in katachi_b:
            out["重説"] = f"重説_{j_kei}_区分所有"
        elif katachi_b:
            out["重説"] = f"重説_{j_kei}_土地建物"
            out["注意"].append("重説は上部の「借地権付建物」にチェックを入れる")
        else:
            out["重説の理由"] = "借地権付の「建物の形」（戸建など／区分所有建物）の答えがない"
        if "定期" in shakuchi:
            out["注意"].append("重説に定期借地権の専用欄はない。借地権の内容（種類・期間・保証金など）を備考に書くか別添にするかを、宅地建物取引士に確かめる")
    else:
        out["重説の理由"] = f"不動産の種類「{shurui or '（答えなし）'}」が分からない"
    if out["食い違い"]:
        out["重説"] = None
        out["重説の理由"] = "答えと登記が食い違う（食い違いを示して聞き直す）"
    # 契約書
    why = ""
    if "実測" in menseki:
        why = "契約書 12点は、すべて公簿売買用（実測との差で代金を精算しない）。実測売買の書式を足すか、公簿売買に変えるか、宅地建物取引士が別の書式で作るかを決める"
    elif menseki != "公簿売買":
        why = f"面積の扱い「{menseki or '（答えなし）'}」が決まっていない"
    elif out["食い違い"]:
        why = "答えと登記が食い違う（食い違いを示して聞き直す）"
    elif shurui == "土地のみ":
        out["契約書"] = f"契約書_{k_kei}_土地"
    elif shurui == "土地と建物":
        out["契約書"] = f"契約書_{k_kei}_土地建物"
    elif shurui == "区分所有建物" or (shurui.startswith("借地権") and "区分" in katachi_b and "定期" not in shakuchi):
        if shiki == "ある":
            out["契約書"] = f"契約書_{k_kei}_区分所有_敷地権"
        elif shiki == "ない":
            out["契約書"] = f"契約書_{k_kei}_区分所有_非敷地権"
        else:
            why = "区分所有の「敷地権の登記」が分からない（建物の登記事項証明書の「敷地権の表示」で確かめる）"
        if shurui.startswith("借地権") and out["契約書"]:
            out["注意"].append("普通借地権付の区分所有：区分所有の書式を使い、権利の種類の欄で借地権を選ぶ")
    elif shurui.startswith("借地権"):
        if "定期" in shakuchi:
            if gyosha:
                why = "業者売主用に、定期借地権付の書式がない"
            else:
                out["契約書"] = "契約書_一般用_定期借地権付区分所有" if "区分" in katachi_b else "契約書_一般用_定期借地権付建物"
        elif "普通" in shakuchi:
            out["契約書"] = f"契約書_{k_kei}_借地権付建物"
        else:
            why = "借地権の種類（普通借地権／定期借地権）が分からない"
    else:
        why = f"不動産の種類「{shurui or '（答えなし）'}」が分からない"
    out["契約書の理由"] = why
    return out


# ---------------------------------------------------------------- 書式の原本の点検（版・そろっているか）
def docx_text(path):
    try:
        z = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        return ""
    parts = [n for n in z.namelist() if re.match(r"word/(document|header\d*|footer\d*)\.xml$", n)]
    txt = []
    for n in parts:
        x = z.read(n).decode("utf-8", "ignore")
        txt.append("".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", x)))
    return "\n".join(txt)


def check_originals(folder):
    res = {"フォルダ": folder, "書式": [], "足りない": [], "版が変わった": [], "知らない書式": []}
    files = {os.path.splitext(os.path.basename(p))[0]: p for p in glob.glob(os.path.join(folder, "*.docx"))}
    for name in KEIYAKU + JUUSETSU:
        if name not in files:
            res["足りない"].append(name)
            continue
        t = re.sub(r"\s+", "", docx_text(files[name]))  # 版の表記は「'2 4 .0 4」のように区切られていることがある
        m = re.findall(r"[’'‘＇`](\d{2})[.．](\d{2})", t)
        ver = f"'{m[0][0]}.{m[0][1]}" if m else "（版の表記が読めない）"
        kind = "契約書" if name.startswith("契約書") else "重説"
        res["書式"].append({"書式": name, "版": ver})
        if ver != KNOWN_VERSION[kind]:
            res["版が変わった"].append({"書式": name, "前の版": KNOWN_VERSION[kind], "今の版": ver})
    res["知らない書式"] = sorted(set(files) - set(KEIYAKU + JUUSETSU))
    return res


# ---------------------------------------------------------------- 材料
class Zairyo:
    def __init__(self):
        self.items = []

    def add(self, doc, sec, item, value="", src="", state="要確認", note="", ask=""):
        self.items.append({"書類": doc, "欄": sec, "項目": item, "値": value, "出典": src, "状態": state,
                           "メモ": note, "照会先": ask})


def hazard_summary(maps):
    hz = (maps or {}).get("ハザード") or {}
    def pick(*names):
        return {n: hz[n] for n in names if n in hz}
    return pick("土砂災害（土石流）", "土砂災害（急傾斜地）", "土砂災害（地すべり）"), pick("津波浸水想定"), \
        pick("洪水（想定最大規模）", "高潮浸水想定")


def build(case, cond, sel, maps, places, changed=()):
    touki = case
    Z = Zairyo()
    J, K = "重説", "契約書"
    lands, bldgs = touki.get("土地", []), touki.get("建物", [])
    gyosha = sel.get("売主が宅建業者", False)
    shop = COMPANY["店舗"].get(cond.get("店舗") or "honsha", COMPANY["店舗"]["honsha"])
    shurui = (cond.get("書式の選択") or {}).get("不動産の種類", "")
    src_touki = "登記の読み取り（" + (touki.get("読み取りの元") or "登記事項証明書") + "）"

    # ---- 表紙・業者
    Z.add(J, "表紙", "説明の日（令和 年 月 日）", state="人が記入", note="説明する日に人が書く")
    Z.add(J, "表紙", "買主様・売主様のお名前", "【買主氏名】／【売主氏名】", state="人が記入")
    Z.add(J, "表紙 宅地建物取引業者A", "主たる事務所の所在地・TEL", f"{COMPANY['本社']['所在地']}・{COMPANY['本社']['TEL']}",
          "会社の基本情報", "会社の情報", note="専任・専属専任の媒介の様式は「泊一丁目」と書かれている。どちらが正しいかを確かめる（未決）")
    Z.add(J, "表紙 宅地建物取引業者A", "商号又は名称", COMPANY["商号"], "会社の基本情報", "会社の情報")
    Z.add(J, "表紙 宅地建物取引業者A", "代表者の氏名", COMPANY["代表者"], "会社の基本情報", "会社の情報", note="押印は人")
    Z.add(J, "表紙 宅地建物取引業者A", "免許証番号", COMPANY["免許"]["表示"] + "（欄の区切り：" + "／".join(COMPANY["免許"]["分け方"]) + "）",
          "会社の基本情報", "会社の情報", note="古い資料の「(8)」「(08)」は誤り")
    if cond.get("相手方の業者"):
        Z.add(J, "表紙 宅地建物取引業者B", "相手方の業者（商号・所在地・代表者・免許）", "", "", "人が記入",
              note=f"相手方：{cond['相手方の業者']}（相手方の重説の記載と合わせる）")
    Z.add(J, "表紙 説明をする宅地建物取引士", "氏名・登録番号", state="人が記入")
    Z.add(J, "表紙 説明をする宅地建物取引士", "業務に従事する事務所の名称・所在地・TEL",
          f"{shop['名称']}・{shop['所在地']}・{shop['TEL']}", "会社の基本情報", "会社の情報")
    Z.add(J, "表紙", "取引態様", "売主" if sel.get("当社の立場") == "売主" else "媒介", "書式の選択の答え", "合意条件")
    Z.add(J, "表紙", "供託所等に関する説明", "（印刷済み。全国宅地建物取引業保証協会・東京法務局）", "書式", "記入しない")
    Z.add(J, "表紙", "売主の表示（住所・氏名・外○名）", state="人が記入",
          note=f"登記の所有者は{len(lands[0].get('共有者', [])) or 1}名（登記の読み取り）" if lands else "")
    Z.add(J, "表紙", "登記名義人と（同じ・異なる）", "", src_touki, "要確認",
          note="相続登記の前・住所や氏名の変更登記の前は「異なる→理由」。登記事項証明書と売主の本人確認書類で確かめる",
          ask="売主（本人確認書類）・法務局")

    # ---- 不動産の表示
    total = 0.0
    for i, l in enumerate(lands, 1):
        sec = f"不動産の表示 (1)土地 {'①②③④⑤⑥⑦⑧⑨⑩'[i - 1] if i <= 10 else i}"
        Z.add(J, sec, "所在", l.get("所在", ""), src_touki, "登記")
        Z.add(J, sec, "地番", l.get("地番", ""), src_touki, "登記")
        Z.add(J, sec, "地目（登記）", l.get("地目", ""), src_touki, "登記")
        Z.add(J, sec, "地目（現況）", "", "", "要確認", "現地を見て書く（登記と違えば、現況を書く）", "現地")
        Z.add(J, sec, "登記簿面積（㎡）", m2(l.get("地積_m2")), src_touki, "登記")
        Z.add(J, sec, "持分", l.get("持分") or "", src_touki, "登記",
              "登記の読み取りに持分がない＝単独所有として空欄（共有なら持分を書く）" if not l.get("持分") else "")
        if isinstance(l.get("地積_m2"), (int, float)):
            total += l["地積_m2"]
        pl = places.get(i)
        if pl and pl.get("見つかった") and pl.get("図上面積_m2"):
            diff = (pl["図上面積_m2"] / l["地積_m2"] - 1) * 100 if l.get("地積_m2") else None
            Z.add(J, sec, "参考：登記所備付地図の図上面積", f"{m2(pl['図上面積_m2'])}㎡" + (f"（登記との差 {diff:+.1f}%）" if diff is not None else ""),
                  "法務省 登記所備付地図データ（locate_parcel.py）", "記入しない",
                  "実測ではない。差が大きいときは、地積測量図・現況測量の有無を確かめる")
    if lands:
        Z.add(J, "不動産の表示 (1)土地", "合計筆数・登記簿面積合計（㎡）", f"{len(lands)}筆・{m2(total)}", src_touki, "計算")
        Z.add(K, "（Ａ）売買の目的物の表示 土地", "所在・地番・地目・地積・持分", "重説の不動産の表示と同じ（登記の記載のまま）", src_touki, "登記")
        Z.add(K, "（Ａ）売買の目的物の表示 土地", "土地面積合計（㎡）", m2(total), src_touki, "計算")
    kenri = "所有権" if not shurui.startswith("借地権") else "（借地権付：権利の種類は借地権の内容で選ぶ）"
    Z.add(J, "不動産の表示 (1)土地", "権利の種類", kenri, "書式の選択の答え・登記（甲区）", "登記" if kenri == "所有権" else "要確認")
    Z.add(J, "不動産の表示 (1)土地", "実測面積（㎡）", m2(cond.get("実測面積_m2")) if cond.get("実測面積_m2") else "",
          "合意条件" if cond.get("実測面積_m2") else "", "合意条件" if cond.get("実測面積_m2") else "要確認",
          "確定測量図・現況測量図があるときだけ", "売主")
    men = (cond.get("書式の選択") or {}).get("面積の扱い", "")
    Z.add(J, "不動産の表示 (1)土地", "契約対象の地積の確定", "公簿面積による" if men == "公簿売買" else ("実測面積による" if "実測" in men else ""),
          "書式の選択の答え", "合意条件" if men in ("公簿売買",) or "実測" in men else "要確認")
    Z.add(J, "不動産の表示 (1)土地", "土地に関する測量図（確定・現況・地積測量図・作製日）", "", "", "要確認",
          "地積測量図は法務局で取る。確定測量図・現況測量図は売主に聞く", "法務局・売主")
    for i, b in enumerate(bldgs, 1):
        sec = f"不動産の表示 (2)建物{'' if len(bldgs) == 1 else i}"
        for key, lab in (("所在", "所在"), ("家屋番号", "家屋番号"), ("種類", "種類"), ("構造", "構造")):
            Z.add(J, sec, lab, b.get(key, ""), src_touki, "登記" if b.get(key) else "要確認")
        floors = b.get("床面積") or {}
        if isinstance(floors, dict) and floors:
            fl = "・".join(f"{k} {m2(v)}㎡" for k, v in floors.items())
            tot = sum(v for v in floors.values() if isinstance(v, (int, float)))
            Z.add(J, sec, "床面積（登記簿）", f"{fl}　計 {m2(tot)}㎡", src_touki, "登記")
            Z.add(K, "（Ａ）売買の目的物の表示 建物", "床面積・延床面積（㎡）", f"{fl}　延床 {m2(tot)}", src_touki, "登記")
        else:
            Z.add(J, sec, "床面積（登記簿）", "", src_touki, "要確認", "登記の読み取りに階ごとの床面積がない")
        Z.add(J, sec, "住居表示", b.get("住居表示", ""), "", "要確認" if not b.get("住居表示") else "登記", "", "市役所（住居表示）")
        Z.add(J, sec, "新築（年月）", b.get("新築", ""), src_touki, "登記" if b.get("新築") else "要確認")
        if b.get("附属建物"):
            Z.add(J, sec, "附属建物", json.dumps(b["附属建物"], ensure_ascii=False), src_touki, "登記")
    if bldgs:
        Z.add(K, "（Ａ）売買の目的物の表示 建物", "所在・家屋番号・種類・構造", "重説の不動産の表示と同じ", src_touki, "登記")

    # ---- Ⅰ-1 登記記録
    Z.add(J, "Ⅰ-1 登記記録", "登記記録の日付（令和 年 月 日現在）", touki.get("証明書の日付", ""), src_touki,
          "登記" if touki.get("証明書の日付") else "要確認", "説明の直前に取り直した登記事項証明書の日付にする", "法務局")
    Z.add(J, "Ⅰ-1 登記記録", "甲区 名義人の住所・氏名", "", src_touki, "人が記入", "登記事項証明書の記載のまま人が書く")
    kou = []
    for l in lands + bldgs:
        kou += l.get("甲区のその他", []) or []
    Z.add(J, "Ⅰ-1 登記記録", "甲区 所有権にかかる権利（差押・仮差押・仮処分・仮登記）", "有：" + "、".join(kou) if kou else "",
          src_touki, "登記" if kou else "要確認", "登記の読み取りに甲区の権利の欄がない場合は、登記事項証明書で確かめる",
          "法務局（登記事項証明書）")
    for label, items in (("土地", lands), ("建物", bldgs)):
        if not items:
            continue
        otsu = []
        for x in items:
            for o in x.get("乙区", []) or []:
                otsu.append(o if isinstance(o, str) else "・".join(str(v) for v in o.values() if v))
        Z.add(J, f"Ⅰ-1 登記記録 {label} 乙区", "所有権以外の権利（抵当権・根抵当権・地上権・賃借権）",
              ("有：" + "／".join(otsu)) if otsu else "無（登記の読み取りでは記録なし）", src_touki, "登記",
              "抵当権などは、引渡しまでに抹消（契約書 第11条 負担の消除）。抹消の手配は決済AI" if otsu else "登記事項証明書で最後に確かめる")
    # ---- Ⅰ-2・3
    Z.add(J, "Ⅰ-2 借地権付建物", "該当する・しない", "該当する" if shurui.startswith("借地権") else "該当しない", "書式の選択の答え", "合意条件")
    Z.add(J, "Ⅰ-3 第三者による占有", "占有者・権利関係", "（賃貸中）賃貸借契約書・レントロールを見て書く" if cond.get("賃貸中") else "",
          "", "要確認", "空き家・更地でも、無断の占有・資材置き・駐車がないかを現地で見る", "売主・現地")

    # ---- Ⅰ-4 法令上の制限
    yz = (maps or {}).get("用途地域") or {}
    hit = yz.get("判定")
    ask_city = "市役所 都市計画課（那覇市は なはMAP も）"
    Z.add(J, "Ⅰ-4(1)① 都市計画区域", "区域区分", "", "", "要確認",
          "用途地域がある＝都市計画区域内。市街化区域か、線引きのない区域かは市で確かめる" if isinstance(hit, dict) and hit.get("用途地域") else "", ask_city)
    Z.add(J, "Ⅰ-4(1)① 都市計画区域", "開発行為等の制限", "", "", "要確認", "", ask_city)
    if isinstance(hit, dict) and hit.get("用途地域"):
        Z.add(J, "Ⅰ-4(1)③ 用途地域", "用途地域", hit.get("用途地域", ""), yz.get("出典") or "", "公開データの目安",
              "都市計画図・窓口で今の指定を確かめてから書く。" + " ".join(yz.get("注意") or []), ask_city)
        Z.add(J, "Ⅰ-4(1)⑤ 建蔽率", "指定建蔽率（％）", str(hit.get("建ぺい率", "")).replace("%", ""), yz.get("出典") or "",
              "公開データの目安", "角地緩和・防火地域の緩和は別に確かめる", ask_city)
        Z.add(J, "Ⅰ-4(1)⑥ 容積率", "指定容積率（％）", str(hit.get("容積率", "")).replace("%", ""), yz.get("出典") or "",
              "公開データの目安", "", ask_city)
    else:
        Z.add(J, "Ⅰ-4(1)③ 用途地域", "用途地域", "", yz.get("出典") or "", "要確認",
              "公開データで分からなかった：" + (" ".join(yz.get("注意") or []) or "地図の結果がない"), ask_city)
        Z.add(J, "Ⅰ-4(1)⑤ 建蔽率", "指定建蔽率（％）", "", "", "要確認", "", ask_city)
        Z.add(J, "Ⅰ-4(1)⑥ 容積率", "指定容積率（％）", "", "", "要確認", "", ask_city)
    w = cond.get("前面道路の幅員_m")
    if isinstance(w, (int, float)) and w < 12:
        Z.add(J, "Ⅰ-4(1)⑥ 容積率", "道路幅員による制限（前面道路12m未満）",
              f"{w}m × 4/10（住居系）＝{w * 40:.0f}％、または × 6/10（その他）＝{w * 60:.0f}％（用途地域で決まる。低い方と指定容積率の低い方）",
              "合意条件（前面道路の幅員）", "計算", "幅員は道路台帳・現地で確かめた値を使う", "市役所 道路管理課・現地")
    for sec, item, note, ask in (
        ("Ⅰ-4(1)② 都市計画制限", "都市計画施設・都市計画事業（道路計画など）", "", ask_city),
        ("Ⅰ-4(1)④ 地区・街区等", "特別用途地区・防火／準防火地域・高度地区・風致地区など", "那覇市：文教地区・風致地区・臨港地区に注意", ask_city),
        ("Ⅰ-4(1)⑦ 高さの制限", "道路斜線・隣地斜線・北側斜線・日影規制・絶対高さ", "日影規制は沖縄県条例。低層住居専用地域は絶対高さ10mまたは12m", "市役所 建築指導課"),
        ("Ⅰ-4(1)⑧ その他の建築制限", "外壁後退・敷地面積の最低限度", "", ask_city),
        ("Ⅰ-4(1)⑨ 条例による制限", "災害危険区域・地区計画・建築協定・がけ条例・景観", "がけ条例（沖縄県建築基準法施行条例 第5条）。景観計画の届出（那覇市・石垣市）", "市役所 都市計画課・建築指導課"),
        ("Ⅰ-4(1)⑩ 敷地と道路", "接道の状況（方向・公私道・道路の種類・幅員・接道長さ）", "道路の種類（42条1項1号〜2項・該当なし）は建築指導課で。幅員・接道長さは現地で測る。2項道路はセットバック", "市役所 建築指導課・道路管理課・現地"),
        ("Ⅰ-4(1)⑫ 私道", "私道の変更・廃止の制限", "私道があるときだけ", "市役所 建築指導課"),
    ):
        Z.add(J, sec, item, "", "", "要確認", note, ask)
    # 他法令の候補（登記の地目などから）
    hints = []
    if any(re.search(r"田|畑", l.get("地目", "")) for l in lands):
        hints.append("農地法（地目が田・畑。3条・5条の許可・届出。農業委員会）")
    if any(re.search(r"山林|原野", l.get("地目", "")) for l in lands):
        hints.append("森林法（地域森林計画の対象民有林を取得したときの届出）")
    if total >= 1000:
        hints.append("沖縄県赤土等流出防止条例（1,000㎡以上の造成などで届出・通知）")
    hints.append("文化財保護法（周知の埋蔵文化財包蔵地か。市の教育委員会）")
    hints.append("航空法（空港の周辺は高さの制限。那覇空港・新石垣空港）")
    hints.append("景観法（那覇市・石垣市の景観計画の届出）")
    Z.add(J, "Ⅰ-4(2) 都市計画法・建築基準法以外の法令", "該当する法令と制限の内容", "", "", "要確認",
          "調べる候補：" + "／".join(hints), "各窓口")
    for sec, item, note, ask in (
        ("Ⅰ-4(2)② 土地区画整理法", "区画整理の名称・仮換地・清算金・賦課金", "那覇：新都心・小禄金城・具志宮城（完了）、宇栄原南（事業中）。石垣：空港跡地", ask_city),
        ("Ⅰ-5 私道の負担", "負担の有無・面積・持分・負担金", "", "法務局（公図・登記）・現地"),
        ("Ⅰ-6 造成宅地防災区域", "外・内", "", "沖縄県・市役所"),
    ):
        Z.add(J, sec, item, "", "", "要確認", note, ask)

    # ---- Ⅰ-7〜9 災害
    dosha, tsunami, flood = hazard_summary(maps)
    if dosha:
        inside = [k for k, v in dosha.items() if v.get("判定") == "区域にかかる"]
        nodata = [k for k, v in dosha.items() if "配信なし" in (v.get("判定") or "")]
        val = ("内の可能性：" + "・".join(inside)) if inside else "外の目安（公開データで色なし）"
        Z.add(J, "Ⅰ-7 土砂災害警戒区域", "警戒区域・特別警戒区域（外・内）", val,
              "国土交通省 ハザードマップポータルサイト（make_maps.py）", "公開データの目安",
              "沖縄県の指定（告示）と市の土砂災害ハザードマップで確かめてから書く" + (f"。データの配信がない種類：{'・'.join(nodata)}" if nodata else ""),
              "沖縄県 土木事務所・市役所 防災担当")
    else:
        Z.add(J, "Ⅰ-7 土砂災害警戒区域", "警戒区域・特別警戒区域（外・内）", "", "", "要確認", "地図の結果がない", "沖縄県 土木事務所")
    ts = tsunami.get("津波浸水想定", {})
    Z.add(J, "Ⅰ-8 津波災害警戒区域", "警戒区域・特別警戒区域（外・内）", "", "", "要確認",
          f"津波浸水想定は「{ts.get('判定', '不明')}{('・' + ts['目安']) if ts.get('目安') else ''}」（ハザードマップポータルの目安）。"
          "浸水想定と、津波防災地域づくり法の警戒区域の指定は別。沖縄県の指定を確かめる", "沖縄県 海岸防災課・市役所")
    for kind, key in (("洪水", "洪水（想定最大規模）"), ("雨水出水（内水）", None), ("高潮", "高潮浸水想定")):
        ref = flood.get(key, {}) if key else {}
        Z.add(J, "Ⅰ-9 水害ハザードマップ", f"{kind}：市町村の図面の有無・図面名称・所在地", "", "", "要確認",
              (f"ポータルの目安：{ref.get('判定')}{('・' + ref['目安']) if ref.get('目安') else ''}。" if ref else "")
              + "重説に書くのは「市町村が配っている水害ハザードマップ」に載っているか。図面がないときは照会先を書く",
              "市役所 防災危機管理課")

    # ---- Ⅰ-10〜15 建物・設備
    if bldgs:
        Z.add(J, "Ⅰ-10 住宅性能評価", "評価書の交付（有・無）", "", "", "要確認", "", "売主")
        Z.add(J, "Ⅰ-11 石綿使用調査", "記録の有無・内容", "", "", "要確認", "売主に照会し、必要に応じて施工会社にも（告知書）", "売主・施工会社")
        bs = cond.get("建物状況調査")
        Z.add(J, "Ⅰ-12 建物状況調査", "実施の有無（1年以内。RC等の共同住宅は2年以内）", bs or "", "合意条件" if bs else "",
              "合意条件" if bs else "要確認", "", "売主")
        Z.add(K, "（Ｊ）の下 建物の構造耐力上主要な部分等", "双方が確認した事項（有・無）", bs or "", "合意条件" if bs else "",
              "合意条件" if bs else "要確認")
        for b in bldgs:
            bd = parse_build_date(b.get("新築"))
            if bd is None:
                v, st, nt = "", "要確認", "新築の日付が分からない"
            elif bd <= dt.date(1981, 5, 31):
                v, st, nt = "該当する（昭和56年5月31日以前に新築）", "登記", "耐震診断の有無を売主に照会する"
            elif bd <= dt.date(1981, 12, 31):
                v, st, nt = "", "要確認", "登記の新築が昭和56年6〜12月。確認済証の交付日で判定する（ない場合、居住用は登記の日付で「該当する」）"
            else:
                v, st, nt = "該当しない（登記の新築が昭和57年以降）", "登記", "確認済証・検査済証の日付があればそれで判定する"
            Z.add(J, "Ⅰ-13 書類の保存・耐震診断", "昭和56年5月31日以前に着工した建物か", v, src_touki, st, nt)
        Z.add(J, "Ⅰ-13 書類の保存・耐震診断", "確認済証・検査済証・増改築・定期報告などの書類（有・無）", "", "", "要確認",
              "検査済証がないときは建築指導課で台帳記載事項証明書", "売主・市役所 建築指導課")
    Z.add(J, "Ⅰ-14 飲用水・ガス・電気・排水", "直ちに利用可能な施設・配管・整備予定と負担金", "", "", "要確認",
          "沖縄は貯水槽・プロパンが多い。電気は沖縄電力。浄化槽か公共下水かを確かめる", "水道局・下水道課・ガス業者・現地")
    Z.add(J, "Ⅰ-15 未完成物件", "該当する・しない", cond.get("未完成") and "該当します" or "該当しません",
          "合意条件", "合意条件", "新築の未完成物件は18点の対象外")

    # ---- Ⅱ 取引条件・契約書の表
    price = (cond.get("代金") or {})
    tot, land_p, bld_p, ctax = price.get("総額"), price.get("土地"), price.get("建物"), price.get("建物の消費税")
    have = lambda v: isinstance(v, (int, float))
    Z.add(J, "Ⅱ-1 代金", "売買代金 総額（円）", yen(tot), "合意条件" if have(tot) else "", "合意条件" if have(tot) else "要確認")
    Z.add(K, "（Ｂ１）売買代金総額", "総額（円）", yen(tot), "合意条件" if have(tot) else "", "合意条件" if have(tot) else "要確認")
    if bldgs:
        for doc, sec in ((J, "Ⅱ-1 代金"), (K, "（Ｂ１）売買代金総額")):
            Z.add(doc, sec, "土地価格・建物価格（円）", f"土地 {yen(land_p)}／建物 {yen(bld_p)}" if have(land_p) and have(bld_p) else "",
                  "合意条件" if have(land_p) else "", "合意条件" if have(land_p) and have(bld_p) else "要確認",
                  "内訳は売主（業者は会計）と決める。固定資産税評価額の比で分ける例が多い")
            Z.add(doc, sec, "うち消費税等（円）", yen(ctax) if have(ctax) else ("" if gyosha else "（個人の売主は建物に消費税がかからない）"),
                  "合意条件" if have(ctax) else "", "合意条件" if have(ctax) else ("要確認" if gyosha else "記入しない"))
    tetsuke = cond.get("手付金")
    Z.add(J, "Ⅱ-2 代金以外の金銭", "手付金（円）", yen(tetsuke), "合意条件" if have(tetsuke) else "", "合意条件" if have(tetsuke) else "要確認")
    Z.add(K, "（Ｂ２）手付金", "契約締結時支払い（円）", yen(tetsuke), "合意条件" if have(tetsuke) else "", "合意条件" if have(tetsuke) else "要確認")
    kiz = cond.get("公租公課の起算日")
    kw, kp = wareki(kiz)
    Z.add(J, "Ⅱ-2 代金以外の金銭", "固定資産税・都市計画税清算金（起算日）", f"起算日 {kw}" if kw else "", "合意条件" if kw else "",
          "合意条件" if kw else "要確認", "金額は評価証明・課税明細と起算日から決済AIが計算する", "売主（課税明細）")
    Z.add(K, "（Ｄ）公租・公課分担の起算日", "日付", kw, "合意条件" if kw else "", "合意条件" if kw else "要確認", json.dumps(kp, ensure_ascii=False) if kp else "")
    chukan = cond.get("中間金") or []
    for i, c in enumerate(chukan, 1):
        cw, _ = wareki(c.get("日"))
        Z.add(K, "（Ｂ３）中間金", f"第{i}回（日付・円）", f"{cw}までに {yen(c.get('金額'))}", "合意条件", "合意条件")
    zan = (tot - (tetsuke or 0) - sum(c.get("金額") or 0 for c in chukan)) if have(tot) else None
    zw, zp = wareki(cond.get("残代金の支払日"))
    Z.add(K, "（Ｂ４）残代金", "日付・円", f"{zw}までに {yen(zan)}" if zw and have(zan) else (yen(zan) if have(zan) else ""),
          "計算（総額−手付金−中間金）・合意条件", "計算" if have(zan) and zw else "要確認", json.dumps(zp, ensure_ascii=False) if zp else "")
    hw, hp = wareki(cond.get("引渡日"))
    Z.add(K, "（Ｃ）所有権移転・引渡し・登記手続きの日", "日付", hw, "合意条件" if hw else "", "合意条件" if hw else "要確認",
          json.dumps(hp, ensure_ascii=False) if hp else "")
    tk = cond.get("手付解除の期限")
    tw, tp = wareki(tk)
    if not sel.get("売主が宅建業者"):
        Z.add(K, "（Ｅ）手付解除の期限", "日付", tw, "合意条件" if tw else "", "合意条件" if tw else "要確認", json.dumps(tp, ensure_ascii=False) if tp else "")
    pct = cond.get("違約金の割合")
    if have(pct) and have(tot):
        Z.add(K, "（Ｆ）違約金の額", f"売買代金の{pct}％相当額（円）", yen(tot * pct / 100), "計算（総額×割合）", "計算")
    else:
        Z.add(K, "（Ｆ）違約金の額", "割合（％）と額（円）", "", "", "要確認", "当社の例：10％（判断基準で決める）")
    if have(tot):
        Z.add(K, "（Ｇ）反社会的勢力排除に係る違約金", "売買代金の20％相当額（円）", yen(tot * 0.2), "計算（書式の定め）", "計算")
        Z.add(K, "（Ｈ）反社会的勢力の事務所等に係る制裁金", "売買代金の80％相当額（円）", yen(tot * 0.8), "計算（書式の定め）", "計算")
    loans = cond.get("融資") or []
    for i, ln in enumerate(loans, 1):
        lw, _ = wareki(ln.get("承認予定日"))
        v = f"{ln.get('申込先', '')}・{lw}までに・{yen(ln.get('金額'))}円"
        Z.add(K, "（Ｉ）融資利用の場合", f"融資{i}（申込先・承認予定日・金額）", v, "合意条件", "合意条件")
        Z.add(J, "Ⅱ-7 金銭の貸借", f"融資{i}（金融機関・金額・金利・期間・あっせんの有無）", v,
              "合意条件", "合意条件", "金利・期間・あっせんの有無は買主・金融機関に確かめる", "買主・金融機関")
    if loans:
        lt = sum(ln.get("金額") or 0 for ln in loans)
        Z.add(K, "（Ｉ）融資利用の場合", "融資利用予定総額（円）", yen(lt), "計算", "計算")
        uw, up = wareki(cond.get("融資未承認の解除期限"))
        for doc, sec in ((K, "（Ｉ）融資利用の場合"), (J, "Ⅱ-7 金銭の貸借")):
            Z.add(doc, sec, "融資未承認の場合の契約解除期限", uw, "合意条件" if uw else "", "合意条件" if uw else "要確認",
                  json.dumps(up, ensure_ascii=False) if up else "")
    else:
        Z.add(J, "Ⅱ-7 金銭の貸借", "融資の利用", "なし（現金）" if cond.get("融資") == [] else "", "合意条件" if cond.get("融資") == [] else "",
              "合意条件" if cond.get("融資") == [] else "要確認")
    tsuchi = cond.get("契約不適合の通知期間")
    if sel.get("売主が宅建業者"):
        Z.add(K, "（Ｊ）契約不適合責任の通知期間", "物件引渡し後", "（業者売主用は引渡し後2年で固定）", "書式", "記入しない",
              "宅地建物取引業法40条。買主に不利な短縮は無効")
    else:
        Z.add(K, "（Ｊ）契約不適合責任の通知期間", "物件引渡し後 ○ 間", tsuchi or "", "合意条件" if tsuchi else "",
              "合意条件" if tsuchi else "要確認", "個人の売主は「3か月」や免責（特約）が多い。免責なら特約に書く")
    # 解除・違約の条番号
    art = ARTICLES.get(sel.get("契約書") or "")
    if sel.get("契約書") in changed:
        art = None  # 原本の版が変わった。条番号は新しい版の条項で確かめ直す
    for item, key in (("手付解除", "手付解除"), ("引渡前の滅失・損傷の場合の解除", "引渡前の滅失・損傷"), ("契約違反による解除", "契約違反"),
                      ("反社会的勢力の排除条項に基づく解除", "反社会的勢力"), ("融資利用の特約による解除", "融資利用"),
                      ("契約不適合責任による解除", "契約不適合")):
        if key == "融資利用" and not loans:
            continue
        if art and key not in art["推定"]:
            Z.add(J, "Ⅱ-3 契約の解除", f"{item}（別添 売買契約書(案) 第○条）", f"第{art[key]}条", f"{sel['契約書']}（{art['版']}）の条項", "計算")
        elif art:
            Z.add(J, "Ⅱ-3 契約の解除", f"{item}（別添 売買契約書(案) 第○条）", f"第{art[key]}条（前後の条からの推定）",
                  f"{sel['契約書']}（{art['版']}）の条項", "要確認", "契約書の表（Ｉ）に書かれた条番号で確かめる", "契約書（案）の条項")
        else:
            Z.add(J, "Ⅱ-3 契約の解除", f"{item}（別添 売買契約書(案) 第○条）", "", "", "要確認",
                  "選んだ契約書の条項で条番号を確かめる（一般用_土地建物 '24.04 は 手付解除15・滅失16・契約違反17・反社18・融資19・契約不適合20）",
                  "契約書（案）の条項")
    if art:
        Z.add(J, "Ⅱ-4 損害賠償額の予定・違約金", "有（別添 売買契約書(案) 第○条及び第○条）", f"有：第{art['契約違反']}条及び第{art['反社会的勢力']}条",
              f"{sel['契約書']}（{art['版']}）の条項", "計算")
    else:
        Z.add(J, "Ⅱ-4 損害賠償額の予定・違約金", "有・無と条番号", "", "", "要確認", "選んだ契約書の条項で確かめる", "契約書（案）の条項")
    # 手付金等の保全（自ら売主）
    if sel.get("当社の立場") == "売主":
        if have(tetsuke) and have(tot):
            need = tetsuke > tot * 0.10 or tetsuke > 10_000_000
            Z.add(J, "Ⅱ-5 手付金等保全措置（完成物件）", "講じる・講じない",
                  "講じます（手付金等が代金の10分の1または1,000万円を超える）" if need else "講じません（10分の1以下かつ1,000万円以下）",
                  "計算（宅地建物取引業法41条の2）", "計算", "引渡し前に受け取る中間金も手付金等に含めて判定する" if chukan else "")
        else:
            Z.add(J, "Ⅱ-5 手付金等保全措置", "講じる・講じない", "", "", "要確認")
    else:
        Z.add(J, "Ⅱ-5 手付金等保全措置", "（宅地建物取引業者が自ら売主となる場合だけ）", "", "書式", "記入しない")
    Z.add(J, "Ⅱ-6 支払金・預り金の保全措置", "講じる・講じない", "", "", "要確認",
          "当社が50万円以上の預り金を受けるかで決まる。手付金を売主が直接受け取るなら、通常は該当しない（宅建士が判断）", "宅地建物取引士")
    Z.add(J, "Ⅱ-8 割賦販売", "該当", "該当なし", "合意条件", "記入しない")
    Z.add(J, "Ⅱ-9 契約不適合責任の保証保険等", "講じる・講じない", cond.get("保証保険") or "", "合意条件" if cond.get("保証保険") else "",
          "合意条件" if cond.get("保証保険") else "要確認", "既存住宅売買瑕疵保険を使うときは「講じます」と概要", "宅地建物取引士")
    # 添付書類
    tenpu = ["売買契約書（案）", "土地登記事項証明書"] + (["建物登記事項証明書"] if bldgs else []) + ["公図（土地）", "重要事項説明書説明資料",
             "地積測量図（あれば）", "都市計画図（用途地域）", "水害ハザードマップ（該当図面）", "物件状況確認書（告知書）"] + (["付帯設備表"] if bldgs else [])
    Z.add(J, "Ⅲ-1 添付書類", "候補", "・".join(tenpu), "書式・調査の結果", "要確認", "実際に付ける書類だけにチェック", "宅地建物取引士")
    for s in cond.get("特約") or []:
        Z.add(K, "特約", "特約の文案", s, "合意条件", "合意条件", "宅地建物取引士が文言を確かめる")
        Z.add(J, "Ⅲ-2 その他", "契約書の特約と合わせて説明すること", s, "合意条件", "合意条件")
    Z.add(K, "署名・押印・媒介業者の欄", "売主・買主の住所氏名、媒介業者（商号・免許・代表者・宅建士の記名）", "", "", "人が記入",
          f"当社の分は {COMPANY['商号']}・{COMPANY['免許']['表示']}・{shop['名称']}")
    return Z


# ---------------------------------------------------------------- 点検
def checks(cond, sel):
    out = []
    p = cond.get("代金") or {}
    tot, land_p, bld_p = p.get("総額"), p.get("土地"), p.get("建物")
    tetsuke = cond.get("手付金")
    chukan = cond.get("中間金") or []
    have = lambda v: isinstance(v, (int, float))
    def ok(name, good, msg):
        out.append({"点検": name, "結果": "OK" if good else "要確認", "内容": msg})
    if have(tot):
        zan = tot - (tetsuke or 0) - sum(c.get("金額") or 0 for c in chukan)
        ok("残代金", zan > 0, f"総額 {yen(tot)} − 手付金 {yen(tetsuke or 0)} − 中間金 {yen(sum(c.get('金額') or 0 for c in chukan))} ＝ {yen(zan)}円")
        if have(land_p) and have(bld_p):
            ok("代金の内訳", land_p + bld_p == tot, f"土地 {yen(land_p)} ＋ 建物 {yen(bld_p)} ＝ {yen(land_p + bld_p)}（総額 {yen(tot)}）")
        if have(tetsuke):
            r = tetsuke / tot * 100
            if sel.get("売主が宅建業者"):
                ok("手付の上限（業者売主）", tetsuke <= tot * 0.2, f"手付金は代金の{r:.1f}％（宅地建物取引業法39条：2割まで）")
            else:
                ok("手付の割合", 0 < r <= 20, f"手付金は代金の{r:.1f}％（一般的には5〜10％）")
        pct = cond.get("違約金の割合")
        if have(pct) and sel.get("売主が宅建業者"):
            ok("違約金の上限（業者売主）", pct <= 20, f"違約金 {pct}％（宅地建物取引業法38条：損害賠償の予定と合わせて2割まで）")
        loans = cond.get("融資") or []
        if loans:
            lt = sum(ln.get("金額") or 0 for ln in loans)
            ok("融資の額", lt <= tot, f"融資の合計 {yen(lt)}（代金 {yen(tot)}）")
        try:
            import souzoku_zei as SZ
            st = SZ.stamp(tot)
            cd = date_of(cond.get("契約日"))
            note = "（軽減の額。軽減は2027年3月31日までに作る契約書が対象。延長は国税庁で確かめる）"
            if cd and cd > SZ.RULES["印紙税の軽減の期限"]:
                note = "（契約日が軽減の期限 2027年3月31日の後。延長がなければ本則の額になる。国税庁で確かめる）"
            out.append({"点検": "印紙税（1通）", "結果": "参考", "内容": f"{yen(st)}円{note}"})
        except Exception:  # noqa: BLE001
            pass
    d = {k: date_of(cond.get(k)) for k in ("契約日", "手付解除の期限", "融資未承認の解除期限", "残代金の支払日", "引渡日", "公租公課の起算日")}
    if d["契約日"] and d["手付解除の期限"]:
        ok("日付の順（契約日→手付解除の期限）", d["契約日"] < d["手付解除の期限"], f"{d['契約日']} → {d['手付解除の期限']}")
    if d["手付解除の期限"] and d["引渡日"]:
        ok("日付の順（手付解除の期限→引渡し）", d["手付解除の期限"] < d["引渡日"], f"{d['手付解除の期限']} → {d['引渡日']}")
    if d["融資未承認の解除期限"] and d["引渡日"]:
        ok("日付の順（融資の解除期限→引渡し）", d["融資未承認の解除期限"] < d["引渡日"], f"{d['融資未承認の解除期限']} → {d['引渡日']}")
    if d["契約日"] and d["融資未承認の解除期限"]:
        ok("日付の順（契約日→融資の解除期限）", d["契約日"] < d["融資未承認の解除期限"], f"{d['契約日']} → {d['融資未承認の解除期限']}")
    if d["残代金の支払日"] and d["引渡日"]:
        ok("残代金の日と引渡しの日", d["残代金の支払日"] == d["引渡日"],
           "同じ日（書式は売買代金全額の受領と同時に引渡し）" if d["残代金の支払日"] == d["引渡日"] else f"残代金 {d['残代金の支払日']}・引渡し {d['引渡日']}（違う日なら特約が要る）")
    if d["公租公課の起算日"]:
        ok("公租公課の起算日", d["公租公課の起算日"].month in (1, 4) and d["公租公課の起算日"].day == 1,
           f"{d['公租公課の起算日']}（1月1日か4月1日が多い。地域・会社の慣行で決める）")
    for k in ("契約日", "引渡日"):
        if d[k] and d[k].weekday() >= 5:
            out.append({"点検": f"{k}の曜日", "結果": "要確認", "内容": f"{d[k]} は土日（金融機関・法務局が休み）"})
    return out


# ---------------------------------------------------------------- 書き出し
def to_md(name, sel, Z, chk, orig, maps_ok):
    L = [f"# 重説・契約書の材料（{name}）", "",
         f"作成：法務AI（make_keiyaku_zairyo.py）／{TODAY}／**下書きの材料。宅地建物取引士が確かめて確定する。AIは確定・説明・署名押印・送付をしない**", "",
         "## 1. 書式の選定（全宅連の様式。書式ガイド 4節の選定表）", "",
         "| 質問 | 答え |", "|---|---|"]
    for k, v in sel["答え"].items():
        if v:
            L.append(f"| {k} | {v} |")
    L += ["", "| 書類 | 選んだ書式 | 様式の版 | 選べなかった理由 |", "|---|---|---|---|",
          f"| 重要事項説明書 | {sel['重説'] or '—'} | {KNOWN_VERSION['重説'] if sel['重説'] else ''} | {sel['重説の理由']} |",
          f"| 売買契約書 | {sel['契約書'] or '—'} | {KNOWN_VERSION['契約書'] if sel['契約書'] else ''} | {sel['契約書の理由']} |", ""]
    for x in sel["食い違い"]:
        L.append(f"- ⚠ 食い違い：{x}")
    for x in sel["注意"]:
        L.append(f"- 注意：{x}")
    if orig:
        L += ["", f"**書式の原本の点検**（{orig['フォルダ']}）：" + (
            "18点そろっている。版は今の版と同じ。" if not (orig["足りない"] or orig["版が変わった"]) else "")]
        for x in orig["足りない"]:
            L.append(f"- 足りない：{x}.docx")
        for x in orig["版が変わった"]:
            L.append(f"- ⚠ 版が変わった：{x['書式']}（{x['前の版']} → {x['今の版']}）。fill_form.py template で欄の番号を出し直し、check_forms.py を動かし、04_様式の対応表を直す")
        if orig["知らない書式"]:
            L.append("- 表にない書式：" + "、".join(orig["知らない書式"]) + "（書式ガイド 4節に行を足す）")
    else:
        L += ["", "書式の原本は点検していない（--書式 で原本のフォルダを渡すと、そろっているかと版を点検する）。"]
    if not maps_ok:
        L += ["", "※ 地図の結果（02_調査/地図/地図の結果.json）がないため、用途地域・ハザードは「要確認」のまま。先に from_touki.py を動かす。"]
    L += ["", "## 2. 数字と日付の点検", "", "| 点検 | 結果 | 内容 |", "|---|---|---|"]
    for c in chk:
        L.append(f"| {c['点検']} | {c['結果']} | {c['内容']} |")
    for doc, title in (("重説", "3. 重要事項説明書の材料"), ("契約書", "4. 売買契約書の材料")):
        L += ["", f"## {title}", ""]
        if doc == "重説":
            L += ["欄の番号（Ⅰ-4 など）は土地建物用の並び。土地用・区分所有用は番号が少し違うので、項目の名前で合わせる。"
                  "区分所有用は、このほかに管理・修繕積立金・専有部分の用途制限などの欄がある（管理会社の「重要事項調査報告書」で書く）。", ""]
        L += ["| 欄 | 項目 | 値 | 状態 | 出典・メモ |", "|---|---|---|---|---|"]
        for it in Z.items:
            if it["書類"] != doc:
                continue
            memo = "　".join(x for x in (it["出典"], it["メモ"]) if x)
            L.append(f"| {it['欄']} | {it['項目']} | {it['値']} | {it['状態']} | {memo} |")
    L += ["", "## 5. 役所・現地・売主に確かめること（照会先ごと）", ""]
    by = {}
    for it in Z.items:
        if it["状態"] == "要確認" or (it["状態"] == "公開データの目安"):
            by.setdefault(it["照会先"] or "（照会先は担当が決める）", []).append(it)
    for ask, its in by.items():
        L.append(f"**{ask}**")
        for it in its:
            L.append(f"- [ ] {it['書類']} {it['欄']}：{it['項目']}" + (f"（目安：{it['値']}）" if it["値"] else ""))
        L.append("")
    L += ["## 6. 人が記入する欄", ""]
    for it in Z.items:
        if it["状態"] == "人が記入":
            L.append(f"- {it['書類']} {it['欄']}：{it['項目']}" + (f"（{it['メモ']}）" if it["メモ"] else ""))
    n = {}
    for it in Z.items:
        n[it["状態"]] = n.get(it["状態"], 0) + 1
    L += ["", "## 7. 次にすること", "",
          "1. 5節を、調査AIと担当者が役所・現地・売主に確かめる（確かめた値と日付・相手を調査報告書に書く）",
          "2. パソコンで、04_契約書類の書式/fill_form.py template で選んだ書式の欄の番号を出し、この材料の「登記・合意条件・会社の情報・計算」と、確かめた値を、番号ごとの値のファイルにする（書式ガイド 6節）",
          "3. fill_form.py fill で下書きを作り、dump --empty で空欄を見て、05_チェックリスト/重説・契約書の点検表で点検する",
          "4. 宅地建物取引士が確かめて確定する（承認⑤）",
          "", "欄の数：" + "・".join(f"{k} {v}" for k, v in n.items())]
    return "\n".join(L) + "\n"


def main(argv):
    if len(argv) < 3:
        print(__doc__)
        print("契約の条件の例 =", json.dumps(EXAMPLE, ensure_ascii=False, indent=1))
        return 2
    args = argv[1:]
    orig_dir = out_dir = None
    for flag in ("--書式", "--出力"):
        if flag in args:
            i = args.index(flag)
            if flag == "--書式":
                orig_dir = args[i + 1]
            else:
                out_dir = args[i + 1]
            del args[i:i + 2]
    case_dir, cond_path = args[0], args[1]
    cond = json.load(open(cond_path, encoding="utf-8"))
    tpath = os.path.join(case_dir, "00_お預かり資料", "登記", "登記の読み取り.json")
    if not os.path.exists(tpath):
        raise SystemExit("登記の読み取り.json がない：" + tpath)
    touki = json.load(open(tpath, encoding="utf-8"))
    mpath = os.path.join(case_dir, "02_調査", "地図", "地図の結果.json")
    maps = json.load(open(mpath, encoding="utf-8")) if os.path.exists(mpath) else None
    places = {}
    for p in glob.glob(os.path.join(case_dir, "02_調査", "場所", "土地*_場所.json")):
        m = re.search(r"土地(\d+)_場所", os.path.basename(p))
        if m:
            places[int(m.group(1))] = json.load(open(p, encoding="utf-8"))
    name = cond.get("物件名") or touki.get("物件名") or "物件"
    sel = select_forms(cond.get("書式の選択"), touki)
    orig = check_originals(orig_dir) if orig_dir else None
    changed = {x["書式"] for x in (orig or {}).get("版が変わった", [])}
    Z = build(touki, cond, sel, maps, places, changed)
    chk = checks(cond, sel)
    for k in ("重説", "契約書"):
        if sel.get(k) and orig and sel[k] in orig["足りない"]:
            chk.append({"点検": f"選んだ{k}の原本", "結果": "要確認", "内容": f"{sel[k]}.docx が原本のフォルダにない"})
        if sel.get(k) in changed:
            chk.append({"点検": f"選んだ{k}の版", "結果": "要確認", "内容": f"{sel[k]} の版が変わった。欄の番号・条番号を新しい版で確かめ直す"})
    out_dir = out_dir or os.path.join(case_dir, "08_契約")
    os.makedirs(out_dir, exist_ok=True)
    base = os.path.join(out_dir, f"重説・契約書の材料（{name}）_{YYMMDD}")
    with open(base + ".md", "w", encoding="utf-8") as f:
        f.write(to_md(name, sel, Z, chk, orig, maps is not None))
    res = {"物件名": name, "作成日": TODAY, "書式の選定": sel, "様式の版（今）": KNOWN_VERSION, "点検": chk,
           "書式の原本の点検": orig, "材料": Z.items}
    with open(base + ".json", "w", encoding="utf-8") as f:
        json.dump(res, f, ensure_ascii=False, indent=1)
    n = {}
    for it in Z.items:
        n[it["状態"]] = n.get(it["状態"], 0) + 1
    print(json.dumps({"材料": base + ".md", "重説": sel["重説"] or sel["重説の理由"], "契約書": sel["契約書"] or sel["契約書の理由"],
                      "欄の数": n, "要確認の点検": [c for c in chk if c["結果"] == "要確認"],
                      "書式の原本": (orig and {"足りない": orig["足りない"], "版が変わった": orig["版が変わった"]})}, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
