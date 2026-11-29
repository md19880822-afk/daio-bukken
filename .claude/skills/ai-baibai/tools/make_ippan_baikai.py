#!/usr/bin/env python3
"""一般媒介契約書（A3）の会社の様式を作る道具。

会社の専任媒介契約書（A3）（SharePoint 00_フォーマット/04_媒介時書類）と同じ作り・同じ会社の書き方で、
国土交通省の標準媒介契約約款のうち「標準一般媒介契約約款」（令和6年4月1日施行 国土交通省告示第34号）の
一般媒介契約書と一般媒介契約約款を、そのままの文言で入れる。

使い方:
  python3 make_ippan_baikai.py "一般媒介契約書（A3）_YYMMDD.xlsx"

できるもの（2枚。どちらも A3 横）:
  一般媒介契約書   … 左：契約型式・当事者・1 依頼する乙以外の業者（明示型）・2 甲の通知義務・3 乙の義務・4 業務・5 建物状況調査
                     右：6 指定流通機構への登録の有無・7 有効期間・8 約定報酬額・9 受領の時期・10 特約事項・別表（目的物件の表示・媒介価額）
  一般媒介契約約款 … 第1条〜第20条

会社の書き方（専任媒介契約書（A3）と同じにしたところ）:
  依頼の内容「売却」、標準約款に基づく旨の一文、約定報酬額「税抜売買価格×３％＋６万円」、受領の時期「売買残代金の決済時」、
  特約事項の固定資産税台帳の委任、甲の住所・氏名を2人分、個人事業主の読み替えの注記
値を入れるセルは fill_satei_template.py に「一般媒介」として登録してある（CELLS）。
"""
import math
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

COMPANY = {
    "商号": "株式会社大央ハウジング",
    "代表者": "代表取締役社長　前盛大旗",
    "所在地": "沖縄県那覇市泊二丁目16番地1",  # 会社の基本情報（那覇本社）。専任・専属専任の様式の「泊一丁目」とは食い違うので要確認
    "免許": "沖縄県知事（　9　）第　2427　号",
}
SOURCE = "標準媒介契約約款（平成2年建設省告示第115号、最終改正 令和6年4月1日国土交通省告示第34号）の標準一般媒介契約約款による"

MINCHO = "ＭＳ 明朝"
THIN = Side(style="thin", color="000000")
HAIR = Side(style="hair", color="808080")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FILL = PatternFill("solid", fgColor="F2F2F2")
INPUT = PatternFill("solid", fgColor="FFFDE7")  # 値を入れる欄（印刷にはほとんど出ない薄い色）

# 左半分 B〜I、右半分 K〜R（J は間）
L0, L1, R0, R1 = 2, 9, 11, 18
COLW = 11.5

TYPES = [
    ("専属専任媒介\n契約型式", "・依頼者は、目的物件の売買又は交換の媒介又は代理を、当社以外の宅地建物取引業者に重ねて依頼することができません。\n"
                        "・依頼者は、自ら発見した相手方と売買又は交換の契約を締結することができません。\n"
                        "・当社は、目的物件を国土交通大臣が指定した指定流通機構に登録します。"),
    ("専任媒介\n契約型式", "・依頼者は、目的物件の売買又は交換の媒介又は代理を、当社以外の宅地建物取引業者に重ねて依頼することができません。\n"
                      "・依頼者は、自ら発見した相手方と売買又は交換の契約を締結することができます。\n"
                      "・当社は、目的物件を国土交通大臣が指定した指定流通機構に登録します。"),
    ("一般媒介\n契約型式", "・依頼者は、目的物件の売買又は交換の媒介又は代理を、当社以外の宅地建物取引業者に重ねて依頼することができます。\n"
                      "・依頼者は、自ら発見した相手方と売買又は交換の契約を締結することができます。"),
]

YAKKAN = [
    ("（目的）", "第１条　この約款は、宅地又は建物の売買又は交換の一般媒介契約について、当事者が契約の締結に際して定めるべき事項及び当事者が契約の履行に関して互いに遵守すべき事項を明らかにすることを目的とします。"),
    ("（当事者の表示と用語の定義）", "第２条　この約款においては、媒介契約の当事者について、依頼者を「甲」、依頼を受ける宅地建物取引業者を「乙」と表示します。\n"
     "２　この約款において、「一般媒介契約」とは、甲が依頼の目的である宅地又は建物（以下「目的物件」といいます。）の売買又は交換の媒介又は代理を乙以外の宅地建物取引業者に重ねて依頼することができるものとする媒介契約をいいます。"),
    ("（目的物件の表示等）", "第３条　目的物件を特定するために必要な表示及び目的物件を売買すべき価額又は交換すべき評価額（以下「媒介価額」といいます。）は、一般媒介契約書の別表に記載します。"),
    ("（重ねて依頼をする宅地建物取引業者の明示）", "第４条　甲は、目的物件の売買又は交換の媒介又は代理を乙以外の宅地建物取引業者に重ねて依頼するときは、その宅地建物取引業者を乙に明示しなければなりません。\n"
     "２　一般媒介契約の締結時においてすでに依頼をしている宅地建物取引業者の商号又は名称及び主たる事務所の所在地は、一般媒介契約書に記載するものとし、その後において更に他の宅地建物取引業者に依頼をしようとするときは、甲は、その旨を乙に通知するものとします。"),
    ("（宅地建物取引業者の義務等）", "第５条　乙は、次の事項を履行する義務を負います。\n"
     "一　契約の相手方との契約条件の調整等を行い、契約の成立に向けて積極的に努力すること。\n"
     "二　目的物件の売買又は交換の申込みがあったときは、甲に対して、遅滞なく、その旨を報告すること。\n"
     "２　乙は、前項に掲げる義務を履行するとともに、次の業務を行います。\n"
     "一　媒介価額の決定に際し、甲に、その価額に関する意見を述べるときは、根拠を示して説明を行うこと。\n"
     "二　甲が乙に目的物件の購入又は取得を依頼した場合にあっては、甲に対して、目的物件の売買又は交換の契約が成立するまでの間に、宅地建物取引士をして、宅地建物取引業法第35条に定める重要事項について、宅地建物取引士が記名した書面を交付（宅地建物取引業法第35条第８項又は第９項の規定による提供を含みます。）して説明させること。\n"
     "三　目的物件の売買又は交換の契約が成立したときは、甲及び甲の相手方に対して、遅滞なく、宅地建物取引業法第37条に定める書面を作成し、宅地建物取引士に当該書面に記名させた上で、これを交付（宅地建物取引業法第37条第４項の規定による提供を含みます。）すること。\n"
     "四　甲に対して、登記、決済手続等の目的物件の引渡しに係る事務の補助を行うこと。\n"
     "五　その他一般媒介契約書に記載する業務を行うこと。"),
    ("（媒介価額の変更の助言等）", "第６条　媒介価額が地価や物価の変動その他事情の変更によって不適当と認められるに至ったときは、乙は、甲に対して、媒介価額の変更について根拠を示して助言します。\n"
     "２　甲は、媒介価額を変更しようとするときは、乙にその旨を通知します。この場合において、価額の変更が引上げであるとき（甲が乙に目的物件の購入又は取得を依頼した場合にあっては、引下げであるとき）は、乙の承諾を要します。\n"
     "３　乙は、前項の承諾を拒否しようとするときは、その根拠を示さなければなりません。"),
    ("（建物状況調査を実施する者のあっせん）", "第７条　乙は、この媒介契約において建物状況調査を実施する者のあっせんを行うこととした場合にあっては、甲に対して、建物状況調査を実施する者をあっせんしなければなりません。"),
    ("（有効期間）", "第８条　一般媒介契約の有効期間は、３ヶ月を超えない範囲で、甲乙協議の上、定めます。"),
    ("（指定流通機構への登録）", "第９条　乙は、この媒介契約において目的物件を指定流通機構に登録することとした場合にあっては、当該目的物件を一般媒介契約書に記載する指定流通機構に登録しなければなりません。"),
    ("（報酬の請求）", "第10条　乙の媒介によって目的物件の売買又は交換の契約が成立したときは、乙は、甲に対して、報酬を請求することができます。ただし、売買又は交換の契約が停止条件付契約として成立したときは、乙は、その条件が成就した場合にのみ報酬を請求することができます。\n"
     "２　前項の報酬の額は、国土交通省告示に定める限度額の範囲内で、甲乙協議の上、定めます。"),
    ("（報酬の受領の時期）", "第11条　乙は、宅地建物取引業法第37条に定める書面を作成し、これを成立した契約の当事者に交付（宅地建物取引業法第37条第４項の規定による提供を含みます。）した後でなければ、前条第1項の報酬（以下「約定報酬」といいます。）を受領することができません。\n"
     "２　目的物件の売買又は交換の契約が、代金又は交換差金についての融資の不成立を解除条件として締結された後、融資の不成立が確定した場合、又は融資が不成立のときは甲が契約を解除できるものとして締結された後、融資の不成立が確定し、これを理由として甲が契約を解除した場合は、乙は、甲に、受領した約定報酬の全額を遅滞なく返還しなければなりません。ただし、これに対しては、利息は付さないこととします。"),
    ("（特別依頼に係る費用）", "第12条　甲が乙に特別に依頼した広告の料金又は遠隔地への出張旅費は甲の負担とし、甲は、乙の請求に基づいて、その実費を支払わなければなりません。"),
    ("（直接取引）", "第13条　一般媒介契約の有効期間内又は有効期間の満了後２年以内に、甲が乙の紹介によって知った相手方と乙を排除して目的物件の売買又は交換の契約を締結したときは、乙は、甲に対して、契約の成立に寄与した割合に応じた相当額の報酬を請求することができます。"),
    ("（費用償還の請求）", "第14条　一般媒介契約の有効期間内に甲が乙に明示していない宅地建物取引業者に目的物件の売買又は交換の媒介又は代理を依頼し、これによって売買又は交換の契約を成立させたときは、乙は、甲に対して、一般媒介契約の履行のために要した費用の償還を請求することができます。\n"
     "２　前項の費用の額は、約定報酬額を超えることはできません。"),
    ("（依頼者の通知義務）", "第15条　甲は、一般媒介契約の有効期間内に、自ら発見した相手方と目的物件の売買若しくは交換の契約を締結したとき、又は乙以外の宅地建物取引業者の媒介若しくは代理によって目的物件の売買若しくは交換の契約を成立させたときは、乙に対して遅滞なくその旨を通知しなければなりません。\n"
     "２　甲が前項の通知を怠った場合において、乙が売買又は交換の契約の成立後善意で甲のために一般媒介契約の事務の処理に要する費用を支出したときは、乙は、甲に対して、その費用の償還を請求することができます。"),
    ("（更新）", "第16条　一般媒介契約の有効期間は、甲及び乙の合意に基づき、更新することができます。\n"
     "２　有効期間の更新をしようとするときは、有効期間の満了に際して甲から乙に対し文書等でその旨を申し出るものとします。\n"
     "３　前２項の規定による有効期間の更新に当たり、甲乙間で一般媒介契約の内容について別段の合意がなされなかったときは、従前の契約と同一内容の契約が成立したものとみなします。"),
    ("（契約の解除）", "第17条　甲又は乙が一般媒介契約に定める義務の履行に関してその本旨に従った履行をしない場合には、その相手方は、相当の期間を定めて履行を催告し、その期間内に履行がないときは、一般媒介契約を解除することができます。\n"
     "第18条　次のいずれかに該当する場合においては、甲は、一般媒介契約を解除することができます。\n"
     "一　乙が一般媒介契約に係る業務について信義を旨とし誠実に遂行する義務に違反したとき。\n"
     "二　乙が一般媒介契約に係る重要な事項について故意若しくは重過失により事実を告げず、又は不実のことを告げる行為をしたとき。\n"
     "三　乙が宅地建物取引業に関して不正又は著しく不当な行為をしたとき。"),
    ("（反社会的勢力の排除）", "第19条　甲及び乙は、それぞれ相手方に対し、次の事項を確約します。\n"
     "一　自らが、暴力団、暴力団関係企業、総会屋若しくはこれらに準ずる者又はその構成員（以下これらを総称して「反社会的勢力」といいます。）でないこと。\n"
     "二　自らの役員（業務を執行する社員、取締役、執行役又はこれらに準ずる者をいいます。）が反社会的勢力でないこと。\n"
     "三　反社会的勢力に自己の名義を利用させ、一般媒介契約を締結するものでないこと。\n"
     "四　一般媒介契約の有効期間内に、自ら又は第三者を利用して、次の行為をしないこと。\n"
     "　イ　相手方に対する脅迫的な言動又は暴力を用いる行為\n"
     "　ロ　偽計又は威力を用いて相手方の業務を妨害し、又は信用を毀損する行為\n"
     "２　一般媒介契約の有効期間内に、甲又は乙が次のいずれかに該当した場合には、その相手方は、何らの催告を要せずして、一般媒介契約を解除することができます。\n"
     "一　前項第１号又は第２号の確約に反する申告をしたことが判明した場合\n"
     "二　前項第３号の確約に反し契約をしたことが判明した場合\n"
     "三　前項第４号の確約に反する行為をした場合\n"
     "３　乙が前項の規定により一般媒介契約を解除したときは、甲に対して、約定報酬額に相当する金額（既に約定報酬の一部を受領している場合は、その額を除いた額とします。なお、この媒介に係る消費税額及び地方消費税額の合計額に相当する額を除きます。）を違約金として請求することができます。"),
    ("（特約）", "第20条　この約款に定めがない事項については、甲及び乙が協議して別に定めることができます。\n"
     "２　この約款の各条項の定めに反する特約で甲に不利なものは無効とします。"),
]

NO_HEAD = set("、。，．）」』】〕〉》）］ゃゅょっぁぃぅぇぉャュョッァィゥェォー・：；？！")


def wrap_ja(text, cpl):
    out, cur = [], ""
    for ch in text:
        if len(cur) >= cpl and ch not in NO_HEAD:
            out.append(cur)
            cur = "　" if out and text.startswith(("一", "二", "三", "四", "五", "　イ", "　ロ")) is False else ""
            cur = ""
        cur += ch
    if cur or not out:
        out.append(cur)
    # 2行目からは1文字下げる（号・項の見やすさ）
    return [out[0]] + ["　" + ln for ln in out[1:]]


CELLS = {}  # 値を入れるセル（fill_satei_template.py と同じ名前）。build() のなかで決まる


ROWH = 11.0  # 方眼紙の1行の高さ（pt）。左右の欄が互いの行の高さに引っぱられないよう、行の高さはそろえ、文章は行をまとめて入れる


class Sheet:
    def __init__(self, ws):
        self.ws = ws
        self.r = {"L": 1, "R": 1}

    @staticmethod
    def width(c0, c1):
        return sum(COLW for _ in range(c0, c1 + 1))

    @staticmethod
    def height(txt, width, size):
        cpl = max(4, width / (size / 11 * 2.2))  # 全角の文字数（1行）。少し少なめに見積もって、文字が切れないようにする
        lines = sum(max(1, math.ceil(len(line) / cpl)) for line in str(txt or " ").split("\n"))
        return lines * size * 1.5 + 4

    def row(self, side, cells, minh=None):
        """1段に並ぶ欄をまとめて置く。cells = [(文字, c0, c1, 設定)]。段の行数は一番高い欄に合わせる。"""
        a, b = (L0, L1) if side == "L" else (R0, R1)
        hs = []
        for txt, c0, c1, o in cells:
            c0 = a if c0 is None else c0
            c1 = b if c1 is None else c1
            hs.append(self.height(txt, self.width(c0, c1), o.get("size", 9)))
        n = max(1, math.ceil(max(hs + [minh or 0]) / ROWH))
        r = self.r[side]
        ws = self.ws
        for txt, c0, c1, o in cells:
            c0 = a if c0 is None else c0
            c1 = b if c1 is None else c1
            if c1 > c0 or n > 1:
                ws.merge_cells(start_row=r, start_column=c0, end_row=r + n - 1, end_column=c1)
            for rr in range(r, r + n):
                for c in range(c0, c1 + 1):
                    x = ws.cell(rr, c)
                    # まとめた行の下のほうのセルにも書式を付けておく（空のままだと、印刷のときに表の終わりとみなされて文字が切れる）
                    x.font = Font(name=MINCHO, size=o.get("size", 9))
                    if o.get("fill"):
                        x.fill = o["fill"]
                    if o.get("border"):
                        x.border = Border(left=THIN if c == c0 else None, right=THIN if c == c1 else None,
                                          top=THIN if rr == r else None, bottom=THIN if rr == r + n - 1 else None)
            cell = ws.cell(r, c0, txt)
            cell.font = Font(name=MINCHO, size=o.get("size", 9), bold=o.get("bold", False))
            cell.alignment = Alignment(wrap_text=True, vertical=o.get("valign", "top" if n > 1 else "center"), horizontal=o.get("align", "left"))
            if o.get("key"):
                CELLS[o["key"]] = f"{ws.title}!{get_column_letter(c0)}{r}"
        self.r[side] += n
        return r

    def text(self, side, txt, c0=None, c1=None, minh=None, **o):
        return self.row(side, [(txt, c0, c1, o)], minh=minh)

    def gap(self, side, h=6):
        self.r[side] += 1


def build(path):
    CELLS.clear()
    wb = Workbook()
    ws = wb.active
    ws.title = "一般媒介契約書"
    for c in range(1, R1 + 2):
        ws.column_dimensions[get_column_letter(c)].width = COLW
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["J"].width = 4
    S = Sheet(ws)

    # ---------- 左：契約書
    S.text("L", "一　般　媒　介　契　約　書", size=16, bold=True, align="center", minh=28)
    S.text("L", "依頼の内容　　売却", c0=L0, c1=L1, size=10, align="right", key="依頼の内容")
    S.text("L", "この媒介契約は、国土交通省が定めた標準媒介契約約款に基づく契約です。", size=9, bold=True)
    S.text("L", "この契約は、次の３つの契約型式のうち、一般媒介契約型式です。なお、依頼者は、重ねて依頼する宅地建物取引業者を明示する義務を負います。"
                "重ねて依頼する宅地建物取引業者を明示しない契約とする場合は、その旨を特約するものとします。", size=9, border=True)
    for name, desc in TYPES:
        S.row("L", [(name, L0, L0 + 1, dict(size=9, bold=name.startswith("一般"), align="center", border=True, valign="center",
                                             fill=FILL if name.startswith("一般") else None)),
                    (desc, L0 + 2, L1, dict(size=8.5, border=True))])
    S.gap("L")
    S.text("L", "依頼者甲は、この契約書及び一般媒介契約約款により、別表に表示する不動産（目的物件）に関する売買（交換）の媒介を宅地建物取引業者乙に依頼し、乙はこれを承諾します。", size=9)
    S.text("L", "　　　　年　　月　　日", c0=L0 + 4, c1=L1, size=9, align="right", key="契約日", fill=INPUT)
    # 甲（2人分）
    for i in (1, 2):
        S.row("L", [("甲・依頼者" if i == 1 else "", L0, L0 + 1, dict(bold=True)), ("住所", L0 + 2, L0 + 2, {}),
                    ("", L0 + 3, L1, dict(key=f"甲{i}の住所", fill=INPUT))], minh=20)
        S.row("L", [("", L0, L0 + 1, {}), ("氏名", L0 + 2, L0 + 2, {}), ("", L0 + 3, L1 - 1, dict(key=f"甲{i}の氏名", fill=INPUT)),
                    ("印", L1, L1, dict(align="center"))], minh=20)
    for label, val, key in (("商号（名称）", COMPANY["商号"], "乙の商号"), ("代表者", COMPANY["代表者"], "乙の代表者"),
                            ("主たる事務所の所在地", COMPANY["所在地"], "乙の所在地"), ("免許証番号", COMPANY["免許"], "乙の免許")):
        S.row("L", [("乙・宅地建物取引業者" if label == "商号（名称）" else "", L0, L0 + 1, dict(bold=True)), (label, L0 + 2, L0 + 3, {}),
                    (val + ("　　　　印" if label == "代表者" else ""), L0 + 4, L1, dict(key=key))])
    S.text("L", "【個人事業主については｢当社｣を｢当事業者｣に読み替えるものとする】", size=8)
    S.gap("L")
    # 1 依頼する乙以外の業者
    S.text("L", "１　依頼する乙以外の宅地建物取引業者", size=10, bold=True)
    S.row("L", [("（商号又は名称）", L0, L0 + 3, dict(align="center", border=True, fill=FILL)),
                ("（主たる事務所の所在地）", L0 + 4, L1, dict(align="center", border=True, fill=FILL))])
    for i in (1, 2, 3):
        S.row("L", [("", L0, L0 + 3, dict(border=True, key=f"他の業者{i}の商号", fill=INPUT)),
                    ("", L0 + 4, L1, dict(border=True, key=f"他の業者{i}の所在地", fill=INPUT))], minh=20)
    # 2 甲の通知義務
    S.text("L", "２　甲の通知義務", size=10, bold=True)
    for t in ("一　甲は、この媒介契約の有効期間内に１に表示する宅地建物取引業者以外の宅地建物取引業者に重ねて目的物件の売買又は交換の媒介又は代理を依頼しようとするときは、乙に対して、その旨を通知する義務を負います。",
              "二　甲は、この媒介契約の有効期間内に、自ら発見した相手方と売買若しくは交換の契約を締結したとき、又は乙以外の宅地建物取引業者の媒介若しくは代理によって売買若しくは交換の契約を締結させたときは、乙に対して、遅滞なくその旨を通知する義務を負います。",
              "三　一及び二の通知を怠った場合には、乙は、一般媒介契約約款の定めにより、甲に対して、費用の償還を請求することができます。"):
        S.text("L", t, c0=L0, c1=L1, size=8.5)
    # 3 乙の義務
    S.text("L", "３　成約に向けての乙の義務", size=10, bold=True)
    for t in ("一　乙は、契約の相手方との契約条件の調整等を行い、契約の成立に向けて積極的に努力します。",
              "二　乙は、目的物件の売買又は交換の申込みがあったときは、甲に対し、遅滞なく、その旨を報告します。"):
        S.text("L", t, size=8.5)
    # 4 業務
    S.text("L", "４　媒介に係る乙の業務", size=10, bold=True)
    S.text("L", "乙は、３に掲げる義務を履行するとともに、次の業務を行います。", size=8.5)
    for t in ("一　乙は、甲に対し、目的物件を売買すべき価額又は評価額について意見を述べるときは、その根拠を明らかにして説明を行います。",
              "二　甲が乙に目的物件の購入又は取得を依頼した場合にあっては、乙は、甲に対し、目的物件の売買又は交換の契約が成立するまでの間に、宅地建物取引士をして、宅地建物取引業法第35条に定める重要事項について、宅地建物取引士が記名した書面を交付（宅地建物取引業法第35条第８項又は第９項の規定による提供を含みます。）して説明させます。",
              "三　乙は、目的物件の売買又は交換の契約が成立したときは、甲及び甲の相手方に対し、遅滞なく、宅地建物取引業法第37条に定める書面を作成し、宅地建物取引士に当該書面に記名させた上で、これを交付（宅地建物取引業法第37条第４項の規定による提供を含みます。）します。",
              "四　乙は、甲に対し、登記、決済手続等の目的物件の引渡しに係る事務の補助を行います。"):
        S.text("L", t, size=8.5)
    S.text("L", "五　その他（　　　　　　　　　　　　　　　　　　　　　　　）", size=8.5, key="その他の業務")
    # ---------- 右：6〜10 と別表
    S.r["R"] = 4
    # 5 建物状況調査（右の上）
    S.row("R", [("５　建物状況調査を実施する者のあっせんの有無", R0, R0 + 5, dict(size=10, bold=True)),
                ("（　有　・　無　）＊", R0 + 6, R1, dict(size=10, align="center", key="建物状況調査のあっせん", fill=INPUT))])
    S.text("R", "＊　目的物件が既存の住宅である場合において、あっせん「無」とするときは、その理由を記入すること。", size=8)
    S.text("R", "（理由）", size=8.5, key="あっせん無の理由", fill=INPUT, minh=26)
    S.text("R", "注　建物状況調査の結果は瑕疵の有無を判定するものではなく、瑕疵がないことを保証するものでもありませんが、住宅の品質に関する情報を提供することにより、"
                "売主・買主が安心して取引ができるよう、目的物件について、目視を中心とした非破壊調査により、劣化事象等の状況を把握し、明らかにするものです。", size=8)

    S.gap("R")
    S.row("R", [("６　指定流通機構への登録の有無", R0, R0 + 4, dict(size=10, bold=True)),
                ("（　有　・　無　）＊", R0 + 5, R1, dict(size=10, align="center", key="登録の有無", fill=INPUT))])
    S.row("R", [("指定流通機構の名称", R0, R0 + 2, {}), ("西日本不動産流通機構", R0 + 3, R1, dict(key="指定流通機構", fill=INPUT))])
    S.text("R", "＊登録をする場合にあっては、当該登録をしようとする指定流通機構の名称を記入する。", size=8)
    S.gap("R")
    S.text("R", "７　有効期間", size=10, bold=True)
    S.text("R", "この媒介契約締結後　　　ヶ月（　　　　年　　月　　日まで）とします。", size=9.5, key="有効期間", fill=INPUT)
    S.gap("R")
    S.text("R", "８　約定報酬額", size=10, bold=True)
    S.text("R", "（消費税及び地方消費税抜き報酬額）税抜売買価格×３％＋６万円　と消費税額及び地方消費税額の合計額とした額とします。", size=9.5, key="約定報酬額")
    S.gap("R")
    S.text("R", "９　約定報酬の受領の時期", size=10, bold=True)
    S.text("R", "売買残代金の決済時　とします。", size=9.5, key="受領の時期")
    S.gap("R")
    S.text("R", "１０　特約事項", size=10, bold=True)
    S.text("R", "甲は乙及び乙の指定する者に、本契約書別表の目的物件にかかる売買契約に関して必要な固定資産税台帳の閲覧及び評価証明書・公課証明書の取得を委任します。", size=9, border=True)
    S.text("R", "", size=9, border=True, key="特約事項", fill=INPUT, minh=60)
    S.gap("R")
    # 別表
    S.text("R", "別　表", size=11, bold=True, align="center")
    def row4(a, b, c, d, keys=(None, None), h=20):
        S.row("R", [(a, R0, R0 + 1, dict(size=8.5, border=True, fill=FILL, align="center", valign="center")),
                    (b, R0 + 2, R0 + 3, dict(border=True, key=keys[0], fill=INPUT if keys[0] else None)),
                    (c, R0 + 4, R0 + 5, dict(size=8.5, border=True, fill=FILL, align="center", valign="center")),
                    (d, R0 + 6, R1, dict(border=True, key=keys[1], fill=INPUT if keys[1] else None))], minh=h)
    row4("所有者　住所", "", "登記名義人　住所", "", ("所有者の住所", "登記名義人の住所"))
    row4("所有者　氏名", "", "登記名義人　氏名", "", ("所有者の氏名", "登記名義人の氏名"))
    S.row("R", [("所在地", R0, R0 + 1, dict(size=8.5, border=True, fill=FILL, align="center", valign="center")),
                ("", R0 + 2, R1, dict(border=True, key="所在地", fill=INPUT))], minh=22)
    S.text("R", "目的物件の表示（土地）", size=9, bold=True)
    row4("実測（㎡）", "", "地目", "宅地・田・畑・山林・雑種地・その他（　）", ("地積_実測", "地目"))
    row4("公簿（㎡）", "", "権利内容", "所有権・借地権", ("地積_公簿", "権利内容"))
    S.text("R", "目的物件の表示（建物）", size=9, bold=True)
    row4("建築面積（㎡）", "", "種類", "", ("建築面積", "種類"))
    row4("延面積（㎡）", "", "構造", "　　　造　　　葺　　階建", ("延面積", "構造"))
    row4("間取り", "", "", "", ("間取り", None))
    S.text("R", "目的物件の表示（マンション）", size=9, bold=True)
    row4("名称", "", "構造", "　　　造　　　階建", ("マンションの名称", "マンションの構造"))
    row4("階・号室", "　　階　　　号室", "タイプ", "　　ＬＤＫ　　ＤＫ", ("階と号室", "タイプ"))
    row4("専有面積（㎡）", "", "共有持分", "　　　　分の", ("専有面積", "共有持分"))
    S.text("R", "媒介価額", size=9, bold=True)
    row4("本体価額", "円", "消費税額及び地方消費税額の合計額", "円", ("本体価額", "消費税額"))
    S.row("R", [("総額", R0, R0 + 1, dict(border=True, fill=FILL, align="center", valign="center")),
                ("円", R0 + 2, R1, dict(size=11, bold=True, border=True, key="媒介価額_総額", fill=INPUT, align="right"))], minh=22)
    S.row("R", [("備考", R0, R0 + 1, dict(size=8.5, border=True, fill=FILL, align="center", valign="center")),
                ("", R0 + 2, R1, dict(border=True, key="備考", fill=INPUT))], minh=44)
    S.text("R", SOURCE, size=7)

    for rr in range(1, max(S.r.values()) + 1):
        ws.row_dimensions[rr].height = ROWH
    for sh in (ws,):
        sh.page_setup.paperSize = 8  # A3
        sh.page_setup.orientation = "landscape"
        sh.page_setup.fitToWidth = 1
        sh.page_setup.fitToHeight = 1
        sh.sheet_properties.pageSetUpPr.fitToPage = True
        sh.page_margins.left = sh.page_margins.right = 0.4
        sh.page_margins.top = sh.page_margins.bottom = 0.4
        sh.print_area = f"A1:{get_column_letter(R1 + 1)}{max(S.r.values())}"

    # ---------- 約款（1行ずつ。高いまとめたセルは、印刷で文字が切れることがあるため使わない）
    wy = wb.create_sheet("一般媒介契約約款")
    for c in range(1, R1 + 2):
        wy.column_dimensions[get_column_letter(c)].width = COLW
    wy.column_dimensions["A"].width = 2
    wy.column_dimensions["J"].width = 4
    size, lh = 8.5, 12.5
    cpl = int(Sheet.width(L0, L1) / (size / 11 * 2.05)) - 2  # 1行の文字数（少なめ）
    lines = []  # (文字, 太字)
    for title, body in YAKKAN:
        lines.append((title, True))
        for para in body.split("\n"):
            for ln in wrap_ja(para, cpl):
                lines.append((ln, False))
        lines.append(("", False))
    half = math.ceil(len(lines) / 2)
    # 条の途中で左右に分かれないよう、見出しの手前で分ける
    split = next((i for i in range(half, len(lines)) if lines[i][1]), half)
    cols = {"L": lines[:split], "R": lines[split:]}
    top = 3
    wy.merge_cells(start_row=1, start_column=L0, end_row=2, end_column=R1)
    t = wy.cell(1, L0, "一　般　媒　介　契　約　約　款")
    t.font = Font(name=MINCHO, size=14, bold=True)
    t.alignment = Alignment(horizontal="center", vertical="center")
    last = top
    for side, (c0, c1) in (("L", (L0, L1)), ("R", (R0, R1))):
        for i, (txt, bold) in enumerate(cols[side]):
            r = top + i
            wy.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c1)
            x = wy.cell(r, c0, txt)
            x.font = Font(name=MINCHO, size=size, bold=bold)
            x.alignment = Alignment(vertical="center")
            last = max(last, r)
    for rr in range(1, last + 1):
        wy.row_dimensions[rr].height = lh
    wy.page_setup.paperSize = 8
    wy.page_setup.orientation = "landscape"
    wy.page_setup.fitToWidth = 1
    wy.page_setup.fitToHeight = 1
    wy.sheet_properties.pageSetUpPr.fitToPage = True
    wy.page_margins.left = wy.page_margins.right = 0.4
    wy.page_margins.top = wy.page_margins.bottom = 0.4
    wy.print_area = f"A1:{get_column_letter(R1 + 1)}{last}"
    # 値を入れるセルの位置を、隠しシートに書いておく（fill_satei_template.py が読む）
    wm = wb.create_sheet("_入力セル")
    wm["A1"], wm["B1"] = "項目", "セル"
    for i, (k, v) in enumerate(CELLS.items(), 2):
        wm.cell(i, 1, k)
        wm.cell(i, 2, v)
    wm.sheet_state = "hidden"
    wb.save(path)
    return dict(CELLS)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(2)
    cells = build(sys.argv[1])
    import json
    print(json.dumps({"作った様式": sys.argv[1], "値を入れるセル": cells}, ensure_ascii=False, indent=1))
