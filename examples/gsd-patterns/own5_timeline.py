"""統合した Excel の図（パターンA〜E とパターン3）の、コマンドの列の中を、起動される順の横並びに描き直す。

人が手を入れた図のまとまり（左の列の説明・吹き出し・ポイントの箱など）には触らない。
まとまりの中から「起動される物」の図形（サブエージェントの箱・fork skill・矢印・番号）だけを外し、
同じまとまりの中に、次の形で描く。

- 1 つのコマンドの中で起動される物は、左から右へ、起動される順に 1 体ずつ横に並べる
- 自作の物の上にだけ、挿入した場所の札を付ける（plan:pre = 計画の前に挿入、など）。GSD 標準のサブエージェントには付けない
- 置き換えで起動されなくなった GSD 標準のサブエージェントは、置き換えた物の下に灰の点線で描く（同じ場所なので縦）
- fork skill は、誰が呼び、誰が自作サブエージェントを起動するかを、線の横の文字と流れの箱で書く

- GSD 標準のサブエージェントの箱に、役割を 1 行書く（GSD に詳しくない人が読むため）。パターン1・2 の箱にも追加する
- --glossary-row N を付けると、N 行目から「図に出てくるサブエージェント」の一覧を描く（先に Excel で行を空けておく）

使い方: python3 own5_timeline.py 入力.xlsx 出力.xlsx [--glossary-row N]
"""
import os
import re
import sys
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(HERE, "..", "..", "skills", "excel-figure", "scripts"))
import build_own5 as bo  # noqa: E402
from xdraw import Drawing, measure_grid, write_into  # noqa: E402

v4 = bo.v4
PART = "xl/drawings/drawing1.xml"
EMU = 12700
BOX_H, GHOST_H, TAG_H = 56, 40, 26
BOX_HS = {"E": 46}
SKILL_HS = {"E": 40, "3": 60, "B": 62}   # パターン3 は狭い列で役割が 2 行に折り返すので、書類を高くする（下の波線に文が重なった）。E は              # 親の書類を一番下に置くので、fork skill の書類を低くする                # 3 段に積むパターンは、箱を低くして、流れの説明の場所を空ける
TAG_TOP, BOX_TOP = 49, 83          # メインエージェントの下端からの距離
LINK_GAP = 26                      # 線でつなぐ物の間
GAP = 14                      # fork skill と、起動されるサブエージェントの間

G, O, OFF = bo.G, bo.O, bo.OFF

# GSD 標準のサブエージェントの役割（箱の中の 1 行）。出どころは gsd-core v1.23.0 の agents/*.md の description
ROLE = {
    "gsd-roadmapper": "ロードマップを作る",
    "gsd-advisor-researcher": "決め事の選択肢を調べる",
    "gsd-phase-researcher": "実装方法を調べる",
    "gsd-planner": "計画書 PLAN.md を書く",
    "gsd-executor": "実装してコミットする",
    "gsd-verifier": "実装を検証する",
    "gsd-debugger": "不具合の原因を調べる",
}


def role_of(name):
    return next((v for k, v in ROLE.items() if name.startswith(k)), None)


def SK(name, sub):
    return dict(kind="skill", name=name, sub=sub)


def MS(name, sub, role=None):
    """メインエージェントが step で呼んで、自分で実行する独自の skill。"""
    return dict(kind="mskill", name=name, sub=sub, role=role)


# 自作サブエージェントと独自の skill の役割の例。Figma のモックから React の画面を作る場合を、単純にして書く（人の指示）。
# 実際のキットの構成とは違う。GSD に詳しくない人が、動きを思い浮かべられる事を優先する
LIST_SCREENS = "モックの画面を一覧にする"
READ_MOCK = "モックを読み取る"
EXPORT = "モックの画像を書き出す"
BUILD = "React の画面を実装する"
COMPARE = "モックと見比べる"
FIND_GAP = "ずれの原因を調べる"


# パターンの図で、箱の下に紫の書類で描く「作るファイル」。GSD 標準は名前の頭で、自作の物は役割の例で決める
FILE_LINE, FILE_FILL = "7030A0", "EBD9F5"      # 作られるファイルは紫。ほかの線・箱と同じ色にしない
GSD_FILES = {
    "gsd-roadmapper": ["ROADMAP.md", "STATE.md"],
    "gsd-planner": ["PLAN.md"],
    "gsd-executor": ["コード", "SUMMARY.md"],
    "gsd-verifier": ["VERIFICATION.md"],
    "gsd-debugger": ["調査の記録"],
}
# 自作の物には、説明用のファイルを付けない（押さえておくファイルは GSD 標準の物だけ。人の指示）
PAPER_H, PAPER_GAP = 24, 8       # 矢印は引かず、箱のすぐ下に並べる（矢印を増やすと追えなくなる。人の指示）


def files_of(it):
    if it.get("nofile") or it["kind"] in ("off", "doc", "skill"):
        return []
    if "files" in it:
        return it["files"]
    if it["kind"] == "gsd":
        return next((v for k, v in GSD_FILES.items() if it["name"].startswith(k)), [])
    return []


def papers(d, x, y, w, files, linked, arrow=False):
    """箱の下（y は箱の下端）に、作るファイルを 1 つずつ紫の書類で描く。下端の y を返す。

    linked は、箱の下に次の物への線がある時。線を左に寄せるので、書類は右に寄せる。描いた書類も返す。"""
    made = []
    px, total = (x + w * 0.3, w * 0.7) if linked else (x + 8, w - 16)
    side = (total - 6 * (len(files) - 1)) / len(files)
    wide = side >= 58                                   # 横に並ばない時は、縦に積む
    top = y + PAPER_GAP
    for j, f in enumerate(files):
        fx, fy, fw = (px + j * (side + 6), top, side) if wide else (px, top + j * (PAPER_H + 4), total)
        paper = d.shape(fx, fy, fw, PAPER_H, "flowChartDocument", fill=FILE_FILL, line=FILE_LINE, lw=1,
                        text=[[(f, {"bold": True, "size": 8})]], size=8, font=bo.YU, color=bo.INK, ins=(1, 1, 1, 1),
                        anchor="t", name="作るファイル " + f)
        made.append(paper)
        if arrow and (wide or j == 0):
            d.connector((paper.site(0)[0], y), (paper, 0), color=FILE_LINE, lw=1.5, name="書く")
    return (top + PAPER_H if wide else top + len(files) * (PAPER_H + 4) - 4), made


# パターンの中の通番。コマンド・サブエージェント・skill・できるファイルに、左の列から順に ①② と振る（人の指示）。
# 線の横の (1) (2) はやめ、図形の左上の角に付ける。skill の実行の流れの小さな図だけは、[1] [2] にして区別する
class Counter:
    def __init__(self):
        self.n = 0

    def next(self):
        self.n += 1
        return str(self.n)


BADGE = 16


def badge(d, x, y, mark, inside=False):
    """図形の左上の角（x, y）に、丸で囲んだ通番を付ける。inside は、書類の中の左に置く時。

    ①② の字は小さくて読めなかったので、丸の図形の中に数字を書く（50 を超えても使える）。"""
    bx, by = (x + 5, y + 3) if inside else (x - BADGE / 2, y - BADGE / 2)
    d.shape(bx, by, BADGE, BADGE, "ellipse", fill="FFFFFF", line="404040", lw=0.75,
            text=[[(mark, {"bold": True, "size": 8.5})]], size=8.5, font=bo.YU, color=bo.INK, ins=(0, 0, 0, 0),
            wrap="none", name="通番（重なり可）")


BAND_GAP = 8                       # 帯と、下の判定の箱の間
BAND_PAPER_H, BAND_PAPER_GAP = 24, 4
BAND_TITLE = "このコマンドでできる主なファイル"
# 人が置いた吹き出し（config.json の説明）とメモのセルが列の下に重なっている所は、帯を箱のすぐ下に置く
BAND_UNDER = {("A", "np"), ("B", "np")}


def band_h(n):
    return 17 + n * BAND_PAPER_H + (n - 1) * BAND_PAPER_GAP + 6


def band_top(can_top, n=1):
    return can_top - BAND_GAP - band_h(n)


def band(d, cx, cw, can_top, files, top=None, counter=None):
    """コマンドの列の一番下に、その列でできるファイルを、列の幅いっぱいの紫の書類で、縦に積む。

    箱のすぐ下に置くと、その箱だけが作るように見え、隣の物が何のために動くのかが分からなくなる。
    横に並べても、真上にある箱が作るように見える（人の指摘）。だから 1 つずつ横長にして、縦に積む。"""
    if not files:
        return
    n = len(files)
    x, w, y = cx + 8, cw - 16, band_top(can_top, n) if top is None else top
    d.shape(x, y, w, band_h(n), "roundRect", fill=None, line=FILE_LINE, lw=0.75, adj=6000, dash="dash", name="作るファイル 枠")
    d.text(x + 6, y + 2, w - 12, 12, BAND_TITLE, size=8.5, font=bo.YU, color=FILE_LINE, bold=True, wrap="none",
           name="作るファイル 見出し")
    for j, f in enumerate(files):
        d.shape(x + 6, y + 17 + j * (BAND_PAPER_H + BAND_PAPER_GAP), w - 12, BAND_PAPER_H, "flowChartDocument",
                fill=FILE_FILL, line=FILE_LINE, lw=1, text=[[(f, {"bold": True, "size": 9.5})]], size=9.5, font=bo.YU,
                color=bo.INK, ins=(1, 2, 1, 1), anchor="t", name="作るファイル " + f)
        if counter:                                     # 書類の上に重ねるので、書類の後に描く
            badge(d, x + 6, y + 17 + j * (BAND_PAPER_H + BAND_PAPER_GAP), counter.next(), inside=True)


def column_files(items):
    out = []
    for it in items:
        for f in files_of(it):
            if f not in out:
                out.append(f)
    return out


def legend_file(d, x, y, arrow=False):
    """凡例の下に足す 1 行。紫の矢印（作る）と、紫の書類（作るファイル）。"""
    if arrow:
        d.connector((x, y + 9), (x + 15, y + 9), color=FILE_LINE, lw=1.5, name="凡例のファイルの線")
    d.shape(x + 18, y + 2, 16, 14, "flowChartDocument", fill=FILE_FILL, line=FILE_LINE, lw=0.75, name="凡例のファイル")
    d.text(x + 40, y, 290, 18, "紫の書類 = そのコマンドでできる主なファイル（列の下）", size=9.5, font=bo.UD, color=bo.INK,
           name="凡例のファイルの文")


def purple_legend(el):
    """まとまりの中の凡例に「書く」の緑の線があれば、紫に変える（ファイルを作る線を紫にしたため）。変えたかも返す。"""
    def fix(m):
        if 'name="書く"' not in m.group(0):
            return m.group(0)
        return re.sub(r'<a:schemeClr val="accent3"\s*/>|<a:schemeClr val="accent3">.*?</a:schemeClr>',
                      f'<a:srgbClr val="{FILE_LINE}"/>', m.group(0), flags=re.S)
    new = re.sub(r"<xdr:cxnSp[ >].*?</xdr:cxnSp>", fix, el, flags=re.S)
    return new, new != el or FILE_LINE in el


def DOC(*lines):
    return dict(kind="doc", name=lines[0], lines=list(lines))


def S(tag, *stack, by="spawn", call=None, links=None):
    """起動される場所 1 つ。tag は札（場所, 説明）。stack は上から下へ描く物。

    by は、メインエージェントから一番上の物への線の種類。call はその線の横の文字。
    links は、stack の中で上の物から下の物へ引く線の横の文字（fork skill が起動する所）。"""
    return dict(tag=tag, stack=list(stack), by=by, call=call, links=links or {})


# 札は、自作の物を挿入した場所にだけ付ける。GSD 標準のサブエージェント（緑の箱）には付けない
# （「本体」の札を緑の箱ごとに付けたら、本体がいくつもあるように読まれた。人の指摘）
BODY = None
WORK = {"discuss": "相談", "plan": "計画", "execute": "実装", "verify": "人の確認"}


def pre(cmd):
    return (cmd + ":pre", WORK[cmd] + "の前に挿入")


def post(cmd):
    return (cmd + ":post", WORK[cmd] + "の後に挿入")


CALL = "メインが skill を実行"      # 前は「Skill の道具で呼ぶ」。何を言っているか分かりにくい（人の指摘）
BY_FORK = "skill の指示で起動"
BY_SKILL = ("spawn", "この指示で起動")   # SKILL.md に「own-○○ で実行する」と書いてあるので、自作サブエージェントが起動される
NOTE_DISCUSS = bo.DISCUSS_TXT["name"]


def step_slots(fork):
    def slot(tag, name, role, sub, *more):
        if not fork:
            return S(tag, O(name, sub, role=role), *more)
        # 起きる順に描く（人の指摘）。メインが skill を実行する → SKILL.md の指示で、自作サブエージェントが起動される
        return S(tag, SK("gsd-" + name + "/\nSKILL.md", None), O(name, sub, role=role), *more,
                 by="read", call="skill を実行", links={0: BY_SKILL})

    return {
        "np": [S(BODY, G(bo.NP_GSD, None))],
        "discuss": [slot(pre("discuss"), "own-discuss", LIST_SCREENS, "追加で起動")],
        "plan": [slot(pre("plan"), "own-researcher", READ_MOCK, "置き換えで起動",
                      OFF("gsd-phase-researcher", "config.json でオフ")),
                 S(BODY, G("gsd-planner", "オフにできない"))],
        "execute": [slot(pre("execute"), "own-execute", EXPORT, "追加で起動"),
                    S(BODY, G("gsd-executor", "オフにできない"))],
        "verify": [slot(pre("verify"), "own-verify", COMPARE, "追加で起動"),
                   S(BODY, G("gsd-debugger", "不具合の報告で起動"))],
    }


def child(parent, name, role, sub=None, files=None):
    """親（GSD 標準）が子（自作）を呼ぶ。起きる順に、上から、親 → SKILL.md → 子 → 親が作るファイル。"""
    kw = {} if files is None else {"files": files}
    slot = S(BODY, G(parent, sub, late=True, **kw), SK(name + "/SKILL.md", None),
             O(name, None, role=role),
             links={0: ("read", "skill を実行"), 1: BY_SKILL})
    return [slot]


BY_TEXT = "文でメインが起動"
SLOTS = {
    "A": step_slots(False),
    "B": step_slots(True),
    "C": {
        "np": [S(BODY, G(bo.NP_GSD, None))],
        "discuss": [S(pre("discuss"), O("own-discuss", BY_TEXT, role=LIST_SCREENS))],
        "plan": [S(BODY, G("gsd-planner", None))],
        "execute": [S(BODY, G("gsd-executor", None)),
                    S(("verify:post", "実装の検証の後に挿入"), O("own-verify", BY_TEXT, role=COMPARE))],
        "verify": [S(("verify:pre", "文で置き換えを指示"), O("own-debugger", "置き換えで起動", role=FIND_GAP),
                     OFF("gsd-debugger", "文で置き換え")),
                   S(("verify:post", "不具合 0 件の時"), O("own-verify", BY_TEXT, role=COMPARE))],
    },
    "D": {
        "np": [S(BODY, G(bo.NP_GSD, None))],
        "discuss": [],
        "plan": [S(BODY, G("gsd-planner", "計画書に agent_hint を書く", nofile=True), DOC("計画書 PLAN.md", "agent_hint: own-executor"))],
        "execute": [S(BODY, O("own-executor", "gsd-executor の代わり", role=BUILD, files=["コード", "SUMMARY.md"]), OFF("gsd-executor", "agent_hint で振り分け")),
                    S(BODY, G("gsd-verifier", "置き換わらない"))],
        "verify": [S(BODY, G("gsd-debugger など", "置き換わらない"))],
    },
    "E": {
        "np": child("gsd-roadmapper", "own-roadmap", LIST_SCREENS),
        "discuss": child("gsd-advisor-researcher", "own-discuss", "モックの該当の画面を調べる", "advisor モードの時だけ起動"),
        "plan": child("gsd-planner", "own-plan", READ_MOCK),
        "execute": child("gsd-executor", "own-execute", BUILD),
        "verify": child("gsd-debugger", "own-verify", COMPARE, "不具合の報告で起動"),
    },
    "3": {
        "np": [S(BODY, G(bo.NP_GSD, None))],
        "discuss": [],
        "plan": [S(BODY, G("gsd-planner", None)),
                 S(post("plan"), MS("○○/SKILL.md", None, "計画書に全画面があるか確認"), by="read", call=CALL)],
        "execute": [S(BODY, G("gsd-executor", None)),
                    S(post("execute"), MS("△△/SKILL.md", None, COMPARE), by="read", call=CALL)],
        "verify": [S(pre("verify"), MS("□□/SKILL.md", None, "確認する画面を一覧にする"), by="read", call=CALL),
                   S(BODY, G("gsd-debugger", "不具合の報告で起動"))],
    },
}
# 何も起動されない事を書く文を、箱の下に置く列
NOTES = {"A": ["discuss"], "B": ["discuss"], "C": ["discuss"], "D": ["discuss"], "3": ["discuss"]}

# fork skill で自作サブエージェントが起動される流れ（列の空いた所に置く。線で fork skill の列につなぐ）
# skill 経由で自作サブエージェントが起動される流れ（小さな図）。(置く列, 呼ぶ側の名前, 呼ぶ側の説明)
FLOW = {
    "B": ("execute", "メインエージェント", "人と話す Claude"),
    "E": ("execute", "親（gsd-○○）", "GSD 標準"),
}
FLOW_TITLE = "skill の実行から、起動までの流れ（<1>→<2>）"


def flow_figure(d, x, top, w, FLOW_H, caller, caller_sub):
    """呼ぶ側 → SKILL.md → 自作サブエージェント。本体の図の積みと同じ順に、3 つを横に並べる。"""
    d.shape(x, top, w, FLOW_H, "rect", fill=None, line="7F7F7F", lw=0.75, name="流れの説明の枠")
    d.text(x + 6, top + 3, w - 12, 13, FLOW_TITLE, size=8.5, font=bo.YU, color=bo.INK, bold=True, wrap="none",
           name="流れの説明の見出し")
    gap = 30
    bw = (w - 12 - 2 * gap) / 3
    row, bh = top + 20, 34

    def at(k):
        return x + 6 + k * (bw + gap)

    def node(k, name, sub, fill, line):
        return d.shape(at(k), row, bw, bh, "roundRect", fill=fill, line=line, lw=0.75, adj=8000,
                       text=[[(name, {"bold": True, "size": 7.5})], [(sub, {"size": 7, "color": bo.SUB})]], size=8,
                       font=bo.YU, color=bo.INK, ins=(0, 1, 0, 1), name="流れの説明 " + name)

    a = node(0, caller, caller_sub, bo.GREEN, bo.GREEN_LINE)
    doc = v4.box(d, at(1), row, bw, bh, [[("SKILL.md", {"bold": True, "size": 8})], [("作業の指示書", {"size": 7.5})]],
                 fill=bo.BLUE, line=bo.BLUE_LINE, size=8, name="流れの説明 SKILL.md", prst="flowChartDocument",
                 dash="dash", anchor="t")
    o = node(2, "own-○○", "自作", bo.BLUE, bo.BLUE_LINE)
    v4.line(d, "read", (a, 3), (doc, 1))
    v4.line(d, "spawn", (doc, 3), (o, 1))
    for k, mark in ((0, "<1>"), (1, "<2>")):
        d.text(at(k) + bw + gap / 2 - 7, row + bh / 2 - 14, 16, 12, mark, size=8, font=bo.YU, color=bo.INK, wrap="none",
               name="流れの説明の番号")
    # 説明は、3 つの下に分けず、枠の幅いっぱいの 2 行にする（列の下に成果物の帯を置くので、高さを抑える）
    cap_y = row + bh + 5
    d.text(x + 4, cap_y, w - 8, FLOW_H - (cap_y - top) - 2,
           ["<1> skill を実行する。SKILL.md に「own-○○ で実行」と書いてある",
            "<2> own-○○ が起動され、SKILL.md の本文を指示として受け取る"],
           size=8, font=bo.YU, color=bo.INK, name="流れの説明の文")


# fork skill が自作サブエージェントを起動する、と読める文の修正（題・比較表の見出し・ポイントの箱）。起動するのは Claude Code
WORDING = {
    "xl/sharedStrings.xml": [("fork skill が自作サブエージェントを起動する", "Claude Code が自作サブエージェントを起動する"),
                             ("はじめに）図に出てくるサブエージェント（GSD に詳しくない人は、先にここを読む）",
                              "はじめに）GSD の標準の流れ。サブエージェントと、作るファイル（GSD に詳しくない人は、先にここを読む）")],
    PART: [("その中から fork skill を呼んで自作サブエージェントを起動する。", "その中から fork skill で自作サブエージェントを起動する。"),
           ("呼ばれた fork skill が、自作サブエージェントを起動する。",
            "skill に context: fork と agent: があるので、Claude Code が自作サブエージェントを起動する。")],
}

# まとまりから外す図形の名前（起動される物・矢印・番号）
DROP = re.compile(r"^(サブエージェント |fork skill |独自の skill |起こす矢印|読む$|書く$|番号$|列の説明の文$|起動されない物$|"
                  r"使わない印$|できない所$|計画書$|起動される場所|流れの説明|線の横の文字|作るファイル |凡例のファイル|通番)")
TOKEN = re.compile(r"<xdr:(grpSp|sp|cxnSp|pic)[ >]|</xdr:(grpSp|sp|cxnSp|pic)>")


def children(xml, start):
    """start にある <xdr:grpSp> の、直下の図形の (開始, 終了) の並びと、まとまりの終了の位置を返す。"""
    out, depth, cur = [], 0, None
    for m in TOKEN.finditer(xml, start):
        if m.group(1):
            depth += 1
            if depth == 2:
                cur = m.start()
        else:
            if depth == 2:
                out.append((cur, m.end()))
            depth -= 1
            if depth == 0:
                return out, m.start()
    raise ValueError("まとまりが閉じていない")


def info(el):
    name = re.search(r'<xdr:cNvPr id="\d+" name="([^"]*)"', el).group(1)
    off = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"/><a:ext cx="(\d+)" cy="(\d+)"/>', el)
    x, y, w, h = (int(v) / EMU for v in off.groups()) if off else (0, 0, 0, 0)
    text = "".join(re.findall(r"<a:t>([^<]*)</a:t>", el))
    return name, x, y, w, h, text


GROUP_XFRM = re.compile(r'<a:off x="(-?\d+)" y="(-?\d+)"/><a:ext cx="(\d+)" cy="(\d+)"/>'
                        r'<a:chOff x="(-?\d+)" y="(-?\d+)"/><a:chExt cx="(\d+)" cy="(\d+)"/>')


def left_docs(xml, start, limit_x, to_outer=lambda p: p, skip=None):
    """左の列にある定義のファイル（config.json・capability.json・自分で置く物）の左上の位置を、上から順に返す。

    書類の形で、コマンドの列より左にある物を、入れ子のまとまりの中も含めて探す（人が名前を変えていても拾う）。凡例は除く。"""
    out = []
    kids, _ = children(xml, start)
    for a, b in kids:
        el = xml[a:b]
        name, x, y, w, h, _ = info(el)
        if a == skip:
            continue
        if el.startswith("<xdr:grpSp"):
            if name == "凡例":
                continue
            v = [int(t) for t in GROUP_XFRM.search(el).groups()]
            out += left_docs(xml, a, limit_x, lambda q, v=v, f=to_outer: f(
                (v[0] + (q[0] - v[4]) * v[2] / v[6], v[1] + (q[1] - v[5]) * v[3] / v[7])))
        elif 'prst="flowChartDocument"' in el and w > 150 and not name.startswith(("作るファイル", "通番")):
            px, py = to_outer((x * EMU, y * EMU))
            if px / EMU < limit_x:
                out.append((px / EMU, py / EMU))
    return sorted(out, key=lambda q: q[1])


def all_left_docs(xml, start, limit_x):
    """left_docs に、人がまとまりを組み直して外へ出した書類も加える（パターンの図と同じ親のまとまりにある物）。

    (x, y, 親の座標) の並びと、親のまとまりの位置を返す。親の座標は、外へ出た書類だけに入る（通番を親の側に描くため。
    パターンの図の中に描くと、後ろにある人の図形に隠れる）。"""
    docs = [(x, y, None) for x, y in left_docs(xml, start, limit_x)]
    anchor = max(xml.rfind(t, 0, start) for t in ("<xdr:twoCellAnchor", "<xdr:oneCellAnchor", "<xdr:absoluteAnchor"))
    stack = []
    for m in TOKEN.finditer(xml, anchor, start):
        if m.group(1) == "grpSp":
            stack.append(m.start())
        elif m.group(2) == "grpSp":
            stack.pop()
    parent = stack[-1] if stack else None
    if stack:                                           # 親の座標を、このまとまりの中の座標に直して比べる
        v = [int(t) for t in GROUP_XFRM.search(xml, start).groups()]
        for px, py in left_docs(xml, parent, 10 ** 9, skip=start):
            x = (v[4] + (px * EMU - v[0]) * v[6] / v[2]) / EMU
            y = (v[5] + (py * EMU - v[1]) * v[7] / v[3]) / EMU
            if x < limit_x:
                docs.append((x, y, (px, py)))
    return sorted(docs, key=lambda q: q[1]), parent


def outer_badges(xml, parent, marks, next_id):
    """親のまとまりの一番上に、外へ出た書類の通番を描く。前に描いた物は外す。"""
    kids, end = children(xml, parent)
    out, pos = [], parent
    for a, b in kids:
        if info(xml[a:b])[0].startswith("通番"):
            out.append(xml[pos:a])
            pos = b
    out.append(xml[pos:end])
    inner, used = "", 0
    if marks:
        d = Drawing(tag="outer", name="通番")
        for (px, py), mark in marks:
            badge(d, px, py, mark)
        inner, used = fragment(d, next_id)
    return xml[:parent] + "".join(out) + inner + xml[end:], next_id + used


# ---- 描く部品 ------------------------------------------------------------------------------
def head_size(w):
    return 7 if w < 125 else 8


def item(d, it, x, y, w, box_h=BOX_H, skill_h=None):
    kind, name, sub = it["kind"], it["name"], it.get("sub")
    if kind == "off":
        texts = [t for t in (name, sub) if t]       # 役割と「起動されない」は書かない（✕ と凡例で分かる）
        s = v4.ghost(d, x, y, w, GHOST_H, [[(t, {"size": 8})] for t in texts], name="起動されない物")
        d.cross(x + w - 3, y + 3, size=14, color=("tx1", 50, 50))
        return s, GHOST_H
    if kind == "doc":
        lines = [[(it["lines"][0], {"bold": True})]] + [[(t, {"color": v4.PURPLE})] for t in it["lines"][1:]]
        return d.shape(x, y, w, 56, "flowChartDocument", fill=FILE_FILL, line=FILE_LINE, lw=1, text=lines, size=9,
                       font=bo.YU, color=bo.INK, ins=(4, 2, 4, 2), anchor="t", name="計画書"), 56
    # 箱の上の見出し（「GSD のサブエージェント」など）は書かない。GSD の物か自作の物かは色で、skill は書類の形と
    # 名前で分かる（記載が増えすぎた。人の指摘）。fork skill にだけ、種類を 1 行添える
    fill, line = (bo.GREEN, bo.GREEN_LINE) if kind == "gsd" else (bo.BLUE, bo.BLUE_LINE)
    file = kind in ("skill", "mskill")
    lines = [[(t, {"bold": True, "size": 8.5 if file else 10})] for t in name.split("\n")]
    if kind == "skill":
        sub = sub or "fork skill"
    role = role_of(name) if kind == "gsd" else it.get("role")
    if role:
        lines.append([(role, {"size": 8, "color": bo.INK})])
    if sub:
        lines.append([(sub, {"size": 8, "color": bo.SUB})])
    plain = name.replace("\n", "")
    if file:
        label = "fork skill " if kind == "skill" else "独自の skill "
        box_h = skill_h or box_h
        return v4.box(d, x, y, w, box_h, lines, fill=fill, line=line, size=10, name=label + plain,
                      prst="flowChartDocument", dash="dash", anchor="t"), box_h
    return v4.box(d, x, y, w, box_h, lines, fill=fill, line=line, size=10, name="サブエージェント " + plain), box_h


def side_text(d, x, y, text, width=120):
    d.text(x, y, width, 12, text, size=8, font=bo.YU, color=bo.SUB, wrap="none", name="線の横の文字")


def draw_slot(d, slot, x, w, bar_bottom, counter, box_h=BOX_H, skill_h=None):
    """1 つの場所を描く。上から、札 → 起動される物。一番下の y と、描いた箱を返す。"""
    tag, ax = None, x + w / 2
    if slot["tag"]:
        place, why = slot["tag"]
        tag = d.shape(x, bar_bottom + TAG_TOP, w, TAG_H, "roundRect", fill="FFFFFF", line=bo.BLUE_LINE, lw=0.75, adj=30000,
                      text=[[(place, {"bold": True, "size": 9})], [(why, {"size": 7.5, "color": bo.SUB})]],
                      size=9, font=bo.YU, color=bo.INK, ins=(2, 0, 2, 0), name="起動される場所 " + place)
        v4.line(d, slot["by"], (ax, bar_bottom), (tag, 0))
    if slot["call"]:
        side_text(d, ax + 5, bar_bottom + 33, slot["call"])
    y, prev, shapes, had_paper, late, made, marks = bar_bottom + BOX_TOP, None, [], False, None, [], []
    for k, it in enumerate(slot["stack"]):
        link = slot["links"].get(k - 1) if prev is not None else None
        if link:                                        # 上の物が、下の物を起動する・読む
            y += 8 if had_paper else LINK_GAP - GAP
        elif prev is not None and it["kind"] == "doc":
            y += 6
        s, h = item(d, it, x, y, w, box_h, skill_h)
        if it["kind"] != "off":                         # 起動されない物には、通番を付けない
            marks.append((x, y, counter.next()))
        if prev is None and tag is None:                # 札の無い物（GSD 標準）は、メインエージェントから箱へ直に引く
            v4.line(d, slot["by"], (ax, bar_bottom), (s, 0))
        if link and had_paper:                          # 書類を右に置いたので、線は左に寄せる
            lx = x + w * 0.14
            v4.line(d, link[0], (lx, prev.site(2)[1]), (lx, y))
            side_text(d, lx + 5, y - 15, link[1])
        elif link:
            v4.line(d, link[0], (prev, 2), (s, 0))
            side_text(d, s.site(0)[0] + 5, y - LINK_GAP + 7, link[1], width=min(120, w / 2 + 4))
        elif prev is not None and it["kind"] == "doc":
            d.connector((prev, 2), (s, 0), color=FILE_LINE, lw=1.5, name="書く")
        shapes.append(s)
        prev, y = s, y + h + GAP
        files = []                                      # 作るファイルは、列の一番下の帯にまとめる（band）
        had_paper = bool(files)
        if files:
            y, ps = papers(d, x, y - GAP, w, files, k in slot["links"])
            y += GAP
            made.append(ps)
        else:
            made.append([])
    if late:
        y, ps = papers(d, x, y - PAPER_GAP, w, late, False)       # 細かい文は添えない（人の指示）
        y += GAP
        made[0] = ps
    for bx, by, mark in marks:                          # 通番は、箱と線の上に重ねるので、最後に描く
        badge(d, bx, by, mark)
    return y - GAP, shapes, made


def draw(key, geo):
    """まとまりの中の座標で、起動される物を描く。geo は、まとまりから読んだ位置。"""
    d = Drawing(tag="timeline" + key, name="起動される順")
    bar_bottom, can_top = geo["bar_bottom"], geo["can_top"]
    counter = Counter()
    for lx, ly, outer in geo["left"]:                   # 左の列の定義のファイルが先（コマンドを打つ前に置く物）
        mark = counter.next()
        if outer is None:
            badge(d, lx, ly, mark)
        else:
            geo["outer_marks"].append((outer, mark))
    for cmd, cx, cw in geo["cols"]:
        badge(d, cx, geo["cmd_y"][cmd], counter.next())
        slots = SLOTS[key].get(cmd, [])
        count = len(slots)
        w = min(190, cw - 24) if count <= 1 else (cw - 12 * (count + 1)) / count
        bottom, drawn, made, bottoms = bar_bottom + 40, [], [], []
        for k, slot in enumerate(slots):
            x = cx + (cw - w) / 2 if count == 1 else cx + 12 + k * (w + 12)
            b, shapes, ps = draw_slot(d, slot, x, w, bar_bottom, counter, BOX_HS.get(key, BOX_H), SKILL_HS.get(key))
            bottom = max(bottom, b)
            bottoms.append(b)
            drawn.append(shapes)
            made.append(ps)
        if cmd in NOTES.get(key, []):
            d.text(cx + 12, bottom + 12, cw - 24, 64, NOTE_DISCUSS, size=9, font=bo.YU, color=bo.SUB, name="列の説明の文")
        files = column_files([it for slot in slots for it in slot["stack"]])
        band(d, cx, cw, can_top, files, bottom + 16 if (key, cmd) in BAND_UNDER else None, counter)
        if key in FLOW and FLOW[key][0] == cmd:
            bottom = bottoms[0]                         # 流れの箱は、fork skill の列の下に置く
            _, caller, caller_sub = FLOW[key]
            top = bottom + 10
            limit = (band_top(can_top, len(files)) if files else can_top) - 8
            flow_figure(d, cx + 6, top, cw - 12, min(90, limit - top), caller, caller_sub)
    if "legend" in geo:
        legend_file(d, *geo["legend"])
    return d


def fragment(d, start_id):
    """まとまりの直下に入れる XML（外側のまとまりの殻を外した物）と、使った id の数を返す。"""
    xml = d.anchor_xml(start_id)
    xml = xml[xml.index("<xdr:grpSp>"):xml.rindex("</xdr:grpSp>")]
    inner = xml[xml.index("</xdr:grpSpPr>") + len("</xdr:grpSpPr>"):]
    return inner, d.count + 2 + d._gcount


ENLARGE = {"E": (992, 90)}          # (元の枠の高さ, 下へ広げる量 pt)。箱の間を空けて入らなくなった図


def enlarge(xml, key):
    """図の枠を下へ広げ、判定の箱から下の物を同じだけ下げる。広げた EMU（シートの上の量）を返す。済んでいれば 0。"""
    if key not in ENLARGE:
        return xml, 0
    base, delta = ENLARGE[key]
    m = re.search(r'<xdr:cNvPr id="\d+" name="[^"]*" descr="xdraw:(own5|merge)' + key + '"', xml)
    start = xml.rindex("<xdr:grpSp>", 0, m.start())
    kids, end = children(xml, start)
    els = [(a, b) + info(xml[a:b]) for a, b in kids]
    frame = next(e for e in els if e[2] == "図の枠")
    if frame[6] > base + 1:
        return xml, 0
    line = min(e[4] for e in els if e[2].startswith("このコマンドで"))
    out, pos = [], start
    for a, b, name, x, y, w, h, _ in els:
        el = xml[a:b]
        if name in ("図の枠", "コマンドごとの境目"):                   # 高さを増やす
            el = re.sub(r'(<a:off x="-?\d+" y="-?\d+"/><a:ext cx="\d+" cy=")(\d+)',
                        lambda g: g.group(1) + str(int(g.group(2)) + delta * EMU), el, count=1)
        elif y >= line - 1:                                          # 判定の箱から下は、下げる
            el = re.sub(r'(<a:off x="-?\d+" y=")(-?\d+)', lambda g: g.group(1) + str(int(g.group(2)) + delta * EMU), el, count=1)
        out.append(xml[pos:a] + el)
        pos = b
    body = "".join(out) + xml[pos:end]
    head = re.search(r'<a:ext cx="\d+" cy="(\d+)"/><a:chOff x="-?\d+" y="-?\d+"/><a:chExt cx="\d+" cy="(\d+)"/>', body)
    cy, chy = int(head.group(1)), int(head.group(2))
    grow = round(delta * EMU * cy / chy)
    new_head = head.group(0).replace(f'cy="{cy}"/><a:chOff', f'cy="{cy + grow}"/><a:chOff').replace(
        f'cy="{chy}"/>', f'cy="{chy + delta * EMU}"/>')
    body = body[:head.start()] + new_head + body[head.end():]
    anchor = xml.rindex("<xdr:to>", 0, start)                        # アンカーの下端を、同じだけ下げる
    to = re.compile(r"(<xdr:row>)(\d+)(</xdr:row><xdr:rowOff>)(-?\d+)")
    g = to.search(xml, anchor)
    total = int(g.group(2)) * ROW_EMU + int(g.group(4)) + grow
    fixed = xml[:g.start()] + f"{g.group(1)}{total // ROW_EMU}{g.group(3)}{total % ROW_EMU}" + xml[g.end():start]
    print(f"  パターン{key}: 図を下へ {delta}pt 広げた")
    return fixed + body + xml[end:], grow


ROW_EMU = 254000                    # このシートの行の高さ（20pt）
TAIL_ROWS = 5                       # 図を広げた時に、図より下のセルを下げる行数


def shift_tail(sheet, from_row):
    """シートの XML で、from_row 以降の行を TAIL_ROWS 行下げる（図を下へ広げた時、下の文字と重ならないように）。"""
    def row(m):
        r = int(m.group(2))
        return m.group(0) if r < from_row else f"{m.group(1)}{r + TAIL_ROWS}{m.group(3)}"
    sheet = re.sub(r'(<row r=")(\d+)(")', row, sheet)
    sheet = re.sub(r'(<c r="[A-Z]+)(\d+)(")', row, sheet)
    return re.sub(r'(<dimension ref="[A-Z]+\d+:[A-Z]+)(\d+)(")', lambda m: f"{m.group(1)}{int(m.group(2)) + TAIL_ROWS}{m.group(3)}", sheet)


def rework(xml, key, next_id):
    m = re.search(r'<xdr:cNvPr id="\d+" name="[^"]*" descr="xdraw:(own5|merge)' + key + '"', xml)
    if not m:
        print(f"  パターン{key}: まとまりが見つからない（飛ばす）")
        return xml, next_id
    start = xml.rindex("<xdr:grpSp>", 0, m.start())
    kids, end = children(xml, start)
    geo = {"cols": [], "cmd_y": {}}
    drop, numbers, recolor, across = [], [], None, []
    names = {"/gsd-new-project": "np", "/gsd-discuss-phase": "discuss", "/gsd-plan-phase": "plan",
             "/gsd-execute-phase": "execute", "/gsd-verify-work": "verify"}
    for a, b in kids:
        name, x, y, w, h, text = info(xml[a:b])
        if name in names:
            geo["cols"].append((names[name], x, w))
            geo["cmd_y"][names[name]] = y
        elif name == "メインエージェント":
            geo["bar_bottom"] = y + h
        elif name.startswith("このコマンドで"):
            geo["can_top"] = y
        elif name == "凡例":
            geo["legend"] = (x, y + h + 1)
            new, geo["legend_has_line"] = purple_legend(xml[a:b])
            recolor = (a, b, new)
        elif name == "番号":
            numbers.append((x, y))
        if DROP.match(name) and not (name == "読む" and w > 1 and h <= 1):
            drop.append((a, b, name, text))
        elif name == "読む":                             # 真横の「読む」
            across.append((a, b, name, text, x))
    geo["cols"].sort(key=lambda c: c[1])
    # 真横の「読む」のうち、左の列への線（人の図）は残す。コマンドの列の中の物（流れの説明の線）は、描き直すので外す
    drop += [t[:4] for t in across if t[4] >= geo["cols"][0][1]]
    geo["left"], parent = all_left_docs(xml, start, geo["cols"][0][1])
    geo["outer_marks"] = []
    d = draw(key, geo)
    inner, used = fragment(d, next_id)
    out, pos = [], start
    for a, b, new in sorted([(a, b, "") for a, b, _, _ in drop] + [recolor]):
        out.append(xml[pos:a] + new)
        pos = b
    out.append(xml[pos:end])
    print(f"  パターン{key}: 外した図形 {len(drop)} 個、描いた図形 {d.count} 個")
    xml, next_id = xml[:start] + "".join(out) + inner + xml[end:], next_id + used
    if parent is not None:
        xml, next_id = outer_badges(xml, parent, geo["outer_marks"], next_id)
    return xml, next_id


def add_roles(xml, key):
    """パターン1・2 の図の、GSD 標準のサブエージェントの箱に、役割の段落を追加する（名前の段落の後ろ）。"""
    m = re.search(r'<xdr:cNvPr id="\d+" name="[^"]*" descr="xdraw:merge' + key + '"', xml)
    if not m:
        return xml
    start = xml.rindex("<xdr:grpSp>", 0, m.start())
    kids, _ = children(xml, start)
    count = 0
    for a, b in reversed(kids):
        el = xml[a:b]
        name = info(el)[0]
        role = role_of(name[len("サブエージェント "):]) if name.startswith("サブエージェント ") else None
        if not role or role in el:
            continue
        ends = [p.end() for p in re.finditer(r"</a:p>", el)]
        if len(ends) < 2:
            continue
        para = ('<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ja-JP" altLang="en-US" sz="800" b="0" i="0"><a:solidFill>'
                f'<a:srgbClr val="{bo.INK}"/></a:solidFill><a:latin typeface="{bo.YU}"/><a:ea typeface="{bo.YU}"/></a:rPr>'
                f"<a:t>{role}</a:t></a:r></a:p>")
        xml = xml[:a] + el[:ends[1]] + para + el[ends[1]:] + xml[b:]
        count += 1
    print(f"  パターン{key}: 役割を追加した箱 {count} 個")
    return xml


RED = "FF0000"


def tidy_step_json(xml):
    """パターン1（キーは 3）の capability.json の書類を、パターン2 と同じ書き方にする（人の指摘）。

    説明の行（skills: と steps: の行）を削除し、注目する所（挿入する場所と、実行する skill）を赤字にする。
    何度実行しても同じ結果になる。"""
    key = "steps の ref に書く名前の宣言"
    if key not in xml:
        return xml
    i = xml.index(key)
    a, b = xml.rfind("<xdr:sp ", 0, i), xml.index("</xdr:sp>", i) + len("</xdr:sp>")
    el = xml[a:b]

    def para(m):
        text = "".join(re.findall(r"<a:t>(.*?)</a:t>", m.group(0)))
        if text.startswith(("skills:", "steps:")):
            return ""
        g = re.match(r'(\{ "point": ")([^"]+)(", "ref": \{ )("skill": "[^"]+" )(\} \},?)$', text)
        if not g:
            return m.group(0)
        run = re.search(r"<a:r>.*?</a:r>", m.group(0), re.S).group(0)

        def r(t, red):
            out = re.sub(r"<a:t>.*?</a:t>", "<a:t>" + t + "</a:t>", run)
            return out.replace('<a:srgbClr val="222222"/>', f'<a:srgbClr val="{RED}"/>') if red else out
        runs = "".join(r(t, k % 2 == 1) for k, t in enumerate(g.groups()))
        return m.group(0).replace(run, runs)
    new = re.sub(r"<a:p>.*?</a:p>", para, el, flags=re.S)
    new = new.replace('cy="1397000"', 'cy="1016000"', 1)             # 2 行減らした分、書類を低くする
    print("  パターン1 の capability.json の書類を整理した")
    return xml[:a] + new + xml[b:]


def drop_heads(xml, key):
    """パターン4・5（キーは 1・2）の箱から、「GSD のサブエージェント」の見出しの行を削除する（色で分かる。人の指摘）。"""
    m = re.search(r'<xdr:cNvPr id="\d+" name="[^"]*" descr="xdraw:merge' + key + '"', xml)
    if not m:
        return xml
    start = xml.rindex("<xdr:grpSp>", 0, m.start())
    kids, _ = children(xml, start)
    count = 0
    for a, b in reversed(kids):
        el = xml[a:b]
        if not info(el)[0].startswith("サブエージェント "):
            continue
        new = re.sub(r"<a:p>(?:(?!</a:p>).)*?<a:t>GSD のサブエージェント</a:t>.*?</a:p>", "", el, count=1, flags=re.S)
        if new != el:
            xml, count = xml[:a] + new + xml[b:], count + 1
    print(f"  パターン{key}: 見出しの行を削除した箱 {count} 個")
    return xml


OLD12 = re.compile(r"^(作るファイル |凡例のファイル|書く$|番号$|通番)")


def add_files12(xml, key, next_id):
    """パターン1・2 の図に、作るファイルの紫の書類を追加する。「渡す物」の書類は下へ動かし、読む線を左に寄せて引き直す。"""
    m = re.search(r'<xdr:cNvPr id="\d+" name="[^"]*" descr="xdraw:merge' + key + '"', xml)
    if not m:
        return xml, next_id
    start = xml.rindex("<xdr:grpSp>", 0, m.start())
    kids, end = children(xml, start)
    els = [(a, b) + info(xml[a:b]) for a, b in kids]
    boxes = [e for e in els if e[2].startswith("サブエージェント ")]
    d = Drawing(tag="files" + key, name="作るファイル")
    edits, gives = [], {}                               # (開始, 終了, 新しい XML)。空の文字は削除。gives は「渡す物」の上端
    for a, b, name, x, y, w, h, _ in els:
        if OLD12.match(name):
            edits.append((a, b, ""))
        elif name == "凡例":
            legend_file(d, x, y + h + 1)
    for _, _, name, x, y, w, h, _ in boxes:
        it = dict(kind="gsd", name=name[len("サブエージェント "):])
        files = files_of(it)
        give = next((e for e in els if e[2].startswith("渡す物 ") and abs(e[3] - x) < 1 and e[4] > y), None)
        for a, b, n2, x2, y2, w2, h2, _ in els:         # 箱から「渡す物」への、前の縦の読む線
            if n2 == "読む" and w2 <= 1 and x <= x2 <= x + w and y2 >= y + h - 1:
                edits.append((a, b, ""))
        files = []                                      # 作るファイルは、列の一番下の帯にまとめる
        if give:
            a, b, top = give[0], give[1], y + h + 24
            el = xml[a:b]
            el = re.sub(r'(<a:off x="-?\d+" y=")(-?\d+)(")', lambda g: g.group(1) + str(round(top * EMU)) + g.group(3), el, count=1)
            edits.append((a, b, el))
            lx = x + w * 0.14 if files else x + w / 2
            v4.line(d, "read", (lx, y + h), (lx, top))
            gives[(x, y)] = top
    can_top = min(e[4] for e in els if e[2].startswith("このコマンドで"))
    counter = Counter()
    for lx, ly, _ in all_left_docs(xml, start, min(e[3] for e in els if e[2].startswith("/gsd-")))[0]:
        badge(d, lx, ly, counter.next())                # 左の列の定義のファイルが先
    for _, _, name, cx, cy, cw, _, _ in sorted((e for e in els if e[2].startswith("/gsd-")), key=lambda e: e[3]):
        badge(d, cx, cy, counter.next())                # コマンド → サブエージェント → 渡す物 → できるファイル
        col = sorted((e for e in boxes if cx - 1 <= e[3] + e[5] / 2 <= cx + cw + 1), key=lambda e: e[3])
        for e in col:
            badge(d, e[3], e[4], counter.next())
            if (e[3], e[4]) in gives:
                badge(d, e[3], gives[(e[3], e[4])], counter.next())
        inside = [dict(kind="gsd", name=e[2][len("サブエージェント "):]) for e in col]
        band(d, cx, cw, can_top, column_files(inside), counter=counter)
    inner, used = fragment(d, next_id)
    out, pos = [], start
    for a, b, new in sorted(edits):
        out.append(xml[pos:a] + new)
        pos = b
    out.append(xml[pos:end])
    print(f"  パターン{key}: 作るファイルの図形 {d.count} 個")
    return xml[:start] + "".join(out) + inner + xml[end:], next_id + used


# GSD の標準の流れ（冒頭の図）。列ごとに、左から起動される順。
# (種類, 名前, 何をするか, 作るファイル, 読むファイルを作った物の番号)。種類 main は、メインエージェントが自分で実行する作業
FLOW_COLS = [
    ("/gsd-new-project", "案件を始める", 270, [
        ("gsd", "gsd-roadmapper など", "要件をフェーズ（作業の区切り）に分け、ロードマップを作る", 1,
         [("ROADMAP.md", "作業を進める\n順番の一覧"), ("STATE.md", "今どこまで\n進んだかの記録")], [])]),
    ("/gsd-discuss-phase", "決め事を相談", 270, [
        ("gsd", "gsd-advisor-researcher", "決め事の選択肢を調べる（advisor モードの時だけ）。ファイルは作らない", 1, [], []),
        ("main", "メインエージェント", "人と相談して、決め事をまとめる", 1, [("CONTEXT.md", "人と相談して\n決めた事のメモ")], [])]),
    ("/gsd-plan-phase", "計画書を書く", 420, [
        ("gsd", "gsd-phase-researcher", "実装方法を調べる", 1, [("RESEARCH.md", "どう作るかを\n調べたメモ")], ["CONTEXT.md"]),
        ("gsd", "gsd-planner", "作業をタスクに分け、計画書を書く", 1, [("PLAN.md", "何をどの順番で\n作るかの計画書")], ["RESEARCH.md"]),
        ("gsd", "gsd-plan-checker", "計画書をチェックし、指摘を返す。ファイルは作らない", 1, [], ["PLAN.md"])]),
    ("/gsd-execute-phase", "作る", 470, [
        ("gsd", "gsd-executor", "タスクを実装し、タスクごとにコミットする", 2,
         [("コード", "実装したソース"), ("SUMMARY.md", "何を作ったかの報告")], ["PLAN.md"]),
        ("gsd", "gsd-verifier", "実装が目標を満たすかを検証する", 1, [("VERIFICATION.md", "目標どおりに\n出来たかの確認")], ["SUMMARY.md"])]),
    ("/gsd-verify-work", "人が確認する", 268, [
        ("main", "メインエージェント", "人に確認してもらい、結果を記録する", 1, [("UAT.md", "人が動かして\n確認した結果")], []),
        ("gsd", "gsd-debugger", "不具合の原因を調べる（報告があった時だけ）", 1, [("調査の記録", "不具合の原因を\n調べたメモ")], ["UAT.md"])]),
]
FLOW_LEGEND = [("cmd", "人のコマンドで、メインエージェントが動く"), ("spawn", "サブエージェントを起動する（呼び出す）"),
               ("boundary", "コマンドごとの境目（その上のコマンドで動く範囲）")]


def flow_line(d, kind, a, b, tail=True):
    if kind == "file":
        return d.connector(a, b, color=FILE_LINE, lw=1.5, tail=tail, name="書く")
    return v4.line(d, kind, a, b, tail=tail)


def glossary(y0):
    """GSD の標準の流れの図（シートの座標）。作るファイルを 1 つずつ紫の書類の形で描き、作る・読むを矢印でつなぐ。"""
    d = Drawing(tag="glossary", name="GSD の標準の流れ")
    total = sum(c[2] for c in FLOW_COLS) + 10 * (len(FLOW_COLS) - 1)
    v4.box(d, bo.FX, y0 + 66, total, 28, ["メインエージェント"], size=12, name="メインエージェント")
    bar_bottom, box_y, box_h, doc_y, doc_h = y0 + 94, y0 + 122, 84, y0 + 216, 60
    docs, x = {}, bo.FX
    with d.group("コマンドごとの境目"):
        cx = bo.FX
        for _, _, cw, _ in FLOW_COLS[:-1]:
            cx += cw + 10
            v4.line(d, "boundary", (cx - 5, y0), (cx - 5, y0 + 62), tail=False)
            v4.line(d, "boundary", (cx - 5, y0 + 98), (cx - 5, doc_y + doc_h + 6), tail=False)
    for cmd, sub, cw, items in FLOW_COLS:
        chev = d.shape(x, y0, cw, 50, "homePlate", fill=bo.GREEN, line=bo.GREEN_LINE, lw=0.75, adj=18000,
                       text=[[(cmd, {"bold": True})], sub], size=11, font=bo.YU, color="000000", ins=(2, 0, 9, 2), name=cmd)
        v4.line(d, "cmd", (chev, 2), (chev.site(2)[0], y0 + 66))
        unit = (cw - 10 * (len(items) + 1)) / sum(it[3] for it in items)
        bx = x + 10
        for kind, name, what, weight, files, reads in items:
            w = unit * weight
            lines = [[(name, {"bold": True, "size": 9})], [(what, {"size": 8})]]
            if kind != "gsd":                           # 緑の箱は凡例で分かるので、見出しは点線の箱にだけ付ける
                lines.insert(0, [("自分で実行する", {"size": 7, "color": bo.SUB})])
            box = d.shape(bx, box_y, w, box_h, "roundRect", fill=bo.GREEN if kind == "gsd" else "FFFFFF", line=bo.GREEN_LINE,
                          lw=0.75, adj=8000, dash=None if kind == "gsd" else "dash", text=lines, size=9, font=bo.YU,
                          color=bo.INK, ins=(4, 2, 4, 2), name=("サブエージェント " if kind == "gsd" else "メインの作業 ") + name)
            if kind == "gsd":
                v4.line(d, "spawn", (box.site(0)[0], bar_bottom), (box, 0))
            pw = (w - 28 - 10 * (len(files) - 1)) / len(files) if files else 0
            for j, (f, about) in enumerate(files):      # ファイルは 1 つずつ、別の図形にする
                px = bx + 14 + j * (pw + 10)
                paper = d.shape(px, doc_y, pw, doc_h, "flowChartDocument", fill=FILE_FILL, line=FILE_LINE, lw=1,
                                text=[[(f, {"bold": True, "size": 9})]] + [[(t, {"size": 8})] for t in about.split("\n")], size=9, font=bo.YU,
                                color=bo.INK, ins=(2, 2, 2, 2), anchor="t", name="作るファイル " + f)
                docs[f] = paper
            bx += w + 10
        x += cw + 10
    ly = doc_y + doc_h + 12
    with d.group("凡例"):
        d.text(bo.FX, ly, 120, 18, "凡例", size=11, font=bo.UD, color=bo.INK, bold=True, name="凡例の見出し")
        for k, (kind, text) in enumerate(FLOW_LEGEND):
            yy = ly + 22 + 19 * k
            flow_line(d, kind, (bo.FX, yy + 9), (bo.FX + 34, yy + 9), tail=kind != "boundary")
            d.text(bo.FX + 40, yy, 330, 18, text, size=9.5, font=bo.UD, color=bo.INK, name="凡例の文")
        rows = [("roundRect", bo.GREEN, bo.GREEN_LINE, None, "緑の箱 = GSD のサブエージェント"),
                ("roundRect", "FFFFFF", bo.GREEN_LINE, "dash", "点線の箱 = メインエージェントが自分で実行する作業"),
                ("flowChartDocument", FILE_FILL, FILE_LINE, None, "紫の書類の形 = すぐ上の物が作るファイル（名前と、書かれる内容）")]
        for k, (prst, fill, line, dash, text) in enumerate(rows):
            yy = ly + 22 + 19 * (len(FLOW_LEGEND) + k)
            d.shape(bo.FX, yy + 2, 34, 14, prst, fill=fill, line=line, lw=0.75, dash=dash,
                    **({"adj": 8000} if prst == "roundRect" else {}), name="凡例の箱")
            d.text(bo.FX + 40, yy, 370, 18, text, size=9.5, font=bo.UD, color=bo.INK, name="凡例の文")
    return d


def plain_bullets(xml):
    """「ポイント）」の箱の箇条書きに、(1) (2) の通番を付ける（前は ①②③。図形の通番の丸の数字と取り違えるので変えた）。

    番号の無い箇条書きにはしない（人の決定）。(1) の形は、線の横の番号をやめたので空いている。
    変えるのは行の頭の記号と、続きの行の字下げだけ。文は変えない。何度実行しても同じ結果になる。"""
    count = 0

    def fix(m):
        nonlocal count
        if 'name="吹き出し 要点"' not in m.group(0):
            return m.group(0)
        n = [0]

        def mark(g):
            n[0] += 1
            return f"{g.group(1)}({n[0]}) "
        new = re.sub(r"(<a:t>)(?:[①-⑳]|・|\(\d+\)) ", mark, m.group(0))
        new = re.sub(r"(<a:t>)\u3000 (?=\S)", "\\1\u3000\u3000", new)      # 続きの行は、(1) の幅に合わせて字下げする
        count += n[0]
        return new
    xml = re.sub(r"<xdr:sp[ >].*?</xdr:sp>", fix, xml, flags=re.S)
    print(f"  ポイントの箱の箇条書きに (1) (2) を付けた: {count} か所")
    return xml


def main(src, dst):
    with zipfile.ZipFile(src) as z:
        xml = z.read(PART).decode("utf-8")
        next_id = max(int(i) for i in re.findall(r'<xdr:cNvPr id="(\d+)"', xml)) + 1
        grown = False
        for key in ("A", "B", "C", "D", "E", "3"):
            xml, grow = enlarge(xml, key)
            grown = grown or bool(grow)
            xml, next_id = rework(xml, key, next_id)
        xml = plain_bullets(xml)
        xml = tidy_step_json(xml)
        for key in ("1", "2"):
            xml = add_roles(xml, key)
            xml = drop_heads(xml, key)
            xml, next_id = add_files12(xml, key, next_id)
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as out:
            for it in z.infolist():
                data = xml.encode("utf-8") if it.filename == PART else z.read(it.filename)
                if grown and it.filename == "xl/worksheets/sheet1.xml":
                    data = shift_tail(data.decode("utf-8"), 466).encode("utf-8")   # E の図より下の行
                for old, new in WORDING.get(it.filename, []):
                    count = data.count(old.encode("utf-8"))
                    data = data.replace(old.encode("utf-8"), new.encode("utf-8"))
                    print(f"  文の修正 {count} か所: {old}")
                out.writestr(it, data)
    print("書きました:", dst)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
    if "--glossary-row" in sys.argv:
        row = int(sys.argv[sys.argv.index("--glossary-row") + 1])
        tmp = sys.argv[2] + ".tmp"
        os.replace(sys.argv[2], tmp)
        grid = measure_grid(tmp)                         # 行の高さは、Excel が留めた実物から測る
        top = sum(grid.custom_rows.get(i, grid.row_h) for i in range(row - 1)) / EMU
        write_into(tmp, sys.argv[2], glossary(top), grid=grid)
        os.remove(tmp)
        print(f"一覧を {row} 行目から描きました")
