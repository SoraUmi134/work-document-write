"""2 つの資料（自作サブエージェントを起動する 5 つの方法・デフォルトのサブエージェントに独自処理を実施させる方法）を、
人が手を入れた Excel を土台にして 1 つのブックに統合する。

使い方（openpyxl の入った venv の python で）:
  python build_merged.py <5つの方法.xlsx> <独自処理を実施させる方法の検討.xlsx> <出力.xlsx>

やること:
- シート 1（図）: 人が手を入れたパターンA〜E の図は、行を下へずらすだけで、中身を変えない。
  上に、パターン1（config.json の agent_skills）とパターン2（Capability の contributions）の図を、
  build_own5.py と同じ部品で描いて追加する。
- シート 2（比較表）: 2 つの資料の比較表を、共通の観点の 1 つの表に作り直す。人が書いたセルは書式ごとコピーする。
  統合の時に新しく書いたセルには、頭に「【統合時に追記】」を付ける。
- ほかのシートは変えない。別のブックのシートの移植は、Excel（AppleScript）で行う。

前の資料のパターン3（Capability の step）は、自作サブエージェントを起動する形（パターンA・B）に統合した。
"""
import math
import os
import re
import sys
import zipfile
from html import escape

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(HERE, "..", "..", "skills", "excel-figure", "scripts"))
import build_own5 as bo  # noqa: E402
import doc_refs  # noqa: E402
from xdraw import CellGrid, Drawing, write_into  # noqa: E402

v4 = bo.v4
G, GF, OF, small = bo.G, bo.GF, bo.OF, bo.small
FX, FW, FH, BAR_X, BAR_W, POINT_H, CAN_H = bo.FX, bo.FW, bo.FH, bo.BAR_X, bo.BAR_W, bo.POINT_H, bo.CAN_H
EMU_PT = 12700

SHEET1_NAME_OLD = "1.自作サブエージェントを起動する方法"
SHEET1_NAME = "1.GSDに独自処理を追加する方法"
AUTO_SHEET = "3.autonomousの動き"

# ---- シート 1 の行の並び（1 始まりの行番号） -------------------------------------------------
INTRO_ROW = 2            # 冒頭の説明（4 行）
HEAD1_ROW = 8            # 見出し 1
P_ROWS = (10, 63, 116)   # パターン1・2・3 の題の行。図は次の行から
SHIFT = 167              # 人の図とセルを下へずらす行数（前の 2 行目 → 169 行目）

INTRO = [
    "GSD に独自処理を追加する方法は、大きく 2 つある。",
    "　1. GSD のデフォルトのサブエージェントはそのまま使い、独自の命令（skill や文）を渡して動かす方法 … パターン1・2・3",
    "　2. 自作のサブエージェントを起動する方法 … パターンA・パターンB（参考: パターンC・D・E）",
    "　パターン3 とパターンA・B は、同じ Capability の step を使う。step の処理を、メインエージェントが実行する形がパターン3、自作サブエージェントが実行する形がパターンA・B。",
]
HEAD1 = "1.GSDのデフォルトサブエージェントに独自命令を渡して動かす方法"
HEAD2 = "2.自作のサブエージェントを起動する 5 つのパターン"

# ---- パターン1・2 の図の内容 -----------------------------------------------------------------
SKILL_DOC = ("skills/○○/SKILL.md", "独自の skill")
CAN_HEAD_RUN = {"○": "○ 独自の処理を実行できる", "△": "△ 一部だけ、独自の処理を実行できる", "✕": "✕ 独自の処理を実行できない"}


def MS(name, sub):
    """メインエージェントが step で呼んで実行する、独自の skill（青の書類）。"""
    return dict(kind="skill", name=name, sub=sub, main=True)


CAN_HEAD = {"○": "○ 独自の命令を渡せる", "△": "△ 一部だけ、独自の命令を渡せる", "✕": "✕ 独自の命令を渡せない"}
NO_POINT = "このコマンドには、Capability の plan:pre のように処理を挿入できる場所が無い。"

PATTERNS = [
    dict(
        key="1",
        title="パターン1（config.json の agent_skills で、デフォルトのサブエージェントに独自の skill を渡す。Capability とは別の機能）",
        note="独自の skill は、ユーザーが案件の中に置き、config.json の agent_skills にパスを書く。",
        setup=[OF("skills/○○/SKILL.md", "独自の skill（渡す相手ごとに指定する）", "既存の SKILL.md も、そのまま使える"),
               GF(".planning/config.json", '"agent_skills": {',
                  *small('  "gsd-planner": ["skills/○○"],', '  "gsd-executor": ["skills/△△"]'), "}")],
        cols={"np": [G(bo.NP_GSD, "案件を始める時に起動される", reads=SKILL_DOC)],
              "discuss": [G("gsd-advisor-researcher", "advisor モードの時だけ起動される", reads=SKILL_DOC)],
              "plan": [G("gsd-planner", "gsd-plan-checker なども同じ", reads=SKILL_DOC)],
              "execute": [G("gsd-executor", "gsd-verifier なども同じ", reads=("skills/△△/SKILL.md", "独自の skill"))],
              "verify": [G("gsd-debugger", "人が不具合を報告した時に起動される", reads=SKILL_DOC)]},
        can={"np": ("○", "config.json を /gsd-new-project の前に置いておくと、gsd-roadmapper など 3 体に渡った。"),
             "discuss": ("△", "通常のモードでは、渡す相手のサブエージェントが起動されない。"
                               "advisor・assumptions のモードで起動される 2 体には渡った。"),
             "plan": ("○", "gsd-phase-researcher・gsd-planner・gsd-plan-checker に渡った。gsd-pattern-mapper には渡らなかった。"),
             "execute": ("○", "gsd-executor・gsd-verifier・gsd-code-reviewer と、実装の後の監査の 3 体に渡った。"
                               "gsd-dom-verifier には渡らなかった。"),
             "verify": ("○", "gsd-debugger・gsd-planner・gsd-plan-checker に渡った。gsd-behavior-verifier には渡らなかった。")},
        auto=("○", "○ 使える"),
        auto_body=["計画と実装では、/gsd-autonomous が呼ぶ /gsd-plan-phase・/gsd-execute-phase が skill を渡す。",
                   "渡る範囲は、単独のコマンドと同じ（GSD の手順書の記載）。"],
        points=[
            "① config.json の agent_skills に、サブエージェントの名前と、読ませたい SKILL.md のパスを書く。",
            "　 GSD が用意した設定の欄で、Capability とは別の機能。",
            "② GSD 1.23.0 の検証では、デフォルトのサブエージェント 36 体のうち 22 体に skill が渡った。",
            "　 渡らなかった 11 体は、定義ファイルに skill を自分で読む手順が無い体。残りの 3 体は検証していない。",
            "③ skill を渡す経路は 2 つある。メインエージェントが、サブエージェントへの依頼文に skill の一覧を書く経路と、",
            "　 サブエージェントが config.json を自分で読む経路。毎回渡る保証は無いが、検証で渡らなかったのは 1 回だけ。",
            "④ 処理を挿入するタイミングは選べない。同じサブエージェントには、どのコマンドで起動された時も同じ skill が渡る。",
            "⑤ サブエージェントが使える道具（MCP など）は、同じ config.json の agent_tools で追加できる。",
        ],
    ),
    dict(
        key="2",
        title="パターン2（Capability の contributions で、デフォルトのサブエージェントへの依頼文に、独自の命令の文を挿入する）",
        note="文のファイルは Capability のフォルダに入れる。設定と一緒に配布できる。",
        setup=[OF(".gsd/capabilities/<名前>/fragments/○○.md", "独自の命令を書いた文のファイル（挿入の場所ごとに 1 つ）"),
               GF(bo.CAP_JSON, "contributions:（挿入の場所・宛先・文のファイル）",
                  *small('{ "point": "plan:pre", "into": "planner",',
                         '  "fragment": { "path": "fragments/plan-rules.md" } },',
                         '{ "point": "execute:wave:pre", "into": "executor",',
                         '  "fragment": { "path": "fragments/exec-rules.md" } }'))],
        cols={"np": [G(bo.NP_GSD, "文を挿入できる場所が無い")],
              "discuss": [G("gsd-advisor-researcher", "advisor モードの時だけ起動される",
                            reads=("fragments/discuss.md", "discuss:pre の文（メインが貼る）"))],
              "plan": [G("gsd-planner", "gsd-plan-checker なども同じ",
                         reads=("fragments/plan-rules.md", "plan:pre の文（依頼文に入る）"))],
              "execute": [G("gsd-executor", "gsd-verifier なども同じ",
                            reads=("fragments/exec-rules.md", "execute:wave:pre の文（依頼文に入る）"))],
              "verify": [G("gsd-debugger", "人が不具合を報告した時に起動される",
                           reads=("fragments/verify.md", "verify:pre の文（メインが貼る）"))]},
        can={"np": ("✕", NO_POINT),
             "discuss": ("△", "サブエージェント宛ての文は書けない。メインエージェント宛ての文（discuss:pre）を、"
                               "メインエージェントが gsd-advisor-researcher への依頼文に貼った。"),
             "plan": ("○", "plan:pre の文が、gsd-phase-researcher・gsd-planner・gsd-plan-checker への依頼文に入った。"
                            "gsd-pattern-mapper は宛先に選べない。"),
             "execute": ("○", "execute:pre・wave:pre の文が、gsd-executor への依頼文に入った。"
                               "execute:post の文は、gsd-code-reviewer・gsd-verifier に入った。"),
             "verify": ("△", "サブエージェント宛ての文は書けない。メインエージェント宛ての文（verify:pre）を、"
                              "メインエージェントが gsd-debugger などへの依頼文に貼った。")},
        auto=("△", "△ 一部だけ使える"),
        auto_body=["計画と実装の文は、単独のコマンドと同じ手順を通る（サブエージェント宛ての文は、実機では未確認）。",
                   "相談（discuss）と人の確認（verify:pre）の文は使われない。"],
        points=[
            "① capability.json の contributions に、挿入する場所・宛先のサブエージェント・文のファイルを書く。",
            "　 文のファイルに SKILL.md を指定しても、Agent Skills としては扱われず、命令が書かれたファイルとして読まれる。",
            "　 そのため、SKILL.md の context: fork や allowed-tools の設定は使われない。",
            "② GSD 1.23.0 の検証では、挿入できる場所を通るコマンドで起動される 18 体のうち、13 体に文が渡った。",
            "　 gsd-ui-researcher・gsd-ui-checker など 5 体には渡らなかった（/gsd-ui-phase に挿入の場所が無い）。",
            "　 残りの 18 体は、挿入できる場所の無いコマンドでしか起動されない 17 体と、検証していない 1 体。",
            "③ サブエージェント宛ての文を書けるのは、plan と execute の挿入の場所だけ。",
            "　 discuss と verify に書けるのは、メインエージェント宛ての文。メインエージェントが依頼文に貼るが、貼らない回があった。",
            "④ 挿入の場所ごとに文を分けられるので、同じサブエージェントにも、タイミングによって別の命令を渡せる。",
            "⑤ /gsd-quick では、plan:pre・execute:pre の文が渡らなかった。",
        ],
    ),
    dict(
        key="3",
        title="パターン3（Capability の step で、デフォルトのサブエージェントの前後に、メインエージェントが独自の skill を実行する）",
        note="skill は、Capability に入れても配置されない事がある。その時は、自分で .claude/skills/ に置く。",
        setup=[OF(".claude/skills/gsd-○○/SKILL.md", "独自の skill（step ごとに 1 つ）", "フォルダの名前は、ref の名前に gsd- を付けた物"),
               GF(bo.CAP_JSON, "skills:（steps の ref に書く名前の宣言）", "steps:（point と ref のほかの欄は省略）",
                  *small('{ "point": "plan:post", "ref": { "skill": "○○" } },',
                         '{ "point": "execute:post", "ref": { "skill": "△△" } },',
                         '{ "point": "verify:pre", "ref": { "skill": "□□" } }'))],
        side=("plan", "execute", "verify"),
        can_head=CAN_HEAD_RUN,
        cols={"np": [G(bo.NP_GSD, "step を入れられない")],
              "discuss": [bo.DISCUSS_TXT],
              "plan": [G("gsd-planner", "そのまま動く"), MS("○○/SKILL.md", "plan:post の step")],
              "execute": [G("gsd-executor", "そのまま動く"), MS("△△/SKILL.md", "execute:post の step")],
              "verify": [G("gsd-debugger", "不具合の報告で起動"), MS("□□/SKILL.md", "verify:pre の step")]},
        can={"np": ("✕", NO_POINT),
             "discuss": ("○", "discuss:pre・post の step で実行できる（図には描いていない）。"),
             "plan": ("○", "plan:pre・post の step で実行できる。"),
             "execute": ("○", "execute:pre・post、wave:pre・post、verify:post の step で実行できる。"),
             "verify": ("○", "verify:pre の step で実行できる。verify:post の step は、不具合が 0 件の時だけ実行される。")},
        auto=("△", "△ 一部だけ使える"),
        auto_body=["計画と実装の step は実行される。相談（discuss）と人の確認（verify:pre）の step は実行されない。",
                   "画面のあるフェーズでは、plan:pre の skill の step が 2 回実行される。"],
        points=[
            "① capability.json の steps に、挿入する場所（plan:post など）と skill を書く。",
            "　 その場所で、メインエージェントが skill を呼び、独自の処理を自分で実行する。",
            "② デフォルトのサブエージェントは、設定を変えずにそのまま動く。独自の処理は、その前後に追加される。",
            "③ step の処理を自作サブエージェントに実行させる形が、パターンA・B。",
            "　 ref に agent を書くとパターンA、skill に context: fork と agent を書くとパターンB になる。",
            "④ step を実行するのはメインエージェントで、毎回の実行は保証されない。手元の 10 回の検証では、毎回実行された。",
            "⑤ この形で、画面構築ができる事は確認済み。デフォルトのサブエージェントは、計画書に従って動いた。",
            "⑥ step は、ref の名前に gsd- を付けた名前の skill を呼ぶ（ref が ○○ なら、gsd-○○）。",
        ],
    ),
]


def draw_reads(d, it, parent, x, y, w):
    """GSD のサブエージェントが読む、独自の skill・文のファイル（青の書類）。線は、読む側から読まれる物へ引く。"""
    r = it.get("reads")
    if not r:
        return
    lines = [[(r[0], {"bold": True})], [(r[1], {"size": 8.5, "color": bo.SUB})]]
    paper = v4.box(d, x, y + bo.ITEM_H + 24, w, 56, lines, fill=bo.BLUE, line=bo.BLUE_LINE, size=9,
                   name="渡す物 " + r[0], prst="flowChartDocument", dash="dash", anchor="t")
    v4.line(d, "read", (parent, 2), (paper, 0))


_draw_child = bo.draw_child


def _draw_child_with_reads(d, it, parent, x, y, w):
    _draw_child(d, it, parent, x, y, w)
    draw_reads(d, it, parent, x, y, w)


bo.draw_child = _draw_child_with_reads

_item_box, _line, _main_skills = bo.item_box, v4.line, []


def _item_box_main(d, it, x, y, w, h=bo.ITEM_H):
    """メインエージェントが実行する skill は、青の書類で描く（サブエージェントの箱と分ける）。"""
    if it["kind"] == "gsd" and w < 110:   # 幅の狭い列では、見出しの字を小さくして 1 行に収める
        lines = [[("GSD のサブエージェント", {"size": 7, "color": bo.SUB})], [(it["name"], {"bold": True, "size": 10})],
                 [(it.get("sub") or "", {"size": 8.5, "color": bo.SUB})]]
        return v4.box(d, x, y, w, h, lines, fill=bo.GREEN, line=bo.GREEN_LINE, size=10, name="サブエージェント " + it["name"])
    if not it.get("main"):
        return _item_box(d, it, x, y, w, h)
    lines = [[("独自の skill", {"size": 8, "color": bo.SUB})], [(it["name"], {"bold": True, "size": 9})],
             [(it["sub"], {"size": 8.5, "color": bo.SUB})]]
    s = v4.box(d, x, y, w, h, lines, fill=bo.BLUE, line=bo.BLUE_LINE, size=10, name="独自の skill " + it["name"],
               prst="flowChartDocument", dash="dash", anchor="t")
    _main_skills.append(s)
    return s


def _line_main(d, kind, a, b, tail=True):
    """メインエージェントから skill への線は、起動ではなく「読んで従う」の線にする。"""
    if isinstance(b, tuple) and any(b[0] is s for s in _main_skills):
        kind = "read"
    return _line(d, kind, a, b, tail)


bo.item_box, v4.line = _item_box_main, _line_main


def figure(p, Y0):
    """build_own5.figure と同じ骨組みで、パターン1・2 の図を描く。"""
    d = Drawing(tag="merge" + p["key"], name="パターン" + p["key"])
    fh = FH
    d.shape(FX, Y0, FW, fh, "rect", fill=None, line="1F2937", lw=1.5, name="図の枠")
    d.text(FX + 44, Y0 + 82, 170, 20, "人（入力するコマンド）", size=11, font=bo.UD, color=bo.SUB, name="段の名前")
    d.connector((FX + 22, Y0 + 104), (FX + FW - 12, Y0 + 104), color="A6A6A6", lw=1, tail=False, name="区切り線")
    d.text(FX + 44, Y0 + 108, 120, 20, "裏側の処理", size=11, font=bo.UD, color=bo.SUB, name="段の名前")
    v4.box(d, BAR_X, Y0 + 144, BAR_W, 41, ["メインエージェント"], size=14, name="メインエージェント")
    with d.group("コマンドごとの境目"):
        for _, cx, _, _, _ in bo.CMDS[1:]:
            v4.line(d, "boundary", (cx - 10, Y0 + 8), (cx - 10, Y0 + 140), tail=False)
            v4.line(d, "boundary", (cx - 10, Y0 + 190), (cx - 10, Y0 + fh - POINT_H - 28), tail=False)
    numbers = iter(range(1, 40))
    for col in bo.CMDS:
        bo.draw_column(d, col, p["cols"].get(col[0], []), Y0, col[0] in p.get("side", ()), numbers)
        mark, why = p["can"][col[0]]
        color = bo.MARK_COLOR[mark]
        d.shape(col[1], Y0 + fh - POINT_H - 32 - CAN_H, col[2], CAN_H, "roundRect", fill="FFFFFF", line=color,
                lw=1.25, adj=10000, text=[[(p.get("can_head", CAN_HEAD)[mark], {"bold": True, "color": color, "size": 10})]]
                + [s + "。" for s in why.split("。") if s],
                size=8.5, font=bo.YU, color=bo.INK, ins=(4, 2, 4, 2), name="このコマンドで独自の命令を渡せるか")

    h = bo.setup_files(d, p["setup"], p["note"], FX + 22, Y0 + 132, 336)
    v4.line(d, "read", (BAR_X, Y0 + 164), (FX + 22 + 336, Y0 + 164))
    bo.legend(d, FX + 22, Y0 + 132 + h + 14, ["cmd", "spawn", "read", "boundary"])

    text = [[("ポイント）", {"bold": True})]] + p["points"]
    d.shape(BAR_X, Y0 + fh - POINT_H - 16, BAR_W, POINT_H, "rect", fill=bo.POINT_FILL, line=bo.POINT_LINE, lw=1, text=text,
            size=11, font="Meiryo", color="000000", align="l", anchor="t", ins=(8, 5, 8, 5), name="吹き出し 要点")
    ref_top = Y0 + fh - 16 - doc_refs.height(p["key"])
    doc_refs.ref_box(d, FX + 22, ref_top, 336, p["key"])
    color = bo.MARK_COLOR[p["auto"][0]]
    d.shape(FX + 22, ref_top - 14 - bo.AUTO_H, 336, bo.AUTO_H, "roundRect", fill="FFFFFF", line=color, lw=1.5, adj=6000,
            align="l", anchor="t", size=9, font=bo.YU, color=bo.INK, ins=(8, 5, 6, 3), name="autonomous で使えるか",
            text=[[("/gsd-autonomous（自動で進めるコマンド）で使えるか", {"bold": True})],
                  [(p["auto"][1], {"bold": True, "color": color, "size": 10})]] + p["auto_body"]
            + [[(f"/gsd-autonomous の動きは、シート「{AUTO_SHEET}」に書いた。", {"color": bo.SUB})]])
    return d


# =============================================================================================
#  xlsx の部品を読む・書く
# =============================================================================================
def read_parts(path):
    with zipfile.ZipFile(path) as z:
        infos = z.infolist()
        return [i.filename for i in infos], {i.filename: z.read(i.filename) for i in infos}


def write_parts(path, order, parts):
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name in order:
            z.writestr(name, parts[name])


def shared_strings(parts):
    xml = parts["xl/sharedStrings.xml"].decode("utf-8")
    out = []
    for si in re.findall(r"<si>(.*?)</si>|<si/>", xml, re.S):
        si = re.sub(r"<rPh\b.*?</rPh>", "", si, flags=re.S)          # 読み仮名は持って行かない
        si = re.sub(r"<phoneticPr\b[^>]*/>", "", si)
        out.append(si)
    return out


def plain(si):
    """<si> の中身から、文字だけを取り出す。"""
    text = "".join(re.findall(r"<t\b[^>]*>(.*?)</t>", si, re.S))
    return text.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"').replace("&amp;", "&")


def sheet_cells(parts, sheet_part):
    """セルの番地 → ("si", 文字の <si> の中身（書式つき）)。式のセルは ("f", 式, 値)。"""
    ss = shared_strings(parts)
    xml = parts[sheet_part].decode("utf-8")
    cells = {}
    for ref, attrs, body in re.findall(r'<c r="([A-Z]+\d+)"([^>]*?)(?:/>|>(.*?)</c>)', xml, re.S):
        f = re.search(r"<f>(.*?)</f>", body or "", re.S)
        v = re.search(r"<v>(.*?)</v>", body or "", re.S)
        if f:
            cells[ref] = ("f", f.group(1), v.group(1) if v else "")
        elif 't="s"' in attrs and v:
            cells[ref] = ("si", ss[int(v.group(1))])
        elif v:
            cells[ref] = ("si", f"<t>{v.group(1)}</t>")
    return cells


# ---- セルの XML -------------------------------------------------------------------------------
FONT = '<rFont val="メイリオ"/><family val="2"/><charset val="128"/>'
MARK_RGB = {"○": "38761D", "△": "BF8F00", "△〜○": "BF8F00", "✕": "FF0000"}


def t(text):
    return f'<t xml:space="preserve">{escape(text, quote=False)}</t>'


def run(text, size=10, color="222222", bold=False):
    b = "<b/>" if bold else ""
    return f'<r><rPr>{b}<sz val="{size}"/><color rgb="FF{color}"/>{FONT}</rPr>{t(text)}</r>'


def c_inline(ref, style, inner):
    return f'<c r="{ref}" s="{style}" t="inlineStr"><is>{inner}</is></c>'


def c_text(ref, style, text):
    return c_inline(ref, style, t(text))


def marked(mark, body, pad=0):
    """上に大きい記号、下に本文（人の表と同じ形）。左寄せの列は、全角の空白で記号を中央へ寄せる。"""
    if not mark:
        return run(body)
    return run("　" * pad + mark, size=14, color=MARK_RGB[mark], bold=True) + run("\n\n" + body)


def label(text, weight=None):
    """観点のセル。weight は「重要」「最も重要」（赤の太字）。"""
    if not weight:
        return t(text)
    return run(text + "\n\n") + run(weight, color="FF0000", bold=True)


def split_mark(text):
    """「△\n\n（本文）」の形の文を、記号と本文に分ける。記号が無ければ、記号は空。"""
    m = re.match(r"^[\s　]*(△〜○|○|△|✕|×)[\s　]*\n+(.*)$", text.strip(), re.S)
    if not m:
        return "", text.strip()
    return m.group(1).replace("×", "✕"), m.group(2).strip()


# =============================================================================================
#  シート 1: 行をずらし、パターン1・2 の題を追加する
# =============================================================================================
def row_top(grid, idx):
    """0 始まりの行 idx の上端（EMU）。"""
    return sum(grid.custom_rows.get(i, grid.row_h) for i in range(idx))


def custom_rows(sheet_xml, row_h):
    out = {}
    drh = float(re.search(r'defaultRowHeight="([\d.]+)"', sheet_xml).group(1))
    for r in re.findall(r"<row\b[^>]*>", sheet_xml):
        ht = re.search(r'\bht="([\d.]+)"', r)
        if ht and 'customHeight="1"' in r:
            out[int(re.search(r'\br="(\d+)"', r).group(1)) - 1] = row_h * float(ht.group(1)) / drh
    return out


def shift_sheet1(xml):
    xml = re.sub(r'<row r="(\d+)"', lambda m: f'<row r="{int(m.group(1)) + SHIFT}"', xml)
    xml = re.sub(r'<c r="([A-Z]+)(\d+)"', lambda m: f'<c r="{m.group(1)}{int(m.group(2)) + SHIFT}"', xml)
    # 前の見出し（共有文字列）を、番号を振り直した文に替える
    xml = re.sub(rf'<c r="B{2 + SHIFT}" s="(\d+)" t="s"><v>\d+</v></c>',
                 lambda m: c_text(f"B{2 + SHIFT}", m.group(1), HEAD2), xml)
    band = re.search(rf'<row r="{2 + SHIFT}"([^>]*)>', xml).group(1)          # 見出しの帯の行の書式
    title = re.search(rf'<row r="{4 + SHIFT}"([^>]*)>', xml).group(1)         # パターンの題の行の書式
    rows = [f'<row r="{INTRO_ROW + k}">{c_text(f"B{INTRO_ROW + k}", 2, line)}</row>' for k, line in enumerate(INTRO)]
    rows.append(f'<row r="{HEAD1_ROW}"{band}>{c_text(f"B{HEAD1_ROW}", 12, HEAD1)}</row>')
    for p, r in zip(PATTERNS, P_ROWS):
        rows.append(f'<row r="{r}"{title}>{c_text(f"B{r}", 1, p["title"])}</row>')
    xml = xml.replace("<sheetData>", "<sheetData>" + "".join(rows), 1)
    xml = re.sub(r'<dimension ref="([A-Z]+)\d+:([A-Z]+)(\d+)"/>',
                 lambda m: f'<dimension ref="{m.group(1)}{INTRO_ROW}:{m.group(2)}{int(m.group(3)) + SHIFT}"/>', xml)
    xml = re.sub(r'<sheetView ([^>]*?)topLeftCell="[A-Z]+\d+" ', r"<sheetView \1", xml)
    xml = re.sub(r"<selection [^>]*/>", '<selection activeCell="A1" sqref="A1"/>', xml)
    return xml


def shift_drawing(xml, dy):
    """図を留めている行を SHIFT だけ下げる。図の中の座標（まとまりの原点）も同じだけ下げる。"""
    def one(m):
        a = re.sub(r"<xdr:row>(\d+)</xdr:row>", lambda r: f"<xdr:row>{int(r.group(1)) + SHIFT}</xdr:row>", m.group(0))
        return re.sub(r'<a:off x="(-?\d+)" y="(-?\d+)"/>',
                      lambda o: f'<a:off x="{o.group(1)}" y="{int(o.group(2)) + dy}"/>', a, count=1)
    return re.sub(r"<xdr:(twoCellAnchor|oneCellAnchor)\b.*?</xdr:\1>", one, xml, flags=re.S)


# =============================================================================================
#  シート 2: 比較表
# =============================================================================================
# 列: B=No, C=観点, D〜F=パターン1・2・3, G=空き, H・I=パターンA・B, J=空き, K〜M=パターンC・D・E（参考）
COLS = {"1": "D", "2": "E", "3": "F", "A": "H", "B": "I", "C": "K", "D": "L", "E": "M"}
OWN_COL = {"A": "D", "B": "E", "C": "G", "D": "H", "E": "I"}     # 5 つの方法の比較表の列
DEF_COL = {"1": "D", "2": "E", "3": "F"}                                    # 独自処理の検討の比較表の列
CENTERED = ("C", "D", "E")                                        # 人の表で、中央寄せにしている列
WIDE, NARROW = 58, 40                                             # 列の幅（パターン1・2 は文が長い）
NEW = "【統合時に追記】"
SAME_A = "（パターンA と同じ）"

# 観点ごとに、どのセルを使うか。
#   ("own", 行)        = 5 つの方法の表の行のセルを、書式ごとコピーする
#   ("own+", 行, 文)   = 人の文の前に、統合の時の文を追加する
#   ("def", 行)        = 独自処理の検討の表の行の文を使う（記号と本文に分けて、この表の形に組み直す）
#   ("def+", 行, 文)   = 人の文の後ろに、統合の時の文を追加する
#   ("new", 記号, 文)  = 統合の時に書いた文
ROWS = [
    dict(label=("独自の命令を渡せる／置き換えられる、デフォルトのサブエージェントの範囲", "重要"),
         cells={
             "1": ("new", "△〜○", "デフォルトのサブエージェント 36 体のうち、22 体に独自の skill を渡せた（GSD 1.23.0 の検証）。\n"
                                    "定義ファイルに skill を自分で読む手順が無い 11 体（gsd-pattern-mapper など）には渡らない。残りの 3 体は検証していない。\n"
                                    "デフォルトのサブエージェントを置き換える方法ではない（命令を追加する方法）。"),
             "2": ("new", "△", "挿入できる場所を通るコマンドで起動される 18 体のうち、13 体に独自の命令を渡せた（GSD 1.23.0 の検証）。\n"
                                "gsd-ui-researcher・gsd-ui-checker など 5 体には渡らない"
                                "（/gsd-ui-phase に挿入できる場所が無い、宛先に選べない、など）。\n"
                                "残りの 18 体のうち 17 体は、挿入できる場所の無いコマンドでしか起動されないので、この方法は使えない（1 体は検証していない）。\n"
                                "デフォルトのサブエージェントを置き換える方法ではない（命令を追加する方法）。"),
             "3": ("def", 5),
             **{k: ("own", 3) for k in "ABCDE"}}),
    dict(label=("使えるコマンドの範囲と、独自処理を挟み込むタイミングの自由さ", "重要"),
         cells={
             "1": ("def+", 7, "コマンドの範囲: サブエージェントが起動される所なら、コマンドを選ばずに渡る。"
                              "ただし /gsd-quick の中など、依頼文に入らない所が一部ある。"),
             "2": ("def+", 7, "コマンドの範囲: 使えるのは、挿入できる場所を通るコマンドだけ（discuss・plan・execute・verify-work など）。"
                              "/gsd-new-project・/gsd-ui-phase・/gsd-debug などには挿入できる場所が無い。"
                              "/gsd-quick では渡らなかった。"),
             "3": ("def+", 7, "コマンドの範囲: 使えるのは、挿入できる場所を通るコマンドだけ（パターンA と同じ）。"),
             **{k: ("own", 4) for k in "ABCDE"}}),
    dict(label=("/gsd-autonomous（人に聞かずに自動で進めるコマンド）で使えるか", "重要"),
         cells={
             "1": ("new", "○", "計画と実装では、/gsd-autonomous が呼ぶ /gsd-plan-phase・/gsd-execute-phase が skill を渡す"
                                "（GSD の手順書の記載。渡る範囲は単独のコマンドと同じ）。"),
             "2": ("new", "△", "計画と実装の文（plan:pre・execute:pre など）は、単独のコマンドと同じ手順を通る"
                                "（この経路は、パターンA・C の実機の検証で確認した。サブエージェント宛ての文そのものは未確認）。\n"
                                "相談（discuss:pre・post）と人の確認（verify:pre）の文は使われない。"),
             "3": ("new", "△", "計画と実装の step は実行される。相談（discuss:pre・post）と人の確認（verify:pre）の step は実行されない。\n"
                                "画面のあるフェーズでは、plan:pre の skill の step が 2 回実行される（パターンB の検証の結果）。"),
             **{k: ("own", 5) for k in "ABCDE"}}),
    dict(label=("毎回、設定どおりに動くか", "重要"),
         cells={"1": ("def", 4), "2": ("def", 4), "3": ("def", 4), **{k: ("own", 6) for k in "ABCDE"}}),
    dict(label=("サブエージェントができる仕事の豊富さ（使える道具・MCP）", "重要"),
         cells={
             "1": ("def", 8), "2": ("def", 8), "3": ("def", 8),
             "A": ("new", "○", "自作サブエージェントの定義ファイル（tools の欄）で、使える道具と MCP を自分で決められる"
                                "（Claude Code の仕様。この検証では、MCP を使う自作サブエージェントは未確認）。"),
             "B": ("new", "○", SAME_A), "C": ("new", "○", SAME_A), "D": ("new", "○", SAME_A),
             "E": ("new", "○", SAME_A + "。ただし、親になるデフォルトのサブエージェントは、GSD が決めた道具だけを使う。"
                                "子を起動するには、親に Skill の道具が要る（36 体のうち 22 体が持つ）。")}),
    dict(label=("既存のSkills資産をそのまま使えるか / 資産として価値あるものが残るか", None),
         cells={
             "1": ("def", 6), "2": ("def", 6), "3": ("def", 6),
             "A": ("new", "○", "自作サブエージェントの定義ファイルの skills の欄に書くと、既存の SKILL.md をそのまま読ませられる"
                                "（実機で確認。起動時に本文が読み込まれる）。\n"
                                "config.json の agent_skills に自作サブエージェントの名前を書く形は、ほとんどの経路で渡らない。\n"
                                "独自の処理は、agents の md と SKILL.md として残る。"),
             "B": ("new", "○", SAME_A + "。fork skill そのものも SKILL.md として残る。"),
             "C": ("new", "○", SAME_A), "D": ("new", "○", SAME_A), "E": ("new", "○", SAME_A)}),
    dict(label=("導入のしやすさ（案件ごとに自分たちで行う下準備（setup）で配置する物）", None),
         cells={
             "1": ("def", 3), "2": ("def", 3), "3": ("def", 3),
             **{k: ("own+", 8, "Capability の設定は capability 配下にまとめられるが、次の物を setup で .claude/ 配下に配置する必要がある。")
                for k in "ABCD"},
             "E": ("own+", 8, "この形は GSD の設定を使わないので、次の物をすべて setup で配置する必要がある。")}),
    dict(label=("メンテのしやすさ（GSD の設定を変えずに使えるか）", "最も重要"),
         cells={"1": ("def", 9), "2": ("def", 9), "3": ("def", 9), **{k: ("own", 7) for k in "ABCDE"}}),
    dict(label=("見つかっている事例", None),
         cells={
             "1": ("def", 10), "2": ("def", 10), "3": ("def", 10),
             "A": ("new", "", "Capability の step を使う事例は、パターン3 の 8 件。"
                              "その中に、自作サブエージェントを起動する step の事例があるかは未確認。"),
             "B": ("new", "", SAME_A),
             **{k: ("new", "", "未調査（別の環境で行う、パターンの動向の調査の対象）") for k in "CDE"}}),
]

NOTES = [
    "※ 「【統合時に追記】」で始まる文は、2 つの資料を統合した時に、既存の検証の結果から追加した文（人の確認が済んでいない）。",
    "※ パターン3 とパターンA・B は、同じ Capability の step を使う。",
    "　 step の処理を、メインエージェントが実行する形がパターン3、自作サブエージェントが実行する形がパターンA・B。",
    "※ パターン1・2 の対象の数は、GSD 1.23.0 の検証の結果に更新した（前の資料は「22 種の全て」「22 種のうち 20 種」）。",
]


def units(text):
    return sum(2 if ord(ch) > 0x2E7F else 1 for ch in text)


def est_height(text, width, mark):
    """折り返した時の行の高さ（pt）の見積もり。メイリオ 10pt は 1 行が約 17.5pt。"""
    per = int(width * 1.1)                       # 幅 40 の列に、半角で約 44 字
    lines = sum(max(1, math.ceil(units(line) / per)) for line in text.split("\n"))
    return lines * 17.5 + (26 if mark else 0) + 14


def data_cell(k, spec, ref, top, own, deff):
    """比較表の 1 セル。戻り値は（セルの XML, 高さの見積もりに使う文, 記号があるか）。"""
    centered = k in CENTERED
    if k == "1":
        style = 25 if top else 27                    # 表の左端の列（左の罫線は、観点の列の二重線）
    elif centered:
        style = 15 if top else 5
    else:
        style = 26 if top else 7
    pad = 0 if centered else (12 if k in DEF_COL else 8)
    kind = spec[0]
    if kind == "own":                                # 人のセルを書式ごとコピー
        si = own[f"{OWN_COL[k]}{spec[1]}"][1]
        return c_inline(ref, style, si), plain(si), True
    if kind == "new":
        mark, body = spec[1], NEW + spec[2]
    elif kind == "own+":
        mark, body = split_mark(plain(own[f"{OWN_COL[k]}{spec[1]}"][1]))
        mark, body = mark or "△", NEW + spec[2] + "\n" + body
    else:                                            # def / def+
        mark, body = split_mark(plain(deff[f"{DEF_COL[k]}{spec[1]}"][1]))
        if kind == "def+":
            body += "\n\n" + NEW + spec[2]
    return c_inline(ref, style, marked(mark, body, pad)), body, bool(mark)


def build_table(own, deff, sheet_xml):
    """own・deff は sheet_cells の結果。新しい sheetData と列の幅を作って、sheet の XML を返す。"""
    out = []
    # 1 行目: 列のまとまりの名前（参考のパターンを括るかっこの図形は、J〜L の上にある）
    out.append('<row r="1" ht="44" customHeight="1">'
               + c_text("D1", 19, "GSD のデフォルトのサブエージェントはそのまま使い、独自の命令を渡す方法")
               + c_text("H1", 19, "自作のサブエージェントを起動する方法") + "</row>")
    # 2 行目: 見出し（人の表のセルを、書式ごとコピー）
    head = [c_inline("B2", 16, own["B2"][1]), c_inline("C2", 22, own["C2"][1])]
    head_style = {"1": 20, "2": 17, "3": 17, "A": 17, "B": 17, "C": 18, "D": 18, "E": 18}
    for k, col in COLS.items():
        si = deff[DEF_COL[k] + "2"][1] if k in DEF_COL else own[OWN_COL[k] + "2"][1]
        head.append(c_inline(col + "2", head_style[k], si))
    out.append('<row r="2" ht="112" customHeight="1" thickBot="1">' + "".join(head) + "</row>")

    for n, row in enumerate(ROWS, start=1):
        r = n + 2
        top = n == 1
        cells = [f'<c r="B{r}" s="{14 if top else 4}"><v>{n}</v></c>',
                 c_inline(f"C{r}", 23 if top else 24, label(*row["label"]))]
        height = est_height(row["label"][0], 20, False) + (36 if row["label"][1] else 0)
        for k, col in COLS.items():
            xml, text, has_mark = data_cell(k, row["cells"][k], f"{col}{r}", top, own, deff)
            cells.append(xml)
            height = max(height, est_height(text, WIDE if k in DEF_COL else NARROW, has_mark))
        attrs = ' thickTop="1"' if top else ""
        out.append(f'<row r="{r}" ht="{min(409, math.ceil(height))}" customHeight="1"{attrs}>' + "".join(cells) + "</row>")

    r = len(ROWS) + 4
    for line in NOTES:
        out.append(f'<row r="{r}">{c_text(f"C{r}", 19, line)}</row>')
        r += 1
    # 参考事例（独自処理の検討の表の 12〜32 行）。リンクの式は、そのまま D 列に置く
    r += 1
    out.append(f'<row r="{r}">{c_text(f"B{r}", 19, "参考事例（agent_skills と Capability を使っている公開のリポジトリ）")}</row>')
    merges = []
    for src in range(12, 33):
        cell = next((deff[c + str(src)] for c in "DEF" if c + str(src) in deff), None)
        if not cell:
            continue
        r += 1
        name = plain(deff[f"B{src}"][1]) if f"B{src}" in deff else ""
        if cell[0] == "f":
            link = f'<c r="D{r}" s="LINK" t="str"><f>{cell[1]}</f><v>{cell[2]}</v></c>'
        else:
            link = c_inline(f"D{r}", "LINK", cell[1])
        out.append(f'<row r="{r}">{c_text(f"B{r}", 19, name)}{link}</row>')
        merges.append(f"D{r}:M{r}")
    r += 2
    out.append(f'<row r="{r}">{c_text(f"B{r}", 19, "以上")}</row>')
    # 人のメモ（表の下にあったセル）は、表の下に残す
    for key in ("C12", "C14", "C15"):
        if key in own:
            r += 1
            out.append(f'<row r="{r}">{c_text(f"C{r}", 19, plain(own[key][1]))}</row>')

    cols = ('<cols><col min="1" max="1" width="1.7109375" style="19" customWidth="1"/>'
            '<col min="2" max="2" width="4.42578125" style="19" customWidth="1"/>'
            '<col min="3" max="3" width="20" style="19" customWidth="1"/>'
            f'<col min="4" max="6" width="{WIDE}" style="19" customWidth="1"/>'
            '<col min="7" max="7" width="8.7109375" style="19"/>'
            f'<col min="8" max="9" width="{NARROW}" style="19" customWidth="1"/>'
            '<col min="10" max="10" width="8.7109375" style="19"/>'
            f'<col min="11" max="13" width="{NARROW}" style="19" customWidth="1"/>'
            '<col min="14" max="16384" width="8.7109375" style="19"/></cols>')
    xml = re.sub(r"<cols>.*?</cols>", cols, sheet_xml, flags=re.S)
    merge_xml = '<mergeCells count="%d">%s</mergeCells>' % (len(merges), "".join(f'<mergeCell ref="{m}"/>' for m in merges))
    xml = re.sub(r"<sheetData>.*?</sheetData>", lambda m: "<sheetData>" + "".join(out) + "</sheetData>" + merge_xml,
                 xml, flags=re.S)
    return re.sub(r'<dimension ref="[^"]+"/>', f'<dimension ref="B1:M{r}"/>', xml)


def link_style(styles_xml):
    """リンクのセルの書式（下線つきの字）の番号。ブックの中の、下線のあるフォントを使う cellXfs を探す。"""
    fonts = re.findall(r"<font>.*?</font>|<font/>", re.search(r"<fonts\b.*?</fonts>", styles_xml, re.S).group(0), re.S)
    under = {i for i, f in enumerate(fonts) if "<u/>" in f or "<u " in f}
    xfs = re.findall(r"<xf\b[^>]*?(?:/>|>.*?</xf>)", re.search(r"<cellXfs\b.*?</cellXfs>", styles_xml, re.S).group(0), re.S)
    for i, xf in enumerate(xfs):
        if int(re.search(r'fontId="(\d+)"', xf).group(1)) in under:
            return i
    return 19


def move_brace(xml):
    """表の上のかっこ（参考のパターンを括る図形）を、G〜I 列から J〜L 列へ移す。列の幅は同じ 40。"""
    xml = xml.replace("<xdr:from><xdr:col>6</xdr:col>", "<xdr:from><xdr:col>10</xdr:col>", 1)
    return xml.replace("<xdr:to><xdr:col>8</xdr:col>", "<xdr:to><xdr:col>12</xdr:col>", 1)


# =============================================================================================
def main(own_path, def_path, dst):
    order, parts = read_parts(own_path)
    _, dparts = read_parts(def_path)

    s1, d1 = "xl/worksheets/sheet1.xml", "xl/drawings/drawing1.xml"
    old_sheet = parts[s1].decode("utf-8")
    old_draw = parts[d1].decode("utf-8")
    g0 = CellGrid.measure(old_draw, old_sheet)
    new_sheet = shift_sheet1(old_sheet)
    grid = CellGrid(g0.col_w, g0.row_h, g0.custom_cols, custom_rows(new_sheet, g0.row_h))
    dy = int(row_top(grid, 1 + SHIFT) - row_top(g0, 1))
    parts[s1] = new_sheet.encode("utf-8")
    parts[d1] = shift_drawing(old_draw, dy).encode("utf-8")

    s2 = "xl/worksheets/sheet2.xml"
    table = build_table(sheet_cells(parts, s2), sheet_cells(dparts, s2), parts[s2].decode("utf-8"))
    parts[s2] = table.replace('s="LINK"', f's="{link_style(parts["xl/styles.xml"].decode("utf-8"))}"').encode("utf-8")
    parts["xl/drawings/drawing2.xml"] = move_brace(parts["xl/drawings/drawing2.xml"].decode("utf-8")).encode("utf-8")
    for name in ("xl/workbook.xml", "docProps/app.xml"):
        if name in parts:
            parts[name] = parts[name].decode("utf-8").replace(SHEET1_NAME_OLD, SHEET1_NAME).encode("utf-8")

    tmp = dst + ".stage.xlsx"
    write_parts(tmp, order, parts)
    tops = [row_top(grid, r) / EMU_PT + 6 for r in P_ROWS]      # 題の次の行の上端から 6pt 下（人の図と同じ）
    write_into(tmp, dst, [figure(p, y) for p, y in zip(PATTERNS, tops)], drawing_part=d1, grid=grid)
    os.remove(tmp)
    print(f"書きました: {dst}")
    for p, y in zip(PATTERNS, tops):
        print(f"  パターン{p['key']}: y {y:.0f}〜{y + FH:.0f}")


if __name__ == "__main__":
    main(*sys.argv[1:4])
