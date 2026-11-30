"""「GSD で自作のサブエージェントを起動する 5 つの方法」の Excel を作る（GSD 1.23.0 の実機の結果）。

使い方（openpyxl が要る。作業用の venv の python で実行する）:
  <venv>/bin/python build_own5.py <テーマの元の xlsx> <出力の xlsx>

- テーマの元の xlsx は、図形の色（緑 = accent6 など）を決めるテーマを写すために使う。前に出力した Excel 自身でよい。
- 人が作った Excel（GSDに独自処理を挟む方法の検討.xlsx）の見た目に合わせてある。
  - 見出しの帯・結論の数行・パターンの題と結果は、図形ではなくセルに書く（メイリオ）。
  - 図はパターンごとに 1 枚。注は紫の「ポイント」の箱 1 つで、3 行まで。長い説明は図に書かない。
  - 比べる話は別のシートのセルの表にする（シート 2: パターンの比較表、シート 3: ロールごとの結果）。
- 図のコマンドは /gsd-new-project から /gsd-verify-work まで描く。
- パターンの並びは、Capability を使う方法が先（利用者の指示）。A = step（ref.agent）、B = step（ref.skill の fork skill）、
  C = メインエージェント宛ての文、D = 計画書の agent_hint、E = GSD 標準のサブエージェントからの委任。
  検証の記録（md・own5_data.py・検証用コピーの名前）は、並べ替える前の名前のまま: 前の B→A、C→B、E→C、A→D、D→E。
- 詳しい検証の結果（問題点の全文・コマンドごとの挿入できる場所・autonomous・GSD の外の方法の全項目）は Excel に入れない。
  作業場の 記録/資料の文字の版と根拠/ の md に残してある。ロールごとの表の内容は own5_data.py の ROLE_ROWS。
"""
import importlib.util
import math
import os
import sys
import zipfile

from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.indexed_list import IndexedList

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "skills", "excel-figure", "scripts"))
from xdraw import CellGrid, Drawing, ensure_drawing, write_into  # noqa: E402

sys.path.insert(0, HERE)
import doc_refs  # noqa: E402

spec = importlib.util.spec_from_file_location("v4", os.path.join(HERE, "build_3ways_v4.py"))
v4 = importlib.util.module_from_spec(spec)
spec.loader.exec_module(v4)
GREEN, GREEN_LINE, BLUE, BLUE_LINE = v4.GREEN, v4.GREEN_LINE, v4.BLUE, v4.BLUE_LINE
INK, SUB, YU, UD, LINES = v4.INK, v4.SUB, v4.YU, v4.UD, v4.LINES
OK_GREEN, GOLD, RED = v4.OK_GREEN, v4.GOLD, v4.RED

# ---- セルの大きさ（人の Excel と同じ方眼。既定の字体は 游ゴシック 12） ---------------------------
# 列の幅 3.7109375・行の高さ 20 のシートを Mac の Excel で開いた時の実際の大きさ（EMU）。既存の図から測った値。
COL_EMU, ROW_EMU = 331931.875, 259772.792
PX_EMU = ROW_EMU / 27            # 行の高さ 20pt は 27 ピクセルで描かれる
EMU_PT = 12700
MEIRYO = "メイリオ"
BAND_FILL = "A9D98B"             # 見出しの帯（人の Excel の緑）
HEAD_FILL = "B4C6E7"             # 表の見出し（人の比較表の青）
SHEETS = ("1.自作サブエージェントを起動する方法", "2.パターンの比較表", "3.ロールごとの結果", "4.autonomousの動き")
LAST_COL = 64                    # 帯を塗る右端の列（図の枠の右端）

# ---- 図の骨組み -----------------------------------------------------------------------------
FX, FW, FH = 45, 1628, 992
POINT_H = 240                    # ポイントの箱の高さ
BAR_X, BAR_W = 441, 1220       # 左の列（幅 336）との間を 38pt、コマンドの列の間を 20pt 空ける
CMDS = [("np", 441, 170, "/gsd-new-project", "案件を始める"), ("discuss", 631, 190, "/gsd-discuss-phase", "決め事を相談"),
        ("plan", 841, 250, "/gsd-plan-phase", "計画書を書く"), ("execute", 1111, 300, "/gsd-execute-phase", "作る"),
        ("verify", 1431, 230, "/gsd-verify-work", "人が確認する")]
ITEM_H, ITEM_GAP, ITEM_TOP = 62, 16, 236
POINT_FILL, POINT_LINE = ("accent5", 20, 80), ("accent5", 50, None)


def G(name, sub=None, **kw):
    return dict(kind="gsd", name=name, sub=sub, **kw)


def O(name, sub=None, **kw):
    return dict(kind="own", name=name, sub=sub, **kw)


def SK(name, sub=None, **kw):
    """fork skill のファイル（SKILL.md）。サブエージェントではない。呼ばれると、自作のサブエージェントを子として起動する。"""
    return dict(kind="skill", name=name, sub=sub, **kw)


def OFF(name, why):
    """起動されないGSD 標準のサブエージェント。why は起動されない理由（自作を置くだけでは止まらない）。"""
    return dict(kind="off", name=name, sub=why)


def NONE(text):
    return dict(kind="none", name=text, sub=None)


def TXT(text):
    """箱にしない説明の文（何も起動されない列に、起動されない事を書く）。"""
    return dict(kind="text", name=text, sub=None)


# どのパターンでも、GSD 標準のサブエージェントが起動される列は、置き換えられなくても箱を描く。
# 何も描かないと、そこに意図があるように読まれる（利用者の指摘）。起動されない列は、文字で 1 文書く
NP_GSD = "gsd-roadmapper など"   # /gsd-new-project で起動される（gsd-project-researcher・gsd-research-synthesizer も）
DISCUSS_TXT = TXT("このコマンドは、通常のモードでは、GSD 標準のサブエージェントを起動しない。"
                  "advisor・assumptions のモードの時だけ起動する。")


def GF(path, *lines):
    """setup が配置する物のうち、GSD が扱う設定ファイル（緑）。"""
    return ("gsd", path, list(lines))


def OF(path, *lines):
    """setup が配置する物のうち、自作のファイル（青）。"""
    return ("own", path, list(lines))


CAP_JSON = ".gsd/capabilities/<名前>/capability.json"
CONF_JSON = ".planning/config.json"
CONF_OFF = GF(CONF_JSON, "置き換える所だけ、GSD 標準のサブエージェントをオフ:",
              '"workflow": { "research": false }', "（plan:pre の gsd-phase-researcher が起動されなくなる）",
              "追加の所（discuss・execute・verify）は、設定が要らない")


def small(*lines):
    """設定の例の行（小さい字）。"""
    return [[(t, {"size": 8})] for t in lines]


def own_item(name, how, fork):
    """自作のサブエージェントを 1 体起動する箱の並び。fork なら、fork skill のファイルを間に置く。"""
    if fork:
        return [SK("gsd-" + name + "/SKILL.md", how + " が呼ぶ"), O(name, "fork skill が子として起動する", from_prev=True)]
    return [O(name, how)]


def step_cols(fork):
    """パターンA・B の列。起動の形（既定に追加・既定をオフにして置き換え・オフにできない既定の前に追加）ごとに 1 体ずつ描く。

    fork が真なら、step が fork skill を呼び、skill が自作を子として起動する（パターンB）。"""
    return {
        "np": [G(NP_GSD, "置き換えも追加もできない")],
        "discuss": own_item("own-discuss", "追加: discuss:pre の step", fork) + [DISCUSS_TXT],
        "plan": own_item("own-researcher", "置き換え: plan:pre の step", fork) + [
            OFF("gsd-phase-researcher", "config.json でオフにした"), G("gsd-planner", "オフにできない（必ず動く）")],
        "execute": own_item("own-execute", "追加: execute:pre の step", fork) + [
            G("gsd-executor", "オフにできない（必ず動く）")],
        "verify": own_item("own-verify", "追加: verify:pre の step", fork) + [
            G("gsd-debugger", "人が「不具合がある」と答えた時に起動される（止める設定は無い）")],
    }


def step_setup(fork):
    """パターンA・B で配置するファイル。図に描いた 4 体の分の設定を全部書く。"""
    ref = "skill" if fork else "agent"
    steps = [f'{{ "point": "{point}", "ref": {{ "{ref}": "{name}" }} }}' for point, name in (
        ("discuss:pre", "own-discuss"), ("plan:pre", "own-researcher"),
        ("execute:pre", "own-execute"), ("verify:pre", "own-verify"))]
    own = [OF(".claude/agents/own-○○.md", "自作サブエージェントの定義（1 体に 1 つ。図では 4 つ）")]
    if fork:
        own.append(OF(".claude/skills/gsd-own-○○/SKILL.md", "fork skill（1 体に 1 つ。context: fork・agent: own-○○）",
                      "フォルダの名前は、ref の名前に gsd- を付けた物"))
    decl = "skills" if fork else "agents"
    return own + [GF(CAP_JSON, f"{decl}:（steps の ref に書く名前の宣言）", "steps:（point と ref のほかの欄は省略）",
                     *small(*steps)), CONF_OFF]


def child_item(parent, name, sub="Skill の道具で fork skill を呼ぶ"):
    """パターンE の列。GSD 標準のサブエージェントが fork skill を呼び、fork skill が自作サブエージェントを子として起動する。"""
    return [G(parent, sub, chain=[SK(name + "/SKILL.md", f"agent: {name}"),
                                  O(name, "fork skill が子として起動する")])]


NOTE = "サブエージェントの追加は GSD の設定に定義できるが、実体の agents の md は、ユーザーが自分で .claude/ 配下に置く必要がある。"
NOTE_C = "追加の定義は GSD の設定に書けるが、実体の agents の md と skill は、ユーザーが自分で .claude/ 配下に置く必要がある。"
NOTE_D = "この形は GSD の設定を使わない。自作の定義・fork skill・指示は、すべてユーザーが自分で Claude Code の側に置く必要がある。"

# コマンドごとに、この方法で自作のサブエージェントを起動できるか（図の各列の下の札。実機の結果）
ONLY_EXEC = ("✕", "agent_hint が効くのは、/gsd-execute-phase の gsd-executor だけ。")
STEP_CAN = {
    "np": ("✕", "このコマンドには、Capability の plan:pre のように処理を挿入できる場所が無いので、step を入れられない。"),
    "discuss": ("○", "discuss:pre・post で起動できる。通常のモードでは、もともと GSD のサブエージェントが起動されないので、オフにする設定は要らない。"),
    "plan": ("○", "plan:pre・post で起動できる。gsd-planner は止められないので、置き換えられない。"),
    "execute": ("○", "execute:pre・post、wave:pre・post、verify:post で起動できる。gsd-executor は止められないので、置き換えられない。"),
    "verify": ("○", "verify:pre で起動できる。verify:post は、不具合が 0 件の時だけ起動できる。gsd-debugger などを止める設定は無いので、追加になる。")}
CAN = {
    "A": STEP_CAN,
    "B": STEP_CAN,
    "C": {"np": ("✕", "メインエージェント宛ての文を入れられる場所が無い。"),
          "discuss": ("○", "discuss:pre・post の文で起動できる。通常のモードでは、もともと GSD のサブエージェントが起動されないので、追加になる。"),
          "plan": ("✕", "メインエージェント宛ての文を入れると、インストールで止まる。"),
          "execute": ("△", "起動できるのは、最後の verify:post の文だけ。"),
          "verify": ("○", "verify:pre の文で起動できる。verify:post の文は、不具合が 0 件の時だけ使われる。")},
    "D": {"np": ONLY_EXEC, "discuss": ONLY_EXEC, "plan": ONLY_EXEC,
          "execute": ("○", "gsd-executor の代わりに、自作サブエージェントが 1 体起動される。"), "verify": ONLY_EXEC},
    "E": {"np": ("○", "gsd-roadmapper などが、自作サブエージェントを子として起動する。"),
          "discuss": ("△", "通常のモードでは、子を起動する親（GSD のサブエージェント）が起動されない。advisor・assumptions のモードでは、親が起動され、子を起動した。"),
          "plan": ("○", "gsd-planner などが、自作サブエージェントを子として起動する。"),
          "execute": ("○", "gsd-executor などが、自作サブエージェントを子として起動する。"),
          "verify": ("○", "gsd-debugger などが、自作サブエージェントを子として起動する。")},
}
CAN_HEAD = {"○": "○ 自作サブエージェントを起動できる", "△": "△ 一部だけ、自作サブエージェントを起動できる",
            "✕": "✕ 自作サブエージェントを起動できない"}
CAN_H = 112

PATTERNS = [
    dict(key="A", auto_fig=("△ 一部だけ使える",),
         auto=('△',), title="パターンA（Capability の step で、plan:pre など GSD が用意した挿入の場所に、自作サブエージェントを起動する）",
         setup=step_setup(False),
         cols=step_cols(False),
         ),
    dict(key="B", auto_fig=("△ 一部だけ使える",),
         auto=('△',), title="パターンB（Capability の step が fork skill を呼び、fork skill が自作サブエージェントを起動する）",
         setup=step_setup(True),
         cols=step_cols(True), note=NOTE_C,
         ),
    dict(key="C", auto_fig=("△ 一部だけ使える",),
         auto=('△',), title="パターンC（Capability の文でメインエージェントに頼み、自作サブエージェントを起動させる）",
         setup=[OF(".claude/agents/own-○○.md", "自作サブエージェントの定義（1 体に 1 つ。図では 3 つ）"),
                GF(CAP_JSON, 'contributions（"into": "orchestrator"）に書く文:',
                   *small('"discuss:pre" 「ここで own-discuss を起動する」',
                          '"verify:post" 「ここで own-verify を起動する」',
                          '"verify:pre" 「gsd-debugger の代わりに own-debugger を起動する」'))],
         cols={"np": [G(NP_GSD, "置き換えも追加もできない")],
               "discuss": [O("own-discuss", "追加: discuss:pre の文"), DISCUSS_TXT],
               "plan": [G("gsd-planner", "前後に文を入れられない（必ず動く）")],
               "execute": [G("gsd-executor", "前後に文を入れられない（必ず動く）"),
                           O("own-verify", "追加: 最後の verify:post の文")],
               "verify": [O("own-debugger", "置き換え: verify:pre の文"), OFF("gsd-debugger", "文で own-debugger に置き換え"),
                          O("own-verify", "追加: verify:post の文（不具合が 0 件の時）")]},
         ),
    dict(key="D", auto_fig=("○ 使える",),
         auto=('○',), title="パターンD（計画書の agent_hint で、gsd-executor を自作サブエージェントに置き換える）",
         setup=[OF(".claude/agents/own-executor.md", "自作のサブエージェントの定義"),
                GF(CAP_JSON, "contributions に、gsd-planner への指示:", "「計画書に agent_hint: own-executor を書く」")],
         cols={"np": [G(NP_GSD, "置き換わらない")],
               "discuss": [DISCUSS_TXT],
               "plan": [G("gsd-planner", doc=["計画書 PLAN.md", "agent_hint: own-executor"])],
               "execute": [O("own-executor", "gsd-executor の代わりに起動される"), OFF("gsd-executor", "agent_hint で own-executor に振り分け"),
                           G("gsd-verifier", "置き換わらない")],
               "verify": [G("gsd-debugger など", "置き換わらない")]},
         ),
    dict(key="E", auto_fig=("○ 使える",),
         auto=('○',), title="パターンE（GSD 標準のサブエージェントが、fork skill で自作サブエージェントを子として起動する）",
         setup=[OF(".claude/agents/own-○○.md", "自作サブエージェント（子）の定義（1 体に 1 つ。図では 5 つ）"),
                OF(".claude/skills/own-○○/SKILL.md", "fork skill（1 体に 1 つ。context: fork・agent: own-○○）"),
                OF("CLAUDE.md（案件の直下）", "GSD 標準のサブエージェントへの指示（1 体に 1 行）:",
                   "「gsd-planner は、最初に Skill で own-plan を呼ぶ」",
                   "（" + CONF_JSON + " の agent_skills でも渡せる）")],
         cols={"np": child_item("gsd-roadmapper", "own-roadmap"),
               "discuss": child_item("gsd-advisor-researcher", "own-discuss", "advisor モードの時だけ起動される"),
               "plan": child_item("gsd-planner", "own-plan"),
               "execute": child_item("gsd-executor", "own-execute"),
               "verify": child_item("gsd-debugger", "own-verify", "人が不具合を報告した時に起動される")},
         note=NOTE_D,
         ),
]

POINTS = {
    "A": [
        "① 自作サブエージェントを起動できるのは、処理を挿入できる場所（plan:pre や execute:post など）を通るコマンドだけ。",
        "　 図の 4 つのほか、/gsd-quick --full（execute:post）と /gsd-ship（ship:pre）でも起動された。",
        "　 /gsd-new-project・/gsd-ui-phase・/gsd-debug など 18 のコマンドでは、1 回も起動されなかった。",
        "　 /gsd-discuss-phase も、assumptions モードでは起動されなかった。",
        "② 設定を変えなければ、GSD 標準のサブエージェントはそのまま動き、自作サブエージェントが追加で起動される。",
        "　 置き換えるには、config.json で GSD 標準のサブエージェントをオフにする。",
        "　 例: workflow の \"research\": false で、gsd-phase-researcher が起動されなくなる。",
        "③ gsd-planner と gsd-executor には、オフにする設定が無い。置き換えはできず、前後に追加する事だけができる。",
        "④ step には、処理を止める力が無い。自作の plan-checker が問題を見つけても、gsd-planner への差し戻しは起きない。",
    ],
    "B": [
        "① パターンA との違いは 1 つ。step は fork skill のファイル（SKILL.md）を呼ぶ。",
        "　 呼ばれた fork skill が、自作サブエージェントを起動する。",
        "　 起動されるサブエージェントは 1 体。fork skill はファイルで、サブエージェントではない。",
        "② 起動できるコマンド、追加と置き換えの形、置き換えられないサブエージェントは、パターンA と同じ。",
        "③ step は、ref の名前に gsd- を付けた名前の skill を呼ぶ（ref が own-○○ なら、gsd-own-○○）。",
        "　 fork skill のファイルは、ユーザーが自分で .claude/skills/gsd-own-○○/ に置く必要がある。",
        "　 GSD を案件だけに導入した検証では、Capability に skill を入れても、.claude/skills/ に配置されなかった。",
        "④ /gsd-autonomous は、画面のあるフェーズで、計画の前に plan:pre の fork skill を自分でも呼ぶ。",
        "　 /gsd-plan-phase の中でもう 1 回呼ばれるので、自作サブエージェントが 2 回起動される。",
    ],
    "C": [
        "① capability.json の contributions に、メインエージェント宛ての文を書く形。",
        "　 文の例:「ここで own-discuss を起動する」「gsd-debugger の代わりに own-debugger を起動する」",
        "　 文に従って自作サブエージェントを起動するかは、メインエージェントの判断で、毎回の起動は保証されない。",
        "② 文を入れられるのは、discuss・verify・ship の前後の 6 か所だけ（discuss:pre・post など）。",
        "　 plan と execute の前後に文を入れると、Capability のインストールが止まる。",
        "③ 「gsd-debugger の代わりに own-debugger を起動する」と書くと、/gsd-verify-work で置き換えができた。",
        "　 同じ書き方で、修正の計画の gsd-planner・gsd-plan-checker も自作サブエージェントに置き換わった。",
    ],
    "D": [
        "① 自作サブエージェントを起動できるのは、/gsd-execute-phase の中だけ。",
        "　 計画書に agent_hint: own-executor と書いておくと、gsd-executor は起動されない。",
        "　 代わりに own-executor が起動される（検証では 4 回中 4 回）。",
        "② 置き換えられる GSD 標準のサブエージェントは、gsd-executor の 1 体だけ。",
        "　 agent_hint に gsd-verifier と書いた計画書は、gsd-executor が実装した（GSD の仕様どおり）。",
        "③ /gsd-quick では、計画書に agent_hint を書いても、gsd-executor が起動された。",
        "　 --interactive を付けた /gsd-execute-phase は、メインエージェントが自分で実装するので、起動されない。",
        "④ 計画書に agent_hint を書かせるために、capability.json で gsd-planner への指示を渡しておく。",
        "⑤ own-executor は、gsd-executor と同じルール（タスクごとのコミット・SUMMARY.md）で動くように作る。",
    ],
    "E": [
        "① この形は置き換えではない。GSD 標準のサブエージェントは必ず起動され、その中から fork skill を呼んで自作サブエージェントを起動する。",
        "　 自作サブエージェントが作業をしても、GSD 標準のサブエージェントは自分のルールで最後まで動く。",
        "② 図は、コマンドごとに GSD 標準のサブエージェントを 1 体ずつ描いた例。ほかのサブエージェントでも、同じ形になる。",
        "　 /gsd-discuss-phase の通常のモードは、GSD 標準のサブエージェントが起動されないので、この形は使えない。",
        "　 advisor モードでは gsd-advisor-researcher が起動されるので、この形を使える。",
        "③ fork skill を呼べるのは、GSD 標準のサブエージェント 36 体のうち、Skill の道具を持つ 22 体だけ。",
        "　 残りの 14 体には、config.json の agent_tools で Skill の道具を追加する必要がある。",
        "④ 指示に従わず、自作サブエージェントを起動しない回がある（gsd-plan-checker は 6 回中 3 回）。",
    ],
}
for _p in PATTERNS:
    _p["points"] = POINTS[_p["key"]]

# 図の高さ。左の列（配置するファイル・凡例・/gsd-autonomous の箱）が長いパターンだけ、高くする
FIG_H = {"B": 1010}


def fig_h(p: dict) -> int:
    return FIG_H.get(p["key"], FH)


AUTO_H = 132                     # /gsd-autonomous の箱の高さ
NO_DISCUSS_VERIFY = "相談（discuss）と人の確認（verify-work）では、自作サブエージェントは起動されない。"
AUTO_BODY = {
    "A": ["計画と実装では、自作サブエージェントが起動される。", NO_DISCUSS_VERIFY],
    "B": ["パターンA と同じ。画面のあるフェーズでは、plan:pre の fork skill が 2 回実行される。", NO_DISCUSS_VERIFY],
    "C": ["起動されるのは、実装の最後の verify:post の文だけ。", NO_DISCUSS_VERIFY],
    "D": ["実装で、gsd-executor の代わりに own-executor が起動される。"],
    "E": ["呼ばれたコマンドの中で、GSD 標準のサブエージェントが、自作サブエージェントを子として起動する。"],
}
AUTO_SEE = "/gsd-autonomous の動きは、シート 4 に書いた。"

# ---- シート 2 の文 ---------------------------------------------------------------------------
COMPARE_HEAD = [
    "【パターンA】\ncapability.json の steps に、挿入する場所（plan:pre など）と自作のサブエージェント（ref.agent）を書く",
    "【パターンB】\ncapability.json の steps に、挿入する場所（plan:pre など）と fork skill（ref.skill）を書き、fork skill が自作サブエージェントを起動する",
    "【パターンC】\ncapability.json の contributions に、メインエージェント宛ての「自作サブエージェントを起動する」文を書く",
    "【パターンD】\n計画書（PLAN.md）の agent_hint の欄に、自作のサブエージェントの名前を書く",
    "【パターンE】\nGSD 標準のサブエージェントに「fork skill を呼ぶ」指示を渡し、自作サブエージェントを子として起動させる",
]
COMPARE_ROWS = [
    ("置き換えられるサブエージェント", [
        ("△〜○", "plan:pre や execute:post など、処理を挿入できる場所にいる 9 体（調査・計画のチェック・コードレビュー・検証・監査）。gsd-planner と gsd-executor はオフにできない"),
        ("△〜○", "パターンA と同じ"),
        ("△", "/gsd-verify-work の中の gsd-debugger・gsd-planner・gsd-plan-checker。メインエージェントが文に従った時だけ"),
        ("△", "gsd-executor だけ。別のサブエージェントの名前を書いても置き換わらない"),
        ("✕", "置き換えではない。GSD 標準のサブエージェントは必ず動き、自作サブエージェントは子として追加される"),
    ]),
    ("使えるコマンドの範囲", [
        ("△", "plan:pre や execute:post など、処理を挿入できる場所を通るコマンドだけ（discuss・plan・execute・verify-work と、/gsd-quick --full の execute:post、/gsd-ship の ship:pre）。/gsd-new-project・/gsd-quick-batch など 18 のコマンドと、/gsd-discuss-phase の assumptions モードでは起動されなかった"),
        ("△", "パターンA と同じ"),
        ("△", "discuss・verify・ship の前後の 6 か所だけ。plan と execute には文を入れられない"),
        ("△", "/gsd-execute-phase だけ。/gsd-quick では置き換わらなかった。--interactive を付けると、メインエージェントが自分で実装し、gsd-executor は起動されない"),
        ("○", "GSD 標準のサブエージェントが起動されるコマンドの全部（指示を案件の CLAUDE.md で渡した場合）。plan:pre のような処理を挿入できる場所の無いコマンドでも、子を起動した。/gsd-discuss-phase の通常のモードは、GSD 標準のサブエージェントが起動されないので使えない。agent_skills で渡すと、渡らないコマンドがある"),
    ]),
    ("/gsd-autonomous（人に聞かずに自動で進めるコマンド）で使えるか\n\n重要", [
        ("△", "一部だけ。計画と実装では起動される。相談（discuss:pre・post）と人の確認（verify:pre）では起動されない。/gsd-autonomous が /gsd-discuss-phase と /gsd-verify-work を呼ばないため（シート 4）"),
        ("△", "一部だけ。パターンA と同じ。さらに、画面のあるフェーズでは plan:pre の fork skill が 2 回実行される"),
        ("△", "一部だけ。起動されるのは、実装の最後の verify:post の文だけ。相談と人の確認の文は使われない（理由はパターンA と同じ）"),
        ("○", "使える。/gsd-autonomous が呼ぶ /gsd-execute-phase の中で、単独のコマンドと同じに起動された"),
        ("○", "使える。指示を案件の CLAUDE.md で渡すと、Skill の道具を持つ 8 体の全部が子を起動した"),
    ]),
    ("毎回、設定どおりに動くか\n\n重要", [
        ("○", "plan:pre など、処理を挿入できる場所では毎回起動された。ただし step に止める力は無い"),
        ("○", "パターンA と同じ"),
        ("△", "メインエージェントが文に従うかしだい。相談のモードによっては文が渡らなかった"),
        ("○", "4 回中 4 回。GSD の手順書が agent_hint を読んで振り分ける"),
        ("△", "サブエージェントが指示に従うかしだい。gsd-plan-checker は 6 回中 3 回"),
    ]),
    ("GSD の設定を変えずに使えるか", [
        ("△", "置き換えるには、config.json で GSD 標準のサブエージェントをオフにする"),
        ("△", "パターンA と同じ"),
        ("○", "変えない"),
        ("○", "GSD の正規の欄を使う。設定は変えない"),
        ("△〜○", "変えない。Skill の道具が無い 14 体に使う時だけ、config の agent_tools で道具を追加する"),
    ]),
    ("案件ごとに自分たちで行う下準備（setup）で配置する物", [
        ("", "自作のサブエージェントの定義（Capability に入れても配置されない）"),
        ("", "自作のサブエージェントの定義と fork skill（.claude/skills/gsd-○○/。step は ref の名前に gsd- を付けた skill を呼ぶ）"),
        ("", "自作のサブエージェントの定義"),
        ("", "自作のサブエージェントの定義"),
        ("", "自作のサブエージェントの定義と fork skill、GSD 標準のサブエージェントへの指示の文"),
    ]),
]
OUTSIDE_TITLE = "参考）GSD の外の方法（Claude Code の仕組みと GSD の設定）"
OUTSIDE_HEAD = ["方法", "やること", "実機の結果", "使うときの注意"]
OUTSIDE_ROWS = [
    ("F　Claude Code の hook で起動を書き換える",
     "GSD が gsd-○○ を起動する直前に、hook（PreToolUse）で起動するサブエージェントを自作に書き換える",
     ("○", "全部のサブエージェントが自作に置き換わった。/gsd-autonomous で 10 回中 10 回、--auto で 9 回中 9 回。実装・人の確認・/gsd-quick でも全部"),
     "Claude Code 以外の実行環境には無い。hook の設定は setup で配置する。自作は GSD の約束（成果物・コミット）を守る必要がある。"
     "config の agent_skills の skill は、GSD 標準の名前（gsd-○○）の欄に書く"),
    ("G　同じ名前のファイルで上書きする",
     ".claude/agents/gsd-○○.md を自作の内容にする",
     ("△", "GSD は gsd-○○ を起動し、動いたのは自作の内容だった。/gsd-autonomous で 10 回中 10 回"),
     "GSD を案件に入れていると、再インストールや版上げで元に戻る"),
    ("E3　サブエージェントの起動時に hook で指示を挿入する",
     "gsd-○○ が起動された直後に、hook（SubagentStart）で「Skill で own-○○ を呼ぶ」を挿入する（パターンE の指示の渡し方）",
     ("○", "/gsd-autonomous と --auto で、Skill の道具を持つ 8 回中 8 回に挿入され、8 回とも子を起動した"),
     "Claude Code 以外の実行環境には無い。Skill の道具が無いサブエージェントには使えない"),
    ("agent_tools　サブエージェントに道具を追加する",
     "config.json の agent_tools に追加したい道具を書き、GSD を再インストールする",
     ("○", "Skill の道具が無かった gsd-pattern-mapper・gsd-debug-session-manager・gsd-doc-verifier も、パターンE で子を起動した"),
     "再インストールが要る（setup で行う）"),
    ("自作のサブエージェントに skill を持たせる",
     "自作の定義ファイル（.claude/agents/own-○○.md）の skills の欄に、skill の名前を書く",
     ("○", "どのパターンで起動しても、起動時に skill の本文が読み込まれた。config の agent_skills に自作の名前を書く形は、step や fork skill で起動した自作には渡らなかった"),
     "skill は .claude/skills/ に配置する（ほかの場所の skill は、Skill の道具で呼べない）。skill の allowed-tools は、道具の制限にならない"),
    ("Capability の gates　チェックして止める",
     "capability.json の gates に、挿入する場所（plan:pre など）とスクリプトの判定を書き、止める設定（blocking: true）にする",
     ("○", "plan:post の gate が失敗を返すと、計画のコミットの後で止まり、実装は始まらなかった。/gsd-autonomous の下でも gate は実行された"),
     "止まっても STATE.md は「実行できる」のままなので、人が /gsd-execute-phase を打つと実装に進む想定（未確認）。サブエージェントに判定させる形（agentVerdict）は、止める設定にできない"),
]
# シート 2 の一番下の参考文献（自作の定義を自分たちで配置する理由の根拠）
REFS_TITLE = "参考文献）自作のサブエージェントの定義を、自分たちの下準備（setup）で .claude/ に配置する理由"
REFS_ROWS = [
    ("[1] GSD の docs に、Capability の agents に書いた自作の定義は配置されない（その仕組みがまだ無い）と書かれている",
     "GitHub の docs（gsd-core v1.23.0）capability-manifest.md「skills and agents」",
     doc_refs.MANIFEST + "#skills-and-agents"),
    ("[2] Capability の自作の定義を配置する機能の要望。承認済み（approved-enhancement）で、1.23.0 では未実装",
     "GitHub の issue（open-gsd/gsd-core）#5738",
     "https://github.com/open-gsd/gsd-core/issues/5738"),
]

MARK_COLOR = {"○": OK_GREEN, "△": GOLD, "△〜○": GOLD, "✕": RED, "": INK}


# =============================================================================================
#  セル（openpyxl）
# =============================================================================================
def new_workbook(theme_src):
    wb = Workbook()
    wb._fonts = IndexedList([Font(name="游ゴシック", sz=12, family=2, charset=128, scheme="minor")])
    with zipfile.ZipFile(theme_src) as z:
        wb.loaded_theme = z.read("xl/theme/theme1.xml")
    return wb


def grid_sheet(ws):
    """人の Excel と同じ方眼（細い列・高さ 20 の行）にする。目盛り線は出さない。"""
    ws.sheet_format.baseColWidth = 10
    ws.sheet_format.defaultColWidth = 3.7109375
    ws.sheet_format.defaultRowHeight = 20
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85


class Rows:
    """シート 1 の行の割り当て。文字を書いた行は高さを決め、図を置く位置（pt）を計算できるようにする。"""

    def __init__(self, ws):
        self.ws, self.heights, self.r = ws, {}, 2

    def put(self, text, size, ht, col=2, bold=False, color=INK, band=False):
        c = self.ws.cell(row=self.r, column=col, value=text)
        c.font = Font(name=MEIRYO, sz=size, b=bold, color=color)
        c.alignment = Alignment(vertical="center")
        self.ws.row_dimensions[self.r].height = ht
        self.heights[self.r] = ht
        if band:
            for k in range(2, LAST_COL + 1):
                self.ws.cell(row=self.r, column=k).fill = PatternFill("solid", fgColor=BAND_FILL)
        self.r += 1

    def skip(self, n=1):
        self.r += n

    def y_of(self, row):
        """row（1 始まり）の上端の位置（pt）。"""
        emu = sum(round(self.heights[k] * 4 / 3) * PX_EMU if k in self.heights else ROW_EMU for k in range(1, row))
        return emu / EMU_PT

    def grid(self):
        custom = {k - 1: round(h * 4 / 3) * PX_EMU for k, h in self.heights.items()}
        return CellGrid(COL_EMU, ROW_EMU, custom_rows=custom)


def box_border(ws, top, bottom, left, right):
    """セルの外周に細い枠線を引く（結論の一覧の枠）。"""
    thin = Side(style="thin", color="000000")
    for r in range(top, bottom + 1):
        for c in range(left, right + 1):
            sides = dict(top=thin if r == top else None, bottom=thin if r == bottom else None,
                         left=thin if c == left else None, right=thin if c == right else None)
            if any(sides.values()):
                ws.cell(row=r, column=c).border = Border(**{k: v for k, v in sides.items() if v})


def sheet1_cells(ws):
    """シート 1 のセルの文字を書き、パターンごとの図の位置（左上の pt）を返す。"""
    grid_sheet(ws)
    ws.sheet_properties.tabColor = "FCE4D6"
    rows = Rows(ws)
    rows.put("自作のサブエージェントを起動する 5 つのパターン", 18, 29, band=True)
    rows.skip()
    tops = []
    for p in PATTERNS:
        rows.put(p["title"], 18, 30)
        tops.append(rows.y_of(rows.r) + 6)
        rows.skip(math.ceil((fig_h(p) + 12) * EMU_PT / ROW_EMU) + 2)
    rows.put("以上", 12, 20)
    return rows, tops


def mark_cell(cell, mark, text, size=10):
    """「○」などの印を色つきで上に置き、その下に理由を書く（人の比較表と同じ形）。"""
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.font = Font(name=MEIRYO, sz=size, color=INK)
    if not mark:
        cell.value = text
        return
    head = TextBlock(InlineFont(rFont=MEIRYO, sz=14, b=True, color=MARK_COLOR[mark]), mark)
    body = TextBlock(InlineFont(rFont=MEIRYO, sz=size, color=INK), f"\n\n（{text}）")
    cell.value = CellRichText(head, body)


def lines_of(text, per_line):
    return sum(max(1, math.ceil(len(p) / per_line)) for p in text.split("\n"))


def table_border(ws, top, bottom, left, right):
    thin = Side(style="thin", color="000000")
    for r in range(top, bottom + 1):
        for c in range(left, right + 1):
            ws.cell(row=r, column=c).border = Border(top=thin, bottom=thin, left=thin, right=thin)


def head_cell(cell, text, size=10):
    cell.value = text
    cell.font = Font(name=MEIRYO, sz=size, color=INK)
    cell.fill = PatternFill("solid", fgColor=HEAD_FILL)
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")


def sheet2_cells(ws):
    """パターンの比較表と、GSD の外の方法の表（どちらもセル）。"""
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 110
    ws.sheet_properties.tabColor = "E2EFDA"
    widths = {"A": 1.7, "B": 4.5, "C": 20, "D": 40, "E": 40, "F": 40, "G": 40, "H": 40}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    per_line = 21                                   # 幅 40 の列に入る、メイリオ 10 の全角の字数の目安
    r = 2
    head_cell(ws.cell(row=r, column=2), "No", 12)
    head_cell(ws.cell(row=r, column=3), "観点")
    for k, text in enumerate(COMPARE_HEAD):
        head_cell(ws.cell(row=r, column=4 + k), text)
    ws.row_dimensions[r].height = 76
    for n, (view, cells) in enumerate(COMPARE_ROWS, 1):
        r += 1
        c = ws.cell(row=r, column=2, value=n)
        c.font, c.alignment = Font(name=MEIRYO, sz=12), Alignment(horizontal="center", vertical="center")
        c = ws.cell(row=r, column=3)
        if "\n\n重要" in view:
            name = view.replace("\n\n重要", "")
            c.value = CellRichText(TextBlock(InlineFont(rFont=MEIRYO, sz=10, color=INK), name + "\n\n"),
                                   TextBlock(InlineFont(rFont=MEIRYO, sz=10, b=True, color=RED), "重要"))
        else:
            c.value = view
        c.font, c.alignment = Font(name=MEIRYO, sz=10, color=INK), Alignment(wrap_text=True, vertical="center", horizontal="center")
        need = 0
        for k, (mark, text) in enumerate(cells):
            mark_cell(ws.cell(row=r, column=4 + k), mark, text)
            need = max(need, lines_of(text, per_line) + (3 if mark else 0))
        ws.row_dimensions[r].height = max(48, need * 16 + 22)
    table_border(ws, 2, r, 2, 8)

    r += 3
    c = ws.cell(row=r, column=2, value=OUTSIDE_TITLE)
    c.font = Font(name=MEIRYO, sz=12, color=INK)
    r += 1
    top = r
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    head_cell(ws.cell(row=r, column=2), OUTSIDE_HEAD[0])
    for k, text in enumerate(OUTSIDE_HEAD[1:]):
        head_cell(ws.cell(row=r, column=4 + k), text)
    ws.row_dimensions[r].height = 26
    for name, what, (mark, result), caution in OUTSIDE_ROWS:
        r += 1
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        left = Alignment(wrap_text=True, vertical="center", horizontal="left")
        for col, text in ((2, name), (4, what), (6, caution)):
            c = ws.cell(row=r, column=col, value=text)
            c.font, c.alignment = Font(name=MEIRYO, sz=10, color=INK), left
        mark_cell(ws.cell(row=r, column=5), mark, result)
        need = max(lines_of(what, per_line), lines_of(result, per_line) + 3, lines_of(caution, per_line))
        ws.row_dimensions[r].height = max(48, need * 16 + 22)
    table_border(ws, top, r, 2, 6)

    r += 3
    c = ws.cell(row=r, column=2, value=REFS_TITLE)
    c.font = Font(name=MEIRYO, sz=12, color=INK)
    for what, label, url in REFS_ROWS:
        r += 1
        c = ws.cell(row=r, column=2, value=what)
        c.font = Font(name=MEIRYO, sz=10, color=INK)
        r += 1
        c = ws.cell(row=r, column=2, value="　" + label)
        c.hyperlink = url
        c.font = Font(name=MEIRYO, sz=10, color=doc_refs.LINK_BLUE, underline="single")


ROLE_ROWS = []          # ロール, パターンA・B, C, D, E の順。own5_data の並び（前の名前の A, B・C, D, E）を main で並べ替える
ROLE_HEAD = ["GSD のサブエージェント（ロール）", "パターンA・B\nCapability の step", "パターンC\nメインエージェント宛ての文",
             "パターンD\nagent_hint", "パターンE\nGSD 標準のサブエージェントからの委任"]
ROLE_NOTES = [
    "○ = 実機で置き換わった（パターンE は、子を起動できた）。△ = 条件つき、または毎回ではない。✕ = できなかった。",
    "パターンE の数は「子を起動できた回 / そのサブエージェントが起動された回」。",
]


def sheet3_cells(ws):
    """ロールごとの結果（セルの表）。印の色は ○ = 緑、△ = 金、✕ = 赤。未検証の文は灰。"""
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 110
    ws.sheet_properties.tabColor = "DDEBF7"
    for col, w in {"A": 1.7, "B": 30, "C": 46, "D": 46, "E": 34, "F": 46}.items():
        ws.column_dimensions[col].width = w
    r = 2
    for note in ROLE_NOTES:
        c = ws.cell(row=r, column=2, value=note)
        c.font = Font(name=MEIRYO, sz=11, color=INK)
        r += 1
    r += 1
    top = r
    for k, text in enumerate(ROLE_HEAD):
        head_cell(ws.cell(row=r, column=2 + k), text)
    ws.row_dimensions[r].height = 40
    per_line = {3: 24, 4: 24, 5: 18, 6: 24}
    wrap = Alignment(wrap_text=True, vertical="center", horizontal="left")
    for name, *cells in ROLE_ROWS:
        r += 1
        c = ws.cell(row=r, column=2, value=name)
        c.font, c.alignment = Font(name=MEIRYO, sz=10, b=True, color=INK), wrap
        need = lines_of(name, 15)
        for k, (color, text) in enumerate(cells[:4]):
            c = ws.cell(row=r, column=3 + k)
            c.font, c.alignment = Font(name=MEIRYO, sz=10, color=INK), wrap
            if text[:1] in "○△✕":                     # 印だけに色を付け、理由は黒で書く
                c.value = CellRichText(TextBlock(InlineFont(rFont=MEIRYO, sz=12, b=True, color=color), text[:1]),
                                       TextBlock(InlineFont(rFont=MEIRYO, sz=10, color=INK), text[1:]))
            else:
                c.value = text
                c.font = Font(name=MEIRYO, sz=10, color=color)
            need = max(need, lines_of(text, per_line[3 + k]))
        ws.row_dimensions[r].height = max(30, need * 16 + 10)
    table_border(ws, top, r, 2, 6)


# ---- シート 4 の文（/gsd-autonomous の動き。出どころは GSD 1.23.0 の手順書 gsd-core/workflows/autonomous.md） ----
AUTO_TITLE = "/gsd-autonomous の動き（GSD 1.23.0）"
AUTO_LEAD = [
    "/gsd-autonomous は、GSD が人に代わって、残りのフェーズを順に進めるコマンド。フェーズごとに、下の表の 1〜6 を行う。",
    "計画と実装は、人が入力する時と同じコマンドを呼ぶ。相談と人の確認は、同じ名前のコマンドを呼ばず、/gsd-autonomous の中の手順で行う。",
    "そのため、/gsd-discuss-phase と /gsd-verify-work の中に挿入した自作サブエージェント（discuss:pre・post、verify:pre）は、起動されない。",
]
# 工程は左から右へ進む（図と同じ向き）。列 = 工程、行 = 見る点。工程の名前は、GSD のコマンドの名前（英語）を先に書く
AUTO_FLOW = "フェーズごとに、左の 1 から右へ順に進む。"
AUTO_SIDE = ["工程", "対応する、人が入力するコマンド", "/gsd-autonomous で動く物", "人が入力するコマンドと同じか",
             "自作サブエージェントへの影響（パターンA・B・C）"]
# （英語の名前, 日本語の名前, 対応するコマンド, 動く物, (印, 同じか), 自作サブエージェントへの影響, 列の幅）
AUTO_COLS = [
    ("discuss", "相談", "/gsd-discuss-phase",
     "/gsd-autonomous の中の、相談の簡略版の手順（smart discuss）で行う。\n後から変えられる技術的な事は自動で決め、"
     "後から変えにくい事と、製品・画面の好みは人に尋ねる。\n決め事のファイル（CONTEXT.md）が既にあるフェーズでは省略する。",
     ("✕", "違う。/gsd-discuss-phase は呼ばれない（--interactive を付けた時だけ呼ばれる）"),
     "discuss:pre・post に置いた自作サブエージェントは、起動されない。", 36),
    ("ui-phase", "UI の設計書\n（画面のあるフェーズで、UI-SPEC.md が無い時だけ）", "/gsd-ui-phase",
     "plan:pre に置かれた step のうち、skill を呼ぶ物を呼ぶ。GSD 標準では /gsd-ui-phase。",
     ("○", "同じ。/gsd-ui-phase が呼ばれる"),
     "パターンB の plan:pre の fork skill も、ここで 1 回呼ばれる。計画の中でもう 1 回呼ばれるので、合わせて 2 回になる。", 30),
    ("plan", "計画", "/gsd-plan-phase",
     "/gsd-plan-phase を呼ぶ。",
     ("○", "同じ"),
     "plan:pre・post で起動される。", 24),
    ("execute", "実装と自動の検証", "/gsd-execute-phase",
     "/gsd-execute-phase を呼ぶ。実装の最後に、gsd-verifier が自動の検証をする。",
     ("○", "同じ"),
     "execute:pre・post、wave:pre・post、verify:post で起動される。", 30),
    ("code-review", "コードレビュー", "/gsd-code-review",
     "/gsd-code-review を呼ぶ。指摘があれば、修正まで続けて行う。",
     ("○", "同じ"),
     "影響なし。", 26),
    ("verify", "検証の結果の確認", "/gsd-verify-work",
     "自動の検証の結果で分かれる。\n・合格: 次のフェーズへ進む。\n"
     "・人の確認が要る: /gsd-autonomous の中で、今確認するか後回しにするかを人に尋ねる。後回しにすると止まり、/gsd-verify-work での再開を案内する。\n"
     "・不足がある: 人に尋ねてから、/gsd-plan-phase --gaps と /gsd-execute-phase でやり直す。",
     ("✕", "違う。/gsd-verify-work は呼ばれない"),
     "verify:pre に置いた自作サブエージェントは、起動されない。", 44),
    ("audit・complete・cleanup", "全部のフェーズの後", "/gsd-audit-milestone\n/gsd-complete-milestone\n/gsd-cleanup",
     "/gsd-audit-milestone、/gsd-complete-milestone、/gsd-cleanup を順に呼ぶ。--only N を付けた時は行わない。",
     ("○", "同じ"),
     "影響なし。", 30),
]
AUTO_NOTES = [
    "主なオプション: --from N（N 番目のフェーズから）、--to N（N 番目まで）、--only N（N 番目だけ）、--interactive（相談を /gsd-discuss-phase で行う）。",
    "実機で確認した範囲: 1〜6（/gsd-autonomous --only 2 を 8 本）。6 の「不足がある」のやり直し、7、--interactive は、手順書の記述で、実機では確認していない。",
    "公式サイトのガイドは「discuss → plan → execute → verify を順に行う」と書いている。この discuss と verify は工程の名前で、"
    "/gsd-discuss-phase と /gsd-verify-work を呼ぶという意味ではない（手順書で確認）。",
]
SRC = "https://github.com/open-gsd/gsd-core/blob/v1.23.0/"
AUTO_REFS_TITLE = "参考リンク）公式ドキュメントと手順書"
AUTO_REFS = [
    ("[1] 公式サイトのガイド（自動で進める使い方と、--interactive の説明）",
     "docs.opengsd.net「Running GSD Core Autonomously Without Intervention」", "https://docs.opengsd.net/core/guides/autonomous-mode"),
    ("[2] 公式サイトのコマンドの説明（オプションの一覧）",
     "docs.opengsd.net「Workflow Commands」/gsd-autonomous", "https://docs.opengsd.net/core/commands/workflow-commands#/gsd-autonomous"),
    ("[3] GitHub の docs（オプションの一覧と、自動の相談が人に尋ねる質問の分け方）",
     "GitHub の docs（gsd-core v1.23.0）COMMANDS.md「/gsd-autonomous」", SRC + "docs/COMMANDS.md#gsd-autonomous"),
    ("[4] /gsd-autonomous の手順書（この表の出どころ。フェーズごとの手順の全文）",
     "GitHub（gsd-core v1.23.0）gsd-core/workflows/autonomous.md", SRC + "gsd-core/workflows/autonomous.md"),
    ("[5] 自動の相談（smart discuss）の手順書",
     "GitHub（gsd-core v1.23.0）gsd-core/references/autonomous-smart-discuss.md", SRC + "gsd-core/references/autonomous-smart-discuss.md"),
    ("[6] UI の設計書の手順書（plan:pre の step の skill を呼ぶ所）",
     "GitHub（gsd-core v1.23.0）gsd-core/references/autonomous-ui-design-contract.md",
     SRC + "gsd-core/references/autonomous-ui-design-contract.md"),
]


def sheet4_cells(ws):
    """/gsd-autonomous の動き（セルの表。工程が左から右へ並ぶ）と、公式ドキュメントへのリンク。"""
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 110
    ws.sheet_properties.tabColor = "FFF2CC"
    ws.column_dimensions["A"].width = 1.7
    ws.column_dimensions["B"].width = 20
    for k, col in enumerate(AUTO_COLS):
        ws.column_dimensions[get_column_letter(3 + k)].width = col[6]
    left = Alignment(wrap_text=True, vertical="center", horizontal="left")
    center = Alignment(wrap_text=True, vertical="center", horizontal="center")
    r = 2
    c = ws.cell(row=r, column=2, value=AUTO_TITLE)
    c.font = Font(name=MEIRYO, sz=14, b=True, color=INK)
    r += 1
    for line in AUTO_LEAD + [AUTO_FLOW]:
        r += 1
        c = ws.cell(row=r, column=2, value=line)
        c.font = Font(name=MEIRYO, sz=11, color=INK)
    r += 2
    top = r
    for k, text in enumerate(AUTO_SIDE):                      # 左の見出しの列
        head_cell(ws.cell(row=top + k, column=2), text)

    def chars(k):                                             # その列に入る、メイリオ 10 の全角の字数の目安
        return max(8, int(AUTO_COLS[k][6] * 0.52))

    heights = [46, 30, 36, 36, 36]
    for k, (en, ja, cmd, what, (mark, same), effect, _) in enumerate(AUTO_COLS):
        col = 3 + k
        c = ws.cell(row=top, column=col)                      # 工程: 番号と英語の名前を太字で、その下に日本語
        c.fill, c.alignment = PatternFill("solid", fgColor=HEAD_FILL), center
        c.value = CellRichText(TextBlock(InlineFont(rFont=MEIRYO, sz=11, b=True, color=INK), f"{k + 1}. {en}"),
                               TextBlock(InlineFont(rFont=MEIRYO, sz=10, color=INK), "\n" + ja))
        c = ws.cell(row=top + 1, column=col, value=cmd)
        c.font, c.alignment = Font(name=MEIRYO, sz=10, color=INK), center
        c = ws.cell(row=top + 2, column=col, value=what)
        c.font, c.alignment = Font(name=MEIRYO, sz=10, color=INK), left
        c = ws.cell(row=top + 3, column=col)
        c.alignment = left
        c.value = CellRichText(TextBlock(InlineFont(rFont=MEIRYO, sz=12, b=True, color=MARK_COLOR[mark]), mark + " "),
                               TextBlock(InlineFont(rFont=MEIRYO, sz=10, color=INK), same))
        c = ws.cell(row=top + 4, column=col, value=effect)
        c.font, c.alignment = Font(name=MEIRYO, sz=10, color=INK), left
        for i, text in enumerate((f"{en}\n{ja}", cmd, what, same, effect)):
            heights[i] = max(heights[i], lines_of(text, chars(k)) * 17 + 12)
    for i, h in enumerate(heights):
        ws.row_dimensions[top + i].height = h
    r = top + len(AUTO_SIDE) - 1
    table_border(ws, top, r, 2, 2 + len(AUTO_COLS))
    r += 1
    for line in AUTO_NOTES:
        r += 1
        c = ws.cell(row=r, column=2, value=line)
        c.font = Font(name=MEIRYO, sz=10, color=INK)
    r += 2
    c = ws.cell(row=r, column=2, value=AUTO_REFS_TITLE)
    c.font = Font(name=MEIRYO, sz=12, color=INK)
    for what, label, url in AUTO_REFS:
        r += 1
        c = ws.cell(row=r, column=2, value=what)
        c.font = Font(name=MEIRYO, sz=10, color=INK)
        r += 1
        c = ws.cell(row=r, column=2, value="　" + label)
        c.hyperlink = url
        c.font = Font(name=MEIRYO, sz=10, color=doc_refs.LINK_BLUE, underline="single")


# =============================================================================================
#  図（図形）
# =============================================================================================
def item_box(d, it, x, y, w, h=ITEM_H):
    kind, name, sub = it["kind"], it["name"], it.get("sub")
    if kind in ("off", "none"):
        text = name.split("\n") if kind == "none" else [name, sub, "（起動されない）"]
        s = v4.ghost(d, x, y, w, h, [[(t, {"size": 9})] for t in text],
                     name="できない所" if kind == "none" else "起動されない物")
        if kind == "off":
            d.cross(x + w - 16, y + h / 2, size=26, color=("tx1", 50, 50))
        return s
    head, fill, line = {"gsd": ("GSD のサブエージェント", GREEN, GREEN_LINE),
                        "own": ("自作のサブエージェント", BLUE, BLUE_LINE),
                        "skill": ("fork skill のファイル", BLUE, BLUE_LINE)}[kind]
    name_size = 9 if kind == "skill" else 10             # fork skill のファイル名は長いので、1 行に収まる大きさにする
    lines = [[(head, {"size": 8, "color": SUB})], [(name, {"bold": True, "size": name_size})]]
    if sub:
        lines.append([(sub, {"size": 8.5, "color": SUB})])
    if kind == "skill":                                  # ファイルなので、書類の形（サブエージェントの箱と分ける）
        return v4.box(d, x, y, w, h, lines, fill=fill, line=line, size=10, name=f"fork skill {name}",
                      prst="flowChartDocument", dash="dash", anchor="t")
    label = "fork skill" if kind == "skill" else "サブエージェント"
    return v4.box(d, x, y, w, h, lines, fill=fill, line=line, size=10, name=f"{label} {name}")


def draw_column(d, col, items, Y0, side, numbers):
    """1 つのコマンドの列を描く。上から、コマンド → メインエージェント → 起動される物。"""
    _, cx, cw, cmd, sub = col
    chev = d.shape(cx, Y0 + 20, cw, 61, "homePlate", fill=GREEN, line=GREEN_LINE, lw=0.75, adj=18000,
                   text=[[(cmd, {"bold": True})], sub], size=11, font=YU, color="000000", ins=(2, 0, 9, 2), name=cmd)
    ax = chev.site(2)[0]
    v4.line(d, "cmd", (chev, 2), (ax, Y0 + 144))
    v4.number(d, ax + 4, Y0 + 108, f"({next(numbers)})")
    notes = [it["name"] for it in items if it["kind"] == "text"]
    items = [it for it in items if it["kind"] != "text"]
    if notes:
        rows = 0 if not items else (1 if len(items) == 1 or side else len(items))
        d.text(cx + 12, Y0 + ITEM_TOP + rows * (ITEM_H + ITEM_GAP), cw - 24, 64, notes[0], size=9, font=YU, color=SUB,
               name="列の説明の文")
    spawned = [it for it in items if it["kind"] in ("gsd", "own", "skill")]
    if not items:
        return
    bar_bottom = Y0 + 185
    if spawned:
        label = f"({next(numbers)})"
    if side:                                         # 2 つを横に並べ、それぞれメインエージェントから直に起動する
        w = (cw - 36) / 2
        for k, it in enumerate(items):
            x = cx + 12 + k * (w + 12)
            s = item_box(d, it, x, Y0 + ITEM_TOP, w)
            v4.line(d, "spawn", (s.site(0)[0], bar_bottom), (s, 0))
            if k == 0:
                v4.number(d, s.site(0)[0] + 4, bar_bottom + 6, label)
            draw_child(d, it, s, x, Y0 + ITEM_TOP, w)
        return
    if len(items) == 1:
        it = items[0]
        w = min(cw - 24, 190)
        x = cx + (cw - w) / 2
        s = item_box(d, it, x, Y0 + ITEM_TOP, w)
        if spawned:
            v4.line(d, "spawn", (s.site(0)[0], bar_bottom), (s, 0))
            v4.number(d, s.site(0)[0] + 4, bar_bottom + 6, label)
        draw_child(d, it, s, x, Y0 + ITEM_TOP, w)
        return
    tx, x, w = cx + 14, cx + 34, cw - 46                 # 縦に並べ、幹から枝で入れる
    last = prev = None
    for k, it in enumerate(items):
        y = Y0 + ITEM_TOP + k * (ITEM_H + ITEM_GAP)
        s = item_box(d, it, x, y, w)
        if it.get("from_prev"):                          # 上の箱（fork skill）が、子として起動する
            v4.line(d, "spawn", (prev, 2), (s, 0))
        elif it["kind"] in ("gsd", "own", "skill"):
            last = s
            d.connector((tx, s.site(1)[1]), (s, 1), color=LINES["spawn"][0], lw=LINES["spawn"][1], name="起こす矢印の枝")
        prev = s
    if last is not None:
        d.connector((tx, bar_bottom), (tx, last.site(1)[1]), color=LINES["spawn"][0], lw=LINES["spawn"][1], tail=False,
                    name="起こす矢印の幹")
        v4.number(d, tx + 4, bar_bottom + 6, label)


def draw_child(d, it, parent, x, y, w):
    """GSD 標準のサブエージェントが fork skill を呼び、skill が起動する自作の子（パターンE）と、書く計画書（パターンD）。"""
    prev, top = parent, y + ITEM_H + 24
    for c in it.get("chain", []):
        s = item_box(d, c, x, top, w)
        v4.line(d, "spawn", (prev, 2), (s, 0))
        prev, top = s, top + ITEM_H + 24
    if it.get("doc"):
        lines = [[(it["doc"][0], {"bold": True})]] + [[(t, {"color": v4.PURPLE})] for t in it["doc"][1:]]
        paper = v4.box(d, x, y + ITEM_H + 24, w, 56, lines, fill=GREEN, line=GREEN_LINE, size=9, name="計画書",
                       prst="flowChartDocument", dash="dash", anchor="t")
        v4.line(d, "write", (parent, 2), (paper, 0))


def legend(d, x, y, kinds):
    with d.group("凡例"):
        d.text(x, y, 120, 18, "凡例", size=11, font=UD, color=INK, bold=True, name="凡例の見出し")
        y += 22
        for kind in kinds:
            v4.line(d, kind, (x, y + 9), (x + 34, y + 9), tail=kind != "boundary")
            d.text(x + 40, y, 290, 18, LINES[kind][3], size=9.5, font=UD, color=INK, name="凡例の文")
            y += 19
        d.shape(x, y + 2, 16, 14, "roundRect", fill=GREEN, line=GREEN_LINE, lw=0.75, adj=8000, name="凡例の箱")
        d.shape(x + 18, y + 2, 16, 14, "roundRect", fill=BLUE, line=BLUE_LINE, lw=0.75, adj=8000, name="凡例の箱")
        d.text(x + 40, y, 290, 18, "緑の箱 = GSD の物　青の箱 = 自作の物", size=9.5, font=UD, color=INK, name="凡例の文")
        y += 19
        d.shape(x, y + 2, 16, 14, "flowChartDocument", fill=GREEN, line=GREEN_LINE, lw=0.75, dash="dash", name="凡例の箱")
        d.shape(x + 18, y + 2, 16, 14, "flowChartDocument", fill=BLUE, line=BLUE_LINE, lw=0.75, dash="dash", name="凡例の箱")
        d.text(x + 40, y, 290, 18, "書類の形 = ファイル（設定・定義・計画書）。色は箱と同じ", size=9.5, font=UD, color=INK, name="凡例の文")
        y += 19
        d.shape(x, y + 2, 34, 14, "roundRect", fill=v4.GHOST_FILL, line=v4.GHOST_LINE, lw=1, dash="dash", adj=8000,
                name="凡例の箱")
        d.text(x + 40, y, 290, 18, "灰の点線の箱 = 起動されない物・できない所", size=9.5, font=UD, color=INK, name="凡例の文")
    return y + 19


def file_h(lines):
    """書類の箱の高さ。書類の形は下の 2 割ほどが波になるので、文の高さを 0.8 で割る。"""
    return round((10 + 13 * (1 + len(lines))) / 0.8)


def file_boxes(d, files, x, top, w):
    """ファイルごとに 1 つの書類の箱を縦に並べる。緑 = GSD が扱う設定ファイル、青 = 自作のファイル。下端を返す。"""
    for kind, path, lines in files:
        fh = file_h(lines)
        fill, line = (GREEN, GREEN_LINE) if kind == "gsd" else (BLUE, BLUE_LINE)
        v4.box(d, x, top, w, fh, [[(path, {"bold": True})]] + lines, fill=fill, line=line, size=9,
               name="配置するファイル " + path, align="l", prst="flowChartDocument", dash="dash", anchor="t")
        top += fh + 8
    return top - 8


def setup_files(d, files, note, x, y, w):
    """左の列の、配置するファイル。全体の高さを返す。

    枠で囲むのは、GSD に配置の方法が無く、ユーザーが自分で Claude Code の側に置く物（青）だけ。
    GSD の設定ファイル（緑）は、GSD が決めた方法なので、枠の外（下）に並べる。"""
    own = [f for f in files if f[0] == "own"]
    gsd = [f for f in files if f[0] == "gsd"]
    note_h = 52
    with d.group("ユーザーが自分で置く物"):
        frame_h = 4 + note_h + 4 + sum(file_h(f[2]) for f in own) + 8 * (len(own) - 1) + 8
        d.shape(x, y, w, frame_h, "rect", fill="FFFFFF", line="7F7F7F", lw=0.75, name="自分で置く物の枠")
        d.text(x + 6, y + 4, w - 12, note_h, note, size=9.5, font=YU, color=INK, bold=True, name="自分で置く物の説明")
        bottom = file_boxes(d, own, x + 8, y + 4 + note_h + 4, w - 16) + 8
    if gsd:
        bottom = file_boxes(d, gsd, x + 8, bottom + 10, w - 16)
    return bottom - y


def figure(p, Y0):
    d = Drawing(tag="own5" + p["key"], name="パターン" + p["key"])
    fh = fig_h(p)
    d.shape(FX, Y0, FW, fh, "rect", fill=None, line="1F2937", lw=1.5, name="図の枠")
    d.text(FX + 44, Y0 + 82, 170, 20, "人（入力するコマンド）", size=11, font=UD, color=SUB, name="段の名前")
    d.connector((FX + 22, Y0 + 104), (FX + FW - 12, Y0 + 104), color="A6A6A6", lw=1, tail=False, name="区切り線")
    d.text(FX + 44, Y0 + 108, 120, 20, "裏側の処理", size=11, font=UD, color=SUB, name="段の名前")
    v4.box(d, BAR_X, Y0 + 144, BAR_W, 41, ["メインエージェント"], size=14, name="メインエージェント")
    with d.group("コマンドごとの境目"):
        for _, cx, _, _, _ in CMDS[1:]:
            v4.line(d, "boundary", (cx - 10, Y0 + 8), (cx - 10, Y0 + 140), tail=False)
            v4.line(d, "boundary", (cx - 10, Y0 + 190), (cx - 10, Y0 + fh - POINT_H - 28), tail=False)
    numbers = iter(range(1, 40))
    for col in CMDS:
        draw_column(d, col, p["cols"].get(col[0], []), Y0, col[0] in p.get("side", ()), numbers)
        mark, why = CAN[p["key"]][col[0]]                # この列のコマンドで、自作を起動できるか
        d.shape(col[1], Y0 + fh - POINT_H - 32 - CAN_H, col[2], CAN_H, "roundRect", fill="FFFFFF", line=MARK_COLOR[mark],
                lw=1.25, adj=10000, text=[[(CAN_HEAD[mark], {"bold": True, "color": MARK_COLOR[mark], "size": 10})]]
                + [t + "。" for t in why.split("。") if t],
                size=8.5, font=YU, color=INK, ins=(4, 2, 4, 2), name="このコマンドで自作を起動できるか")

    h = setup_files(d, p["setup"], p.get("note", NOTE), FX + 22, Y0 + 132, 336)
    v4.line(d, "read", (BAR_X, Y0 + 164), (FX + 22 + 336, Y0 + 164))
    kinds = ["cmd", "spawn", "read"] + (["write"] if p["key"] == "D" else []) + ["boundary"]
    legend(d, FX + 22, Y0 + 132 + h + 14, kinds)

    text = [[("ポイント）", {"bold": True})]] + p["points"]
    d.shape(BAR_X, Y0 + fh - POINT_H - 16, BAR_W, POINT_H, "rect", fill=POINT_FILL, line=POINT_LINE, lw=1, text=text, size=11,
            font="Meiryo", color="000000", align="l", anchor="t", ins=(8, 5, 8, 5), name="吹き出し 要点")
    # この方法が公式ドキュメントのどこに書かれているか（凡例の下、ポイントの箱の左）
    ref_top = Y0 + fh - 16 - doc_refs.height(p["key"])
    doc_refs.ref_box(d, FX + 22, ref_top, 336, p["key"])
    # /gsd-autonomous で使えるか（公式ドキュメントの箱の上）
    color = MARK_COLOR[p["auto"][0]]
    d.shape(FX + 22, ref_top - 14 - AUTO_H, 336, AUTO_H, "roundRect", fill="FFFFFF", line=color, lw=1.5, adj=6000,
            align="l", anchor="t", size=9, font=YU, color=INK, ins=(8, 5, 6, 3), name="autonomous で使えるか",
            text=[[("/gsd-autonomous（自動で進めるコマンド）で使えるか", {"bold": True})],
                  [(p["auto_fig"][0], {"bold": True, "color": color, "size": 10})]] + AUTO_BODY[p["key"]]
            + [[(AUTO_SEE, {"color": SUB})]])
    return d


# =============================================================================================
def build(theme_src, dst):
    wb = new_workbook(theme_src)
    ws1 = wb.active
    ws1.title = SHEETS[0]
    rows, tops = sheet1_cells(ws1)
    sheet2_cells(wb.create_sheet(SHEETS[1]))
    sheet3_cells(wb.create_sheet(SHEETS[2]))
    sheet4_cells(wb.create_sheet(SHEETS[3]))
    tmp = dst + ".cells.xlsx"
    wb.properties.creator = None  # 作成者の欄に「openpyxl」を出力しない
    wb.save(tmp)
    part = ensure_drawing(tmp, tmp)
    drawings = [figure(p, y) for p, y in zip(PATTERNS, tops)]
    write_into(tmp, dst, drawings, drawing_part=part, grid=rows.grid())
    os.remove(tmp)
    return tops


if __name__ == "__main__":
    sys.path.insert(0, HERE)
    import own5_data

    class Shim:           # own5_data.fill が書き込む先（ロールごとの表だけを使う）
        OK_GREEN, GOLD, RED, SUB, INK = OK_GREEN, GOLD, RED, SUB, INK
        T_, ROLE_ROWS, FIRE_ROWS, HEAD_CONCLUSION, VERIFY_NOTE, CONCLUSION, TEXT_TABLES = {}, [], [], [], [], [], []

    own5_data.fill(Shim)
    # own5_data の列は、並べ替える前の名前の順（agent_hint, step, 委任, メインエージェント宛ての文）
    ROLE_ROWS[:] = [(name, step, text, hint, child, *rest) for name, hint, step, child, text, *rest in Shim.ROLE_ROWS]
    tops = build(sys.argv[1], sys.argv[2])
    print(f"書きました: {sys.argv[2]}")
    for p, y in zip(PATTERNS, tops):
        print(f"  パターン{p['key']}: y {y:.0f}〜{y + fig_h(p):.0f}")
