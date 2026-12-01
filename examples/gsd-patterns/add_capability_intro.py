#!/usr/bin/env python3
"""シート 1 の 2 章と「パターン1〜4」の間に、「3.GSD の Capability」の章（見出し・説明の文・リンク・図）を追加する。

使い方: python3 add_capability_intro.py 入力.xlsx 出力.xlsx
- 59 行目の前に N 行を挿入する（sheet1.xml の行とセル、drawing1.xml の図のアンカーを下へずらす）。
- 1 回だけ実行する物。見出しの文字列が既にあれば何もしない。
"""
import os
import re
import sys
import zipfile

sys.path.insert(0, os.path.expanduser("~/Develop/work-document-write/skills/excel-figure/scripts"))
from xdraw import Drawing, CellGrid  # noqa: E402

SHEET = "xl/worksheets/sheet1.xml"
SHEET_RELS = "xl/worksheets/_rels/sheet1.xml.rels"
DRAWING = "xl/drawings/drawing1.xml"
SST = "xl/sharedStrings.xml"
AT = 59          # この行（1 始まり）の前に挿入する
N = 22           # 挿入する行の数
FIG_ROW = 65     # 図を置く行（1 始まり。挿入した後の番号）
DOC_URL = "https://github.com/open-gsd/gsd-core/blob/v1.23.0/docs/reference/capability-manifest.md"

HEAD = "3.GSD の Capability（GSD に独自処理を追加するための、GSD 公式の仕組み）"
TEXT1 = ("GSD は、AI に開発を進めさせるための土台（開発の流れ・コンテキスト管理・タスク管理）を用意しているフレームワーク。"
         "ただし、自分たちの方法論に固有の処理は GSD に入っていないので、追加する必要がある。")
TEXT2 = ("この「追加する物」を入れる GSD 公式の仕組みが Capability。GSD 本体は書き換えず、設定ファイル（capability.json）に"
         "「いつ」「何を」追加するかを書く。パターン1〜4 は、その使い方の違い。")

GREEN = ("accent6", 20, 80)
GREEN_LN = ("accent3",)
BLUE = ("accent1", 20, 80)
BLUE_LN = "2F6DB5"
ORANGE = ("accent2",)
GRAY_DASH = ("tx1", 50, 50)
YU = "Yu Gothic"


def shift_sheet(s, sst_base):
    def row(m):
        r = int(m.group(1))
        return m.group(0) if r < AT else f'<row r="{r + N}"'
    s = re.sub(r'<row r="(\d+)"', row, s)

    def cell(m):
        r = int(m.group(2))
        return m.group(0) if r < AT else f'<c r="{m.group(1)}{r + N}"'
    s = re.sub(r'<c r="([A-Z]+)(\d+)"', cell, s)
    s = re.sub(r'<dimension ref="B2:B(\d+)"/>', lambda m: f'<dimension ref="B2:B{int(m.group(1)) + N}"/>', s)
    h, t1, t2, link = sst_base, sst_base + 1, sst_base + 2, sst_base + 3
    rows = (f'<row r="{AT}" spans="2:2" s="78" customFormat="1" ht="29" customHeight="1"><c r="B{AT}" s="12" t="s"><v>{h}</v></c></row>'
            f'<row r="{AT + 2}" spans="2:2"><c r="B{AT + 2}" s="18" t="s"><v>{t1}</v></c></row>'
            f'<row r="{AT + 3}" spans="2:2"><c r="B{AT + 3}" s="18" t="s"><v>{t2}</v></c></row>'
            f'<row r="{AT + 4}" spans="2:2" ht="21"><c r="B{AT + 4}" s="81" t="s"><v>{link}</v></c></row>')
    mark = f'<row r="{AT + N}"'
    assert s.count(mark) == 1
    s = s.replace(mark, rows + mark)
    hl = f'<hyperlink ref="B{AT + 4}" r:id="rIdCapDoc"/>'
    assert "</hyperlinks>" in s
    return s.replace("</hyperlinks>", hl + "</hyperlinks>")


def shift_drawing(d):
    def anchor(m):
        a = m.group(0)
        f = re.search(r"<xdr:from>.*?<xdr:row>(\d+)</xdr:row>", a, re.S)
        if int(f.group(1)) < AT - 1:
            return a
        return re.sub(r"(<xdr:(?:from|to)>.*?<xdr:row>)(\d+)(</xdr:row>)",
                      lambda k: f"{k.group(1)}{int(k.group(2)) + N}{k.group(3)}", a, count=2, flags=re.S)
    return re.sub(r"<xdr:twoCellAnchor\b.*?</xdr:twoCellAnchor>", anchor, d, flags=re.S)


def add_strings(sst, strings):
    m = re.search(r'<sst [^>]*count="(\d+)" uniqueCount="(\d+)"', sst)
    count, uniq = int(m.group(1)), int(m.group(2))
    add = "".join(f"<si><t>{s.replace('&', '&amp;').replace('<', '&lt;')}</t></si>" for s in strings)
    sst = sst.replace("</sst>", add + "</sst>")
    sst = sst.replace(f'count="{count}" uniqueCount="{uniq}"',
                      f'count="{count + len(strings)}" uniqueCount="{uniq + len(strings)}"')
    return sst, uniq


def build(x0, y0):
    d = Drawing(tag="capintro", name="Capabilityの紹介")
    W, H = 1594, 270
    DARK_GREEN = "38761D"

    def X(v):
        return x0 + v

    def Y(v):
        return y0 + v
    d.shape(X(0), Y(0), W, H, "rect", line="1F2937", lw=1.5, name="図の枠")

    # 上の層: 自分たちで追加する物（Capability）
    d.text(X(22), Y(52), 330, 19, "自分たちで追加する物", size=12, bold=True, color=BLUE_LN, name="層の名前")
    d.shape(X(374), Y(20), 806, 86, "roundRect", fill=BLUE, line=BLUE_LN, adj=6000, name="Capability の枠")
    d.text(X(388), Y(25), 780, 20, "Capability = 自分たちの方法論に固有の処理（GSD 本体の外に置く）", size=12, bold=True, font=YU,
           name="Capability の題")
    adds = [(386, "① 処理を追加する（→ パターン1・3・4）", "例: 実装した画面をモックと見比べる処理を、実装の後に実行する"),
            (783, "② 命令の文を追加する（→ パターン2）", "例: 「画面はこのルールで作る」という命令を、GSD のサブエージェントに渡す")]
    for px, title, body in adds:
        d.shape(X(px), Y(50), 385, 48, "roundRect", fill="FFFFFF", line=BLUE_LN, adj=10000, font=YU, align="l", ins=(10, 2, 10, 2),
                text=[[(title, {"size": 11, "bold": True, "color": BLUE_LN})], [(body, {"size": 9.5})]], name=f"追加する物 {title}")

    d.text(X(374), Y(110), 806, 18, "▼ 各コマンドの前・後の、GSD が決めたタイミングに追加する（/gsd-new-project だけは追加できない）",
           size=10.5, bold=True, color=BLUE_LN, font=YU, align="ctr", name="追加する場所")

    # 下の層: GSD 本体
    d.text(X(22), Y(172), 330, 19, "GSD が用意している物", size=12, bold=True, color=DARK_GREEN, name="層の名前")
    d.text(X(22), Y(194), 330, 17, "（書き換えずに、そのまま使う）", size=10, color=DARK_GREEN, name="層の名前の補足")
    d.shape(X(374), Y(132), 806, 122, "roundRect", fill=GREEN, line=GREEN_LN, adj=6000, name="GSD 本体の枠")
    d.text(X(388), Y(137), 780, 20, "GSD 本体 = AI に開発を進めさせる土台", size=12, bold=True, font=YU, name="GSD 本体の題")
    cmds = [("案件を始める", "/gsd-new-project"), ("決め事を相談", "/gsd-discuss-phase"), ("計画書を書く", "/gsd-plan-phase"),
            ("実装する", "/gsd-execute-phase"), ("人が確認する", "/gsd-verify-work")]
    for i, (jp, cmd) in enumerate(cmds):
        d.shape(X(386 + i * 157), Y(162), 154, 40, "homePlate", fill="FFFFFF", line=GREEN_LN, adj=18000, font=YU,
                text=[[(jp, {"size": 10, "bold": True})], [(cmd, {"size": 8})]], name=f"開発の流れ {cmd}")
    bases = [(386, "コンテキスト管理", "作業をサブエージェント（別の AI）に分けて任せる"),
             (783, "タスク管理", "計画と進捗をファイルに記録しながら進める")]
    for px, title, body in bases:
        d.shape(X(px), Y(210), 385, 36, "roundRect", fill="FFFFFF", line=GREEN_LN, adj=10000, font=YU, align="l", ins=(10, 2, 10, 2),
                text=[[(title + ": ", {"size": 10.5, "bold": True}), (body, {"size": 9.5})]], name=f"土台 {title}")

    # 右: ほかの技術での例え
    d.shape(X(1200), Y(20), 372, 234, "roundRect", fill="F2F2F2", line="7F7F7F", adj=4000, font=YU, align="l", anchor="t",
            ins=(12, 10, 12, 8),
            text=[[("ほかの技術で例えると", {"size": 12, "bold": True})],
                  [("", {"size": 6})],
                  [("フレームワーク本体は書き換えず、決まった所に自分たちの処理を追加する仕組み。", {"size": 10})],
                  [("", {"size": 6})],
                  [("・Maven: フェーズ（compile・test など）に、プラグインの処理を追加する", {"size": 10})],
                  [("・Spring: AOP の @Before・@After で、メソッドの前後に処理を追加する", {"size": 10})],
                  [("", {"size": 6})],
                  [("Spring の DI（部品を差し替える）とは少し違う。GSD の部品は差し替えず、その前後に追加する。", {"size": 10})]],
            name="ほかの技術での例え")
    return d


def main(src, dst):
    with zipfile.ZipFile(src) as zin:
        infos = zin.infolist()
        parts = {i.filename: zin.read(i.filename) for i in infos}
    sst = parts[SST].decode("utf-8")
    if HEAD in sst:
        raise SystemExit("既に追加済み")
    sst, base = add_strings(sst, [HEAD, TEXT1, TEXT2, DOC_URL])
    sheet = shift_sheet(parts[SHEET].decode("utf-8"), base)
    drawing = shift_drawing(parts[DRAWING].decode("utf-8"))
    rels = parts[SHEET_RELS].decode("utf-8").replace(
        "</Relationships>",
        '<Relationship Id="rIdCapDoc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
        f'Target="{DOC_URL}" TargetMode="External"/></Relationships>')

    grid = CellGrid.measure(drawing, sheet)
    y0 = sum(grid.custom_rows.get(i, grid.row_h) for i in range(FIG_ROW - 1)) / 12700 + 6
    x0 = grid.custom_cols.get(0, grid.col_w) / 12700 + 19
    d = build(x0, y0)
    used = [int(v) for v in re.findall(r'<xdr:cNvPr id="(\d+)"', drawing)]
    drawing = drawing[: drawing.rfind("</xdr:wsDr>")] + d.anchor_xml(max(used) + 1, grid) + "</xdr:wsDr>"

    parts.update({SST: sst.encode("utf-8"), SHEET: sheet.encode("utf-8"), DRAWING: drawing.encode("utf-8"),
                  SHEET_RELS: rels.encode("utf-8")})
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in infos:
            zout.writestr(info, parts[info.filename])
    print("y0", round(y0), "x0", round(x0), "row_h", grid.row_h / 12700, "col_w", grid.col_w / 12700)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
