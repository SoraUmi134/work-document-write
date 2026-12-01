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
N = 21           # 挿入する行の数
FIG_ROW = 65     # 図を置く行（1 始まり。挿入した後の番号）
DOC_URL = "https://github.com/open-gsd/gsd-core/blob/v1.23.0/docs/reference/capability-manifest.md"

HEAD = "3.GSD の Capability（独自処理を追加するための、GSD 公式の仕組み）"
TEXT1 = ("Capability は、GSD 本体を書き換えずに、GSD のコマンドの決まったタイミング（挿入ポイント）に"
         "独自処理を追加するための、GSD 公式の拡張の仕組み。")
TEXT2 = "案件のフォルダに設定ファイル（capability.json）を置き、「いつ」「何を」追加するかを書く。パターン1〜4 は、その使い方の違い。"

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
    W, H = 1594, 236

    def X(v):
        return x0 + v

    def Y(v):
        return y0 + v
    d.shape(X(0), Y(0), W, H, "rect", line="1F2937", lw=1.5, name="図の枠")

    # 1 段目: 人が入力するコマンド
    d.text(X(22), Y(40), 330, 19, "人（入力するコマンド）", size=11, name="段の名前")
    # 2 段目: いつ追加できるか
    d.text(X(22), Y(96), 330, 19, "いつ: 独自処理を追加できるタイミング", size=11, bold=True, color=BLUE_LN, name="段の名前")
    cols = [("/gsd-new-project", "案件を始める", 374, 170, False), ("/gsd-discuss-phase", "決め事を相談", 554, 190, True),
            ("/gsd-plan-phase", "計画書を書く", 754, 250, True), ("/gsd-execute-phase", "作る", 1014, 300, True),
            ("/gsd-verify-work", "人が確認する", 1324, 230, True)]
    for cmd, sub, cx, cw, ok in cols:
        d.shape(X(cx), Y(24), cw, 50, "homePlate", fill=GREEN, line=GREEN_LN, adj=18000, font=YU, size=11,
                text=[[(cmd, {"bold": True})], sub], name=cmd)
        if not ok:
            d.shape(X(cx), Y(90), cw - 14, 30, "roundRect", fill="F2F2F2", line="7F7F7F", lw=1, dash="dash", adj=30000,
                    font=YU, size=10, text="追加できない", name="追加できない")
            continue
        half = (cw - 20) / 2
        for i, label in enumerate(("前に追加できる", "後に追加できる")):
            d.shape(X(cx + i * (half + 6)), Y(90), half, 30, "roundRect", fill="FFFFFF", line=BLUE_LN, lw=1, adj=30000,
                    font=YU, size=10, bold=True, color=BLUE_LN, text=label, name=f"タイミング {cmd} {label}")

    # 3 段目: 何を追加できるか
    d.text(X(22), Y(160), 330, 19, "何を: 追加できる物は 2 種類", size=11, bold=True, color=BLUE_LN, name="段の名前")
    kinds = [(374, "① 処理を追加する", "そのタイミングで、独自の SKILL.md を実行させる、または自作のサブエージェントを起動させる。",
              "→ パターン1・3・4"),
             (980, "② 命令の文を追加する", "GSD のデフォルトのサブエージェントへの依頼文に、独自の命令の文を挿入する。",
              "→ パターン2")]
    for px, title, body, foot in kinds:
        d.shape(X(px), Y(136), 574, 84, "roundRect", fill=BLUE, line=BLUE_LN, adj=8000, font=YU,
                align="l", ins=(12, 4, 12, 4),
                text=[[(title, {"size": 12, "bold": True})], [(body, {"size": 10.5})],
                      [(foot, {"size": 11, "bold": True, "color": BLUE_LN})]], name=f"追加できる物 {title}")

    # 凡例（色だけ）
    d.shape(X(22), Y(196), 34, 14, "roundRect", fill=GREEN, line=GREEN_LN, adj=8000, name="凡例の箱")
    d.text(X(62), Y(194), 110, 18, "= GSD の物", size=9.5, name="凡例の文")
    d.shape(X(176), Y(196), 34, 14, "roundRect", fill=BLUE, line=BLUE_LN, adj=8000, name="凡例の箱")
    d.text(X(216), Y(194), 150, 18, "= 自分たちで用意する物", size=9.5, name="凡例の文")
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
