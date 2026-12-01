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
N = 25           # 挿入する行の数
FIG_ROW = 64     # 図を置く行（1 始まり。挿入した後の番号）
DOC_URL = "https://github.com/open-gsd/gsd-core/blob/v1.23.0/docs/reference/capability-manifest.md"

HEAD = "3.GSD の Capability（GSD に独自処理を追加するための、GSD 公式の仕組み）"
TEXT1 = "GSD に独自処理を追加するための、GSD 公式の仕組みが Capability。Capability の構成と、パターン1〜4 との対応は下記の通り。"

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
    h, t1, link = sst_base, sst_base + 1, sst_base + 2
    rows = (f'<row r="{AT}" spans="2:2" s="78" customFormat="1" ht="29" customHeight="1"><c r="B{AT}" s="12" t="s"><v>{h}</v></c></row>'
            f'<row r="{AT + 2}" spans="2:2"><c r="B{AT + 2}" s="18" t="s"><v>{t1}</v></c></row>'
            f'<row r="{AT + 3}" spans="2:2" ht="21"><c r="B{AT + 3}" s="81" t="s"><v>{link}</v></c></row>')
    mark = f'<row r="{AT + N}"'
    assert s.count(mark) == 1
    s = s.replace(mark, rows + mark)
    hl = f'<hyperlink ref="B{AT + 3}" r:id="rIdCapDoc"/>'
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
    GRAY = "F2F2F2"
    GRAY_LN = "7F7F7F"

    def X(v):
        return x0 + v

    def Y(v):
        return y0 + v

    def head(x, y, w, title, body, color="222222"):
        d.text(X(x), Y(y), w, 18, [[(title, {"bold": True, "size": 12}), (body, {"size": 10})]], color=color, font=YU, name="階層の題")

    # 一番外: GSD
    d.shape(X(0), Y(0), 1060, 340, "roundRect", fill="FFFFFF", line="1F2937", lw=1.5, adj=3000, name="GSD の枠")
    head(14, 8, 400, "GSD", "　AI に開発を進めさせるフレームワーク")
    # 脇役: GSD が標準で持っている機能（名前だけ）
    d.text(X(14), Y(40), 166, 16, "標準で持っている機能", size=9.5, color="595959", font=YU, name="階層の補足")
    for i, t in enumerate(["開発の流れ（コマンド）", "コンテキスト管理", "タスク管理", "標準のサブエージェント"]):
        d.shape(X(14), Y(62 + i * 46), 166, 38, "roundRect", fill=GREEN, line=GREEN_LN, adj=10000, font=YU, size=10, text=t,
                name=f"標準の機能 {t}")
    d.text(X(14), Y(250), 166, 16, "など", size=9.5, color="595959", font=YU, align="ctr", name="階層の補足")

    # 主役: Capability
    d.shape(X(190), Y(36), 856, 292, "roundRect", fill="FFFFFF", line=BLUE_LN, lw=2, adj=3000, name="Capability の枠")
    head(202, 43, 836, "Capability", "　GSD に機能を追加する仕組み。1 つのフォルダと、定義ファイル capability.json で定義する。種類は 3 つ")

    # 種類 1: feature
    d.shape(X(202), Y(70), 560, 246, "roundRect", fill=GREEN, line=GREEN_LN, lw=1.5, adj=3000, name="feature の枠")
    head(212, 77, 540, "feature（機能）", "　開発の流れに処理を追加できる種類。独自処理に使うのはこれ")

    def chip(x, y, w, pat, what):
        d.shape(X(x), Y(y), w, 50, "roundRect", fill=BLUE, line=BLUE_LN, adj=12000, font=YU, align="l", ins=(8, 2, 8, 2),
                text=[[("【" + pat + "】", {"size": 11, "bold": True})], [(what, {"size": 10})]], name=f"使い方 {pat}")

    d.shape(X(212), Y(104), 256, 200, "roundRect", fill="FFFFFF", line=GREEN_LN, adj=3000, name="steps の枠")
    head(222, 110, 240, "steps", "　決まったタイミングで処理を実行")
    chip(222, 134, 236, "パターン1", "独自の skill を実行する")
    chip(222, 190, 236, "パターン3", "自作のサブエージェントを起動する")
    chip(222, 246, 236, "パターン4", "skill 経由で自作のサブエージェントを起動")

    d.shape(X(476), Y(104), 176, 200, "roundRect", fill="FFFFFF", line=GREEN_LN, adj=4000, name="contributions の枠")
    head(486, 110, 158, "contributions", "")
    d.text(X(486), Y(130), 158, 50, "GSD のサブエージェントへの依頼文に、命令の文を挿入", size=10, font=YU, name="階層の説明")
    chip(486, 246, 156, "パターン2", "独自の命令の文を挿入する")

    d.shape(X(660), Y(104), 92, 200, "roundRect", fill=GRAY, line=GRAY_LN, dash="dash", adj=6000, name="gates の枠")
    head(668, 110, 78, "gates", "", color="595959")
    d.text(X(668), Y(130), 78, 84, "条件を満たさなければ、先へ進ませない", size=10, color="595959", font=YU, name="階層の説明")
    d.text(X(668), Y(246), 78, 50, "パターン1〜4 では使わない", size=9.5, color="595959", font=YU, name="階層の補足")

    # 種類 2・3（feature と同じ階層なので、横に並べる）
    for i, (name, body) in enumerate([("runtime", "GSD を載せる先の AI ツール（Claude Code など）ごとの違いを宣言する種類"),
                                      ("reviewer", "計画書のレビューを依頼する、外部の AI を宣言する種類")]):
        xx = 770 + i * 137
        d.shape(X(xx), Y(70), 129, 246, "roundRect", fill=GRAY, line=GRAY_LN, dash="dash", adj=6000, name=f"{name} の枠")
        head(xx + 8, 77, 113, name, "", color="595959")
        d.text(X(xx + 8), Y(104), 113, 100, body, size=9.5, color="595959", font=YU, name="階層の説明")
        d.text(X(xx + 8), Y(262), 113, 34, "独自処理には使わない", size=9.5, color="595959", font=YU, name="階層の補足")

    # 要点（パターンの図と同じオレンジの箱）
    d.shape(X(1080), Y(0), 494, 340, "rect", fill=("accent2", 20, 80), line=("accent5", 50), lw=1, align="l", anchor="t", ins=(10, 8, 10, 8),
            size=16, text=["GSDは、開発の流れ・コンテキスト管理・タスク管理などの機能を持つ。Capabilityは、そこに機能を追加するための公式の仕組み。",
                           "自作のCapabilityを追加すると、GSD本体を書き換えずに、独自処理を追加できる。",
                           "独自処理の追加に使うのは、featureのstepsとcontributions。パターン1〜4は、その使い方の違い。"],
            name="吹き出し 要点")
    return d


def main(src, dst):
    with zipfile.ZipFile(src) as zin:
        infos = zin.infolist()
        parts = {i.filename: zin.read(i.filename) for i in infos}
    sst = parts[SST].decode("utf-8")
    if HEAD in sst:
        raise SystemExit("既に追加済み")
    sst, base = add_strings(sst, [HEAD, TEXT1, DOC_URL])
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
