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
N = 30           # 挿入する行の数
FIG_ROW = 65     # 図を置く行（1 始まり。挿入した後の番号）
DOC_URL = "https://github.com/open-gsd/gsd-core/blob/v1.23.0/docs/reference/capability-manifest.md"

HEAD = "3.GSD の Capability（独自処理を追加するための、GSD 公式の仕組み）"
TEXT1 = ("Capability は、GSD 本体を書き換えずに、GSD のコマンドの決まったタイミング（挿入ポイント）に"
         "独自処理を追加するための、GSD 公式の拡張の仕組み。")
TEXT2 = ("案件のフォルダに設定ファイル（capability.json）を置き、「どの挿入ポイントで」「何を追加するか」を書く。"
         "追加の方法は主に 2 つあり、パターン1〜4 は、その使い方の違い。")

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


def chip(d, x, y, w, name, sub):
    return d.shape(x, y, w, 26, "roundRect", fill="FFFFFF", line=BLUE_LN, adj=30000, font=YU,
                   text=[[(name, {"size": 9, "bold": True})], [(sub, {"size": 7.5})]],
                   ins=(2, 0, 2, 0), name=f"挿入ポイント {name}")


def green_box(d, x, y, w, h, title, sub=None, size=10):
    text = [[(title, {"size": size, "bold": True})]] + ([[(sub, {"size": 8})]] if sub else [])
    return d.shape(x, y, w, h, "roundRect", fill=GREEN, line=GREEN_LN, adj=8000, font=YU, text=text, name=f"GSD の物 {title}")


def build(x0, y0):
    d = Drawing(tag="capintro", name="Capabilityの紹介")
    W, H = 1594, 408

    def X(v):
        return x0 + v

    def Y(v):
        return y0 + v
    d.shape(X(0), Y(0), W, H, "rect", line="1F2937", lw=1.5, name="図の枠")

    # 上の段: 人が入力するコマンド
    d.text(X(22), Y(40), 200, 19, "人（入力するコマンド）", size=11, name="段の名前")
    cols = [("/gsd-new-project", "案件を始める", 374, 170), ("/gsd-discuss-phase", "決め事を相談", 554, 190),
            ("/gsd-plan-phase", "計画書を書く", 754, 250), ("/gsd-execute-phase", "作る", 1014, 300),
            ("/gsd-verify-work", "人が確認する", 1324, 230)]
    for cmd, sub, cx, cw in cols:
        d.shape(X(cx), Y(24), cw, 50, "homePlate", fill=GREEN, line=GREEN_LN, adj=18000, font=YU, size=11,
                text=[[(cmd, {"bold": True})], sub], name=cmd)

    # 挿入ポイントの段
    area = d.shape(X(366), Y(88), 1196, 98, "roundRect", line=BLUE_LN, dash="dash", adj=6000, name="挿入ポイントの枠")
    d.text(X(378), Y(93), 900, 16, "挿入ポイント（GSD が決めた、独自処理を追加できるタイミング）",
           size=9.5, bold=True, color=BLUE_LN, font=YU, name="挿入ポイントの題")
    d.shape(X(374), Y(114), 160, 58, "roundRect", fill="F2F2F2", line="7F7F7F", lw=1, dash="dash", adj=8000, font=YU,
            text=[[("挿入ポイントなし", {"size": 9, "bold": True})], [("このコマンドには追加できない", {"size": 8})]],
            name="挿入ポイントなし")
    chip(d, X(554), Y(114), 90, "discuss:pre", "相談の前")
    chip(d, X(650), Y(114), 90, "discuss:post", "相談の後")
    chip(d, X(754), Y(114), 118, "plan:pre", "計画の前")
    chip(d, X(878), Y(114), 118, "plan:post", "計画の後")
    chip(d, X(1014), Y(114), 143, "execute:pre", "実装の前")
    chip(d, X(1163), Y(114), 143, "execute:post", "実装の後")
    chip(d, X(1014), Y(146), 143, "execute:wave:pre", "計画のまとまりごとの前")
    chip(d, X(1163), Y(146), 143, "execute:wave:post", "計画のまとまりごとの後")
    chip(d, X(1324), Y(114), 108, "verify:pre", "人の確認の前")
    chip(d, X(1438), Y(114), 108, "verify:post", "人の確認の後")

    # 左の列: 設定ファイル
    d.text(X(22), Y(78), 320, 16, "設定ファイル（案件のフォルダに置く）", size=9.5, bold=True, font=YU, name="設定ファイルの題")
    doc = d.shape(X(22), Y(97), 320, 80, "flowChartDocument", fill=GREEN, line=GREEN_LN, dash="dash", font=YU,
                  align="l", anchor="t", ins=(6, 3, 6, 3),
                  text=[[(".gsd/capabilities/<名前>/capability.json", {"size": 9, "bold": True})],
                        [("どの挿入ポイントで、何を追加するかを書く", {"size": 8})],
                        [('"steps": [ { "point": "', {"size": 8}), ("plan:post", {"size": 8, "color": "FF0000"}),
                         ('", "ref": { "skill": "○○" } } ]', {"size": 8})],
                        [('"contributions": [ { "point": "', {"size": 8}), ("plan:pre", {"size": 8, "color": "FF0000"}),
                         ('", "into": "planner", … } ]', {"size": 8})]],
                  name="配置するファイル capability.json")
    d.connector((area, 1), (doc, 3), color=GRAY_DASH, lw=1.25, dash="dash", name="読む")

    # 追加の方法の 2 つの箱
    def panel(px, title, lead, foot):
        py = 200
        d.shape(X(px), Y(py), 590, 176, "rect", fill="FFFFFF", line="7F7F7F", name="追加の方法の枠")
        d.text(X(px + 12), Y(py + 8), 566, 18, title, size=11, bold=True, font=YU, name="追加の方法の題")
        d.text(X(px + 12), Y(py + 30), 566, 16, lead, size=9.5, font=YU, name="追加の方法の説明")
        d.text(X(px + 12), Y(py + 152), 566, 18, foot, size=10.5, bold=True, color=BLUE_LN, font=YU, name="使うパターン")
        return py

    py = panel(374, "追加の方法 ① steps（処理を追加する）",
               "挿入ポイントに来たら、メインエージェントが、指定した独自処理を 1 つ実行する。",
               "→ パターン1・3・4 が使う（1 は独自の SKILL.md、3・4 は自作のサブエージェント）")
    m1 = green_box(d, X(390), Y(py + 66), 130, 44, "メインエージェント")
    c1 = chip(d, X(566), Y(py + 75), 110, "plan:post", "計画の後")
    own = d.shape(X(722), Y(py + 60), 226, 56, "roundRect", fill=BLUE, line=BLUE_LN, adj=8000, font=YU,
                  text=[[("独自処理", {"size": 10, "bold": True})],
                        [("独自の SKILL.md を実行する、または", {"size": 8})],
                        [("自作のサブエージェントを起動する", {"size": 8})]], name="独自処理")
    d.connector((m1, 3), (c1, 1), color=ORANGE, lw=1.5, tail=False, name="起こす矢印")
    d.connector((c1, 3), (own, 1), color=ORANGE, lw=1.5, name="起こす矢印")

    py = panel(980, "追加の方法 ② contributions（命令の文を追加する）",
               "GSD のデフォルトのサブエージェントを起動する時の依頼文に、独自の命令の文を挿入する。",
               "→ パターン2 が使う")
    m2 = green_box(d, X(996), Y(py + 66), 130, 44, "メインエージェント")
    sub = green_box(d, X(1404), Y(py + 60), 150, 56, "gsd-planner など", "GSD のデフォルトのサブエージェント")
    d.connector((m2, 3), (sub, 1), color=ORANGE, lw=1.5, name="起こす矢印")
    d.text(X(1150), Y(py + 70), 90, 14, "依頼文", size=8.5, font=YU, align="ctr", name="線の横の文字")
    frag = d.shape(X(1240), Y(py + 102), 150, 44, "flowChartDocument", fill=BLUE, line=BLUE_LN, dash="dash", font=YU,
                   text=[[("独自の命令を書いたファイル", {"size": 8.5, "bold": True})], [("fragments/○○.md", {"size": 8})]],
                   ins=(4, 1, 4, 1), name="渡す物 fragments/○○.md")
    chip(d, X(1260), Y(py + 54), 110, "plan:pre", "計画の前")
    d.connector((frag, 0), (X(1315), Y(py + 89)), color=BLUE_LN, lw=1.25, dash="sysDash", name="文を渡す")

    d.text(X(374), Y(384), 1190, 16,
           "挿入ポイントは GSD が決めた物だけで、自分で増やすことはできない。",
           size=9.5, font=YU, name="補足")

    # 凡例
    with d.group("凡例"):
        lx, ly = 22, 204
        d.text(X(lx), Y(ly), 120, 18, "凡例", size=11, name="凡例の見出し")
        rows = [("box", GREEN, GREEN_LN, None, "緑の箱 = GSD の物（コマンド・サブエージェント）"),
                ("box", BLUE, BLUE_LN, None, "青の箱 = 自分たちで用意する物（独自処理）"),
                ("chip", "FFFFFF", BLUE_LN, None, "白の角丸 = 挿入ポイント"),
                ("doc", GREEN, GREEN_LN, "dash", "書類の形 = ファイル（緑は GSD の設定、青は独自）"),
                ("起こす矢印", ORANGE, 1.5, None, "独自処理を実行する・サブエージェントを起動する"),
                ("読む", GRAY_DASH, 1.25, "dash", "GSD が、設定ファイルを読んで従う"),
                ("文を渡す", BLUE_LN, 1.25, "sysDash", "独自の命令の文を、依頼文に挿入する")]
        for i, (kind, a, b, c, label) in enumerate(rows):
            yy = ly + 24 + i * 19
            if kind in ("box", "chip", "doc"):
                prst = {"box": "roundRect", "chip": "roundRect", "doc": "flowChartDocument"}[kind]
                adj = {"box": 8000, "chip": 30000, "doc": None}[kind]
                d.shape(X(lx), Y(yy + 2), 34, 14, prst, fill=a, line=b, dash=c, adj=adj, name="凡例の箱")
            else:
                d.connector((X(lx), Y(yy + 9)), (X(lx + 34), Y(yy + 9)), color=a, lw=b, dash=c, name=kind)
            d.text(X(lx + 42), Y(yy), 290, 18, label, size=9.5, name="凡例の文")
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
