"""統合した Excel のパターンの呼び名を、1〜8 の通し番号に付け替える（1 回だけ実行する）。

前の呼び名は、数字（1・2・3）と英字（A〜E）が混ざっていた。人の決定で、次のように付け替える。
  前の 3 → 1、A → 2、B → 3（この 3 つが本線）。前の 1 → 4、2 → 5、C → 6、D → 7、E → 8（4 以降は参考）。

する事:
- ブックの中の文（セル・図）の「パターン○」を付け替える。並べて書いてある所（パターンA・B）は、番号の小さい順に並べ直す
- シート 1 の図とセルを、1・2・3・参考（4〜8）の順に並べ替える（前の 1・2 のかたまりと、3・A・B のかたまりを入れ替える）
- シート 1 の見出しを、新しい分け方に合わせる
- 比較表（シート 2）の列を、1・2・3、4・5、6・7・8 の順に並べ替える

付け替えの後にもう一度実行しても、何もしない（「パターンE（」の題が残っているかで判定する）。
図のまとまりの目印（descr の xdraw:own5A など）は、前の呼び名のまま残す（own5_timeline.py が使う）。

使い方: python3 renumber_patterns.py 元.xlsx 出力.xlsx
"""
import re
import sys
import zipfile

MAP = {"3": "1", "A": "2", "B": "3", "1": "4", "2": "5", "C": "6", "D": "7", "E": "8"}
NAME = re.compile(r"パターン( ?)([1-3A-E])((?:[・〜][1-3A-E])*)(?![0-9A-Za-z])")
SHEET1, SHEET2, STRINGS, DRAWING = ("xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml", "xl/sharedStrings.xml",
                                    "xl/drawings/drawing1.xml")
# シート 1 の行（1 始まり）。X = 前のパターン1・2、Y = 前のパターン3・A・B
X_ROWS, Y_ROWS = (36, 141), (142, 303)
X_SHIFT, Y_SHIFT = Y_ROWS[1] - Y_ROWS[0] + 1, -(X_ROWS[1] - X_ROWS[0] + 1)

HEAD_MAIN = "パターン1・2・3）Capability の step で、独自処理を追加する方法"
HEAD_OWN = "パターン2・3 は、自作のサブエージェントを起動する方法（参考のパターン6・7・8 も同じ）"
HEAD_REF1 = "（参考1）GSD のデフォルトのサブエージェントはそのまま使い、独自の命令（skill や文）を渡して動かす方法"
NOTE = "　パターン1・2・3 が、Capability の step を使う方法。パターン4〜8 は参考。"
TABLE_HEADS = {"D1": "Capability の step で、独自処理を追加する方法",
               "H1": "（参考）GSD のデフォルトのサブエージェントはそのまま使い、独自の命令を渡す方法"}
# K〜M の上には、人が描いた括弧と説明の文があるので、見出しを足さない。参考の列の題は、K の題と同じ色（緑）にする
REF_HEADS = ("H2", "I2")
# 比較表の列の入れ替え（新しい列 ← 前の列）。K・L・M は動かさない
TABLE_COLS = {"D": "F", "E": "H", "F": "I", "H": "D", "I": "E"}
TABLE_ROWS = range(2, 12)
WIDE_PAD, NARROW_PAD = 12, 8           # 評価の記号の前の全角の空白。幅 58 の列は 12、幅 40 の列は 8


def rename(text):
    def one(m):
        keys = [m.group(2)] + re.findall(r"[1-3A-E]", m.group(3))
        seps = re.findall(r"[・〜]", m.group(3))
        new = sorted(MAP[k] for k in keys) if "〜" not in seps else [MAP[k] for k in keys]
        out = new[0]
        for sep, n in zip(seps, new[1:]):
            out += sep + n
        return "パターン" + m.group(1) + out
    return NAME.sub(one, text)


def rename_tags(xml, tag):
    """<t> や <a:t> の中の文だけを付け替える。"""
    return re.sub(rf"(<{tag}(?: [^>]*)?>)([^<]*)(</{tag}>)", lambda m: m.group(1) + rename(m.group(2)) + m.group(3), xml)


def shift(row):
    if X_ROWS[0] <= row <= X_ROWS[1]:
        return row + X_SHIFT
    if Y_ROWS[0] <= row <= Y_ROWS[1]:
        return row + Y_SHIFT
    return row


def esc(text):
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def inline(ref, style, text):
    s = f' s="{style}"' if style else ""
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{esc(text)}</t></is></c>'


def cell_style(row_xml, ref):
    m = re.search(rf'<c r="{ref}"([^>]*)', row_xml)
    s = re.search(r' s="(\d+)"', m.group(1)) if m else None
    return s.group(1) if s else None


def set_cell(row_xml, ref, text, style=None):
    """行の XML の中の 1 つのセルを、じかに書いた文に置き換える（スタイルは残す。無いセルには style を使う）。"""
    style = cell_style(row_xml, ref) or style
    new = inline(ref, style, text)
    pat = re.compile(rf'<c r="{ref}"[^>]*?(?:/>|>.*?</c>)', re.S)
    return pat.sub(lambda m: new, row_xml, count=1) if pat.search(row_xml) else row_xml.replace("</row>", new + "</row>")


def sheet1(xml):
    head, body, tail = re.match(r"(.*<sheetData>)(.*)(</sheetData>.*)", xml, re.S).groups()
    rows = {}
    for m in re.finditer(r'<row r="(\d+)"[^>]*/>|<row r="(\d+)"[^>]*(?<!/)>.*?</row>', body, re.S):
        r = int(m.group(1) or m.group(2))
        new = shift(r)
        el = re.sub(r'^<row r="\d+"', f'<row r="{new}"', m.group(0))
        el = re.sub(r'(<c r="[A-Z]+)\d+(")', rf"\g<1>{new}\2", el)
        rows[new] = el
    band = rows[304]                                    # 緑の帯の見出しの行（参考の見出し）。同じ形の行を作る
    attrs = re.match(r'<row r="\d+"([^>]*)>', band).group(1)
    style = cell_style(band, "B304")
    rows[34] = set_cell(rows[34], "B34", HEAD_MAIN)
    own = 195 + Y_SHIFT
    rows[own] = set_cell(rows[own], f"B{own}", HEAD_OWN)
    rows[196] = f'<row r="196"{attrs}>' + inline("B196", style, HEAD_REF1) + "</row>"
    rows[6] = '<row r="6">' + inline("B6", cell_style(rows[5], "B5"), NOTE) + "</row>"
    return head + "".join(rows[r] for r in sorted(rows)) + tail


def strings(xml):
    """文の付け替えと、参考の見出しの番号の付け替え。ふりがなは、文と合わなくなるので、変えた文からは外す。"""
    def one(m):
        si = m.group(0)
        plain = re.sub(r"<rPh.*?</rPh>|<phoneticPr[^>]*/>", "", si, flags=re.S)
        new = rename_tags(plain, "t")
        new = new.replace("（参考2）Capabilityではなく", "（参考3）Capabilityではなく").replace(
            "（参考1）Capabilityを利用して", "（参考2）Capabilityを利用して")
        return new if new != plain else si
    return re.sub(r"<si>.*?</si>", one, xml, flags=re.S)


def pad(si, count):
    """文の頭の全角の空白の数を、列の幅に合わせる（評価の記号を、列の中ほどに置くための空白）。"""
    return re.sub(r"(<t[^>]*>)　{6,}", lambda m: m.group(1) + "　" * count, si, count=1)


def sheet2(xml, sst):
    """比較表の列を並べ替える。セルのスタイルは行き先の物を残し、中身だけを入れ替える。"""
    sis = re.findall(r"<si>.*?</si>", sst, flags=re.S)
    added = []

    def content(cell):
        m = re.match(r'<c r="[A-Z]+\d+"([^>]*?)(?:/>|>(.*?)</c>)', cell, re.S)
        t = re.search(r' t="(\w+)"', m.group(1))
        return (t.group(1) if t else None), (m.group(2) or "")

    def row_fix(m):
        r = int(m.group(1))
        row = m.group(0)
        if r not in TABLE_ROWS:
            return row
        cells = {c.group(1): c.group(0) for c in re.finditer(r'<c r="([A-Z]+)\d+"[^>]*?(?:/>|>.*?</c>)', row, re.S)}
        for dst, src in TABLE_COLS.items():
            t, inner = content(cells[src])
            if t == "s" and r >= 3:                     # 評価のセルは、行き先の列の幅に合わせて、頭の空白を付け替える
                idx = int(re.search(r"<v>(\d+)</v>", inner).group(1))
                want = WIDE_PAD if dst in "DEF" else NARROW_PAD
                fixed = pad(sis[idx], want)
                if fixed != sis[idx]:
                    added.append(fixed)
                    inner = f"<v>{len(sis) + len(added) - 1}</v>"
            style = re.search(r' s="(\d+)"', re.match(r"<c[^>]*", cells[dst]).group(0))
            s = f' s="{style.group(1)}"' if style else ""
            tt = f' t="{t}"' if t else ""
            row = row.replace(cells[dst], f'<c r="{dst}{r}"{s}{tt}>{inner}</c>')
        return row

    xml = re.sub(r'<row r="(\d+)"[^>]*(?<!/)>.*?</row>', row_fix, xml, flags=re.S)
    second = re.search(r'<row r="2"[^>]*(?<!/)>.*?</row>', xml, re.S)
    row2, green = second.group(0), cell_style(second.group(0), "K2")
    for ref in REF_HEADS:
        row2 = re.sub(rf'(<c r="{ref}") s="\d+"', rf'\1 s="{green}"', row2, count=1)
    xml = xml[:second.start()] + row2 + xml[second.end():]
    first = re.search(r'<row r="1"[^>]*(?<!/)>.*?</row>', xml, re.S)
    row1 = first.group(0)
    for ref, text in TABLE_HEADS.items():
        row1 = set_cell(row1, ref, text, cell_style(row1, "H1"))
    order = {c: i for i, c in enumerate("ABCDEFGHIJKLM")}
    cells = re.findall(r'<c r="[A-Z]+1"[^>]*?(?:/>|>.*?</c>)', row1, re.S)
    cells.sort(key=lambda c: order[re.match(r'<c r="([A-Z]+)', c).group(1)])
    row1 = re.match(r"<row[^>]*>", row1).group(0) + "".join(cells) + "</row>"
    xml = xml[:first.start()] + row1 + xml[first.end():]
    if added:
        sst = sst.replace("</sst>", "".join(added) + "</sst>")
        sst = re.sub(r'uniqueCount="(\d+)"', lambda m: f'uniqueCount="{int(m.group(1)) + len(added)}"', sst, count=1)
    return xml, sst


def drawing(xml):
    xml = rename_tags(xml, "a:t")
    # 図のまとまりの名前（選択のウィンドウに出る名前）も付け替える。目印（descr）は残す
    xml = re.sub(r'name="パターン([1-3A-E])" (descr="xdraw:(?:own5|merge)[1-3A-E]")',
                 lambda m: f'name="パターン{MAP[m.group(1)]}" {m.group(2)}', xml)

    def anchor(m):
        el = m.group(0)
        rows = re.findall(r"<xdr:row>(\d+)</xdr:row>", el)[:2]
        if not rows or shift(int(rows[0]) + 1) == int(rows[0]) + 1:
            return el
        seen = [0]

        def fix(g):
            seen[0] += 1
            return g.group(0) if seen[0] > 2 else f"<xdr:row>{shift(int(g.group(1)) + 1) - 1}</xdr:row>"
        return re.sub(r"<xdr:row>(\d+)</xdr:row>", fix, el)
    return re.sub(r"<xdr:(twoCellAnchor|oneCellAnchor)[ >].*?</xdr:\1>", anchor, xml, flags=re.S)


def main(src, dst):
    with zipfile.ZipFile(src) as z:
        sst = z.read(STRINGS).decode("utf-8")
        if "パターンE（" not in sst:
            print("付け替えは済んでいる（何もしない）")
            data = {it.filename: z.read(it.filename) for it in z.infolist()}
        else:
            data = {}
            for it in z.infolist():
                raw = z.read(it.filename)
                if re.match(r"xl/drawings/drawing\d+\.xml$", it.filename):
                    text = raw.decode("utf-8")
                    raw = (drawing(text) if it.filename == DRAWING else rename_tags(text, "a:t")).encode("utf-8")
                data[it.filename] = raw
            sst = strings(sst)
            s2, sst = sheet2(data[SHEET2].decode("utf-8"), sst)
            data[SHEET2] = s2.encode("utf-8")
            data[SHEET1] = sheet1(data[SHEET1].decode("utf-8")).encode("utf-8")
            data[STRINGS] = sst.encode("utf-8")
            print("パターンの呼び名を付け替えた:", " ".join(f"{k}→{v}" for k, v in MAP.items()))
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as out:
            for it in z.infolist():
                out.writestr(it, data[it.filename])
    print("書きました:", dst)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
