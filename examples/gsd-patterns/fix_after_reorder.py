"""利用者が並べ替えた後の Excel への修正（1 回だけ実行する物）。
誤字 2 か所・参照先の無い文・GSD の標準の図の凡例・リンクの札の重なり・パターン2〜4 の要点の箱の文。"""
import sys, zipfile, re

src, dst = sys.argv[1], sys.argv[2]
zin = zipfile.ZipFile(src)
data = {n: zin.read(n) for n in zin.namelist()}

def once(s, old, new):
    assert s.count(old) == 1, (s.count(old), old[:60])
    return s.replace(old, new)

# --- 比較表の誤字と、シート 1 の文 ---
ss = data["xl/sharedStrings.xml"].decode()
ss = once(ss, "どのタイミング独自命令を", "どのタイミングで独自命令を")
ss = once(ss, "自作部サブエージェント", "自作サブエージェント")
items = re.findall(r"<si>.*?</si>", ss, re.S)
OLD = "パターン3・4 は、自作のサブエージェントを起動する方法（参考のパターン6・7・8 も同じ）"
idx = [i for i, it in enumerate(items) if re.sub(r"<[^>]+>", "", it) == OLD]
assert len(idx) == 1, idx
new_si = items[idx[0]].replace("（参考のパターン6・7・8 も同じ）", "")
assert new_si != items[idx[0]]
new_index = len(items)
ss = once(ss, "</sst>", new_si + "</sst>")
m = re.search(r'<sst [^>]*count="(\d+)" uniqueCount="(\d+)"', ss)
ss = ss.replace(f'uniqueCount="{m.group(2)}"', f'uniqueCount="{int(m.group(2)) + 1}"', 1)
data["xl/sharedStrings.xml"] = ss.encode()
s1 = data["xl/worksheets/sheet1.xml"].decode()
cell = re.search(r'<c r="B157"[^>]*t="s"[^>]*><v>(\d+)</v>', s1)
assert cell and int(cell.group(1)) == idx[0], cell
s1 = once(s1, cell.group(0), cell.group(0).replace(f"<v>{idx[0]}</v>", f"<v>{new_index}</v>"))
data["xl/worksheets/sheet1.xml"] = s1.encode()

# --- 図 ---
d = data["xl/drawings/drawing1.xml"].decode()
PURPLE = '<a:ln w="19050"><a:solidFill><a:srgbClr val="7030A0"/></a:solidFill><a:tailEnd type="triangle"/></a:ln>'

def shape(d, cid, tag):
    i = d.index(f'<xdr:cNvPr id="{cid}" ')
    s = d.rindex(f"<xdr:{tag} ", 0, i); e = d.index(f"</xdr:{tag}>", i) + len(f"</xdr:{tag}>")
    return s, e

# メインエージェントが自分で作るファイルへの矢印（手描きの 2 本）
for cid in ("143", "151"):
    s, e = shape(d, cid, "cxnSp"); x = d[s:e]
    x = once(x, 'name="起こす矢印"', 'name="書く"')
    x = once(x, '<a:ln><a:tailEnd type="triangle"/></a:ln>', PURPLE)
    d = d[:s] + x + d[e:]
# 凡例: 使っていない点線の箱の行を、この矢印の行にする
s, e = shape(d, "10634", "sp")
assert 'prstDash val="dash"' in d[s:e] and 'name="凡例の箱"' in d[s:e]
d = d[:s] + ('<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="10634" name="書く"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr>'
             '<a:xfrm><a:off x="-1277774" y="7439925"/><a:ext cx="431800" cy="0"/></a:xfrm>'
             '<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>' + PURPLE + '</xdr:spPr></xdr:cxnSp>') + d[e:]
d = once(d, "点線の箱 = メインエージェントが自分で実行する作業", "メインエージェントが、自分でファイルを作る")

# リンクの札と説明の箱の重なり（見た目は変わらない。箱の枠だけ縮める）
d = once(d, '<a:off x="24797037" y="3064344"/><a:ext cx="4085792" cy="855211"/>', '<a:off x="24797037" y="3064344"/><a:ext cx="4085792" cy="770000"/>')
d = once(d, '<a:off x="25341833" y="3848779"/>', '<a:off x="25461833" y="3848779"/>')
d = once(d, '<a:off x="1018927" y="16859922"/><a:ext cx="4178497" cy="878841"/>', '<a:off x="1018927" y="16859922"/><a:ext cx="4178497" cy="795000"/>')
d = once(d, '<a:off x="1706108" y="17680328"/>', '<a:off x="1726108" y="17680328"/>')

# 「人（入力するコマンド）」のラベルの枠が、コマンドの箱の下に入り込んでいる（枠だけ縮める）
d = once(d, '<a:off x="327199" y="8204200"/><a:ext cx="2135809" cy="251572"/>', '<a:off x="327199" y="8204200"/><a:ext cx="1700000" cy="251572"/>')

# パターン2〜4 の要点の箱
POINTS = {
    "挿入できる場所の無いコマンドのサブエージェントには渡らない": [
        "GSDのデフォルトのサブエージェントに独自の命令を追加するだけなので、GSDの思想に沿い、メンテナンスの負担も小さい。",
        "ただし、サブエージェントができること（使える道具・MCP）は、GSDが決めた範囲に限られる。"],
    "置き換えではなく前後への追加になる": [
        "独自処理を自作のサブエージェントに任せるため、できること（使える道具・MCP）を自分たちで決められ、自由度が最も高い。",
        "ただし、GSDのサブエージェントと自作のサブエージェントの二本立てになり、自分たちで維持する範囲が広がる。"],
    "仕組みが分かりにくい": [
        "できることはパターン3と同じ。GSDに加えてClaude Codeの機能（fork skill）にも依存し、仕組みの説明と維持の負担が増える。",
        "パターン3を上回る利点は見当たらない。"],
}
done = set()
out, pos = [], 0
for m in re.finditer(r"<xdr:sp [^>]*>(?:(?!</xdr:sp>).)*?name=\"吹き出し 要点\".*?</xdr:sp>", d, re.S):
    x = m.group(0); plain = "".join(re.findall(r"<a:t>([^<]*)</a:t>", x))
    for key, paras in POINTS.items():
        if key in plain or paras[0] in plain:
            body = "".join(f'<a:p><a:pPr algn="l"/><a:r><a:rPr lang="ja-JP" altLang="en-US" sz="2000"/><a:t>{p}</a:t></a:r></a:p>' for p in paras)
            x = re.sub(r"(<a:lstStyle/>).*?(</xdr:txBody>)", lambda mm: mm.group(1) + body + mm.group(2), x, flags=re.S)
            done.add(key)
    out.append(d[pos:m.start()]); out.append(x); pos = m.end()
d = "".join(out) + d[pos:]
assert len(done) == 3, done
data["xl/drawings/drawing1.xml"] = d.encode()

zout = zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED)
for info in zin.infolist():
    zout.writestr(info, data[info.filename], compress_type=info.compress_type)
zout.close()
print("ok", dst)
