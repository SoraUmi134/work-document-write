"""コメントの箱の冒頭に、どういう形の方法かの 1 文を追加（パターン1・2・5・6。両方のシート）。1 回だけ実行する物。"""
import sys, zipfile, re
zin = zipfile.ZipFile(sys.argv[1]); data = {n: zin.read(n) for n in zin.namelist()}
BIG = '<a:p><a:pPr algn="l"/><a:r><a:rPr lang="ja-JP" altLang="en-US" sz="2000"/><a:t>%s</a:t></a:r></a:p>'
LEAD = {
    "にそぐわない": "Capabilityの設定で、GSDのコマンドの決まったタイミングに、メインエージェントに独自のSKILL.mdを実行させる。",
    "メンテナンスの負担も小さい": "Capabilityの設定で、GSDのデフォルトのサブエージェントへの依頼文に、独自の命令を書いたファイルを挿入する。",
    "既存のSKILL.mdをそのまま資産として使え": "GSDの設定ファイル（config.json）で、GSDのデフォルトのサブエージェントに、独自のSKILL.mdを読ませる。",
    "毎回の起動が保証されない": "Capabilityの設定に、メインエージェント宛ての依頼の文（「ここで自作のサブエージェントを起動する」）を書く。",
}
EXPECT = {"xl/drawings/drawing1.xml": 2, "xl/drawings/drawing3.xml": 4}
for name, want in EXPECT.items():
    d = data[name].decode(); out, pos, n = [], 0, 0
    for m in re.finditer(r"<xdr:sp [^>]*>(?:(?!</xdr:sp>).)*?name=\"吹き出し 要点\".*?</xdr:sp>", d, re.S):
        x = m.group(0); plain = "".join(re.findall(r"<a:t>([^<]*)</a:t>", x))
        for key, lead in LEAD.items():
            if key in plain:
                assert lead not in plain and x.count("<a:lstStyle/>") == 1
                x = x.replace("<a:lstStyle/>", "<a:lstStyle/>" + BIG % lead); n += 1
        out.append(d[pos:m.start()]); out.append(x); pos = m.end()
    assert n == want, (name, n)
    data[name] = ("".join(out) + d[pos:]).encode()
zout = zipfile.ZipFile(sys.argv[2], "w", zipfile.ZIP_DEFLATED)
for i in zin.infolist(): zout.writestr(i, data[i.filename], compress_type=i.compress_type)
zout.close(); print("ok")
