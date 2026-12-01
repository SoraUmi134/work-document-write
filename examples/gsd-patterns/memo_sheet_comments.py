"""メモ用のシート「1.GSDに独自処理を追加する方法 (2)」の、パターン1〜8 の説明の箱を、
シート 1 と同じオレンジの箱と、方針の判断に使うコメントに置き換える（1 回だけ実行する物）。"""
import sys, zipfile, re
zin = zipfile.ZipFile(sys.argv[1]); data = {n: zin.read(n) for n in zin.namelist()}
NAME = "xl/drawings/drawing3.xml"
d = data[NAME].decode()
COMMENTS = {
    "capability.json の steps に、挿入する場所（plan:post など）と skill": [
        "メインエージェントにSKILL.mdでタスクをさせるが、GSDの思想（メインエージェントはサブエージェントにタスクを任せて、自身は管理に集中する）にそぐわない。"],
    "capability.json の contributions に、挿入する場所": [
        "GSDのデフォルトのサブエージェントに独自の命令を追加するだけなので、GSDの思想に沿い、メンテナンスの負担も小さい。",
        "ただし、サブエージェントができること（使える道具・MCP）は、GSDが決めた範囲に限られる。",
        "また、独自の命令はSKILL.md（Agent Skills）として扱われないため、Skillsの資産として再利用しにくい。"],
    "自作サブエージェントを起動できるのは、処理を挿入できる場所": [
        "独自処理を自作のサブエージェントに任せるため、できること（使える道具・MCP）を自分たちで決められ、自由度が最も高い。",
        "ただし、GSDのサブエージェントと自作のサブエージェントの二本立てになり、自分たちで維持する範囲が広がる。"],
    "パターン3 との違いは 1 つ": [
        "できることはパターン3と同じ。GSDに加えてClaude Codeの機能（fork skill）にも依存し、仕組みの説明と維持の負担が増える。",
        "パターン3を上回る利点は見当たらない。"],
    "config.json の agent_skills に": [
        "既存のSKILL.mdをそのまま資産として使え、サブエージェントが使える道具（MCP）も設定で追加できる。",
        "ただし、タイミングごとに命令を変えることはできない。",
        "また、config.jsonに方法論の設定を持つため、方法論ごとに内部の仕組みがばらつき、メンテナンスの負担が大きい。"],
    "capability.json の contributions に、メインエージェント宛て": [
        "自作のサブエージェントを起動するかどうかがメインエージェントの判断に委ねられ、毎回の起動が保証されない。",
        "GSDが想定した使い方でもなく、方法論の土台にするには不安定。"],
    "/gsd-execute-phase の中だけ": [
        "GSDの正規の欄を使うため確実に動くが、置き換えられるのは実装のサブエージェント（gsd-executor）だけ。",
        "計画・検証など、ほかの工程には独自処理を追加できず、方法論全体の仕組みにはならない。"],
    "この形は置き換えではない": [
        "GSDのほぼ全てのコマンドで自作のサブエージェントを起動できるが、GSDの設定に現れない所で動くため、動きを追いにくい。",
        "起動するかどうかもサブエージェントの判断に委ねられ、確実さに欠ける。"],
}
OLD_FILL = '<a:solidFill><a:schemeClr val="accent5"><a:lumMod val="20000"/><a:lumOff val="80000"/></a:schemeClr></a:solidFill><a:ln w="12700">'
NEW_FILL = OLD_FILL.replace("accent5", "accent2", 1)
done, out, pos = [], [], 0
for m in re.finditer(r"<xdr:sp [^>]*>(?:(?!</xdr:sp>).)*?name=\"吹き出し 要点\".*?</xdr:sp>", d, re.S):
    x = m.group(0); plain = "".join(re.findall(r"<a:t>([^<]*)</a:t>", x))
    keys = [k for k in COMMENTS if k in plain]
    assert len(keys) == 1, (keys, plain[:60])
    assert x.count(OLD_FILL) == 1
    x = x.replace(OLD_FILL, NEW_FILL)
    body = "".join(f'<a:p><a:pPr algn="l"/><a:r><a:rPr lang="ja-JP" altLang="en-US" sz="2000"/><a:t>{p}</a:t></a:r></a:p>' for p in COMMENTS[keys[0]])
    x = re.sub(r"(<a:lstStyle/>).*?(</xdr:txBody>)", lambda mm: mm.group(1) + body + mm.group(2), x, flags=re.S)
    done.append(keys[0]); out.append(d[pos:m.start()]); out.append(x); pos = m.end()
d = "".join(out) + d[pos:]
assert sorted(done) == sorted(COMMENTS), done
data[NAME] = d.encode()
zout = zipfile.ZipFile(sys.argv[2], "w", zipfile.ZIP_DEFLATED)
for n in zin.infolist(): zout.writestr(n, data[n.filename], compress_type=n.compress_type)
zout.close(); print("ok", len(done))
