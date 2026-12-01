"""メモ用のシート「…(2)」: パターン8 のコメントの書き換えと、パターン2 の capability.json の図形に
discuss:pre・verify:pre の設定を追加（1 回だけ実行する物）。"""
import sys, zipfile, re
zin = zipfile.ZipFile(sys.argv[1]); data = {n: zin.read(n) for n in zin.namelist()}
NAME = "xl/drawings/drawing3.xml"
d = data[NAME].decode()
def once(s, old, new):
    assert s.count(old) == 1, (s.count(old), old[:70]); return s.replace(old, new)
BIG = '<a:p><a:pPr algn="l"/><a:r><a:rPr lang="ja-JP" altLang="en-US" sz="2000"/><a:t>%s</a:t></a:r></a:p>'
# --- パターン8 のコメント ---
P8 = sys.argv[3:] or [
    "Capabilityではなく、Claude Codeの仕組み（CLAUDE.mdの指示とfork skill）で、GSDのサブエージェントに自作のサブエージェントを起動させる。",
    "GSDのほぼ全てのコマンドで使えるが、GSDの設定に現れない所で動くため、動きを追いにくい。",
    "起動するかどうかもサブエージェントの判断に委ねられ、確実さに欠ける。"]
old8 = BIG % "GSDのほぼ全てのコマンドで自作のサブエージェントを起動できるが、GSDの設定に現れない所で動くため、動きを追いにくい。" + BIG % "起動するかどうかもサブエージェントの判断に委ねられ、確実さに欠ける。"
d = once(d, old8, "".join(BIG % p for p in P8))
# --- パターン2 の左の列 ---
parts = re.split(r"(?=<xdr:twoCellAnchor)", d)
k = [i for i, p in enumerate(parts) if 'name="パターン2"' in p]; assert len(k) == 1
a = parts[k[0]]
XF = '<a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/>'
a = once(a, XF % (850900, 18281275, 4267200, 1435100) + '</a:xfrm><a:prstGeom', XF % (850900, 18281275, 4267200, 958725) + '</a:xfrm><a:prstGeom')   # 枠
a = once(a, XF % (927100, 18332075, 4114800, 660400), XF % (927100, 18332075, 4114800, 250000))     # 説明
a = once(a, XF % (952500, 19043275, 4064000, 571500), XF % (952500, 18620000, 4064000, 571500))     # 文のファイル
a = once(a, XF % (850900, 18941675, 203200, 203200), XF % (850900, 18518400, 203200, 203200))       # 通番 1
a = once(a, XF % (952500, 19843375, 4064000, 1397000), XF % (952500, 19367000, 4064000, 2026000))   # capability.json
a = once(a, XF % (850900, 19741775, 203200, 203200), XF % (850900, 19265400, 203200, 203200))       # 通番 2
# グループの枠（自分で置く物）
a = once(a, XF % (850900, 18281275, 4267200, 1435100) + '<a:chOff x="850900" y="18281275"/><a:chExt cx="4267200" cy="1435100"/>',
         XF % (850900, 18281275, 4267200, 958725) + '<a:chOff x="850900" y="18281275"/><a:chExt cx="4267200" cy="958725"/>')
i = a.index("contributions:（挿入の場所・宛先・文のファイル）")
s = a.rindex("<xdr:sp ", 0, i); e = a.index("</xdr:sp>", i) + 9
x = a[s:e]
SMALL = ('<a:p><a:pPr algn="l"/><a:r><a:rPr lang="ja-JP" altLang="en-US" sz="800" b="0" i="0"><a:solidFill><a:srgbClr val="222222"/></a:solidFill>'
         '<a:latin typeface="Yu Gothic"/><a:ea typeface="Yu Gothic"/></a:rPr><a:t>%s</a:t></a:r><a:endParaRPr lang="ja-JP" altLang="en-US" sz="800"/></a:p>')
first = SMALL % '{ "point": "plan:pre", "into": "planner",'
last_old = SMALL % '  "fragment": { "path": "fragments/exec-rules.md" } }'
assert "verify" not in x and "discuss" not in x
x = once(x, first, SMALL % '{ "point": "discuss:pre", "into": "orchestrator",' + SMALL % '  "fragment": { "path": "fragments/discuss.md" } },' + first)
x = once(x, last_old, SMALL % '  "fragment": { "path": "fragments/exec-rules.md" } },' + SMALL % '{ "point": "verify:pre", "into": "orchestrator",' + SMALL % '  "fragment": { "path": "fragments/verify.md" } }')
parts[k[0]] = a[:s] + x + a[e:]
data[NAME] = "".join(parts).encode()
zout = zipfile.ZipFile(sys.argv[2], "w", zipfile.ZIP_DEFLATED)
for n in zin.infolist(): zout.writestr(n, data[n.filename], compress_type=n.compress_type)
zout.close(); print("ok")
