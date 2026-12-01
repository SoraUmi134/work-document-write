"""前提知識なしのレビューの指摘の反映（両方のシートのコメントの箱）。1 回だけ実行する物。"""
import sys, zipfile
zin = zipfile.ZipFile(sys.argv[1]); data = {n: zin.read(n) for n in zin.namelist()}
FIX = [
    ("を自分たちで決められ、自由度が最も高い。", "を自分たちで決められ、自由度が高い。"),
    ("また、独自の命令はSKILL.md（Agent Skills）として扱われないため、Skillsの資産として再利用しにくい。",
     "また、独自の命令は単なるファイルとして読まれ、SKILL.md（Agent Skills）としては扱われないため、資産として再利用しにくい。"),
]
for name in ("xl/drawings/drawing1.xml", "xl/drawings/drawing3.xml"):
    d = data[name].decode()
    for old, new in FIX:
        assert d.count(old) == 1, (name, d.count(old), old[:30]); d = d.replace(old, new)
    data[name] = d.encode()
zout = zipfile.ZipFile(sys.argv[2], "w", zipfile.ZIP_DEFLATED)
for n in zin.infolist(): zout.writestr(n, data[n.filename], compress_type=n.compress_type)
zout.close(); print("ok")
