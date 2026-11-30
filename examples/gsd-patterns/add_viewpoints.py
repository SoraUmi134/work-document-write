"""比較表（シート 2）に、実機の検証から分かった観点を 1 行追加する。1 回だけ実行する物。

    python3 add_viewpoints.py 入力.xlsx 出力.xlsx

- 観点 9 の下の空いている 12 行目に、No.10 を追加する（ほかの行は動かさない）。
- 「【統合時に追記】」のような、人の確認が済んでいない事を示すラベルと、それを説明する ※ の注は付けない。
  既にある物も削除する（文は人が全部読むので、マークは要らない。人の指示）。
- 参考事例のリンクの文に残っていた前の呼び名（パターン1・2・3）を、今の呼び名（4・5・1）に付け替える。
  renumber_patterns.py は、数式の中の文を付け替えていなかった。
- 表の下の ※ の注の行は、すべて削除する（人の指示）。
- 追加した後で削除した観点（DROPPED）の行があれば削除し、下の行を上へ詰める。
- 追加済みの Excel には、観点を追加しない（注の削除だけを行う）。
- 資産と管理の面の観点を 2 行（No.11・12）、No.10 の下に追加する。参考事例から下は、3 行ぶん下げる。
- 記号と理由の文が食い違っていたセルの文を修正する（CELL_FIX。レビューの指摘。人の了承済み）。
- パターン1・2・3 を記号で比べられるように、記号を見直す（REGRADE。人の了承済み）。
"""
import re
import sys
import zipfile

SHEET = "xl/worksheets/sheet2.xml"
FIRST = 12                                # 追加する行（観点 9 の下の、空いている行）
LABEL = "【統合時に追記】"                  # 削除するラベル（共有文字列の中）
MARK = "仕組みが複雑にならないか"
PAD = {"D": 12, "E": 12, "F": 12, "H": 8, "I": 8, "K": 0, "L": 0, "M": 0}   # 記号を中央に寄せる全角の空白（既存の行と同じ）
COLS = "DEFHIKLM"                          # パターン1〜8 の列

# (観点, 行の高さ, パターン1〜8 の (記号, 文))
# 1 行は 1 つの観点にする。「制約として受け入れる事」のように、いくつもの事を 1 行に詰め込まない（人の指摘。
# 同じ観点で比べるために ○△✕ を付けるので、詰め込むと比べられない）。制約の 1 つ 1 つは、観点 1〜9 の行にある。
# 止められるか・コンテキスト・公式の記載の有無、という仕組みの観点も、聞く人に響かないので入れない（人の指摘）
ROWS = [
    (MARK + "（どこで何が動くかを追いやすいか）", 170, [
        ("○", "動くのは、メインエージェントと GSD 標準のサブエージェントだけ。流れは GSD 標準のままで、capability.json を読めば、どこで skill が実行されるかが分かる。"),
        ("△", "場所ごとに、GSD 標準と自作のどちらが動くかが変わる。capability.json と config.json（オフにする設定）の両方を読まないと、動きが分からない。"),
        ("△", "パターン2 に加えて、step → skill → 自作サブエージェントと、起動までが 1 段増える。「skill を実行すると、サブエージェントが起動される」事の説明が要る。"),
        ("○", "GSD の流れは変わらない。config.json の 1 欄を読めば、どのサブエージェントに何を渡すかが分かる。"),
        ("○", "GSD の流れは変わらない。capability.json を読めば、どこで何を渡すかが分かる。"),
        ("△", "文で依頼する形なので、設定を読んでも、どこで何が起動されるかが分かりにくい。起動されない回がある。"),
        ("△", "計画書に agent_hint が書かれたかで動きが変わるので、計画書ごとに確認が要る。"),
        ("✕", "親 → skill → 子の 2 段になる。GSD の設定には現れないので、動きを追いにくい。"),
    ]),
]
# 資産と管理の面の観点（人の依頼）。No.10 の下の 13 行目から追加する。
# パターン5 は、命令をファイルに書けるが skill として扱われない。パターン6 は、依頼の文を capability.json に書く。
# この差が、No.6（SKILL.md として残るか）では表に出ていなかった
MORE_FIRST = 13
MARK2 = "複数の場所で使い回せるか"
SAME1, SAME2 = "（パターン1 と同じ）", "（パターン2 と同じ）"
MORE = [
    ("同じ命令を、" + MARK2, 130, [
        ("○", "命令は SKILL.md の 1 ファイル。複数の step から、同じ skill を指定できる。"),
        ("○", "命令は、自作サブエージェントの定義ファイルと SKILL.md。複数の step から、同じ自作サブエージェントを指定できる。"),
        ("○", SAME2),
        ("○", "命令は SKILL.md の 1 ファイル。config.json の agent_skills で、複数のサブエージェントに同じ skill を指定できる。"),
        ("△", "命令のファイルそのものは使い回せる。ただし skill として扱われないので、skill に付属するスクリプトや参照ファイルは、一緒に使い回せない。"),
        ("✕", "依頼の文を、capability.json に場所ごとに書く。同じ文を使う場所が増えると、同じ修正を何か所にも行う事になる。"),
        ("△", "自作サブエージェントの定義は 1 ファイルだが、どの計画書で使うかは、計画書ごとの agent_hint で決まる。"),
        ("○", "命令は、SKILL.md と自作サブエージェントの定義。複数の GSD 標準のサブエージェントに、同じ skill を渡せる。"),
    ]),
    ("GSD を通さずに、その命令だけを実行して確認できるか（GSD の中で動く時と同じ動きを、直接実行して確認できれば ○）", 130, [
        ("○", "Claude Code から skill を直接実行して、動きを確認できる。修正のたびに GSD のコマンドを実行せずに済む。"),
        ("○", "Claude Code から自作サブエージェントを直接起動して、動きを確認できる。"),
        ("○", SAME2),
        ("△", "skill の内容は直接実行して確認できる。GSD 標準のサブエージェントが読んだ時の動きは、GSD のコマンドを実行して確認する。"),
        ("△", "ファイルを Claude Code に読ませれば内容は確認できる。GSD 標準のサブエージェントに挿入された時の動きは、GSD のコマンドを実行して確認する。"),
        ("✕", "起動されるかどうかがメインエージェント次第なので、GSD のコマンドを実行しないと確認できない。"),
        ("△", "自作サブエージェントは直接起動して確認できる。agent_hint が計画書に書かれるかは、GSD の計画を実行して確認する。"),
        ("△", "skill と子のサブエージェントは直接実行できる。親の GSD 標準のサブエージェントからの委任は、GSD のコマンドを実行して確認する。"),
    ]),
]
# 参考事例のリンクの文。前の呼び名 → 今の呼び名（1=agent_skills→4、2=contributions→5、3=step→1）
CASE = {"パターン1＋2": "パターン4＋5", "パターン2＋3": "パターン1＋5", "パターン1": "パターン4", "パターン2": "パターン5",
        "パターン3": "パターン1"}
CASE_RE = re.compile(r"｜(パターン[123](?:＋[123])?)（")


def esc(text):
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def inline(ref, style, text):
    return f'<c r="{ref}" s="{style}" t="inlineStr"><is><t xml:space="preserve">{esc(text)}</t></is></c>'


def new_rows(xml, rows=None, first=FIRST, no=10):
    """観点 8 の行（10 行目）のスタイルを使って、追加する観点の行を作る。"""
    rows = ROWS if rows is None else rows
    base = re.search(r'<row r="10".*?</row>', xml, re.S).group(0)
    style = dict(re.findall(r'<c r="([A-Z]+)10" s="(\d+)"', base))
    out = []
    for k, (title, height, cells) in enumerate(rows):
        r = first + k
        row = [f'<row r="{r}" spans="2:13" ht="{height}" customHeight="1">',
               f'<c r="B{r}" s="{style["B"]}"><v>{no + k}</v></c>', inline(f"C{r}", style["C"], title)]
        for col, (mark, text) in zip(COLS, cells):
            head = "　" * PAD[col] + mark + "\n\n" if mark else ""
            row.append(inline(f"{col}{r}", style[col], head + text))
        out.append("".join(row) + "</row>")
    return "".join(out)


def sheet(xml, sst):
    if MARK in xml:
        print("  追加済み（何もしない）")
        return xml
    cases = len(CASE_RE.findall(xml))
    xml = CASE_RE.sub(lambda m: "｜" + CASE[m.group(1)] + "（", xml)
    # ラベルを説明する ※ の注の行を削除する（共有文字列の番号で探す）
    notes = [k for k, t in enumerate(sst) if t.startswith("※") and LABEL in t]
    dropped = 0
    for k in notes:
        xml, n = re.subn(rf'<row r="\d+"[^>]*><c r="[A-Z]+\d+"[^>]*t="s"><v>{k}</v></c></row>', "", xml)
        dropped += n
    at = xml.index(f'<row r="{FIRST + 1}"') if f'<row r="{FIRST + 1}"' in xml else xml.index(f'<row r="{FIRST + 2}"')
    print(f"  観点を {len(ROWS)} 行追加した。注の行を {dropped} 行削除した。参考事例の呼び名の付け替え {cases} か所")
    return xml[:at] + new_rows(xml) + xml[at:]


# 記号の色と大きさ。既存の行（観点 1〜9）と同じ書式にする（人の指示）
MARK_COLOR = {"○": "FF38761D", "△": "FFBF8F00", "✕": "FFFF0000"}
RPR = '<rPr>{bold}<sz val="{size}"/><color rgb="{color}"/><rFont val="メイリオ"/><family val="2"/><charset val="128"/></rPr>'


def color_marks(xml):
    """追加した行のセルで、頭の記号だけを色付きの太字にする（記号と文を、書式の違う 2 つの部分に分ける）。済んでいれば何もしない。"""
    def cell(m):
        g = re.match(r"(\u3000*)([○△✕][〜○△✕]*)(\n\n.*)$", m.group(3), re.S)
        if not g:
            return m.group(0)
        head = RPR.format(bold="<b/>", size=14, color=MARK_COLOR[g.group(2)[0]])
        body = RPR.format(bold="", size=10, color="FF222222")
        return (f'{m.group(1)}<is><r>{head}<t xml:space="preserve">{g.group(1)}{g.group(2)}</t></r>'
                f'<r>{body}<t xml:space="preserve">{g.group(3)}</t></r></is>{m.group(4)}')

    def row(m):
        return re.sub(r'(<c r="[D-M]\d+"[^>]*t="inlineStr">)(<is><t xml:space="preserve">)(.*?)</t></is>(</c>)', cell, m.group(0), flags=re.S)
    for r in range(FIRST, MORE_FIRST + len(MORE)):
        xml = re.sub(rf'<row r="{r}"[^>]*>.*?</row>', row, xml, count=1, flags=re.S)
    return xml


def push(n, first, by):
    """first 行目から下を by 行ぶん下げた後の、行の番号。"""
    return n + by if n >= first else n


def add_more(xml):
    """No.10 の下に MORE の行を追加し、その下の行（参考事例）を同じだけ下げる。追加済みなら何もしない。下げた行数を返す。"""
    if MARK2 in xml:
        return xml, 0
    by = len(MORE)

    def row(m):
        n = push(int(m.group(1)), MORE_FIRST, by)
        body = re.sub(r'(<c r="[A-Z]+)(\d+)"', lambda c: f'{c.group(1)}{n}"', m.group(0))
        return re.sub(r'<row r="\d+"', f'<row r="{n}"', body, count=1)
    xml = re.sub(r'<row r="(\d+)"[^>]*?(?:/>|>.*?</row>)', row, xml, flags=re.S)
    xml = re.sub(r'<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/>',
                 lambda m: f'<mergeCell ref="{m.group(1)}{push(int(m.group(2)), MORE_FIRST, by)}:{m.group(3)}{push(int(m.group(4)), MORE_FIRST, by)}"/>', xml)
    xml = re.sub(r'(<dimension ref="[A-Z]+\d+:[A-Z]+)(\d+)"', lambda m: f'{m.group(1)}{int(m.group(2)) + by}"', xml)
    below = min(int(r) for r in re.findall(r'<row r="(\d+)"', xml) if int(r) >= MORE_FIRST + by)
    at = xml.index(f'<row r="{below}"')
    print(f"  資産と管理の観点を {by} 行追加した")
    return xml[:at] + new_rows(xml, MORE, MORE_FIRST, 11) + xml[at:], by


# 記号の見直し（人の了承済み）。パターン2 と 3 が全部の行で同じ記号になり、表から区別できなかったため。
# 4 行目（No.2）: パターン1 と同じ step を使い、挿入できる場所もコマンドの範囲も同じなので、パターン1 と同じ ○ に統一する。
# 12 行目（No.10）: パターン3 は起動までが 1 段増える。
# 9 行目（No.7）のパターン3 は △ のまま（fork skill を配置するだけで ✕ 寄りにするのは下げすぎ。人の指摘）
# 5 行目（No.3）のパターン4: 使えるのは計画と実装だけで、△ のパターン1・2・5 と同じ内容だった（レビューの指摘）。
# 10 行目（No.8）のパターン2・3: 置き換えずに追加で起動するだけなら、GSD の設定を変えずに済む（同じセルの文のとおり）
REGRADE = {"E4": "○", "F4": "○", "F9": "△", "F12": "△〜✕", "H5": "△", "E10": "△〜○", "F10": "△〜○"}

# 前提知識なしのレビュアーが、記号と理由の文の食い違いを指摘したセルの文の修正（人の了承済み）。セル: (前の文, 後の文)
CELL_FIX = {
    # ○ の理由（タイミングの自由さ）が書かれておらず、制限の文だけだった
    "E4": ("plan:pre や execute:post など、処理を挿入できる場所を通るコマンドだけ（discuss",
           "（パターン1 と同じく、plan:pre などのように、どのタイミングで自作サブエージェントを起動するかは自由に設定できる）\n\n"
           "コマンドの範囲: 使えるのは、plan:pre や execute:post など、処理を挿入できる場所を通るコマンドだけ（discuss"),
    "H5": ("（GSD の手順書の記載。渡る範囲は単独のコマンドと同じ）。",
           "（GSD の手順書の記載。渡る範囲は単独のコマンドと同じ）。\n/gsd-autonomous は /gsd-discuss-phase と /gsd-verify-work を呼ばないので、"
           "この 2 つのコマンドの中で起動されるサブエージェントには渡らない。"),
    # パターン5 の文のままだった。パターン1 は、メインエージェントが step の skill を実行する形
    "D6": ("（capability.jsonを読み込んで対象のサブエージェントに命令を追加するかはメインエージェント次第）",
           "（capability.json を読み込んで step の skill を実行するかは、メインエージェント次第）"),
    # 「毎回動くか」と関係の無い、止める力の話を削除する
    "E6": ("では毎回起動された。ただし step に止める力は無い）", "では毎回起動された）"),
    # 理由の文が疑問の形で終わっていた
    "H9": ("←ただ、ユーザ側でconfgi.jsonを設定するほどいろいろとチューニングする人は少ない気がするし、方法論はダウンロードしてそのまま使ってもらう想定のため、マージはそもそも想定しないべきか？",
           "ただし、ユーザ側で config.json を細かく設定する人は少なく、方法論はダウンロードしてそのまま使ってもらう想定なので、マージが要る場面は限られる。"),
    # 「1」は前の呼び名（今のパターン4）。呼び名の付け替えで漏れていた
    "D10": ("メンテは1と比較すると楽", "メンテはパターン4 と比較すると楽"),
    "I10": ("メンテは1と比較すると楽", "メンテはパターン4 と比較すると楽"),
    "E10": ("ただし、デフォルトのサブエージェントのオフにしなくても方法論としては動く。",
            "ただし、置き換えずに、自作サブエージェントを追加で起動するだけなら、オフにする必要は無く、GSD の設定は変えずに使える。"),
}


def cell_fix(page, shared):
    """CELL_FIX のセルの文を修正する（文は共有文字列にある）。修正済みなら何もしない。"""
    todo = {}
    for ref, pair in CELL_FIX.items():
        idx = int(re.search(rf'<c r="{ref}"[^>]*t="s"><v>(\d+)</v>', page).group(1))
        assert len(re.findall(rf"<v>{idx}</v>", page)) == 1, ref      # ほかのセルと共有していない事
        todo[idx] = pair
    count = iter(range(10 ** 6))

    def si(m):
        k = next(count)
        if k not in todo:
            return m.group(0)
        old, new = todo[k]
        new = new.replace("\n", "\r\n" if "\r\n" in m.group(0) else "\n")      # 改行は、そのセルの改行に合わせる
        if new in m.group(0):
            return m.group(0)
        assert old in m.group(0), old
        return m.group(0).replace(old, new)
    return re.sub(r"<si>.*?</si>", si, shared, flags=re.S)


def regrade_run(xml, mark):
    """セルの文の、頭の記号の部分（最初の <r>）だけを、新しい記号と色にする。"""
    def first(m):
        run = re.sub(r'<color rgb="[0-9A-F]{8}"/>', f'<color rgb="{MARK_COLOR[mark[0]]}"/>', m.group(0), count=1)
        return re.sub(r"(\u3000*)[○△✕][〜○△✕]*(</t>)", lambda t: t.group(1) + mark + t.group(2), run, count=1)
    return re.sub(r"<r>.*?</r>", first, xml, count=1, flags=re.S)


def regrade(page, shared):
    """REGRADE のセルの記号を付け替える。文がシートの中にあるセルと、共有文字列にあるセルの両方を扱う。再実行しても同じ。"""
    todo = {}
    for ref, mark in REGRADE.items():
        cell = re.search(rf'<c r="{ref}"[^>]*>.*?</c>', page, re.S).group(0)
        idx = re.search(r't="s"><v>(\d+)</v>', cell)
        if idx:
            todo[int(idx.group(1))] = mark
        else:
            page = page.replace(cell, regrade_run(cell, mark))
    count = iter(range(10 ** 6))

    def si(m):
        k = next(count)
        return regrade_run(m.group(0), todo[k]) if k in todo else m.group(0)
    return page, re.sub(r"<si>.*?</si>", si, shared, flags=re.S)


# 前提知識なしのレビュアーの指摘で修正した文（追加済みの Excel にも当てる）。
# No.11 のパターン5 は、理由が使い回しの話になっていなかった。No.13 は、何を確認できれば ○ かの基準が無かった
TEXT_FIX = {
    "命令はファイルに書けるが、skill として扱われず、ただの文として挿入される。skill に付属するスクリプトや参照ファイルは使えない。": "命令のファイルそのものは使い回せる。ただし skill として扱われないので、skill に付属するスクリプトや参照ファイルは、一緒に使い回せない。",
    "GSD を通さずに、その命令だけを実行して確認できるか</t>": "GSD を通さずに、その命令だけを実行して確認できるか（GSD の中で動く時と同じ動きを、直接実行して確認できれば ○）</t>",
}


def text_fix(xml):
    for old, new in TEXT_FIX.items():
        xml = xml.replace(old, new)
    return xml


# 追加した後で削除した観点。No.6（資産として残るか）と重なる、というレビューの指摘で削除した（人の了承済み）
DROPPED = "GSD を使わない場面でも、そのまま使えるか"


def dropped_row(xml):
    """DROPPED の行の番号を返す（無ければ None）。"""
    m = re.search(rf'<row r="(\d+)"[^>]*>(?:(?!</row>).)*?{DROPPED}', xml, re.S)
    return int(m.group(1)) if m else None


def note_rows(xml, sst):
    """表の下の ※ の注の行（と、その続きの行）の番号を返す。注は付けない（人の指示）。"""
    rows = []
    for m in re.finditer(r'<row r="(\d+)"[^>]*><c r="C\d+"[^>]*t="s"><v>(\d+)</v></c></row>', xml):
        text = sst[int(m.group(2))]
        if text.startswith("※") or (rows and int(m.group(1)) == rows[-1] + 1 and text.startswith("\u3000")):
            rows.append(int(m.group(1)))
    return rows


def lift(n, gone):
    """削除した行の分だけ、下の行を上げた後の行の番号。"""
    return n - sum(1 for g in gone if g < n)


def drop_notes(xml, gone):
    for g in gone:
        xml = re.sub(rf'<row r="{g}"[^>]*>.*?</row>', "", xml, count=1, flags=re.S)

    def row(m):
        n = lift(int(m.group(1)), gone)
        body = re.sub(r'(<c r="[A-Z]+)(\d+)"', lambda c: f'{c.group(1)}{n}"', m.group(0))
        return re.sub(r'<row r="\d+"', f'<row r="{n}"', body, count=1)
    xml = re.sub(r'<row r="(\d+)"[^>]*?(?:/>|>.*?</row>)', row, xml, flags=re.S)
    xml = re.sub(r'<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/>',
                 lambda m: f'<mergeCell ref="{m.group(1)}{lift(int(m.group(2)), gone)}:{m.group(3)}{lift(int(m.group(4)), gone)}"/>', xml)
    return re.sub(r'(<dimension ref="[A-Z]+\d+:[A-Z]+)(\d+)"', lambda m: f'{m.group(1)}{lift(int(m.group(2)), gone)}"', xml)


def main(src, dst):
    with zipfile.ZipFile(src) as z, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as out:
        raw = z.read("xl/sharedStrings.xml").decode("utf-8")
        sst = ["".join(re.findall(r"<t[^>]*>(.*?)</t>", si, re.S)) for si in re.findall(r"<si>(.*?)</si>", raw, re.S)]
        page, by = add_more(sheet(z.read(SHEET).decode("utf-8"), sst))
        page = text_fix(color_marks(page))
        page, raw = regrade(page, raw)
        raw = cell_fix(page, raw)
        gone = note_rows(page, sst)
        old = dropped_row(page)
        if old:
            gone = sorted(gone + [old])
            # 削除した行より下の観点の No を 1 つ繰り上げる（表の行だけ。参考事例の行には No の数値が無い）
            page = re.sub(rf'(<row r="{old + 1}"[^>]*><c r="B{old + 1}"[^>]*><v>)(\d+)(</v>)',
                          lambda m: f"{m.group(1)}{int(m.group(2)) - 1}{m.group(3)}", page)
            print(f"  {old} 行目の観点を削除した")
        print(f"  ※ の注の行を削除した: {gone}")
        for it in z.infolist():
            data = z.read(it.filename)
            if it.filename == SHEET:
                data = drop_notes(page, gone).encode("utf-8")
            elif it.filename == "xl/calcChain.xml":
                # 数式のセル（参考事例のリンク。全部シート 2）の場所も、同じだけ上げる。古い場所のままだと Excel が修復を求める
                data = re.sub(r'(<c r="[A-Z]+)(\d+)"', lambda m: f'{m.group(1)}{lift(push(int(m.group(2)), MORE_FIRST, by), gone)}"',
                              data.decode("utf-8")).encode("utf-8")
            elif it.filename == "xl/sharedStrings.xml":
                print(f"  ラベルを削除した: {raw.count(LABEL)} か所")
                text = raw.replace(LABEL, "")
                text = re.sub(r"(<t[^>]*>)※ 「」で始まる文は[^<]*(</t>)", r"\1\2", text)   # 使わなくなった注の文も消す
                data = text.encode("utf-8")
            out.writestr(it, data)
    print("書きました:", dst)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
