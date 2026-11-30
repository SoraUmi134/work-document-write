"""比較表（シート 2）に、実機の検証から分かった観点を 1 行追加する。1 回だけ実行する物。

    python3 add_viewpoints.py 入力.xlsx 出力.xlsx

- 観点 9 の下に No.10 を追加し、その下の行（注と参考事例）を 2 行下げる。
- 追加する文は「【追記】」で始める（人の確認が済んでいない事が分かるように）。
- 参考事例のリンクの文に残っていた前の呼び名（パターン1・2・3）を、今の呼び名（4・5・1）に付け替える。
  renumber_patterns.py は、数式の中の文を付け替えていなかった。
- 追加済みの Excel には何もしない。
"""
import re
import sys
import zipfile

SHEET = "xl/worksheets/sheet2.xml"
FIRST, SHIFT = 12, 2                      # 12 行目から下を、2 行下げる（追加 1 行と、空きの 1 行）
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
NOTE = "※ 「【追記】」で始まる No.10 は、ここまでの実機の検証の結果から追加した観点（人の確認が済んでいない）。"

# 参考事例のリンクの文。前の呼び名 → 今の呼び名（1=agent_skills→4、2=contributions→5、3=step→1）
CASE = {"パターン1＋2": "パターン4＋5", "パターン2＋3": "パターン1＋5", "パターン1": "パターン4", "パターン2": "パターン5",
        "パターン3": "パターン1"}
CASE_RE = re.compile(r"｜(パターン[123](?:＋[123])?)（")


def esc(text):
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def inline(ref, style, text):
    return f'<c r="{ref}" s="{style}" t="inlineStr"><is><t xml:space="preserve">{esc(text)}</t></is></c>'


def moved(n):
    return n + SHIFT if n >= FIRST else n


def shift_rows(xml):
    def row(m):
        n = moved(int(m.group(1)))
        body = re.sub(r'(<c r="[A-Z]+)(\d+)"', lambda c: f'{c.group(1)}{n}"', m.group(0))
        return re.sub(r'<row r="\d+"', f'<row r="{n}"', body, count=1)
    xml = re.sub(r'<row r="(\d+)"[^>]*?(?:/>|>.*?</row>)', row, xml, flags=re.S)
    xml = re.sub(r'<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/>',
                 lambda m: f'<mergeCell ref="{m.group(1)}{moved(int(m.group(2)))}:{m.group(3)}{moved(int(m.group(4)))}"/>', xml)
    return re.sub(r'(<dimension ref="[A-Z]+\d+:[A-Z]+)(\d+)"', lambda m: f'{m.group(1)}{int(m.group(2)) + SHIFT}"', xml)


def new_rows(xml):
    """観点 8 の行（10 行目）のスタイルを使って、追加する観点の行と、注の行を作る。"""
    base = re.search(r'<row r="10".*?</row>', xml, re.S).group(0)
    style = dict(re.findall(r'<c r="([A-Z]+)10" s="(\d+)"', base))
    out = []
    for k, (title, height, cells) in enumerate(ROWS):
        r = FIRST + k
        row = [f'<row r="{r}" spans="2:13" ht="{height}" customHeight="1">',
               f'<c r="B{r}" s="{style["B"]}"><v>{10 + k}</v></c>', inline(f"C{r}", style["C"], title)]
        for col, (mark, text) in zip(COLS, cells):
            head = "　" * PAD[col] + mark + "\n\n" if mark else ""
            row.append(inline(f"{col}{r}", style[col], head + "【追記】" + text))
        out.append("".join(row) + "</row>")
    note = re.search(rf'<c r="C{FIRST + SHIFT + 1}" s="(\d+)"', xml)             # 元の 13 行目（注の 1 行目）のスタイル
    r = FIRST + len(ROWS) + 1
    out.append(f'<row r="{r}" spans="2:13">' + inline(f"C{r}", note.group(1) if note else "19", NOTE) + "</row>")
    return "".join(out)


def sheet(xml):
    if MARK in xml:
        print("  追加済み（何もしない）")
        return xml
    cases = len(CASE_RE.findall(xml))
    xml = CASE_RE.sub(lambda m: "｜" + CASE[m.group(1)] + "（", xml)
    xml = shift_rows(xml)
    at = xml.index(f'<row r="{FIRST + SHIFT + 1}"')              # 元の 13 行目（今は 18 行目）の前に入れる
    print(f"  観点を {len(ROWS)} 行追加した。参考事例の呼び名の付け替え {cases} か所")
    return xml[:at] + new_rows(xml) + xml[at:]


def main(src, dst):
    with zipfile.ZipFile(src) as z, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as out:
        todo = MARK not in z.read(SHEET).decode("utf-8")
        for it in z.infolist():
            data = z.read(it.filename)
            if it.filename == SHEET:
                data = sheet(data.decode("utf-8")).encode("utf-8")
            elif it.filename == "xl/calcChain.xml" and todo:
                # 数式のセル（参考事例のリンク。全部シート 2）の場所も、同じだけ下げる。古い場所のままだと Excel が修復を求める
                data = re.sub(r'(<c r="[A-Z]+)(\d+)"', lambda m: f'{m.group(1)}{moved(int(m.group(2)))}"',
                              data.decode("utf-8")).encode("utf-8")
            out.writestr(it, data)
    print("書きました:", dst)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
