"""比較表（シート 2）に、実機の検証から分かった観点を 4 行追加する。1 回だけ実行する物。

    python3 add_viewpoints.py 入力.xlsx 出力.xlsx

- 観点 9 の下に No.10〜13 を追加し、その下の行（注と参考事例）を 5 行下げる。
- 追加する文は「【追記】」で始める（人の確認が済んでいない事が分かるように）。
- 参考事例のリンクの文に残っていた前の呼び名（パターン1・2・3）を、今の呼び名（4・5・1）に付け替える。
  renumber_patterns.py は、数式の中の文を付け替えていなかった。
- 追加済みの Excel には何もしない。
"""
import re
import sys
import zipfile

SHEET = "xl/worksheets/sheet2.xml"
FIRST, SHIFT = 12, 5                      # 12 行目から下を、5 行下げる（追加 4 行と、空きの 1 行）
MARK = "基準を満たさない時に、先へ進むのを止められるか"
PAD = {"D": 12, "E": 12, "F": 12, "H": 8, "I": 8, "K": 0, "L": 0, "M": 0}   # 記号を中央に寄せる全角の空白（既存の行と同じ）
COLS = "DEFHIKLM"                          # パターン1〜8 の列

# (観点, 行の高さ, パターン1〜8 の (記号, 文))
ROWS = [
    (MARK + "（判定と修正ループ）", 215, [
        ("△", "step そのものに止める力は無い（公式ドキュメントにも「step は追加だけで、流れを止めない」とある）。実行されなくても、先の工程へ進む。\n"
              "止めたい時は、同じ Capability の gates に predicate（ファイルの有無などを宣言で書く判定）を書く。失敗で流れが止まり、"
              "/gsd-autonomous の下でも実行された（実機）。AI に判定させる形（agentVerdict）では止められない。\n"
              "修正ループを回すなら、skill の本文に書く（メインエージェントが回す）。"),
        ("△", "止める力は、パターン1 と同じ（step は止めない。止めるのは gates の predicate）。\n"
              "修正ループは、自作サブエージェントの定義に書けば、その中で回せる。"),
        ("△", "（パターン2 と同じ）\nfork skill で起動した自作サブエージェントが、判定を 5 回繰り返して作業をやり切った検証がある。"),
        ("✕", "config.json の agent_skills は skill を渡すだけで、止める仕組みは無い。止めるのは、GSD 標準の確認（gsd-plan-checker・gsd-verifier など）だけ。"),
        ("△", "contributions は文を渡すだけで、止めない。同じ Capability の gates（predicate）を書けば止められる（パターン1 と同じ）。"),
        ("△", "（パターン5 と同じ）"),
        ("✕", "agent_hint は、作業するサブエージェントを振り分けるだけ。止める仕組みは無い。"),
        ("✕", "GSD の設定を使わないので、止める仕組みは無い。親への指示の文に書いて依頼するだけ。"),
    ]),
    ("メインエージェントのコンテキスト（会話の中で覚えておける量）を使わずに済むか", 150, [
        ("△", "独自の処理は、メインエージェントが自分で実行する。読んだファイルや画像が、メインエージェントのコンテキストに残る。"
              "長い作業や、画像を多く読む作業を入れると、後の工程で使える量が減る。"),
        ("○", "自作サブエージェントは、別のコンテキストで動く。メインエージェントに戻るのは報告だけ（Claude Code の仕様）。"),
        ("○", "（パターン2 と同じ。fork skill は別のコンテキストで実行される）"),
        ("○", "skill は、GSD のサブエージェントの側で読まれる。メインエージェントのコンテキストは使わない。渡した skill の分、そのサブエージェントのコンテキストは増える。"),
        ("○", "文は、サブエージェントへの依頼文に入り、作業はサブエージェントの側で行う（文を取り出す分だけ、メインエージェントも読む）。"),
        ("○", "（パターン2 と同じ）"),
        ("○", "（パターン2 と同じ）"),
        ("○", "子は、親とは別のコンテキストで動く。親に戻るのは報告だけ。"),
    ]),
    ("独自処理の結果が、後の工程と GSD の記録（SUMMARY.md など）に引き継がれるか", 200, [
        ("△", "結果を後の工程へ渡すには、ファイルかコミットに書かせる必要がある。GSD の記録には自動では入らない（パターン3 の検証からの推定。パターン1 では未確認）。"),
        ("△〜○", "置き換えた自作サブエージェントが、GSD 標準と同じ成果物を書くと、後の工程（gsd-planner など）がそれを読んだ（実機）。\n"
                 "追加で起動した場合の報告は、メインエージェントに戻るだけで、GSD の記録には自動では入らない（パターン3 の検証からの推定）。"),
        ("△", "fork skill で起動した自作サブエージェントの報告は、メインエージェントで止まり、SUMMARY.md に入らなかった（実機）。\n"
              "コミットの本文に書かせ、gsd-executor に文で伝えると、SUMMARY.md にそのままコピーされた（2 回の検証）。"),
        ("○", "作業するのは GSD のサブエージェントなので、成果物も記録も GSD の通常どおりに作られる。"),
        ("○", "（パターン4 と同じ）"),
        ("", "未確認"),
        ("", "未確認（自作サブエージェントが、gsd-executor と同じ SUMMARY.md を書くかを確認していない）"),
        ("", "記録を書くのは親（GSD 標準のサブエージェント）で、子の結果は親に戻る。記録に子の結果が入るかは未確認。"),
    ]),
    ("公式ドキュメントに記載のある使い方か（GSD の版上げで動かなくなる恐れ）", 200, [
        ("○", "step と ref.skill は、公式ドキュメント（capability-manifest.md）に記載がある。\n"
              "ただし案件だけに導入すると、skill が .claude/skills/ に配置されなかった（実機。自分で置く）。"),
        ("△", "ref.agent は記載がある。ただし公式ドキュメントに「外部の Capability の agents は配置されない」と明記されている。\n"
              "配置の処理は issue #5738 で承認済み・未実装（GSD 1.24.0 でも同じ）。実装されると、自分で .claude/agents/ に置く手順が不要になる。"),
        ("△", "（パターン2 と同じ）\nfork skill（context: fork と agent:）は Claude Code の機能で、step と組み合わせる使い方は、GSD のドキュメントに記載が無い。"),
        ("○", "agent_skills は、公式ドキュメント（CONFIGURATION.md と、サブエージェントに skill を持たせる手順）に記載がある。"),
        ("○", "contributions は、公式ドキュメントとチュートリアル（最初の Capability を作る）に記載がある。"),
        ("△", "メインエージェント宛ての文（into: orchestrator）は記載がある。自作サブエージェントの起動を依頼する使い方は、記載が無い。"),
        ("○", "agent_hint は、公式ドキュメント（executor-identity.md など）に記載がある。対象は gsd-executor の振り分けだけ。"),
        ("✕", "GSD の機能を使わない（Claude Code の skill の機能と、指示の文だけ）。GSD のドキュメントに記載は無い。"),
    ]),
]
NOTE = "※ 「【追記】」で始まる No.10〜13 は、実機の検証と公式ドキュメントから追加した観点（人の確認が済んでいない）。"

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
    """観点 8 の行（10 行目）のスタイルを使って、No.10〜13 の行と、注の行を作る。"""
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
    note = re.search(r'<c r="C18" s="(\d+)"', xml)             # 元の 13 行目（注の 1 行目）のスタイル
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
