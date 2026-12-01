#!/usr/bin/env python3
"""Capability の紹介の図を、身近な物の比喩で描いた案 3 つ。確認用のコピーのシート 1 の下の空きに描く。見せるためだけの物。"""
import os, sys
sys.path.insert(0, os.path.expanduser("~/Develop/work-document-write/skills/excel-figure/scripts"))
from xdraw import Drawing, write_into, measure_grid

GREEN = ("accent6", 20, 80); GREEN_LN = ("accent3",); BLUE = ("accent1", 20, 80); BLUE_LN = "2F6DB5"
DARK = "404040"; YU = "Yu Gothic"

def title(d, x, y, t):
    d.text(x, y, 560, 22, t, size=13, bold=True, font=YU, name="案の名前")

def note(d, x, y, w, t, color="222222", bold=False, size=10.5, align="l"):
    d.text(x, y, w, 18, t, size=size, bold=bold, color=color, font=YU, align=align, name="説明")

def game(x, y):
    d = Drawing("m1", "比喩1")
    title(d, x, y, "比喩1: ゲーム機とカートリッジ")
    # カートリッジ（独自処理）
    d.shape(x+190, y+40, 150, 84, "round2SameRect", fill=BLUE, line=BLUE_LN, lw=1.5, adjs={"adj1": 16000, "adj2": 0}, font=YU,
            text=[[("独自処理", {"size": 12, "bold": True})], [("（ニノ型の方法論）", {"size": 9.5})]], name="カートリッジ")
    d.shape(x+215, y+124, 100, 10, "rect", fill="8FAADC", line=BLUE_LN, name="カートリッジの端子")
    d.shape(x+380, y+52, 120, 66, "round2SameRect", fill="FFFFFF", line=BLUE_LN, dash="dash", adjs={"adj1": 16000, "adj2": 0}, font=YU,
            size=9.5, color="7F7F7F", text=["別の型の", "独自処理"], name="別のカートリッジ")
    d.shape(x+250, y+138, 30, 24, "downArrow", fill=BLUE_LN, name="入れる向き")
    # 本体（GSD）
    d.shape(x+90, y+178, 350, 96, "roundRect", fill=GREEN, line=GREEN_LN, lw=1.5, adj=14000, font=YU, anchor="b", ins=(8, 4, 8, 10),
            text=[[("GSD（本体）", {"size": 13, "bold": True})], [("開発の流れ・コンテキスト管理・タスク管理", {"size": 9.5})]], name="本体")
    d.shape(x+195, y+168, 140, 22, "roundRect", fill=DARK, adj=20000, name="スロット")
    d.shape(x+110, y+192, 26, 26, "ellipse", fill="FFFFFF", line=GREEN_LN, name="本体のボタン")
    d.shape(x+394, y+192, 26, 26, "ellipse", fill="FFFFFF", line=GREEN_LN, name="本体のボタン")
    note(d, x+345, y+138, 215, "↙ スロット = Capability", bold=True)
    note(d, x+362, y+156, 215, "（GSD 公式の、独自処理の入れ口）", size=9.5)
    return d

def phone(x, y):
    d = Drawing("m2", "比喩2")
    title(d, x, y, "比喩2: スマホとアプリ")
    d.shape(x+60, y+40, 190, 240, "roundRect", fill="FFFFFF", line=DARK, lw=2.25, adj=12000, name="スマホ")
    d.shape(x+125, y+48, 60, 8, "roundRect", fill=DARK, adj=50000, name="スマホのスピーカー")
    note(d, x+72, y+64, 166, "GSD（スマホ本体）", bold=True, align="ctr", size=11)
    for i, t in enumerate(["開発の\n流れ", "コンテキ\nスト管理", "タスク\n管理"]):
        d.shape(x+72+i*58, y+90, 50, 50, "roundRect", fill=GREEN, line=GREEN_LN, adj=22000, font=YU, size=7.5, text=t.split("\n"),
                ins=(1, 1, 1, 1), name="標準のアプリ")
    note(d, x+72, y+144, 166, "最初から入っている機能", align="ctr", size=8.5)
    for i, t in enumerate(["独自\n処理 A", "独自\n処理 B"]):
        d.shape(x+72+i*58, y+176, 50, 50, "roundRect", fill=BLUE, line=BLUE_LN, adj=22000, font=YU, size=7.5, bold=True, text=t.split("\n"),
                ins=(1, 1, 1, 1), name="追加したアプリ")
    d.shape(x+188, y+176, 50, 50, "roundRect", fill="FFFFFF", line="7F7F7F", dash="dash", adj=22000, font=YU, size=14, color="7F7F7F",
            text="＋", name="空き")
    note(d, x+72, y+230, 166, "自分たちで追加したアプリ", align="ctr", size=8.5)
    d.shape(x+262, y+190, 34, 22, "leftArrow", fill=BLUE_LN, name="入れる向き")
    d.shape(x+304, y+168, 240, 66, "roundRect", fill="FFFFFF", line=BLUE_LN, adj=10000, font=YU, align="l", ins=(10, 4, 10, 4),
            text=[[("アプリを追加する仕組み = Capability", {"size": 10.5, "bold": True})],
                  [("本体は書き換えずに、機能を追加できる", {"size": 9.5})]], name="Capability の説明")
    return d

def plan(x, y):
    d = Drawing("m3", "比喩3")
    title(d, x, y, "比喩3: 基本プランと追加パック")
    d.shape(x+40, y+196, 500, 76, "roundRect", fill=GREEN, line=GREEN_LN, lw=1.5, adj=10000, font=YU,
            text=[[("基本プラン = GSD", {"size": 13, "bold": True})], [("開発の流れ・コンテキスト管理・タスク管理", {"size": 9.5})]], name="基本プラン")
    for i, t in enumerate(["独自処理 A", "独自処理 B"]):
        d.shape(x+70+i*150, y+118, 136, 70, "roundRect", fill=BLUE, line=BLUE_LN, lw=1.5, adj=12000, font=YU,
                text=[[("追加パック", {"size": 9.5})], [(t, {"size": 12, "bold": True})]], name="追加パック")
    d.shape(x+370, y+118, 136, 70, "roundRect", fill="FFFFFF", line="7F7F7F", dash="dash", adj=12000, font=YU, size=10, color="7F7F7F",
            text=["＋", "必要な分だけ追加"], name="空き")
    d.shape(x+70, y+52, 436, 44, "roundRect", fill="FFFFFF", line=BLUE_LN, adj=14000, font=YU,
            text=[[("追加パックを付ける仕組み = Capability", {"size": 11, "bold": True})]], name="Capability の説明")
    d.shape(x+273, y+98, 30, 18, "downArrow", fill=BLUE_LN, name="付ける向き")
    return d

src, dst = sys.argv[1], sys.argv[2]
g = measure_grid(src)
y0 = 300 * g.row_h / 12700
write_into(src, dst, [game(44, y0), phone(640, y0), plan(1230, y0)], grid=g)
