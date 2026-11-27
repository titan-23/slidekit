"""二分探索の考え方を説明する 4:3 の 13 枚の資料
座標の単位はポイント

雛形、表紙、章扉の飾り、分岐図、計算から作る状態図、配列の区間の図、編集可能な数式、準備済みの図、
数式を含む表、文献一覧を示す
構成、用語、書式は writing_ja のガイドにしたがう
ページは章ごとの関数で作り、部分の検査・生成（--slides）では、選んだページを含む章だけを作る（context.selected）
"""

from slidekit import Deck, Emphasis, Math, Rect, Text, align, distribute, key_id
from slidekit.markup import parse

# 図を作るスクリプトと同じ座標の計算で、図に添えるラベルを置く
from make_figure import FIGURE_SIZE, LARGEST, binary_comparisons, plot_point

# 具体例の配列と探索値
# 5 ページ目の表と状態図はこの値から計算する
VALUES = (2, 3, 5, 7, 11, 13, 17, 19)
TARGET = 13
# 文献一覧に載せる文献キー
REFERENCES = ("knuth1998", "cormen2022")
# 13 ページ目の要点に使用する要素数
MILLION = 10**6

# 本編とまとめで同じ文を使用する
PURPOSE = "は、昇順の配列から探索値以上の最初の値の位置を求める"
RANGE = r" $[l, r)$ は、探索値 $x$ との大小が確定していない添字の範囲"
STEPS = (
    r"中央の添字 $m = \lfloor (l + r) / 2 \rfloor$ の値 $a_m$ と探索値 $x$ を比較する",
    r"$a_m < x$ なら $l$ を $m + 1$ に、それ以外なら $r$ を $m$ に更新する",
)
RANGE_RECALL = "探索範囲" + RANGE + "である"
HALVING = "中央で分けるので、どちらの場合も探索範囲の要素数は半分以下になる"
INVARIANT = r"探索範囲の左の値はすべて $x$ 未満で、右の値はすべて $x$ 以上である"
CONCLUSION = r"終了時は探索範囲が空なので、$l$ が $x$ 以上の最初の位置である"
WORST = r" $T(n)$ は、要素数 $n$ の探索範囲が空になるまでの比較回数の最大値である"
SOLUTION = r"T(n) = \left\lfloor \log_2 n \right\rfloor + 1 \quad (n \ge 1)"
GROWTH = rf"要素数が ${LARGEST}$ のとき、線形探索の ${LARGEST}$ 回に対して二分探索は ${LARGEST.bit_length()}$ 回である"
SORTED = "配列がソート済みであれば、最悪の比較回数は要素数の対数で済む"
DOUBLING = r"要素数 $n$ が $2$ 倍になっても、最悪の比較回数の増加は $1$ 回である"


def trace(values, target):
    """x 以上の最初の位置を探し、各比較の (l, r, m) と、終了時の l を返す"""
    left, right, steps = 0, len(values), []
    while left < right:
        middle = (left + right) // 2
        steps.append((left, right, middle))
        if values[middle] < target:
            left = middle + 1
        else:
            right = middle
    return steps, left


def lines(*texts):
    """複数の文を、改行で区切った 1 つの文章にする"""
    fragments = []
    for index, text in enumerate(texts):
        if index:
            fragments.append(Text("\n"))
        fragments.extend(parse(text))
    return fragments


# ---- 役割ごとの部品 ----
# 枠と色の役割は 1 つずつに固定する

# 枠の内側の余白
# 左右を上下より広くする（辺ごとの余白）
FRAME_PADDING = {"left": 10, "right": 10, "top": 6, "bottom": 6}


def definition(column, *, id, term, rest, **arguments):
    """定義の枠（淡い緑）
    定義する語は強調する
    """
    return column.box(
        id=id,
        fill="definition_fill",
        line_color="definition_line",
        padding_pt=FRAME_PADDING,
        phrase_wrap=True,
        text=[Emphasis(term), *parse(rest)],
        **arguments,
    )


def steps_box(column, *, id, texts=STEPS):
    """そのページが説明する手順の箱（灰色）"""
    numbered = [f"手順 ${number}$：{text}" for number, text in enumerate(texts, 1)]
    return column.box(id=id, fill="step_fill", line_color="none", padding_pt=FRAME_PADDING, text=lines(*numbered))


def recall(column, *, id, texts):
    """前のページの定義、記号、結論を確認する枠（薄い水色）"""
    return column.box(
        id=id,
        role="recall",
        fill="recall_fill",
        line_color="recall_line",
        padding_pt=FRAME_PADDING,
        phrase_wrap=True,
        text=lines(*texts),
    )


def item(column, *, id, text):
    """項目名（青緑の太字）"""
    return column.text(id=id, role="item", text=text)


def takeaway(column, *, id, text):
    """要点の 1 行（赤の太字）
    1 行に収めるので、折り返しを無効にする
    """
    return column.text(id=id, role="takeaway", text=parse(text), word_wrap=False)


def section_page(deck, *, id, title, notes, seconds):
    """章扉を作る
    題名の下の線とひし形は、テーマのページ種別 section の飾りが置く
    """
    return deck.slide(id=id, kind="section", title=title, notes=notes, seconds=seconds)


# ---- 表紙と結果 ----


def cover_page(deck):
    cover = deck.slide(
        id="cover",
        kind="cover",
        title="二分探索の考え方",
        notes="二分探索の考え方を説明します。昇順の配列で、比較のたびに探索範囲を半分にする方法です。"
        "最後に、比較回数を線形探索と比較します。",
        seconds=20,
    )
    cover.line(id="title_rule", start=(120, 256), end=(600, 256), line_color="primary", line_width_pt=2)
    cover.text(id="author", area=Rect(60, 420, 600, 32), text="slidekit example", align="center")


def overview_page(deck):
    slide = deck.slide(
        id="overview",
        title="二分探索の入力と結果",
        notes="最初に、この資料で示す結果をまとめます。入力は昇順の配列と探索値です。"
        "出力は、探索値以上の最初の値の添字です。該当する値がなければ、配列の要素数を返します。"
        "最悪の比較回数は、log2 n の切り捨てに 1 を加えた回数です。"
        "要素数が 2 倍になっても、比較回数は 1 回しか増加しません。",
        seconds=40,
    )
    column = slide.stack(slide.content.inset(top=4), gap=20)
    column.text(id="purpose", sources="knuth1998", text=[Emphasis("二分探索"), *parse(PURPOSE)])
    column.table(
        id="result",
        headers=["項目", "内容"],
        rows=[
            ["入力", parse(r"昇順の配列 $a_0, a_1, \ldots, a_{n-1}$ と探索値 $x$")],
            ["出力", parse(r"$a_i \ge x$ を満たす最小の添字 $i$ で、存在しなければ $n$")],
            ["最悪の比較回数", parse(r"$\lfloor \log_2 n \rfloor + 1$ 回")],
        ],
        row_keys=["input", "output", "comparisons"],
        column_keys=["item", "content"],
        column_widths=[164, 484],
        row_heights=[44, 52, 52, 52],
        valign="middle",
        padding_pt=8,
        line_color="line",
        header_style={"fill": "primary", "color": "FFFFFF", "bold": True},
        column_styles={"item": {"color": "item", "bold": True}},
    )
    takeaway(column, id="doubling", text=DOUBLING)


def opening(deck):
    cover_page(deck)
    overview_page(deck)


# ---- 前半：考え方 ----


def branching_page(deck):
    slide = deck.slide(
        id="branching",
        title="考え方：比較による探索範囲の更新",
        notes="探索値 x との大小が確定していない添字の範囲を、探索範囲と呼びます。左端 l を含み、右端 r を含みません。"
        "最初の探索範囲は 0 以上 n 未満です。中央の添字 m の値と x を比較します。"
        "a_m が x より小さければ、答えは m より右にあるので l を m＋1 にします。"
        "そうでなければ、答えは m 以下にあるので r を m にします。どちらの場合も要素数は半分以下になり、"
        "探索範囲が空になったところで終了します。",
        seconds=60,
    )
    column = slide.stack(slide.content.inset(top=2), gap=8)
    column.text(id="purpose", text=parse(r"答えを含む添字の範囲を、$1$ 回の比較で半分以下にする"))
    definition(column, id="range", term="探索範囲", rest=RANGE + "で、\n左端 $l$ を含み右端 $r$ を含まない")
    column.text(id="repeat", text=parse(r"探索範囲を $[0, n)$ から始め、空になるまで次の手順を繰り返す"))
    steps_box(column, id="steps")
    # 分岐図は 1 つのまとまりにし、PowerPoint でもグループとして動くようにする
    # 数式を含むまとまりはグループにならないので、条件と更新の数式はまとまりの外に置く
    place = column.take(142)
    diagram = slide.group(id="decision", area=Rect(place.x, place.y, place.w, 112))
    compare = diagram.box(
        id="compare",
        area=Rect(239, 0, 170, 64),
        shape="diamond",
        text="比較",
        align="center",
        valign="middle",
        fill="background",
        line_color="primary",
        line_width_pt=2,
    )
    to_left = diagram.box(
        id="to_left",
        area=Rect(0, 72, 250, 40),
        shape="rounded_rectangle",
        text="右端を中央に移す",
        align="center",
        valign="middle",
    )
    to_right = diagram.box(
        id="to_right",
        area=Rect(398, 72, 250, 40),
        shape="rounded_rectangle",
        text="左端を中央の右に移す",
        align="center",
        valign="middle",
    )
    # 矢印の先は箱の上辺から 6 pt 離す
    for name, side, box in (("if_not_less", "left", to_left), ("if_less", "right", to_right)):
        diagram.arrow(
            id=name,
            start=compare.anchor(side),
            end=box.anchor("top", gap=6),
            line_color="primary",
            line_width_pt=2,
        )
    top = diagram.area.y
    slide.text(id="not_less", area=Rect(place.x + 50, top + 4, 120, 28), text=Math(r"a_m \ge x"), align="right")
    slide.text(id="less", area=Rect(place.x + 478, top + 4, 120, 28), text=Math(r"a_m < x"))
    for name, box, expression in (
        ("left_update", to_left, r"r \leftarrow m"),
        ("right_update", to_right, r"l \leftarrow m + 1"),
    ):
        area = box.area
        slide.text(id=name, area=Rect(area.x, area.bottom + 2, area.w, None), text=Math(expression), align="center")
    takeaway(column, id="halving", text=HALVING)


def trace_page(deck):
    steps, final = trace(VALUES, TARGET)
    slide = deck.slide(
        id="trace",
        title="考え方：探索範囲の推移の例",
        notes="具体例として、8 個の値から 13 以上の最初の位置を求めます。"
        "最初の探索範囲は 0 以上 8 未満です。中央の a_4 は 11 で 13 より小さいので、l を 5 にします。"
        "次の中央 a_6 は 17 なので r を 6 にし、その次の a_5 は 13 なので r を 5 にします。"
        "l と r が 5 で等しくなり、探索範囲が空になります。求める位置は 5 です。",
        seconds=60,
    )
    column = slide.stack(slide.content.inset(top=2), gap=10)
    column.text(
        id="purpose",
        text=parse(rf"${len(VALUES)}$ 個の値から探索値 ${TARGET}$ 以上の最初の位置を求め、探索範囲の変化を確認する"),
    )
    recall(column, id="rule", texts=[RANGE_RECALL, *STEPS])
    # 列キーは位置から作る（key_id("i", 3) は "i_3"）
    label_width, cell = 60, 40
    positions = [key_id("i", index) for index in range(len(VALUES))]
    table = column.table(
        id="values",
        width=label_width + cell * len(VALUES),
        headers=[Math("i"), *(Math(str(index)) for index in range(len(VALUES)))],
        rows=[[Math("a_i"), *(Math(str(value)) for value in VALUES)]],
        row_keys=["value"],
        column_keys=["label", *positions],
        column_widths=[label_width] + [cell] * len(VALUES),
        row_heights=28,
        align="center",
        valign="middle",
        padding_pt=2,
        header_role="body",
        header_style={"fill": "primary", "color": "FFFFFF", "bold": True},
        line_color="line",
    )
    # 状態図：各段は探索範囲 [l, r) の位置を塗り、比較する位置 m を強調する
    # 列は上の表とそろえる
    pitch, height = 40, 28
    states = [*steps, (final, final, None)]
    place = column.take(pitch * (len(states) - 1) + height)
    left_edge = table.area.x + label_width
    chain = slide.group(id="states", area=Rect(left_edge - 4, place.y - 4, cell * len(VALUES) + 8, place.h + 8))
    previous = None
    for number, (left, right, middle) in enumerate(states):
        y = number * pitch
        frame = chain.box(
            id=key_id("range", left, right),
            area=Rect(0, y, cell * len(VALUES) + 8, height + 8),
            fill="none",
            line_color="line",
        )
        for index in range(len(VALUES)):
            fill = "accent" if index == middle else "surface" if left <= index < right else "background"
            chain.box(
                id=key_id("range", left, right, index),
                area=Rect(4 + cell * index, y + 4, cell, height),
                fill=fill,
                line_color="line",
                padding_pt=0,
            )
        if previous is not None:
            chain.arrow(
                id=key_id("step", left, right),
                start=previous.anchor("bottom"),
                end=frame.anchor("top"),
                line_color="primary",
                line_width_pt=2,
            )
        previous = frame
    # 範囲の値と比較は数式なので、まとまりの外に置く
    # 数字の間のカンマは数の一部になり後ろが空かないので、範囲の値の間には \, を挟む
    right_edge = chain.area.right + 12
    for number, (left, right, middle) in enumerate(states):
        y = place.y + number * pitch
        slide.text(
            id=key_id("label", left, right),
            area=Rect(table.area.x, y, label_width - 8, height),
            size_pt=18,
            align="right",
            valign="middle",
            text=Math(rf"[{left},\,{right})"),
        )
        if middle is None:
            note = [Text("探索範囲が空になり終了する")]
        else:
            smaller = VALUES[middle] < TARGET
            relation = "<" if smaller else r"\ge"
            update = rf"l \leftarrow {middle + 1}" if smaller else rf"r \leftarrow {middle}"
            note = [Math(rf"a_{middle} = {VALUES[middle]} {relation} x"), Text(" なので "), Math(update)]
        slide.text(
            id=key_id("compare", left, right),
            area=Rect(right_edge, y, 684 - right_edge, height),
            size_pt=18,
            valign="middle",
            text=note,
        )
    takeaway(
        column,
        id="result",
        text=rf"${len(steps)}$ 回の比較で探索範囲が空になり、求める位置は $l = {final}$ である",
    )


def invariant_page(deck):
    slide = deck.slide(
        id="invariant",
        title="考え方：繰り返しの間に成り立つ条件",
        notes="終了時の l が答えになる理由を説明します。"
        "繰り返しの間は、l より左の値はすべて x 未満、r 以降の値はすべて x 以上です。"
        "l 以上 r 未満の区間だけが、大小の確定していない部分です。"
        "終了時は l と r が等しく探索範囲が空になるので、l が x 以上の最初の位置になります。",
        seconds=45,
    )
    column = slide.stack(slide.content.inset(top=2), gap=14)
    column.text(id="purpose", text=parse(r"終了時の $l$ が求める位置になる理由を、繰り返しの間に成り立つ条件から示す"))
    recall(column, id="range_recall", texts=[RANGE_RECALL])
    column.text(id="statement", text=parse(INVARIANT))
    conditions = (Math(r"a_i < x"), Text("大小が未確定"), Math(r"a_i \ge x"))
    # 図の縦の並び（境界の印、区間、条件）は、計測した高さで等間隔に置く
    heights = [28, 48, max(slide.measure(text).height for text in conditions)]
    place = column.take(sum(heights) + 24)
    rows = distribute([Rect(place.x, 0, place.w, height) for height in heights], place, axis="vertical")
    marker_row, bar_row, condition_row = rows
    # 配列を 3 つの区間に分ける
    # 幅の比は区間の長さの目安で、区間の間を空けて境界を示す
    names = ("below", "range", "above")
    boxes = {}
    for name, interval, part in zip(names, (r"[0, l)", r"[l, r)", r"[r, n)"), place.columns([3, 2, 3], gap=16)):
        outlined = name == "range"
        boxes[name] = slide.box(
            id=name,
            area=Rect(part.x, bar_row.y, part.w, bar_row.h),
            text=Math(interval),
            align="center",
            valign="middle",
            fill="background" if outlined else "surface",
            line_color="primary" if outlined else "line",
            line_width_pt=2 if outlined else 1,
        )
    # 各区間の条件を区間の箱の下の中央にそろえる
    for name, condition in zip(names, conditions):
        measured = slide.measure(condition)
        (area,) = align(
            [Rect(0, condition_row.y, measured.width, measured.height)], boxes[name].area, horizontal="center"
        )
        slide.text(id=f"{name}_condition", area=area, text=condition)
    # 境界の印 l と r から、区間の箱の左上の角（辺の上の位置 at=0）へ矢印を引く
    for name, symbol in (("range", "l"), ("above", "r")):
        corner = boxes[name].area.x
        marker = slide.text(
            id=f"{symbol}_marker", area=Rect(corner - 20, marker_row.y, 40, 28), text=Math(symbol), align="center"
        )
        slide.arrow(
            id=f"{symbol}_boundary",
            start=marker.anchor("bottom", gap=2),
            end=boxes[name].anchor("top", at=0, gap=4),
            line_color="primary",
            line_width_pt=2,
        )
    takeaway(column, id="conclusion", text=CONCLUSION)


def idea_summary_page(deck):
    slide = deck.slide(
        id="idea_summary",
        title="考え方：まとめ",
        notes="前半をまとめます。二分探索は、昇順の配列から探索値以上の最初の値の位置を求めます。"
        "探索範囲は、探索値との大小が確定していない添字の範囲です。"
        "中央の値と探索値を比較し、結果に応じて探索範囲の端を更新します。"
        "繰り返しの間に成り立つ条件から、終了時の l が求める位置になります。",
        seconds=30,
    )
    column = slide.stack(slide.content.inset(top=2), gap=8)
    column.text(id="purpose", text=[Text("二分探索"), *parse(PURPOSE)])
    item(column, id="range_item", text="探索範囲")
    recall(column, id="range_recall", texts=[RANGE_RECALL])
    item(column, id="steps_item", text="手順")
    steps_box(column, id="steps")
    item(column, id="invariant_item", text="繰り返しの間に成り立つ条件")
    column.text(id="statement", text=parse(INVARIANT))
    takeaway(column, id="conclusion", text=CONCLUSION)


def idea_chapter(deck):
    section_page(
        deck,
        id="idea",
        title="考え方",
        notes="前半では、比較による探索範囲の更新と、具体例での探索範囲の変化を説明します。",
        seconds=10,
    )
    branching_page(deck)
    trace_page(deck)
    invariant_page(deck)
    idea_summary_page(deck)


# ---- 後半：比較回数 ----


def recurrence_page(deck):
    slide = deck.slide(
        id="recurrence",
        title="比較回数：最悪の比較回数の式",
        notes="要素数 n の探索範囲が空になるまでの比較回数の最大値を、T(n) とします。"
        "1 回の比較で、要素数は n を 2 で割って切り捨てた値以下になるので、次の漸化式が成り立ちます。T(0) は 0 です。"
        "これを解くと、T(n) は log2 n の切り捨てに 1 を加えた値になります。要素数が 100 万でも 20 回です。",
        seconds=50,
    )
    # 文と式を上から順に積む
    # 高さは内容から決まる
    column = slide.stack(slide.content.inset(top=2), gap=8)
    column.text(id="purpose", text=parse(r"要素数 $n$ の配列で必要な比較回数を、探索範囲の要素数の変化から求める"))
    recall(column, id="halving", texts=[HALVING])
    # 句の切れ目で改行する
    definition(column, id="worst", term="最悪の比較回数", rest=WORST.replace("までの", "までの\n"))
    column.text(id="shrink", text=parse(r"要素数は $\lfloor n / 2 \rfloor$ 以下になるので、次の式が成り立つ"))
    # 役割を指定しない equation() は、テーマの役割 equation（この例では 28 pt の主の色）を使用する
    column.equation(
        id="relation",
        indent=48,
        sources="knuth1998",
        expression=r"T(n) = T\left(\left\lfloor \frac{n}{2} \right\rfloor\right) + 1",
    )
    column.text(id="base", text=parse(r"$T(0) = 0$ から順に求めると次の式になる"))
    column.equation(id="solution", align="center", sources="cormen2022", expression=SOLUTION)
    takeaway(
        column,
        id="million",
        text=rf"要素数が $10^6$ でも、最悪の比較回数は ${MILLION.bit_length()}$ 回である",
    )


def growth_page(deck):
    slide = deck.slide(
        id="growth",
        title="比較回数：要素数に対する増加",
        notes="式から求めた最悪の比較回数を図にしました。線形探索は、先頭から順に探索値と比較する方法です。"
        "要素数が 64 のとき、線形探索は 64 回ですが、二分探索は 7 回です。"
        "図の値は式から計算したもので、測定結果ではありません。",
        seconds=45,
        # 軸名の役割 chart_label は、使用する場所を限った小さい文字の役割なので、このページで使用すると宣言する
        allow_roles=["chart_label"],
    )
    column = slide.stack(slide.content.inset(top=2), gap=8)
    column.text(
        id="purpose",
        text=parse(rf"式から求めた最悪の比較回数を、要素数 ${LARGEST}$ までの範囲で線形探索と比較する"),
    )
    column.text(
        id="linear",
        text=[Emphasis("線形探索"), *parse(r"は先頭から順に比較する方法で、最悪の比較回数は $n$ 回である")],
    )
    column.text(id="y_label", width=160, text="最悪の比較回数", role="chart_label", gap=2)
    scale = 0.75
    chart = column.image(
        id="chart",
        path="figures/comparisons.svg",
        width=FIGURE_SIZE[0] * scale,
        height=FIGURE_SIZE[1] * scale,
        vector=True,
        sources="figure_script",
        description="線形探索と二分探索の、要素数ごとの最悪の比較回数のグラフ",
        gap=2,
    )
    area = chart.area
    column.text(id="x_label", width=area.w, text=[Text("要素数 "), Math("n")], role="chart_label", align="center")
    # 線の名前と終わりの値を、線の終わりの右に添える
    # 図の余白に重なるのは意図したものなので、理由を付けて許容する
    for name, label, value in (
        ("linear_value", "線形探索 ", LARGEST),
        ("binary_value", "二分探索 ", binary_comparisons(LARGEST)),
    ):
        x, y = plot_point(LARGEST, value)
        placed = slide.text(
            id=name,
            area=Rect(area.x + x * scale + 8, area.y + y * scale - 13, 220, 26),
            text=[Text(label), Math(str(value)), Text(" 回")],
            role="note",
            valign="middle",
        )
        slide.allow_warning(
            "element_overlap",
            element=placed,
            related=chart,
            reason="線の名前と終わりの値を示すラベルを、図の右の余白に重ねている",
        )
    takeaway(column, id="difference", text=GROWTH)


def comparison_page(deck):
    slide = deck.slide(
        id="comparison",
        title="比較回数：線形探索との比較",
        notes="線形探索は並び順を問いませんが、最悪の場合は n 回比較します。"
        "二分探索は配列が昇順にソート済みである必要がありますが、比較回数は log2 n の切り捨てに 1 を加えた回数です。"
        "要素数が 100 万のとき、二分探索は 20 回で済みます。",
        seconds=40,
    )
    column = slide.stack(slide.content.inset(top=2), gap=24)
    column.text(id="purpose", text="二分探索を使用する条件と効果を、線形探索との比較で示す")
    column.table(
        id="methods",
        sources="cormen2022",
        headers=["", "線形探索", "二分探索"],
        rows=[
            ["前提", "並び順を問わない", "昇順にソート済み"],
            ["最悪の比較回数", Math("n"), Math(r"\lfloor \log_2 n \rfloor + 1")],
            [[Math("n = 10^6"), Text(" のとき")], Math("10^6"), Math(str(MILLION.bit_length()))],
        ],
        row_keys=["premise", "worst", "million"],
        column_keys=["item", "linear", "binary"],
        column_widths=[200, 224, 224],
        row_heights=[48, 60, 60, 60],
        align="center",
        valign="middle",
        padding_pt=8,
        line_color="line",
        header_style={"fill": "primary", "color": "FFFFFF", "bold": True},
        column_styles={"item": {"align": "left", "color": "item", "bold": True}},
        row_styles={"million": {"fill": "surface"}},
        # 数式だけのセルは役割 table_math（主の色）にする
        math_role="table_math",
    )
    takeaway(column, id="sorted", text=SORTED)


def cost_summary_page(deck):
    slide = deck.slide(
        id="cost_summary",
        title="比較回数：まとめ",
        notes="後半をまとめます。最悪の比較回数 T(n) は、要素数 n の探索範囲が空になるまでの比較回数の最大値です。"
        "T(n) は log2 n の切り捨てに 1 を加えた値です。"
        "要素数が 64 のとき、線形探索の 64 回に対して二分探索は 7 回です。"
        "配列がソート済みであれば、最悪の比較回数は要素数の対数で済みます。",
        seconds=30,
    )
    column = slide.stack(slide.content.inset(top=2), gap=10)
    column.text(id="purpose", text=parse(DOUBLING))
    item(column, id="worst_item", text="最悪の比較回数")
    recall(column, id="worst_recall", texts=["最悪の比較回数" + WORST])
    item(column, id="solution_item", text="式")
    column.equation(id="solution", align="center", expression=SOLUTION)
    item(column, id="growth_item", text="線形探索との比較")
    column.text(id="difference", text=parse(GROWTH))
    takeaway(column, id="sorted", text=SORTED)


def cost_chapter(deck):
    section_page(
        deck,
        id="cost",
        title="比較回数",
        notes="後半では、最悪の場合の比較回数を式で求め、線形探索と比較します。",
        seconds=10,
    )
    recurrence_page(deck)
    growth_page(deck)
    comparison_page(deck)
    cost_summary_page(deck)


# ---- 文献 ----


def closing(deck):
    slide = deck.slide(
        id="references",
        kind="references",
        title="参考文献",
        notes="二分探索と、その比較回数の考え方は、次の教科書で扱われています。",
        seconds=15,
    )
    # 項目は文献ファイルから作り、出典に文献キーを付ける
    slide.references(id="entries", keys=list(REFERENCES), gap_pt=24)


# 章ごとのページの識別子と、章を作る関数（ページの順）
CHAPTERS = (
    (("cover", "overview"), opening),
    (("idea", "branching", "trace", "invariant", "idea_summary"), idea_chapter),
    (("cost", "recurrence", "growth", "comparison", "cost_summary"), cost_chapter),
    (("references",), closing),
)


def build(context):
    deck = Deck(context)
    for slide_ids, make in CHAPTERS:
        # --slides で選んだページを含む章だけを作る（選択がなければすべて作る）
        if context.selected(*slide_ids):
            make(deck)
    return deck
