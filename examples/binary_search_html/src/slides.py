"""昇順の配列から挿入位置を求める二分探索"""

from html import escape
from inspect import getsource

from slidekit.html import Document, component, figures, html

VALUES = (2, 3, 5, 7, 11, 13, 17, 19)
TARGET = 13
STEPS = ("中央の値と探索値を比較する", "比較結果に応じて範囲の端を更新する")


def insertion_point(a, x, comparisons):
    lo, hi = 0, len(a)
    while lo < hi:
        m = (lo + hi) // 2
        comparisons.append((lo, hi, m))
        if a[m] < x:
            lo = m + 1
        else:
            hi = m
    return lo


@component
def definition(*, id, term, meaning):
    return f'<p id="{id}" class="definition"><strong>{escape(term)}</strong>は{escape(meaning)}</p>'


@component
def steps_box(*, id, steps, start=1):
    items = "".join(f"<li>{escape(step)}</li>" for step in steps)
    return f'<div id="{id}" class="steps"><ol start="{start}">{items}</ol></div>'


@component
def recall(*, id, lines):
    paragraphs = "".join(f"<p>{escape(line)}</p>" for line in lines)
    return f'<div id="{id}" class="recall">{paragraphs}</div>'


@component
def takeaway(*, id, text):
    return f'<p id="{id}" class="takeaway">{escape(text)}</p>'


@component
def item_label(*, id, text):
    return f'<h3 id="{id}" class="item">{escape(text)}</h3>'


def comparison_state(lo, hi, m):
    return figures.ArrayState(range=(lo, hi), marks={f"m = {m}": m})


def widths_figure(widths):
    groups = []
    for i, width in enumerate(widths):
        y = 18 + i * 34
        length = width * 32
        label = f"比較 {i} 回後" if i else "比較前"
        groups.append(
            f'<text x="0" y="{y}">{label}</text>'
            f'<rect x="112" y="{y-12}" width="{length}" height="12" fill="var(--sk-color-primary)"/>'
            f'<text x="{124+length}" y="{y}">{width} 個</text>'
        )
    alt = "比較対象の個数は " + "、".join(map(str, widths)) + " の順に減少"
    return html(
        f'<svg id="widths" width="{180+max(widths)*32}" height="{len(widths)*34}" '
        f'role="img" aria-label="{alt}">{"".join(groups)}</svg>'
    )


def build(context):
    doc = Document(context)
    doc.add_css("search.css")
    comparisons = []
    answer = insertion_point(VALUES, TARGET, comparisons)
    lo, hi, m = comparisons[0]
    end = figures.ArrayState(range=(answer, answer), marks={f"位置 {answer}": answer})
    inputs = f"配列 a は [{', '.join(map(str, VALUES))}] で、探索値 x は {TARGET} である"
    position = "探索値以上の最初の値の添字で、該当する値がなければ配列の長さである"
    bounds = "比較範囲 [lo, hi) は左端 lo を含み、右端 hi を含まない"
    middle = "m は中央の添字で、a[m] はその位置の値である"
    widths = [right - left for left, right, _ in comparisons] + [0]

    overview = doc.section(id="method", title="挿入位置と二分探索")
    overview.text(
        id="objective",
        text="昇順の配列に値を追加するために、同じ値があればその先頭に挿入する位置を求める",
        sources=["python-bisect"],
    )
    overview.text(id="indices", text="配列 a の添字は 0 から始まり、挿入する値を探索値 x とする")
    overview.add(definition(id="position", term="挿入位置", meaning=position))
    overview.text(id="bisection", text="二分探索では配列全体から始め、比較する値がなくなるまで次の手順を繰り返す")
    overview.add(steps_box(id="plan", steps=STEPS))
    overview.add(item_label(id="example-label", text=f"探索値 {TARGET} の挿入位置"))
    overview.add(figures.array(id="overview-array", values=VALUES, states=[end], mode="row"))
    overview.add(
        takeaway(
            id="overview-result",
            text=f"中央で範囲を二分するため、この配列の挿入位置 {answer} を {len(comparisons)} 回の比較で求めることができる",
        )
    )

    midpoint = doc.section(id="midpoint", title="中央の値と探索値の比較")
    midpoint.text(id="mid-objective", text="比較範囲を二分するために、中央の値を選ぶ", sources=["cpython-bisect"])
    midpoint.add(steps_box(id="compare-step", steps=STEPS[:1]))
    midpoint.add(recall(id="mid-input", lines=[inputs, "添字は 0 から始まる"]))
    midpoint.add(
        definition(id="range", term="比較範囲", meaning="左端 lo 以上、右端 hi 未満の添字の範囲 [lo, hi) である")
    )
    midpoint.text(id="rounding", text="中央の添字 m は両端の平均の小数点以下を切り捨てて求める")
    midpoint.equation(id="formula", expression=r"m = \left\lfloor \frac{\mathrm{lo}+\mathrm{hi}}{2} \right\rfloor")
    midpoint.add(figures.array(id="mid-array", values=VALUES, states=[comparison_state(lo, hi, m)], mode="row"))
    midpoint.add(
        takeaway(
            id="mid-result",
            text=f"最初の両端は {lo} と {hi} なので、添字 {m} の値 {VALUES[m]} を探索値 {TARGET} と比較する",
        )
    )

    update = doc.section(id="update", title="比較結果に応じた範囲の更新")
    update.text(
        id="update-objective",
        text="挿入位置を求めるために、比較結果から次に調べる範囲を定める",
        sources=["cpython-bisect"],
    )
    update.add(steps_box(id="update-step", steps=STEPS[1:], start=2))
    update.add(recall(id="update-input", lines=[inputs, bounds, middle]))
    update.add(item_label(id="smaller", text="中央の値が探索値より小さい場合"))
    update.text(id="left", text="配列は昇順なので添字 m までの値はすべて x より小さく、左端を m + 1 に移すことができる")
    smaller = next((mid for _, _, mid in comparisons if VALUES[mid] < TARGET), None)
    if smaller is not None:
        update.text(
            id="left-example", text=f"{VALUES[smaller]} < {TARGET} なので左端は {smaller} + 1 = {smaller + 1} になる"
        )
    update.add(item_label(id="larger", text="中央の値が探索値以上の場合"))
    update.text(id="right", text="添字 m 以降の値はすべて x 以上なので、右端を m に移しても挿入位置は残る")
    at_least = next((mid for _, _, mid in reversed(comparisons) if VALUES[mid] >= TARGET), None)
    if at_least is not None:
        relation = "=" if VALUES[at_least] == TARGET else ">"
        update.text(id="right-example", text=f"{VALUES[at_least]} {relation} {TARGET} なので右端は {at_least} になる")
    update.add(
        takeaway(id="update-result", text="探索値と等しい場合も右端を中央に移すため、同じ値が続いても先頭の位置が残る")
    )

    trace = doc.section(id="trace", title="探索値の挿入位置が定まるまでの比較")
    trace.text(
        id="trace-objective",
        text=f"探索値 {TARGET} の挿入位置を、両端が一致するまでの比較から求める",
        sources=["cpython-bisect"],
    )
    trace.add(recall(id="trace-input", lines=[inputs, "挿入位置は" + position, bounds, middle]))
    trace.add(figures.array(id="steps", values=VALUES, states=[comparison_state(*row) for row in comparisons] + [end]))
    trace.table(
        id="comparisons",
        headers=["比較", "比較前の範囲", "中央の添字 m", "中央の値と探索値", "比較後の範囲"],
        rows=[
            [
                str(i),
                f"[{left}, {right})",
                str(mid),
                f"{VALUES[mid]} {'<' if VALUES[mid] < TARGET else '≥'} {TARGET}",
                f"[{next_left}, {next_right})",
            ]
            for i, ((left, right, mid), (next_left, next_right)) in enumerate(
                zip(comparisons, [(l, r) for l, r, _ in comparisons[1:]] + [(answer, answer)]), 1
            )
        ],
    )
    trace.add(
        takeaway(
            id="trace-result",
            text=f"{len(comparisons)} 回目の比較で両端が {answer} に一致するため、{TARGET} の挿入位置は {answer} である",
        )
    )

    cost = doc.section(id="cost", title="比較対象の個数と比較回数")
    cost.text(
        id="cost-objective",
        text="比較対象の個数の減り方から、配列の長さと比較回数の関係を求める",
        sources=["python-bisect", "cpython-bisect"],
    )
    cost.add(
        recall(id="cost-input", lines=[inputs, "中央の値を比較するたびに、中央の左右のどちらかが次の比較範囲になる"])
    )
    cost.add(item_label(id="count-label", text=f"探索値 {TARGET} に対する比較対象の個数"))
    cost.add(widths_figure(widths))
    cost.text(
        id="halving",
        text=f"長さ {len(VALUES)} の配列では、探索値が変化しても比較回数は高々 {len(VALUES).bit_length()} 回である",
    )
    cost.add(
        takeaway(
            id="cost-result",
            text="比較対象が毎回半分以下になるため、最悪の場合でも比較回数は配列の長さに対して対数的に増える",
        )
    )

    implementation = doc.section(id="implementation", title="挿入位置を返す Python 関数")
    implementation.text(
        id="code-objective",
        text="昇順の配列から挿入位置を求め、各比較の直前の状態を記録する",
        sources=["python-bisect", "cpython-bisect"],
    )
    implementation.add(
        recall(id="code-input", lines=["a は昇順の配列で、x は探索値である", "挿入位置は" + position, bounds, middle])
    )
    implementation.text(
        id="history", text="comparisons は空のリストで、各比較の左端、右端、中央の添字をこの順で記録する"
    )
    implementation.code(id="algorithm", text=getsource(insertion_point).rstrip())
    implementation.add(item_label(id="sources-label", text="参考文献"))
    implementation.references(
        id="bibliography", formatter=lambda ref: f"{', '.join(ref.authors)}, {ref.fields['title']}"
    )
    implementation.add(
        takeaway(id="code-result", text="両端が一致すると比較範囲が空になるため、関数は左端 lo を挿入位置として返す")
    )
    return doc
