"""テーマの色で SVG を作る部品。座標と寸法は SVG の利用者単位。"""

from dataclasses import dataclass, field
from collections.abc import Mapping
from html import escape
from math import atan2, cos, isfinite, sin

from ..errors import InputError
from ..styles import COLOR_NAME
from .components import Element, component, html


def _number(value):
    if not isinstance(value, (int, float)) or isinstance(value, bool) or not isfinite(value):
        raise InputError("図の寸法と座標は有限の数で指定してください")
    return f"{value:g}"


def _color(name):
    if not isinstance(name, str) or not COLOR_NAME.fullmatch(name):
        raise InputError("図の色はテーマの色名で指定してください")
    return f"var(--sk-color-{name})"


class SVG:
    def __init__(self, *, width, height, alt):
        self.width = _number(width)
        self.height = _number(height)
        if width <= 0 or height <= 0:
            raise InputError("図の幅と高さは正の数で指定してください")
        self.alt = alt
        self.shapes = []

    def rect(self, x, y, width, height, *, fill="surface", stroke="line"):
        self.shapes.append(
            f'<rect x="{_number(x)}" y="{_number(y)}" width="{_number(width)}" height="{_number(height)}" fill="{_color(fill)}" stroke="{_color(stroke)}"/>'
        )

    def circle(self, x, y, radius, *, fill="surface", stroke="line"):
        self.shapes.append(
            f'<circle cx="{_number(x)}" cy="{_number(y)}" r="{_number(radius)}" fill="{_color(fill)}" stroke="{_color(stroke)}"/>'
        )

    def line(self, x1, y1, x2, y2, *, color="line"):
        self.shapes.append(
            f'<line x1="{_number(x1)}" y1="{_number(y1)}" x2="{_number(x2)}" y2="{_number(y2)}" stroke="{_color(color)}"/>'
        )

    def arrow(self, x1, y1, x2, y2, *, color="primary"):
        self.line(x1, y1, x2, y2, color=color)
        direction = atan2(y2 - y1, x2 - x1)
        for offset in (-0.5, 0.5):
            self.line(x2 - 8 * cos(direction + offset), y2 - 8 * sin(direction + offset), x2, y2, color=color)

    def label(self, x, y, text, *, color="text"):
        self.shapes.append(
            f'<text x="{_number(x)}" y="{_number(y)}" fill="{_color(color)}" text-anchor="middle" dominant-baseline="central">{escape(str(text))}</text>'
        )

    def element(self, *, id=None):
        name = f' id="{escape(str(id), quote=True)}"' if id is not None else ""
        return html(
            f'<svg{name} xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {self.width} {self.height}" width="{self.width}" height="{self.height}" role="img" aria-label="{escape(str(self.alt), quote=True)}">{"".join(self.shapes)}</svg>'
        )


def _state_group(id, elements, mode):
    elements = tuple(elements)
    if not elements or mode not in ("switch", "row"):
        raise InputError("状態を 1 つ以上指定し、mode は switch または row にしてください")
    items = "".join(
        f'<div data-sk-state="{i}">{value if isinstance(value, Element) else escape(str(value))}</div>'
        for i, value in enumerate(elements)
    )
    return f'<div id="{escape(str(id))}" class="sk-states" data-sk-mode="{mode}">{items}</div>'


@component
def states(*, id, elements, mode="switch"):
    return _state_group(id, elements, mode)


@dataclass(frozen=True)
class ArrayState:
    range: tuple[int, int] | None = None
    marks: dict[str, int] = field(default_factory=dict)


def _array(values, state, alt):
    if not isinstance(state, ArrayState) or not isinstance(state.marks, Mapping):
        raise InputError("配列の状態は ArrayState で、印は名前と位置の対応で指定してください")
    bounds = state.range if state.range is not None else (0, len(values))
    if not isinstance(bounds, (list, tuple)) or len(bounds) != 2 or any(type(i) is not int for i in bounds):
        raise InputError("配列の範囲には先頭と末尾の整数を指定してください")
    left, right = bounds
    if not (0 <= left <= right <= len(values)) or any(
        not isinstance(name, str) or type(i) is not int or not 0 <= i <= len(values) for name, i in state.marks.items()
    ):
        raise InputError("配列の範囲と印の位置を確かめてください")
    if alt is None:
        marks = "、".join(f"{name} は {index}" for name, index in state.marks.items())
        alt = f"配列 [{', '.join(map(str, values))}]、範囲 [{left}, {right})" + (f"、印 {marks}" if marks else "")
    svg = SVG(width=max(1, len(values) + 1) * 48, height=76, alt=alt)
    for i, value in enumerate(values):
        active = left <= i < right
        svg.rect(i * 48 + 1, 2, 46, 36, fill="primary" if active else "background")
        svg.label(i * 48 + 24, 20, value, color="background" if active else "text")
    for i in sorted(set(state.marks.values())):
        svg.label(i * 48 + 24, 56, ", ".join(k for k, v in state.marks.items() if v == i), color="primary")
    return svg


@component
def array(*, id, values, states=(), mode="switch", alt=None):
    if not states:
        return str(_array(values, ArrayState(), alt).element(id=id))
    return _state_group(id, [_array(values, state, alt).element() for state in states], mode)


@component
def board(*, id, rows, alt=None):
    if not rows or not rows[0] or any(len(row) != len(rows[0]) for row in rows):
        raise InputError("盤面の行と列をそろえてください")
    if alt is None:
        alt = f"{len(rows)} 行 {len(rows[0])} 列の盤面"
    svg = SVG(width=len(rows[0]) * 48 + 2, height=len(rows) * 40 + 2, alt=alt)
    for y, row in enumerate(rows):
        for x, value in enumerate(row):
            svg.rect(x * 48 + 1, y * 40 + 1, 48, 40)
            svg.label(x * 48 + 25, y * 40 + 21, value)
    return str(svg.element(id=id))


@component
def graph(*, id, positions, edges, alt=None):
    if not positions:
        raise InputError("グラフには頂点が必要です")
    edges = list(edges)
    if alt is None:
        alt = (
            "頂点 " + "、".join(map(str, positions)) + "。辺 " + ("、".join(f"{a} と {b}" for a, b in edges) or "なし")
        )
    xs, ys = zip(*positions.values())
    svg = SVG(width=max(xs) - min(xs) + 64, height=max(ys) - min(ys) + 64, alt=alt)
    points = {v: (x - min(xs) + 32, y - min(ys) + 32) for v, (x, y) in positions.items()}
    for a, b in edges:
        if a not in points or b not in points:
            raise InputError("辺の端点に未定義の頂点があります")
        svg.line(*points[a], *points[b])
    for v, (x, y) in points.items():
        svg.circle(x, y, 24)
        svg.label(x, y, v)
    return str(svg.element(id=id))


@component
def tree(*, id, root, children, alt=None):
    positions, edges = {}, []
    level = [root]
    depth = 0
    while level:
        following = []
        for index, node in enumerate(level):
            if node in positions:
                raise InputError("木の頂点に循環または複数の親があります")
            positions[node] = ((index - (len(level) - 1) / 2) * 88, depth * 72)
            for child in children.get(node, ()):
                following.append(child)
                edges.append((node, child))
        level, depth = following, depth + 1
    if set(children) - positions.keys():
        raise InputError("根から到達できない頂点があります")
    if alt is None:
        alt = (
            f"根 {root} の木。頂点 "
            + "、".join(map(str, positions))
            + "。親子 "
            + ("、".join(f"{a} から {b}" for a, b in edges) or "なし")
        )
    return str(graph(id=id, positions=positions, edges=edges, alt=alt))
