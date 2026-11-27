"""HTML の要素と、資料側の部品にも使える作成関数。"""

from contextlib import contextmanager
from contextvars import ContextVar
from collections.abc import Iterable, Mapping
from dataclasses import dataclass, field
from functools import wraps
from html import escape
from html.parser import HTMLParser
import json
from math import isfinite
from pathlib import Path
import sys

from lxml import etree, html as dom

from ..errors import InputError
from ..fragments import Emphasis, Math, Text
from ..math.syntax import MathSyntaxError
from ..model import _identifier
from ..styles import COLOR_NAME
from .mathml import mathml

# 資料コードの実行中だけ使う。入れ子の f 文字列でも元の部品の作成位置を保つ。
_context = ContextVar("slidekit_html_context", default=None)


@dataclass
class Authoring:
    project: object
    embedded: list = field(default_factory=list)


@contextmanager
def constructing(project):
    parent = _context.get()
    if parent is not None and parent.project is project:
        yield
        return
    token = _context.set(Authoring(project))
    try:
        yield
    finally:
        _context.reset(token)


def caller():
    frame = sys._getframe(1)
    while frame.f_back and frame.f_globals.get("__name__", "").startswith("slidekit.html"):
        frame = frame.f_back
    return Path(frame.f_code.co_filename), frame.f_lineno


@dataclass(frozen=True)
class Element:
    markup: str
    location: tuple[Path, int]
    id: str | None

    # 元の文字列内のタグの位置、識別子、編集元。HTML には書き込まない。
    origins: tuple = field(default=(), repr=False, compare=False)

    def __str__(self):
        context = _context.get()
        if context is not None and self.origins:
            context.embedded.append(self)
        return self.markup


class _Ids(HTMLParser):
    def __init__(self, source):
        super().__init__()
        self.lines = [0]
        self.lines.extend(index + 1 for index, char in enumerate(source) if char == "\n")
        self.tags = []
        self.feed(source)
        self.close()

    def handle_starttag(self, tag, attrs):
        identifier = dict(attrs).get("id")
        if identifier is not None:
            row, col = self.getpos()
            self.tags.append((self.lines[row - 1] + col, identifier))


def html(text):
    if not isinstance(text, str):
        raise InputError("html() の引数は文字列にしてください")
    location = caller()
    try:
        root = dom.fragment_fromstring(text, create_parent="div")
        first = next(iter(root), None)
        identifier = first.get("id") if first is not None else None
        tags = _Ids(text).tags
    except (ValueError, AssertionError, etree.LxmlError):
        tags, identifier = [], None
    context = _context.get()
    nested = {}
    if context is not None:
        # f 文字列で挿入された部品の編集元を、同じ id の何個目かまで区別する。
        remaining = []
        cursor = 0
        for child in context.embedded:
            start = text.find(child.markup, cursor)
            if start < 0:
                remaining.append(child)
            else:
                cursor = start + len(child.markup)
                for pos, key, origin in child.origins:
                    nested[start + pos, key] = origin
        context.embedded = remaining
    origins = tuple((pos, key, nested.get((pos, key), location)) for pos, key in tags)
    return Element(text, location, identifier, origins)


def attr(value):
    return escape(str(value), quote=True)


def component(function):
    """HTML 文字列を組み立てる関数に、編集元の記録と入力エラーの収集を加える。"""

    @wraps(function)
    def create(*args, **kwargs):
        try:
            if "id" in kwargs:
                _identifier(kwargs["id"])
            return html(function(*args, **kwargs))
        except (InputError, MathSyntaxError) as error:
            context = _context.get()
            if context is None or not context.project.collect_errors:
                raise
            # 生成を続け、配置されたページ・要素の位置で診断する。
            identifier = f' id="{attr(kwargs["id"])}"' if "id" in kwargs else ""
            return html(f'<span{identifier} data-sk-error="{attr(error.code)}" data-sk-message="{attr(error)}"></span>')

    return create


@component
def math(expression, display=False):
    if not isinstance(expression, str):
        raise InputError("数式は文字列で指定してください", code="math_syntax_error")
    context = _context.get()
    functions = context.project.config.get("math", {}).get("functions", ()) if context else ()
    return mathml(expression, display, functions)


def _inline(value):
    if isinstance(value, Element):
        return str(value)
    if isinstance(value, str):
        return escape(value)
    if isinstance(value, (list, tuple)):
        return "".join(map(_inline, value))
    if isinstance(value, (Text, Emphasis, Math)):
        content = str(math(value.text)) if isinstance(value, Math) else escape(value.text)
        if value.bold or (value.bold is None and (isinstance(value, Emphasis) or getattr(value, "emphasis", False))):
            content = f"<strong>{content}</strong>"
        if getattr(value, "superscript", False):
            content = f"<sup>{content}</sup>"
        if getattr(value, "underline", False):
            content = f"<u>{content}</u>"
        declarations = []
        if value.color:
            if not COLOR_NAME.fullmatch(value.color):
                raise InputError("色はテーマの色名で指定してください", code="invalid_fragment")
            declarations.append(f"color:var(--sk-color-{value.color})")
        if value.size_pt is not None:
            declarations.append(f"font-size:{value.size_pt:g}pt")
        if declarations:
            content = f'<span style="{";".join(declarations)}">{content}</span>'
        if getattr(value, "link", None):
            content = f'<a href="{attr(value.link)}">{content}</a>'
        return content
    raise InputError("本文には文字列、断片、HTML の要素を指定してください", code="invalid_fragment")


def _sources(sources):
    if not sources:
        return ""
    if not isinstance(sources, (list, tuple)):
        sources = [sources]
    if any(not isinstance(source, (str, dict)) for source in sources):
        raise InputError("出典には元資料の識別子か文献キーを指定してください", code="source_missing")
    return f' data-sk-sources="{attr(json.dumps(sources, ensure_ascii=False, sort_keys=True))}"'


def _sequence(values, name):
    if isinstance(values, (str, bytes, Mapping)) or not isinstance(values, Iterable):
        raise InputError(f"{name} は列で指定してください")
    return tuple(values)


@component
def text(*, id, text, sources=()):
    return f'<p id="{attr(id)}"{_sources(sources)}>{_inline(text)}</p>'


@component
def note(*, id, text):
    return f'<aside id="{attr(id)}">{_inline(text)}</aside>'


@component
def item_list(*, id, items, ordered=False):
    items = _sequence(items, "項目")
    tag = "ol" if ordered else "ul"
    return f'<{tag} id="{attr(id)}">' + "".join(f"<li>{_inline(item)}</li>" for item in items) + f"</{tag}>"


@component
def equation(*, id, expression):
    return f'<div id="{attr(id)}">{math(expression, display=True)}</div>'


@component
def table(*, id, headers, rows):
    headers = _sequence(headers, "列の見出し")
    if not headers:
        raise InputError("列の見出しを 1 つ以上指定してください")

    def row(tag, values):
        return "<tr>" + "".join(f"<{tag}>{_inline(cell)}</{tag}>" for cell in values) + "</tr>"

    body = []
    for values in _sequence(rows, "表の行"):
        values = _sequence(values, "行のセル")
        if len(values) != len(headers):
            raise InputError("表の各行のセル数を見出しの数にそろえてください")
        body.append(row("td", values))
    return f'<table id="{attr(id)}"><thead>{row("th", headers)}</thead><tbody>{"".join(body)}</tbody></table>'


@component
def code(*, id, text, line_numbers=True, highlight=()):
    if not isinstance(text, str) or not isinstance(line_numbers, bool):
        raise InputError("コードは文字列、行番号の有無は真偽値で指定してください")
    lines = text.splitlines()
    selected = _sequence(highlight, "強調する行")
    if any(type(n) is not int or not 1 <= n <= len(lines) for n in selected):
        raise InputError("強調する行はコードの行番号で指定してください")
    body = []
    for n, line in enumerate(lines, 1):
        number = f'<span aria-hidden="true" class="sk-line-number">{n} </span>' if line_numbers else ""
        value = f"<mark>{escape(line)}</mark>" if n in selected else escape(line)
        body.append(number + value)
    return f'<pre id="{attr(id)}"><code>' + "\n".join(body) + "</code></pre>"


@component
def image(*, id, path, alt=None):
    alternative = f' alt="{attr(alt)}"' if alt is not None else ""
    return f'<img id="{attr(id)}" src="{attr(path)}"{alternative}>'


@component
def columns(*, id, elements, ratios=None):
    values = _sequence(elements, "列の要素")
    ratios = (1,) * len(values) if ratios is None else _sequence(ratios, "列の比率")
    if (
        not values
        or len(ratios) != len(values)
        or any(isinstance(n, bool) or not isinstance(n, (int, float)) or not isfinite(n) or n <= 0 for n in ratios)
    ):
        raise InputError("列ごとに正の有限の比率を指定してください")
    tracks = " ".join(f"minmax(0,{n:g}fr)" for n in ratios)
    return (
        f'<div class="sk-columns" id="{attr(id)}" style="grid-template-columns:{tracks}">'
        + "".join(f"<div>{_inline(value)}</div>" for value in values)
        + "</div>"
    )
