"""slidekit の数式の構文木を MathML に変換する。"""

from html import escape
from unicodedata import lookup, name

from ..math import syntax


def _row(nodes):
    return "<mrow>" + "".join(_node(node) for node in nodes) + "</mrow>"


def _scripts(base, low, high, *, limits=False):
    if low is None and high is None:
        return base
    lower, upper = ("under", "over") if limits else ("sub", "sup")
    tag = "m" + (lower if low is not None else "") + (upper if high is not None else "")
    return f"<{tag}>{base}" + "".join(_row(part) for part in (low, high) if part is not None) + f"</{tag}>"


def _styled(char, style, variant):
    # MathML Core の数式用の異体字は Unicode の数学用英数字で表す。
    if not variant and style == "upright":
        return char
    if char == "h" and style == "italic" and not variant:
        return "ℎ"
    family = variant or ""
    modifiers = " ".join(filter(None, (family, style.replace("-", " ") if style != "upright" else ""))).upper()
    letter = name(char, "").replace("LATIN ", "").replace("GREEK ", "").replace("LETTER ", "")
    for form in ("MATHEMATICAL " + modifiers, modifiers.replace("FRAKTUR", "BLACK-LETTER")):
        try:
            return lookup(f"{form} {letter}")
        except KeyError:
            pass
    return char


def _node(node):
    match node:
        case syntax.Run(text, style, variant, kind):
            tag = "mn" if text[:1].isdigit() else "mi" if text.isalpha() else "mo"
            value = escape("".join(_styled(c, style, variant) for c in text))
            attr = ' mathvariant="normal"' if tag == "mi" and style == "upright" else ""
            return f"<{tag}{attr}>{value}</{tag}>"
        case syntax.Text(text):
            return f"<mtext>{escape(text)}</mtext>"
        case syntax.Space(_, em):
            return f'<mspace width="{em:g}em"></mspace>'
        case syntax.Fenced(opening, closing, parts, stretchy, separator):

            def fence(value):
                return f'<mo stretchy="{str(stretchy).lower()}">{escape(value)}</mo>' if value else ""

            return "<mrow>" + fence(opening) + fence(separator).join(map(_row, parts)) + fence(closing) + "</mrow>"
        case syntax.Fraction(top, bottom, "lin"):
            return f"<mrow>{_row(top)}<mo>/</mo>{_row(bottom)}</mrow>"
        case syntax.Fraction(top, bottom, kind):
            attr = ' linethickness="0"' if kind == "noBar" else ""
            return f"<mfrac{attr}>{_row(top)}{_row(bottom)}</mfrac>"
        case syntax.Radical(degree, body):
            return f"<mroot>{_row(body)}{_row(degree)}</mroot>" if degree else f"<msqrt>{_row(body)}</msqrt>"
        case syntax.Scripts(base, sub, sup):
            return _scripts(_row(base), sub, sup)
        case syntax.Limits(base, over, under):
            return _scripts(_row(base), under, over, limits=True)
        case syntax.Nary(char, sub, sup, body, limits):
            op = _scripts(f'<mo largeop="true">{escape(char)}</mo>', sub, sup, limits=limits == "undOvr")
            return f"<mrow>{op}{_row(body)}</mrow>"
        case syntax.Function(function, body):
            return f"<mrow>{_row(function)}<mo>&#x2061;</mo>{_row(body)}</mrow>"
        case syntax.Accent(char, body):
            return f'<mover accent="true">{_row(body)}<mo>{escape(char)}</mo></mover>'
        case syntax.Bar(body, position):
            tag = "mover" if position == "top" else "munder"
            return f"<{tag}>{_row(body)}<mo>‾</mo></{tag}>"
    raise TypeError(f"未対応の数式の節点です: {node!r}")


def mathml(expression, display, functions):
    attr = ' display="block"' if display else ""
    return f'<math xmlns="http://www.w3.org/1998/Math/MathML"{attr}>{_row(syntax.parse(expression, functions))}</math>'
