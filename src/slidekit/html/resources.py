"""素材を許可された範囲から集め、HTML と CSS の読み込み先を同梱先への相対 URL に直す。"""

from collections import defaultdict
from hashlib import sha256
from html import escape, unescape
from html.parser import HTMLParser
import posixpath
import re
from urllib.parse import unquote, urlsplit

import tinycss2
from tinycss2.serializer import serialize_string_value

_ATTRIBUTE = re.compile(r"""([^\s=/>]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+)))?""")
_VOID = set("area base br col embed hr img input link meta param source track wbr".split())


def _candidates(value):
    """srcset の URL と幅・倍率。URL 内のカンマ（data: など）を保つ。"""
    remaining = value.strip(" \t\r\n\f,")
    while remaining:
        url, *rest = remaining.split(None, 1)
        after = rest[0] if rest else ""
        if url.endswith(","):
            yield url.rstrip(","), ""
            remaining = after
        else:
            descriptor, _, remaining = after.partition(",")
            yield url, descriptor.strip()
        remaining = remaining.lstrip(" \t\r\n\f,")


class Resources:
    def __init__(self, project, files):
        self.project = project
        self.files = files
        self.checked = set()
        self.section = None
        self.section_assets = defaultdict(set)
        self.dependencies = defaultdict(set)

    def reference(self, url, base, output, report, *, stylesheet=False):
        url = url.strip()
        if not url or url.startswith("#") or url.lower().startswith("data:"):
            return url
        try:
            parts = urlsplit(url)
            if parts.scheme or parts.netloc or url.startswith(("//", "\\\\")):
                report("html_external_resource", f"外部の素材を読み込みます: {url}")
                return ""
            source = self.project.resolve_input(base / unquote(parts.path))
            root_number, root = next(
                (i, root) for i, root in enumerate(self.project.read_roots) if source.is_relative_to(root)
            )
            identity = f"{root_number}/{source.relative_to(root).as_posix()}"
            suffix = source.suffix.lower()
            name = "assets/" + sha256(identity.encode()).hexdigest()[:24] + suffix
            if output == "index.html":
                self.section_assets[self.section].add(name)
            else:
                self.dependencies[output].add(name)
            # 同じ CSS・SVG でも各参照元に診断を付ける。循環参照は同じ参照元で一度だけたどる。
            nested = stylesheet or suffix in (".css", ".svg", ".html", ".htm")
            visit = (source, report if nested else None)
            if visit not in self.checked:
                self.checked.add(visit)
                data = source.read_bytes()
                if stylesheet or suffix == ".css":
                    data = self.css(data.decode("utf-8-sig"), source.parent, name, report).encode()
                elif suffix in (".svg", ".html", ".htm"):
                    data = self.markup(data.decode("utf-8-sig"), source.parent, name, lambda _: report).encode()
                self.files[name] = data
            return (
                posixpath.relpath(name, posixpath.dirname(output) or ".")
                + ("?" + parts.query if parts.query else "")
                + ("#" + parts.fragment if parts.fragment else "")
            )
        except (OSError, ValueError) as error:
            report("html_missing_asset", f"素材を同梱できません: {url}（{error}）")
            return ""

    def css(self, source, base, output, report):
        def rewrite(tokens):
            importing = False
            for token in tokens:
                if token.type in ("whitespace", "comment"):
                    continue
                if token.type == "url" or (importing and token.type == "string"):
                    value = self.reference(token.value, base, output, report, stylesheet=importing)
                    quoted = '"' + serialize_string_value(value) + '"'
                    token.representation = quoted if token.type == "string" else "url(" + quoted + ")"
                elif token.type == "function" and token.lower_name == "url":
                    args = [part for part in token.arguments if part.type not in ("comment", "whitespace")]
                    if len(args) == 1 and args[0].type == "string":
                        value = self.reference(args[0].value, base, output, report, stylesheet=importing)
                        args[0].representation = '"' + serialize_string_value(value) + '"'
                else:
                    rewrite(getattr(token, "arguments", getattr(token, "content", ())))
                importing = token.type == "at-keyword" and token.lower_value == "import"

        tokens = tinycss2.parse_component_value_list(source)
        rewrite(tokens)
        return tinycss2.serialize(tokens)

    def markup(self, source, base, output, reporter):
        parser = _Rewrite(source, self, base, output, reporter)
        parser.feed(source)
        parser.close()
        parts = []
        previous = 0
        for start, end, value in parser.edits:
            parts.extend((source[previous:start], value))
            previous = end
        return "".join([*parts, source[previous:]])


class _Rewrite(HTMLParser):
    """URL の値だけを置換し、直接記述した SVG の大文字・小文字やスクリプトを保つ。"""

    def __init__(self, source, resources, base, output, reporter):
        super().__init__(convert_charrefs=False)
        self.resources, self.base, self.output, self.reporter = resources, base, output, reporter
        self.edits = []
        self.stack = []
        self.lines = [0, *(match.end() for match in re.finditer("\n", source))]

    def source_offset(self):
        line, col = self.getpos()
        return self.lines[line - 1] + col

    def start(self, tag, attrs, closed):
        info = dict(attrs)
        identifier = info.get("id") or (self.stack[-1][1] if self.stack else None)
        report = self.reporter(identifier)
        raw = self.get_starttag_text()
        for match in list(_ATTRIBUTE.finditer(raw[1:-1]))[1:]:
            name = match[1].lower()
            value = unescape(next((part for part in match.groups()[1:] if part is not None), ""))
            if tag in ("a", "area") and name in ("href", "xlink:href"):
                # 外部へのリンクは読者が選ぶまで読み込まない。ローカル文書へのリンクは素材として同梱する。
                if value.startswith(("#", "//")) or re.match(r"^[a-zA-Z][a-zA-Z0-9+.-]*:", value):
                    continue
            resource = (
                name in ("src", "poster") or (tag == "object" and name == "data") or name in ("href", "xlink:href")
            )
            if resource:
                changed = self.resources.reference(
                    value,
                    self.base,
                    self.output,
                    report,
                    stylesheet=tag == "link" and "stylesheet" in (info.get("rel") or "").lower().split(),
                )
            elif name == "style" or (name in ("fill", "stroke", "filter", "mask", "clip-path") and "url(" in value):
                changed = self.resources.css(value, self.base, self.output, report)
            elif name in ("srcset", "imagesrcset"):
                changed = ", ".join(
                    self.resources.reference(url, self.base, self.output, report) + (" " + size if size else "")
                    for url, size in _candidates(value)
                )
            else:
                continue
            if changed != value:
                start = self.source_offset() + 1 + match.start()
                self.edits.append(
                    (start, self.source_offset() + 1 + match.end(), f'{match[1]}="{escape(changed, quote=True)}"')
                )
        if not closed and tag not in _VOID:
            self.stack.append((tag, identifier))

    def handle_starttag(self, tag, attrs):
        self.start(tag, attrs, False)

    def handle_startendtag(self, tag, attrs):
        self.start(tag, attrs, True)

    def handle_endtag(self, tag):
        for index in range(len(self.stack) - 1, -1, -1):
            if self.stack[index][0] == tag:
                del self.stack[index:]
                break

    def handle_data(self, data):
        if self.stack and self.stack[-1][0] == "style":
            value = self.resources.css(data, self.base, self.output, self.reporter(self.stack[-1][1]))
            if value != data:
                self.edits.append((self.source_offset(), self.source_offset() + len(data), value))
