"""資料をメモリー上で生成し、完成物と同じ HTML の構造と参照を検査する。"""

from collections import Counter, defaultdict
from collections.abc import Mapping
from dataclasses import dataclass
from functools import partial
from html import escape
from pathlib import Path
from urllib.parse import quote, unquote

from lxml import etree, html as dom

from ..errors import InputError
from ..model import _identifier
from ..validators import _check_writing, make_diagnostic
from . import fonts
from .document import sources_of
from .resources import Resources

_PACKAGE = Path(__file__).parent
_BLOCK = set("p div aside li td th pre figcaption h1 h2 h3 h4 h5 h6 section header text".split())


@dataclass
class GeneratedHTML(Mapping):
    files: dict[str, bytes]
    locations: dict[str, dict]
    issues: list[dict]
    sections: dict[str, str]
    section_assets: dict
    dependencies: dict

    def __getitem__(self, key):
        return self.files[key]

    def __iter__(self):
        return iter(self.files)

    def __len__(self):
        return len(self.files)


def _location(value, project):
    path, line = value
    name = path.relative_to(project.root) if path.is_relative_to(project.root) else path
    return {"relative_path": name.as_posix(), "line": line}


def _theme_css(theme):
    settings = theme["html"]
    colors = dict(theme["colors"])
    if settings["color_scheme"] == "dark":
        colors.update(settings["dark_colors"])
    values = {f"color-{name}": f"#{value}" for name, value in colors.items()}
    values.update(
        {
            "width": f'{settings["width_px"]}px',
            "font-size": f'{settings["font_size_px"]}px',
            "min-font-size": f'{settings["min_font_size_px"]}px',
            "line-height": settings["line_height"],
        }
    )
    values.update({f"font-{family}": fonts.stack(settings, family) for family in ("body", "code", "math")})
    from .browser import MARGIN, PANEL_OUTSET, page_height, page_size

    width, height = page_size(settings)
    values["page-height"] = f"{page_height(settings)}px"
    # 用紙の幅と余白。内容の高さに伸ばしたページの用紙の大きさを、capture.js がこの値から決める
    values["sheet-width"] = f"{width}px"
    values["sheet-margin"] = f"{MARGIN - PANEL_OUTSET}px"
    # ページの枠は本文の幅の外側に PANEL_OUTSET だけ広がる。用紙は、枠の周囲に同じ幅の余白を取った大きさにする。
    page = f"@page{{size:{width}px {height}px;margin:{MARGIN - PANEL_OUTSET}px;}}\n"
    scheme = f"color-scheme:{settings['color_scheme']};"
    return page + ":root{" + scheme + "".join(f"--sk-{key}:{value};" for key, value in sorted(values.items())) + "}\n"


def _accessible(node, identifiers):
    if any(a.get("aria-hidden", "").lower() == "true" for a in (node, *node.iterancestors())):
        return True
    if node.get("aria-label", "").strip() or any(key in identifiers for key in node.get("aria-labelledby", "").split()):
        return True
    if node.tag == "img":
        return "alt" in node.attrib
    if node.tag == "svg":
        return bool(node.xpath("./title[normalize-space()]"))
    return bool(node.xpath("./figcaption[normalize-space()]|.//img[@alt]|.//svg[@aria-label or title]"))


def _page(document, resources, locations, occurrences, sections, report):
    project = document.project
    metadata = project.config["metadata"]

    def include(path, source, stylesheet):
        return resources.reference(
            str(path),
            project.root,
            "index.html",
            partial(report, position=_location(source, project)),
            stylesheet=stylesheet,
        )

    head = [
        '<meta charset="utf-8">',
        f'<title>{escape(metadata["title"])}</title>',
        f'<meta name="author" content="{escape(metadata["author"])}">',
        '<link rel="stylesheet" href="assets/slidekit.css">',
    ]
    for path, source in document.stylesheets:
        head.append(f'<link rel="stylesheet" href="{escape(include(path, source, True))}">')
    scripts = [
        f'<script defer src="{escape(include(path, source, False))}"></script>' for path, source in document.scripts
    ]
    toc, body = [], []
    for section in document.sections:
        sid = section.id
        resources.section = sid
        start = len(body)
        locations[sid] = _location(section.location, project)
        occurrences[sid].append(locations[sid])
        title = escape(str(section.title))
        toc.append(f'<li><a href="#{quote(sid, safe="")}">{title}</a></li>')
        label = f"<small>{escape(str(section.label))}</small>" if section.label is not None else ""
        free = ' data-sk-height="content"' if section.height == "content" else ""
        classes = "sk-section sk-chapter" if section.kind == "section" else "sk-section"
        body.append(f'<section class="{classes}" id="{escape(sid)}"{free}><header>{label}<h2>{title}</h2></header>')
        for element in section.elements:
            raw = str(element)
            position = _location(element.location, project)
            try:
                tree = dom.fragment_fromstring(
                    raw, create_parent="div", parser=dom.HTMLParser(recover=False, collect_ids=False)
                )
                origins = element.origins or [(0, key, element.location) for key in tree.xpath(".//@id")]
                for _, identifier, origin in origins:
                    locations[identifier] = _location(origin, project)
                    occurrences[identifier].append(locations[identifier])
                if any("<" in n.tag for n in tree.iter() if isinstance(n.tag, str)):
                    raise ValueError("タグが閉じていません")
            except (ValueError, etree.LxmlError) as error:
                report(
                    "html_invalid_markup", f"HTML を解析できません: {error}", sid, element.id or sid, position=position
                )
                continue

            def reporter(identifier):
                return partial(report, section=sid, element=identifier or element.id or sid)

            body.append(resources.markup(raw, project.root, "index.html", reporter))
        body.append("</section>")
        sections[sid] = "".join(body[start:])

    title = escape(metadata["title"])
    lang = escape(metadata.get("language", "ja"))
    front = f'<header class="sk-cover"><h1>{title}</h1><nav aria-label="目次"><ol>{"".join(toc)}</ol></nav></header>'
    # ページの枠の番号（1 / 6 の形）の分母。番号は CSS のカウンターで表示し、ページの HTML には含めない
    opening = f"<main style='--sk-section-count:\"{len(document.sections)}\"'>"
    markup = f'<!doctype html>\n<html lang="{lang}"><head>{"".join(head)}</head><body>{front}{opening}{"".join(body)}</main>{"".join(scripts)}</body></html>'
    return markup


def _check_element(node, identifiers, project, element_report):
    tag = node.tag
    if "id" in node.attrib:
        try:
            _identifier(node.get("id"))
        except InputError as error:
            element_report(error.code, str(error))
        if identifiers[node.get("id")] > 1:
            element_report("html_duplicate_id", f"識別子が重複しています: {node.get('id')}")
    link = node.get("href", node.get("xlink:href", ""))
    if link.startswith("#") and len(link) > 1 and unquote(link[1:]) not in identifiers:
        element_report("html_broken_link", f"参照先の識別子がありません: {link}")
    if tag == "script" and node.get("type", "").strip().lower() == "module":
        element_report("html_unsupported_script", "ES モジュールは同梱できません")
    if tag in ("img", "svg", "figure") and not _accessible(node, identifiers):
        element_report("html_missing_alt", f"{tag} に代替テキストがありません")
    if node.get("data-sk-error"):
        element_report(node.get("data-sk-error"), node.get("data-sk-message", ""))
    if "data-sk-sources" in node.attrib:
        try:
            documents = {d["id"] for d in project.config["inputs"]["documents"]}
            for source in sources_of(node.get("data-sk-sources"), project):
                for field, known in (("document_id", documents), ("bib_key", project.bibliography)):
                    if field in source and (not isinstance(source[field], str) or source[field] not in known):
                        element_report("source_missing", f"未定義の出典です: {source[field]}", source=source)
        except ValueError as error:
            element_report("source_missing", str(error))


def _inspect(markup, project, report):
    tree = dom.document_fromstring(markup)
    identifiers = Counter(tree.xpath("//*[@id]/@id"))
    usage, prose = defaultdict(set), defaultdict(list)
    has_switch = False

    def visit(node, section=None, element=None, family="body", bold=False, block=None):
        nonlocal has_switch
        tag = node.tag
        if not isinstance(tag, str):
            return
        classes = node.get("class", "").split()
        if tag == "section" and "sk-section" in classes:
            section = node.get("id")
        element = node.get("id", element)
        element_report = partial(report, section=section, element=element)
        _check_element(node, identifiers, project, element_report)
        if "sk-states" in classes:
            mode = node.get("data-sk-mode")
            children = [c.get("data-sk-state") for c in node if isinstance(c.tag, str)]
            if mode not in ("switch", "row") or not children or children != [str(i) for i in range(len(children))]:
                element_report("html_invalid_markup", "状態の mode と 0 から始まる連番を確認してください")
            has_switch |= mode == "switch"
            if mode == "switch":
                usage["body", False, section, element].update("前へ次へ")
        if tag in ("head", "style", "script", "template"):
            return
        if tag in ("code", "pre", "kbd", "samp"):
            family = "code"
        elif tag == "math":
            family = "math"
        bold |= tag in ("strong", "b", "th", "h1", "h2", "h3", "h4", "h5", "h6")
        if tag in _BLOCK:
            block = node
        # 空の code・math でも対応するフォントが必要。
        chars = usage[family, bold, section, element]

        def add(value):
            if value:
                chars.update(value)
                if section is not None and family == "body" and block is not None:
                    prose[section, element, block].append(value)

        add(node.text)
        for child in node:
            if child.tag == "br":
                add("\n")
            visit(child, section, element, family, bold, block)
            add(child.tail)

    visit(tree)
    for (sid, eid, _), values in prose.items():
        data = {"id": eid, "content": [{"kind": "text", "text": "".join(values)}]}

        def writing(rule, message, element, *, scope, observations):
            for item in observations if isinstance(observations, list) else [observations]:
                report(rule, message, sid, eid, scope=scope, **item)

        _check_writing(data, {"id": sid}, project.rules, writing)
    return usage, has_switch


def generate(document):
    """パスからバイト列への対応を返す。locations は識別子ごとの編集元、issues は静的検査の診断。"""
    project = document.project
    files, locations, issues = {}, {}, []
    occurrences = defaultdict(list)
    resources = Resources(project, files)
    numbers = {s.id: i for i, s in enumerate(document.sections, 1)}

    def report(code, message, section=None, element=None, *, position=None, scope="html", **observations):
        if code == "html_duplicate_id":
            observations["locations"] = occurrences[element]
        location = position or locations.get(element) or locations.get(section)
        if location:
            observations["location"] = location
        issues.append(
            make_diagnostic(
                code,
                message,
                slide_id=section,
                slide_number=numbers.get(section),
                element_id=element,
                scope=scope,
                observations=observations,
            )
        )

    sections = {}
    markup = _page(document, resources, locations, occurrences, sections, report)
    usage, has_switch = _inspect(markup, project, report)
    if has_switch:
        files["assets/slidekit.js"] = (_PACKAGE / "slidekit.js").read_bytes()
        markup = markup.removesuffix("</body></html>") + '<script src="assets/slidekit.js"></script></body></html>'
    capture = (_PACKAGE / "capture.js").read_text(encoding="utf-8")
    markup = markup.removesuffix("</body></html>") + f"<script data-sk-capture>{capture}</script></body></html>"
    faces = fonts.bundle(project, usage, files, report)
    files["assets/slidekit.css"] = (_PACKAGE / "slidekit.css").read_bytes() + (
        _theme_css(project.theme) + faces
    ).encode()
    files["index.html"] = (markup + "\n").encode()
    return GeneratedHTML(files, locations, issues, sections, resources.section_assets, resources.dependencies)
