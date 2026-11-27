"""HTML 資料のページ、素材と文献。"""

from functools import wraps
import json

from lxml import html as dom

from ..bibliography import format_reference
from ..errors import InputError
from ..model import _WarningDeclarations, _identifier
from . import components as parts


def sources_of(value, project):
    sources = json.loads(value)
    if not isinstance(sources, list):
        raise ValueError("出典は列で指定してください")
    documents = {entry["id"] for entry in project.config["inputs"]["documents"]}
    for source in sources:
        if isinstance(source, str):
            source = {"document_id" if source in documents else "bib_key": source}
        if not isinstance(source, dict) or not (source.get("document_id") or source.get("bib_key")):
            raise ValueError(f"出典の識別子がありません: {source}")
        yield source


class Document:
    def __init__(self, context):
        self.project = context
        self.sections = []
        self.stylesheets = []
        self.scripts = []

    @property
    def bibliography(self):
        return self.project.bibliography

    def cited_keys(self):
        keys = {}
        for section in self.sections:
            for element in section.elements:
                root = dom.fragment_fromstring(element.markup, create_parent="div")
                for value in root.xpath(".//*[@data-sk-sources]/@data-sk-sources"):
                    try:
                        for source in sources_of(value, self.project):
                            if isinstance(source.get("bib_key"), str):
                                keys.setdefault(source["bib_key"])
                    except ValueError:
                        continue
        return list(keys)

    def section(self, *, id, title, label=None, height="page", kind="content"):
        """ページを追加する。height が "page" ならテーマのページの高さに固定し、"content" なら内容の高さまで伸ばす。

        kind が "section" のページは章扉で、題を大きく中央に表示する。
        """
        _identifier(id, "ページの識別子", code="invalid_slide_id")
        if height not in ("page", "content"):
            raise InputError('height は "page" か "content" で指定してください', slide_id=id)
        if kind not in ("content", "section"):
            raise InputError('kind は "content" か "section" で指定してください', slide_id=id)
        section = Section(self, id, title, label, height, kind)
        self.sections.append(section)
        return section

    def add_css(self, path):
        self.stylesheets.append((path, parts.caller()))

    def add_js(self, path):
        self.scripts.append((path, parts.caller()))


def _add(function):
    @wraps(function)
    def method(self, **kwargs):
        with parts.constructing(self.project):
            return self.add(function(**kwargs))

    return method


@parts.component
def _references(*, id, keys, bibliography, formatter):
    if (
        not isinstance(keys, (list, tuple))
        or not keys
        or any(not isinstance(key, str) or not key for key in keys)
        or len(keys) != len(set(keys))
    ):
        raise InputError("文献一覧には重複しない文献キーを指定してください", code="invalid_reference")
    items = []
    for key in keys:
        content = parts._inline(formatter(bibliography[key]))
        sources = parts._sources([{"bib_key": key}])
        items.append(parts.html(f"<span{sources}>{content}</span>"))
    return str(parts.item_list(id=id, items=items, ordered=True))


class Section(_WarningDeclarations):
    _html_warnings = True

    def __init__(self, document, id, title, label, height="page", kind="content"):
        self.height = height
        self.kind = kind
        self.document = document
        self.project = document.project
        self.id = id
        self.title = title
        self.label = label
        self.location = parts.caller()
        self.elements = []
        self._allowed_warnings = []

    def add(self, element):
        if not isinstance(element, parts.Element):
            raise InputError("section.add() には部品または html() の戻り値を渡してください", slide_id=self.id)
        self.elements.append(element)
        return element

    text = _add(parts.text)
    list = _add(parts.item_list)
    note = _add(parts.note)
    equation = _add(parts.equation)
    table = _add(parts.table)
    code = _add(parts.code)
    image = _add(parts.image)
    columns = _add(parts.columns)

    def references(self, *, id, keys=None, formatter=None):
        keys = self.document.cited_keys() if keys is None else keys
        with parts.constructing(self.project):
            return self.add(
                _references(
                    id=id, keys=keys, bibliography=self.document.bibliography, formatter=formatter or format_reference
                )
            )

    def _declared_target(self, value, name, failure):
        if isinstance(value, parts.Element):
            if value not in self.elements or not value.id:
                raise failure(f"{name} にはこのページの識別子付き要素を指定してください")
            return value.id
        if value is None or (isinstance(value, str) and value.strip()):
            return value
        raise failure(f"{name} には要素か識別子を指定してください")
