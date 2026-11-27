"""オフラインで読める HTML 資料の作成と静的検査。"""

from .components import (
    Element,
    code,
    columns,
    component,
    equation,
    html,
    image,
    item_list as list,
    math,
    note,
    table,
    text,
)
from .document import Document, Section
from .generate import GeneratedHTML, generate
from . import figures

__all__ = [
    "Document",
    "Section",
    "Element",
    "GeneratedHTML",
    "generate",
    "html",
    "math",
    "component",
    "text",
    "list",
    "note",
    "equation",
    "table",
    "code",
    "image",
    "columns",
    "figures",
]
