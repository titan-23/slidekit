"""ブラウザーと PowerPoint を使わず HTML の公開 API・生成結果・診断を確かめる。"""

from io import BytesIO
import json
from pathlib import Path
import shutil

from fontTools.ttLib import TTFont
from lxml import html as dom
import pytest

from slidekit import pipeline
from slidekit.cli import main
from slidekit.config import load_project
from slidekit.html import Document, figures, generate, html, math, text
from slidekit.markup import parse
from slidekit.schema import SettingsError

DECK = """format = "html"
theme = "theme/theme.toml"
[metadata]
title = "Sample"
author = "Writer"
language = "en"
"""
SOURCE = """from slidekit.html import Document, html, math, figures, text

def build(context):
    doc = Document(context)
    s = doc.section(id="intro", title="First", label="A")
    s.text(id="summary", text="Body")
    return doc
"""


@pytest.fixture
def project(tmp_path, monkeypatch):
    root = tmp_path / "document"
    directory = root / "theme"
    directory.mkdir(parents=True)
    (directory / "theme.toml").write_text("", encoding="utf-8")
    (root / "deck.toml").write_text(DECK, encoding="utf-8")
    (root / "slides.py").write_text(SOURCE, encoding="utf-8")

    return root


def read_generation(root):
    return generate(pipeline.construct(load_project(root))["document"])


def extend(root, lines):
    path = root / "slides.py"
    path.write_text(SOURCE.replace("    return doc", lines + "\n    return doc"), encoding="utf-8")


@pytest.mark.parametrize(
    "setting",
    [
        'size="16:9"',
        '[template]\npath="x"',
        "[images]\nvector=true",
        '[math]\nfallback="off"',
        "[math]\nfallback_scale=4",
        '[deliverables]\npptx="x"',
        '[deliverables]\nnotes="x"',
    ],
)
def test_pptx_settings_rejected(project, setting):
    (project / "deck.toml").write_text('format="html"\n' + setting + '\n[metadata]\ntitle="Test"\nauthor=""')
    with pytest.raises(SettingsError, match="HTML 資料では指定できません"):
        load_project(project)


def test_layout_without_renderer_or_writes(project):
    before = sorted(project.rglob("*"))
    result = pipeline.layout(project)
    assert (result["exit_code"], result["format"], result["layout"], result["fallback_required"]) == (
        0,
        "html",
        None,
        None,
    )
    assert sorted(project.rglob("*")) == before
    out = read_generation(project)
    assert out.issues == []
    tree = dom.fromstring(out["index.html"].decode())
    assert tree.get("lang") == "en" and tree.xpath("//title/text()") == ["Sample"]
    assert tree.xpath("//nav//a/@href") == ["#intro"]
    assert tree.xpath("//section[@class='sk-section']/@id") == ["intro"]
    assert "assets/slidekit.js" not in out
    assert out.locations["summary"] == {"relative_path": "slides.py", "line": 6}
    assert out.files == read_generation(project).files
    assert all(str(project).encode() not in data for data in out.values())


def test_html_components_and_custom_component(project):
    doc = Document(load_project(project))
    s = doc.section(id="s", title="<Intro>")

    def custom(value):
        return html(f'<article>{text(id="inside", text=value)}</article>')

    s.add(custom("<body>"))
    s.note(id="note", text=html("<strong>raw</strong>"))
    s.list(id="items", items=[parse("**bold**"), html("<em>inner</em>")])
    s.equation(id="formula", expression="x_1")
    s.table(id="table", headers=["<T>"], rows=[[math("x")]])
    s.code(id="code", text="a<b\n&", highlight=[2])
    s.columns(id="cols", elements=[custom("column"), "<x>"], ratios=[1, 2])
    s.image(id="image", path="sample.svg", alt='a " b')
    markup = "".join(map(str, s.elements))
    tree = dom.fragment_fromstring(markup, create_parent=True)
    assert tree.xpath("//article/p/text()") == ["<body>", "column"]
    assert tree.xpath("//aside/strong/text()") == ["raw"]
    assert tree.xpath("//ul/li/em/text()") == ["inner"]
    assert tree.xpath("//thead//th/text()") == ["<T>"] and tree.xpath("//td/math")
    assert tree.xpath("//code/mark/text()") == ["&"]
    assert tree.xpath("//img/@alt") == ['a " b']
    assert tree.xpath("//math[@display='block']/mrow/msub")


@pytest.mark.parametrize(
    "expr,tags",
    [
        (r"\text{a b}\,x", ["mtext", "mspace", "mi"]),
        (r"\left( \frac{1}{\sqrt[3]{x}} \right)", ["mo", "mfrac", "mn", "mroot"]),
        (r"\sum\limits_{i=1}^n x_i^2", ["munderover", "msubsup"]),
        (r"\overset{a}{b} + \underset{a}{b}", ["mover", "munder"]),
        (r"\sin(x) + \hat{x} + \overline{x} + \sqrt{x}", ["mi", "mover", "msqrt"]),
    ],
)
def test_mathml_nodes(expr, tags):
    tree = dom.fromstring(str(math(expr)))
    assert all(tree.xpath(".//" + tag) for tag in tags)


def test_figures_and_raw_switch(project):
    drawing = figures.SVG(width=90, height=50, alt="Shapes")
    drawing.rect(0, 0, 20, 10)
    drawing.circle(20, 20, 8)
    drawing.arrow(0, 0, 20, 20)
    drawing.label(20, 20, "<name>")
    assert "&lt;name&gt;" in str(drawing.element())
    assert 'data-sk-state="1"' in str(
        figures.array(
            id="a", values=[3, 4], states=[figures.ArrayState(), figures.ArrayState(range=(1, 2), marks={"m": 1})]
        )
    )
    assert "<rect " in str(figures.board(id="b", rows=[[1, 2]]))
    assert "<line " in str(figures.graph(id="g", positions={"a": (0, 0), "b": (20, 30)}, edges=[("a", "b")]))
    assert "<line " in str(figures.tree(id="t", root="a", children={"a": ["b"]}))
    extend(
        project,
        """    s.add(html('<div class="sk-states" data-sk-mode="switch"><div data-sk-state="0">A</div><div data-sk-state="1">B</div></div>'))""",
    )
    output = read_generation(project)
    assert "assets/slidekit.js" in output and b"assets/slidekit.js" in output["index.html"]
    assert b"SPDX-License-Identifier: MIT" in output["assets/slidekit.js"].splitlines()[0]
    assert b"@media print" in output["assets/slidekit.css"]


def test_reader_font_stacks_and_no_default_files(project):
    out = read_generation(project)
    css = out["assets/slidekit.css"].decode()
    assert '--sk-font-body:"Yu Gothic UI", "Hiragino Sans", "Noto Sans CJK JP", sans-serif;' in css
    assert '--sk-font-code:"Consolas", "Menlo", "DejaVu Sans Mono", monospace;' in css
    assert '--sk-font-math:"Cambria Math", "STIX Two Math", "Latin Modern Math", math;' in css
    assert css.splitlines()[0] == "/* Copyright (c) 2026 titan. SPDX-License-Identifier: MIT */"
    assert not any(path.startswith("assets/fonts/") for path in out)
    theme = project / "theme/theme.toml"
    theme.write_text('[html.fonts]\nbody=["Second", "First", "serif"]')
    assert '--sk-font-body:"Second", "First", serif;' in read_generation(project)["assets/slidekit.css"].decode()


def test_color_scheme_and_section_panels(project):
    theme = project / "theme/theme.toml"
    theme.write_text('[colors]\ncustom = "ABCDEF"\nother = "111111"\n[html.dark_colors]\ncustom = "123456"\n')
    out = read_generation(project)
    css = out["assets/slidekit.css"].decode()
    # 既定はダーク。[colors] に同梱のダークの配色と [html.dark_colors] を重ねる。指定のない色名は [colors] の値である。
    assert ":root{color-scheme:dark;" in css
    for value in ("--sk-color-background:#121212;", "--sk-color-panel:#1B1F25;", "--sk-color-custom:#123456;"):
        assert value in css
    assert "--sk-color-other:#111111;" in css
    # ページの数は main に置き、ページの HTML には含めない（番号が変わってもページの証拠は変わらない）。
    page = out["index.html"].decode()
    assert f"<main style='--sk-section-count:\"{page.count('class=\"sk-section\"')}\"'>" in page
    assert "break-before: page" in css and "counter(sk-section)" in css
    theme.write_text(
        '[colors]\ncustom = "ABCDEF"\n[html]\ncolor_scheme = "light"\n[html.dark_colors]\ncustom = "123456"\n'
    )
    css = read_generation(project)["assets/slidekit.css"].decode()
    assert ":root{color-scheme:light;" in css and "--sk-color-background:#FFFFFF;" in css
    assert "--sk-color-custom:#ABCDEF;" in css and "--sk-color-panel:" not in css
    for setting in ('[html]\ncolor_scheme = "sepia"', '[html.dark_colors]\ncustom = "red"'):
        theme.write_text(setting)
        with pytest.raises(Exception):
            load_project(project)


def test_fixed_page_height_cover_and_content_height(project):
    out = read_generation(project)
    css, page = out["assets/slidekit.css"].decode(), out["index.html"].decode()
    # ページの高さの既定は、枠の幅（本文の幅 960 px と左右の 33 px）に対して 4:3 である。用紙は周囲に 15 px の余白を取る。
    assert "--sk-page-height:770px;" in css and "@page{size:1056px 800px;margin:15px;}" in css
    assert "--sk-sheet-width:1056px;" in css and "--sk-sheet-margin:15px;" in css
    assert '<header class="sk-cover"><h1>' in page and "data-sk-height" not in page.split("<script")[0]
    (project / "theme/theme.toml").write_text("[html]\npage_height_px = 700\n")
    extend(project, '    doc.section(id="long", title="Long", height="content")')
    out = read_generation(project)
    assert "--sk-page-height:700px;" in out["assets/slidekit.css"].decode()
    assert '<section class="sk-section" id="long" data-sk-height="content">' in out["index.html"].decode()
    # 章扉は題を中央に表示するページで、内容のページと同じ枠と番号を持つ。
    extend(project, '    doc.section(id="part", title="Part", kind="section")')
    assert '<section class="sk-section sk-chapter" id="part">' in read_generation(project)["index.html"].decode()
    extend(project, '    doc.section(id="part", title="Part", kind="cover")')
    with pytest.raises(Exception, match="kind"):
        read_generation(project)
    extend(project, '    doc.section(id="odd", title="Odd", height="tall")')
    with pytest.raises(Exception, match="height"):
        read_generation(project)


def test_bundled_fonts_and_licenses(project, dejavu):
    theme = project / "theme/theme.toml"
    font_path = theme.parent / "font.ttf"
    with TTFont(dejavu.path, recalcTimestamp=False) as font:
        for tag, value in ((0, "Original copyright"), (13, "License record"), (14, "License URL")):
            font["name"].setName(value, tag, 3, 1, 0x409)
        font.save(font_path)
    license_bytes = b"Test font license\n"
    (theme.parent / "license.txt").write_bytes(license_bytes)
    settings = "".join(
        f'[html.font_files.{family}]\nregular="font.ttf"\nlicense="license.txt"\n' for family in ("code", "math")
    )
    theme.write_text(settings)
    extend(project, """    s.add(html('<code>7</code><math><mi>x</mi></math>'))""")
    out = read_generation(project)
    assert out.issues == [] and out.files == read_generation(project).files
    assert not any(path.startswith("assets/fonts/body") for path in out)
    css = out["assets/slidekit.css"].decode()
    assert '--sk-font-code:"slidekit-code", "Consolas"' in css
    assert '--sk-font-math:"slidekit-math", "Cambria Math"' in css
    assert out["assets/fonts/math-regular.ttf"] == font_path.read_bytes()
    assert out["assets/fonts/math-license.txt"] == out["assets/fonts/code-license.txt"] == license_bytes
    with TTFont(BytesIO(out["assets/fonts/code-regular.woff"])) as font:
        assert font.flavor == "woff" and ord("7") in font.getBestCmap() and ord("p") not in font.getBestCmap()
        names = font["name"]
        assert names.getBestFamilyName() == "slidekit-code"
        assert [names.getName(i, 3, 1, 0x409).toUnicode() for i in (0, 13, 14)] == [
            "Original copyright",
            "License record",
            "License URL",
        ]
    theme.write_text("[html]\nsubset_fonts=false\n" + settings)
    assert read_generation(project)["assets/fonts/code-regular.ttf"] == font_path.read_bytes()


def test_font_errors_and_glyphs(project, dejavu):
    theme = project / "theme/theme.toml"
    theme.write_text('[html.font_files.body]\nregular="font.ttf"\nlicense="license.txt"')
    assert {i["code"] for i in read_generation(project).issues} == {"html_font_missing"}
    (theme.parent / "license.txt").write_text("License")
    (theme.parent / "font.ttf").write_bytes(b"invalid")
    assert {i["code"] for i in read_generation(project).issues} == {"html_font_missing"}
    shutil.copy(dejavu.path, theme.parent / "font.ttf")
    extend(project, '    s.text(id="rare",text="\U000f0001")')
    (issue,) = read_generation(project).issues
    assert (issue["code"], issue["slide_id"], issue["element_id"]) == ("html_missing_glyph", "intro", "rare")


@pytest.mark.parametrize(
    "config",
    [
        '[html.font_files.body]\nregular="a.ttf"',
        '[html.font_files.math]\nbold="b.otf"\nregular="a.otf"\nlicense="OFL"',
        '[html.fonts]\nbody="single"',
        "[html.fonts]\nmath=[]",
    ],
)
def test_invalid_font_settings(project, config):
    (project / "theme/theme.toml").write_text(config)
    with pytest.raises(SettingsError):
        load_project(project)


def test_html_diagnostics_selection_and_source(project):
    extend(
        project,
        """    s.add(html('<div id="owner"><img src="missing.png"><a href="#gone">link</a></div>'))
    s.allow_warning("html_missing_alt",element="owner",reason="図の説明は本文にある")
    s.image(id="external",path="https://example.org/a",alt="")
    s.add(html('<script type="module">x</script><code>hello</code>'))
    s.add(html('<span id="summary">重複</span>'))
    s.add(html('<div id="broken"><b></div>'))
    s.equation(id="bad-math",expression=r"\\unknowncmd")
    clean = doc.section(id="clean",title="Clean")
    clean.text(id="other",text="Valid")""",
    )
    result = pipeline.layout(project)
    assert result["exit_code"] == 1
    by_code = {issue["code"]: issue for issue in result["issues"]}
    assert {
        "html_missing_asset",
        "html_external_resource",
        "html_unsupported_script",
        "html_invalid_markup",
        "html_duplicate_id",
        "html_broken_link",
        "html_missing_alt",
        "math_syntax_error",
    } <= by_code.keys()
    alt = by_code["html_missing_alt"]
    assert (alt["slide_id"], alt["slide_number"], alt["element_id"]) == ("intro", 1, "owner")
    assert alt["observations"][0]["location"] == {"relative_path": "slides.py", "line": 7}
    assert alt["declared"] == {"reason": "図の説明は本文にある", "location": "slides.py:8"}
    assert pipeline.layout(project, slides="2")["exit_code"] == 0


def test_css_js_and_nested_assets(project):
    (project / "styles").mkdir()
    (project / "styles/p.css").write_text('@import "nested.css"; p { background-image: url(../image.svg); }')
    (project / "styles/nested.css").write_text("p{color:var(--sk-color-text)}")
    (project / "image.svg").write_text(
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 2 3"><linearGradient id="G"/></svg>'
    )
    (project / "local.js").write_text("void 0;")
    extend(
        project,
        """    doc.add_css("styles/p.css")
    doc.add_js("local.js")
    s.image(id="image",path="image.svg",alt="image")
    s.add(html('<a href="https://example.org/">source</a>'))""",
    )
    out = read_generation(project)
    assert out.issues == []
    root = dom.fromstring(out["index.html"].decode())
    image = root.xpath("//img/@src")[0]
    css = out[root.xpath("//link/@href")[-1]].decode()
    assert Path(image).name in css and b"linearGradient" in out[image]
    assert out[root.xpath("//script/@src")[0]] == b"void 0;"
    (project / "styles/nested.css").write_text('@import "https://example.org/external.css";')
    assert "html_external_resource" in {issue["code"] for issue in read_generation(project).issues}


def test_writing_and_bibliography(project):
    (project / "deck.toml").write_text('rules="rules.toml"\n' + DECK)
    (project / "rules.toml").write_text('forbidden_characters=["!"]\nrequire_notes=true')
    extend(
        project,
        """    s.text(id="body",text="Forbidden!",sources=[{"bib_key":"missing"}])
    s.add(html('<pre>!</pre><math><mtext>!</mtext></math><style>/* ! */</style><span title="!">ok</span>'))""",
    )
    result = pipeline.layout(project)
    assert [(i["slide_id"], i["element_id"]) for i in result["issues"] if i["code"] == "forbidden_character"] == [
        ("intro", "body")
    ]
    assert any(i["code"] == "source_missing" and i["element_id"] == "body" for i in result["issues"])


def test_html_measure_is_unsupported(project, capsys):
    assert main(["measure", "test", "--project", str(project), "--json"]) == 2
    assert "未対応" in json.loads(capsys.readouterr().out)["message"]
    assert not (project / "out").exists()


def test_type_and_wraps(project, capsys):
    assert main(["layout", "--project", str(project), "--wraps"]) == 0
    assert "ブラウザーによる build" in capsys.readouterr().out
    (project / "slides.py").write_text("from slidekit import Deck\n\ndef build(context):\n    return Deck(context)\n")
    assert pipeline.layout(project)["exit_code"] == 2


@pytest.mark.parametrize("format_setting", ["", 'format = "pptx"\n'])
def test_pptx_rejects_document(write_deck, tmp_path, format_setting):
    root = write_deck(tmp_path, slides=SOURCE)
    config = root / "deck.toml"
    config.write_text(format_setting + config.read_text())
    assert load_project(root).config["format"] == "pptx"
    result = pipeline.layout(root)
    assert result["exit_code"] == 2
    assert "Deck" in str(result["issues"])


def test_inherited_html_format_and_invalid_value(project):
    (project / "base.toml").write_text(DECK)
    (project / "deck.toml").write_text('extends="base.toml"')
    assert pipeline.layout(project)["format"] == "html"
    (project / "deck.toml").write_text(DECK.replace('"html"', '"unknown"'))
    with pytest.raises(SettingsError, match="format"):
        load_project(project)


def test_references_and_recoverable_errors(project):
    (project / "deck.toml").write_text(DECK + '\n[inputs]\nbibliography=["source.bib"]\n')
    (project / "source.bib").write_text("@book{book, title={Reference title}, author={Doe, Jane}, year={2025}}")
    extend(
        project,
        """    s.text(id="citation", text="Author", sources="book")
    assert doc.cited_keys() == ["book"]
    s.references(id="works")
    s.references(id="missing", keys=["absent"])
    s.table(id="bad-table", headers=["head"], rows=[[]])
    s.code(id="bad-code", text=None)""",
    )
    out = read_generation(project)
    tree = dom.fromstring(out["index.html"].decode())
    assert "Reference title" in tree.get_element_by_id("works").text_content()
    assert {(i["code"], i["element_id"]) for i in out.issues} == {
        ("invalid_reference", "missing"),
        ("input_error", "bad-table"),
        ("input_error", "bad-code"),
    }


def test_shared_css_and_cross_section_links(project):
    (project / "style.css").write_text("@import 'cycle.css'; p {background: url(unknown.jpg)}")
    (project / "cycle.css").write_text("@import 'style.css';")
    extend(
        project,
        """    s.add(html('<link rel="stylesheet" href="style.css">'))
    other = doc.section(id="other", title="Other")
    other.add(html('<div id="local"><a href="#summary">first</a><link rel="stylesheet" href="style.css"></div>'))""",
    )
    result = pipeline.layout(project, slides="other")
    assert [(i["code"], i["slide_id"], i["element_id"]) for i in result["issues"]] == [
        ("html_missing_asset", "other", "local")
    ]


def test_custom_component_keeps_nested_locations(project):
    extend(
        project,
        """    from slidekit.html import component
    @component
    def custom(*, id):
        return f'<figure id="{id}"><img alt="test" src="absent.svg"></figure>'
    inner = custom(id="inner")
    s.add(html(f'<div id="outer">{inner}</div>'))""",
    )
    out = read_generation(project)
    (issue,) = out.issues
    assert issue["element_id"] == "inner"
    assert out.locations["inner"] == {"relative_path": "slides.py", "line": 11}
    assert out.locations["outer"] == {"relative_path": "slides.py", "line": 12}


def test_optional_font_paths_remain_in_read_roots(project, tmp_path, dejavu):
    shutil.copy(dejavu.path, tmp_path / "outside.ttf")
    theme = project / "theme/theme.toml"
    theme.write_text('[html.font_files.body]\nregular="../../outside.ttf"\nlicense="license.txt"')
    (theme.parent / "license.txt").write_text("License")
    result = pipeline.layout(project)
    assert result["exit_code"] == 1 and result["issues"][0]["code"] == "html_font_missing"


def test_bold_faces_and_row_only_states(project, dejavu):
    directory = project / "theme"
    shutil.copy(dejavu.path, directory / "normal.ttf")
    shutil.copy(dejavu.bold_path, directory / "bold.ttf")
    (directory / "OFL.txt").write_text("Test license")
    (directory / "theme.toml").write_text(
        '[html.font_files.body]\nregular="normal.ttf"\nbold="bold.ttf"\nlicense="OFL.txt"'
    )
    extend(
        project,
        """    s.add(html('<p><strong>9</strong>0</p>'))
    s.add(figures.states(id="states", elements=["a","b"], mode="row"))""",
    )
    out = read_generation(project)
    assert out.issues == [] and "assets/slidekit.js" not in out
    for weight, included, excluded in (("regular", "0", "9"), ("bold", "9", "0")):
        with TTFont(BytesIO(out[f"assets/fonts/body-{weight}.woff"])) as font:
            assert ord(included) in font.getBestCmap() and ord(excluded) not in font.getBestCmap()
