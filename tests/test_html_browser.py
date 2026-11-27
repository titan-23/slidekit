"""HTML のブラウザー試験。利用者のプロファイルとは別の一時プロファイルで起動する。"""

import json
import os
from pathlib import Path

import pytest
from PIL import Image
from pypdf import PdfReader

from slidekit import pipeline, records
from slidekit.html.browser import Browser, TILE_HEIGHT

pytestmark = [
    pytest.mark.browser,
    pytest.mark.skipif(os.environ.get("SLIDEKIT_TEST_BROWSER") != "1", reason="実際のブラウザーを使う任意の検査である"),
]


@pytest.mark.parametrize("height", [TILE_HEIGHT, 16384, 32768])
def test_tall_screenshot(tmp_path, height):
    browser = Browser({})
    index = tmp_path / "index.html"
    index.write_text(
        '<meta charset="utf-8"><style>*{margin:0}body{height:40000px;background:linear-gradient(red 0 1000px, blue 1000px)}</style>'
    )
    path = tmp_path / "tall.png"
    browser.run(index, ["--screenshot=" + browser.filename(path)], 300, height)
    with Image.open(path) as image:
        assert image.size == (300, height)
        assert image.convert("RGB").getpixel((150, height - 1)) == (0, 0, 255)


def test_timeout_removes_only_own_profile(tmp_path, monkeypatch):
    from slidekit.html import browser as driver
    from slidekit.renderers import RendererError

    browser = Browser({})
    profile_root = browser.temp or tmp_path
    import tempfile

    with tempfile.TemporaryDirectory(prefix="slidekit-test-", dir=profile_root) as work:
        browser.temp = Path(work)
        monkeypatch.setattr(driver, "TIMEOUT", 3)
        page = tmp_path / "idle.html"
        page.write_text(
            "<script>const until=Date.now()+8000; for(let i=0;i<300000000 && Date.now()<until;i++){} </script>"
        )
        # 終了時刻と反復回数の両方に上限のある、計測の制限時間より長い処理。
        with pytest.raises(RendererError, match="制限時間"):
            browser.run(page, ["--dump-dom"], 800, 600)
        assert list(browser.temp.iterdir()) == []


@pytest.fixture
def project(tmp_path):
    (tmp_path / "deck.toml").write_text('format="html"\n[metadata]\ntitle="Title"\nauthor="Test"')
    (tmp_path / "slides.py").write_text("""from slidekit.html import Document, html, figures
def build(context):
    doc = Document(context)
    first = doc.section(id="first", title="First section")
    first.text(id="para", text="Words in a paragraph. " * 40)
    first.add(figures.states(id="states", elements=[html('<b style="color:#123456">First state</b>'), html('<b style="color:#654321">Second state</b>')]))
    second = doc.section(id="next", title="Second section")
    second.add(html('<p id="large" style="width:1100px">Wide</p><div id="clip" style="width:10px;overflow:hidden;white-space:nowrap">clipped content</div>'))
    second.add(html('<div style="position:relative;height:40px"><span id="one" style="position:absolute">Overlap</span><span id="two" style="position:absolute">Overlap</span></div>'))
    second.add(html('<svg id="tiny" width="100" height="20" viewBox="0 0 200 40" aria-label="sample"><text x="1" y="25" font-size="16">Small</text></svg>'))
    return doc
""")
    return tmp_path


def test_build_and_doctor(project):
    doctor = pipeline.doctor(project)
    assert doctor["exit_code"] == 0, doctor
    assert doctor["environment"]["browser"]["version"]
    result = pipeline.build(project)
    assert result["status"] == "built", result["issues"]
    run = Path(result["build"])
    assert not (run / ".building").exists() and (run / "review.json").is_file()
    manifest = records._manifest(run)
    assert manifest["format"] == "html" and manifest["exportable"]
    assert len(manifest["required_reviews"]) == 5
    assert {i["code"] for i in result["issues"]} >= {
        "html_overflow",
        "html_small_text",
        "html_text_clipped",
        "html_text_overlap",
    }
    layout = json.loads((run / "layout.json").read_text())
    state_lines = [line["text"] for t in layout["texts"] if t["element"] == "states" for line in t["lines"]]
    assert state_lines == ["First state", "Second state"]
    folder = run / "renders/chrome/standard"
    with Image.open(folder / "section-001.png") as pic:
        assert {(18, 52, 86), (101, 67, 33)} <= set(pic.get_flattened_data())
    assert (folder / "section-002.png").is_file() and (folder / "contact-001.png").is_file()
    pdf = PdfReader(run / "deck.pdf")
    assert abs(float(pdf.pages[0].mediabox.width) - 1056 * 0.75) < 2
    assert "First section" in "".join(p.extract_text() for p in pdf.pages)
    again = pipeline.build(project, slides="first", draft=True)
    assert again["exit_code"] == 0, again["issues"]
    partial = Path(again["build"])
    assert not again["exportable"] and not (partial / "deck.pdf").exists()
    assert [p.name for p in (partial / "renders/chrome/standard").iterdir()] == ["section-001.png"]
    assert (partial / "renders/chrome/standard/section-001.png").read_bytes() == (
        folder / "section-001.png"
    ).read_bytes()
    assert (partial / "html/index.html").read_bytes() == (run / "html/index.html").read_bytes()


def test_review_export_and_rebuild(project):
    (project / "slides.py").write_text("""from slidekit.html import Document
def build(context):
    doc = Document(context)
    doc.section(id="one",title="Interval").text(id="bounds",text="Left and right bounds")
    return doc
""")
    result = pipeline.build(project)
    assert result["exit_code"] == 0, result["issues"]
    run = Path(result["build"])
    records.record_review(run, "content,visual,overview", "all", "試験", "ブラウザー試験の確認記録", variant="all")
    exported = records.export_build(run)
    assert exported["exit_code"] == 0
    assert (project / "html/index.html").read_bytes() == (run / "html/index.html").read_bytes()
    assert (project / "document.pdf").read_bytes() == (run / "deck.pdf").read_bytes()
    again = pipeline.build(project)
    assert again["carry"]["count"] == 3
    assert records.check_build(Path(again["build"]), final=True)["exit_code"] == 0


def test_two_screen_tiles_align(project):
    slides = project / "slides.py"
    slides.write_text("""from slidekit.html import Document, html
def build(context):
    d = Document(context)
    s = d.section(id="tall",title="Long document",height="content")
    s.add(html('<div style="height:8250px;background:#ff0000"></div><div style="height:200px;background:#0000ff"></div>'))
    return d
""")
    result = pipeline.build(project, draft=True)
    assert result["status"] == "built", result["issues"]
    run = Path(result["build"])
    with Image.open(run / "renders/chrome/standard/section-001.png") as image:
        x = image.width // 2
        assert image.height > 8192
        pixels = [image.getpixel((x, y)) for y in range(image.height)]
        red = pixels.index((255, 0, 0))
        assert pixels[red : red + 8250] == [(255, 0, 0)] * 8250
        assert pixels[red + 8250 : red + 8450] == [(0, 0, 255)] * 200


def test_pdf_heading_in_contents_only(project):
    css = project / "print.css"
    css.write_text("@media print { #next > header { display: none } }")
    slides = project / "slides.py"
    slides.write_text(slides.read_text().replace("    return doc", '    doc.add_css("print.css")\n    return doc'))
    result = pipeline.build(project)
    assert result["exit_code"] == 2
    assert any("印刷用 PDF にページの見出しがありません" in i["message"] for i in result["issues"])


def test_math_scripts_are_not_small_text(project):
    slides = project / "slides.py"
    slides.write_text("""from slidekit.html import Document
def build(context):
    d = Document(context)
    s = d.section(id="math", title="Math")
    s.equation(id="sum", expression=r"\\sum_{i=1}^{\\log_2 n} x_{i_k}")
    return d
""")
    result = pipeline.build(project, draft=True)
    assert result["status"] == "built", result["issues"]
    layout = json.loads((Path(result["build"]) / "layout.json").read_text())
    sizes = [text["size"] for text in layout["texts"] if text["script"]]
    assert sizes and min(sizes) < 11
    assert "html_small_text" not in {issue["code"] for issue in result["issues"]}


def test_fixed_pages_and_pdf_sheets(project):
    slides = project / "slides.py"
    slides.write_text("""from slidekit.html import Document, html
def build(context):
    d = Document(context)
    d.section(id="short", title="Short page").text(id="one", text="One line")
    tall = d.section(id="tall", title="Content height page", height="content")
    tall.add(html('<div id="long" style="height:900px">Long content</div>'))
    over = d.section(id="over", title="Overflowing page")
    over.add(html('<div id="excess" style="height:900px">Too long</div>'))
    return d
""")
    result = pipeline.build(project)
    assert result["status"] == "built", result["issues"]
    overflow = [issue for issue in result["issues"] if issue["code"] == "html_page_overflow"]
    assert [(issue["slide_id"], issue["element_id"]) for issue in overflow] == [("over", "excess")]
    run = Path(result["build"])
    with Image.open(run / "renders/chrome/standard/section-001.png") as short:
        assert abs(short.height - 770) <= 1
    with Image.open(run / "renders/chrome/standard/section-002.png") as tall:
        assert tall.height > 900
    # 1 ページが PDF の 1 ページになる。用紙は枠の周囲に 15 px の余白を取り、内容の高さのページだけ大きくなる。
    sizes = [
        (float(page.mediabox.width) / 0.75, float(page.mediabox.height) / 0.75)
        for page in PdfReader(run / "deck.pdf").pages
    ]
    assert len(sizes) >= 4 and all(abs(width - 1056) < 2 for width, _ in sizes)
    cover, short_sheet, tall_sheet = sizes[:3]
    assert abs(cover[1] - 800) < 2 and abs(short_sheet[1] - 800) < 2 and tall_sheet[1] > 930
