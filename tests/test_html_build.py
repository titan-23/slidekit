"""保存したブラウザー計測値、成果物の証拠と実行記録をブラウザーなしで検査する。"""

import json
from pathlib import Path

from PIL import Image
import pytest

from slidekit import pipeline
from slidekit.config import load_project
from slidekit.diagnostics import WARNING_CODES
from slidekit.html import figures, generate
from slidekit.html.browser import detect
from slidekit.html.build import evidence
from slidekit.html.images import crop_tiles
from slidekit.html.inspection import diagnose
from slidekit.report import summarize
from slidekit.validators import apply_declarations


def test_measured_diagnostics(tmp_path):
    box = {"x": 2, "y": 3, "w": 30, "h": 10}
    base = {"section": "s", "element": "small"}
    text = {
        **base,
        "owner": 1,
        "color": "rgb(190, 190, 190)",
        "size": 8,
        "weight": 400,
        "clips": [{"rect": {**box, "w": 3}, "x": True, "y": False}],
        "lines": [{"rect": box, "text": "test", "background": [255, 255, 255]}],
    }
    theme = {"width_px": 100, "min_font_size_px": 11, "font_files": {}}
    layout = {
        "page": {"body": {**box, "w": 100}},
        "elements": [{**base, "tag": "figure", "rect": {**box, "w": 120, "h": 400}, "scroll": False}],
        "texts": [text, {**text, "owner": 2, "element": "other"}],
        "assets": [base],
        "errors": [base],
        "external": [base],
        "fonts": {"body": {"available": [], "generic": None, "candidates": ["Missing"]}},
        "unchecked": [{**base, "tag": "canvas"}, {**base, "tag": "img"}],
    }
    path = tmp_path / "layout.json"
    path.write_text(json.dumps(layout))
    location = {"relative_path": "slides.py", "line": 12}
    issues = diagnose(json.loads(path.read_text()), theme, {"small": location}, {"s": 1})
    assert {i["code"] for i in issues} == {
        "html_overflow",
        "html_text_clipped",
        "html_text_overlap",
        "html_small_text",
        "html_low_contrast",
        "html_asset_failed",
        "html_script_error",
        "html_external_request",
        "html_font_unavailable",
        "html_print_split",
        "html_unchecked",
    }
    issue = next(i for i in issues if i["code"] == "html_small_text")
    assert issue["observations"][0]["location"] == location
    assert sum(i["code"] == "html_unchecked" for i in issues) == 1
    # ページの枠は本文の幅の外側に広がる。枠そのものは、本文の幅を超える要素にしない。
    panel = {
        "section": "s",
        "element": "s",
        "id": "s",
        "tag": "section",
        "rect": {**box, "x": -31, "w": 166},
        "scroll": False,
    }
    clean = {**layout, "elements": [panel], "texts": [], "assets": [], "errors": [], "external": [], "unchecked": []}
    assert "html_overflow" not in {i["code"] for i in diagnose({**clean, "fonts": {}}, theme, {}, {"s": 1})}
    # ページの高さは固定である。内容の下端が枠の内側の余白を超えるか、枠の外に出るとエラーにする。
    page = {"id": "s", "rect": {**box, "h": 100}, "free": False, "client_height": 98, "scroll_height": 98}
    page.update(inner_bottom=80, content_bottom=95)
    pages = {**clean, "fonts": {}, "sections": [page]}
    overflow = [i for i in diagnose(pages, theme, {}, {"s": 1}) if i["code"] == "html_page_overflow"]
    assert len(overflow) == 1 and overflow[0]["observations"][0]["excess_px"] == 15
    page.update(content_bottom=80, scroll_height=140)
    assert [i["code"] for i in diagnose(pages, theme, {}, {"s": 1})] == ["html_page_overflow"]
    # 内容の高さを選んだページと、収まっているページは対象にしない。
    page.update(free=True)
    assert diagnose(pages, theme, {}, {"s": 1}) == []
    page.update(free=False, scroll_height=98)
    assert diagnose(pages, theme, {}, {"s": 1}) == []
    # 数式の添字は、最小の文字サイズの検査の対象にしない。
    scripts = {**layout, "texts": [{**text, "script": True}]}
    assert "html_small_text" not in {i["code"] for i in diagnose(scripts, theme, {}, {"s": 1})}
    # 同じ数式の中の文字は、文字の重なりの検査の対象にしない。別の数式の文字は対象にする。
    formula = [{**text, "formula": 0}, {**text, "owner": 2, "element": "other", "formula": 0}]
    assert "html_text_overlap" not in {i["code"] for i in diagnose({**layout, "texts": formula}, theme, {}, {"s": 1})}
    formula[1]["formula"] = 1
    assert "html_text_overlap" in {i["code"] for i in diagnose({**layout, "texts": formula}, theme, {}, {"s": 1})}
    assert "html_unchecked" not in WARNING_CODES
    page = {
        "id": "s",
        "number": 1,
        "allowed_warnings": [
            {
                "code": "html_small_text",
                "element_id": "small",
                "related_element_id": None,
                "reason": "意図した注記",
                "location": "slides.py:13",
            }
        ],
    }
    assert apply_declarations([issue], {"slides": [page]})[0]["declared"]["reason"] == "意図した注記"
    layout.update(
        texts=[{**text, "color": "rgb(0,0,0)", "size": 16, "clips": []}],
        assets=[],
        errors=[],
        external=[],
        unchecked=[],
        fonts={},
    )
    layout["elements"] = [{**base, "tag": "p", "rect": {**box, "w": 120}, "scroll": True}]
    assert diagnose(layout, theme, {}, {"s": 1}) == []


def project_files(root):
    (root / "deck.toml").write_text('format="html"\n[metadata]\ntitle="Doc"\nauthor="A"')
    slides = root / "slides.py"
    slides.write_text("""from slidekit.html import Document,html
def build(context):
    doc=Document(context)
    doc.add_css("style.css")
    doc.section(id="first",title="First").text(id="one",text="First paragraph")
    doc.section(id="second",title="Second").text(id="two",text="Second paragraph")
    return doc
""")
    (root / "style.css").write_text("p {color: black}")
    return slides


def test_evidence_local_and_shared(tmp_path):
    slides = project_files(tmp_path)

    def hashes():
        p = load_project(tmp_path)
        return evidence(generate(pipeline.construct(p)["document"]), p)

    first = hashes()
    slides.write_text(slides.read_text().replace("First paragraph", "Revised"))
    second = hashes()
    assert first["second"] == second["second"]
    assert all(a != b for a, b in zip(first["first"], second["first"]))
    (tmp_path / "style.css").write_text("p {color: green}")
    third = hashes()
    assert all(second[s][0] == third[s][0] and second[s][1] != third[s][1] for s in second)


def test_environment_and_missing_browser(tmp_path):
    project_files(tmp_path)
    config = tmp_path / "deck.toml"
    config.write_text('environment_override="env.toml"\n' + config.read_text())
    (tmp_path / "env.toml").write_text('[browser]\npath="missing-browser"')
    assert pipeline.layout(tmp_path)["exit_code"] == 0
    for result in (pipeline.doctor(tmp_path), pipeline.build(tmp_path)):
        assert result["exit_code"] == 2
        issue = result["issues"][0]
        assert issue["code"] == "renderer_missing" and "[browser]" in issue["message"]
    run = Path(result["build"])
    assert not (run / ".building").exists() and (run / "traceback.txt").exists()
    assert not json.loads((run / "manifest.json").read_text())["exportable"]
    exe = tmp_path / "my-browser"
    exe.touch()
    exe.chmod(0o755)
    assert detect({"browser": {"path": str(exe)}}) == exe


def test_duplicates_and_data_alt(tmp_path):
    slides = project_files(tmp_path)
    slides.write_text(
        slides.read_text().replace(
            "    return doc",
            """    a = html('<p id="dup">a</p>')
    b = html('<p id="dup">b</p>')
    doc.sections[0].add(html(f"<article>{a}{b}</article>"))
    return doc""",
        )
    )
    issue = next(i for i in pipeline.layout(tmp_path)["issues"] if i["code"] == "html_duplicate_id")
    lines = [i + 1 for i, line in enumerate(slides.read_text().splitlines()) if 'id="dup"' in line]
    assert issue["observations"][0]["locations"] == [{"relative_path": "slides.py", "line": i} for i in lines]
    assert "範囲 [0, 1)" in str(
        figures.array(id="a", values=[7, 8], states=[figures.ArrayState(range=(0, 1), marks={"m": 0})])
    )
    assert "2 行 3 列" in str(figures.board(id="b", rows=[[1, 2, 3], [4, 5, 6]]))
    assert "A と B" in str(figures.graph(id="g", positions={"A": (0, 0), "B": (100, 0)}, edges=[("A", "B")]))
    assert "A から B" in str(figures.tree(id="t", root="A", children={"A": ["B"]}))


def test_crop_two_tiles(tmp_path):
    tiles = []
    for i, color in enumerate(["red", "blue"]):
        path = tmp_path / f"{i}.png"
        Image.new("RGB", (10, 20), color).save(path)
        tiles.append((i * 20, (i + 1) * 20, path))
    measurement = {"page": {"width": 10}, "sections": [{"id": "s", "rect": {"y": 10, "h": 20}}], "texts": []}
    images, contacts = crop_tiles(tiles, measurement, {"s": 1}, tmp_path, True)
    with Image.open(images["s"]["path"]) as image:
        assert (
            image.size == (10, 20) and image.getpixel((0, 9)) == (255, 0, 0) and image.getpixel((0, 10)) == (0, 0, 255)
        )
    assert len(contacts) == 1
    measurement["sections"].append({"id": "other", "rect": {"y": 0, "h": 10}})
    _, selected = crop_tiles(tiles, measurement, {"s": 1}, tmp_path, True)
    with Image.open(selected[0]["path"]) as contact:
        assert contact.size == (10, 20)
        assert contact.getpixel((0, 19)) == (0, 0, 255)


def test_html_build_wrap_summary():
    result = {
        "format": "html",
        "command": "build",
        "status": "built",
        "paragraphs": [
            {
                "section": "s",
                "element": "text",
                "lines": [{"text": "こ", "x": 0, "right": 10}, {"text": "れは", "x": 0, "right": 16}],
            }
        ],
        "issues": [],
    }
    assert "文節の途中" in summarize("build", result, wraps=True)
