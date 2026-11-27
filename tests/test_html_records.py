"""HTML の確認・反映・復旧を、ブラウザーを起動せずに検証する。"""

import json
from pathlib import Path

from PIL import Image
import pytest
from reportlab.pdfgen.canvas import Canvas

from slidekit import pipeline, records, runs
from slidekit.config import load_project
from slidekit.files import file_hash
from slidekit.html import build as builder, generate
from slidekit.report import summarize


class Browser:
    path = Path("chromium")
    version = "123"
    color = "white"

    def __init__(self, environment):
        pass

    def measure(self, index, theme):
        sections = [{"id": sid, "rect": {"x": 0, "y": i * 20, "w": 100, "h": 20}} for i, sid in enumerate(("a", "b"))]
        return {
            "page": {
                "width": 100,
                "height": 60,
                "document_height": 50,
                "body": sections[0]["rect"],
                "user_agent": "Chromium/" + self.version,
            },
            "sections": sections,
            "elements": [],
            "texts": [],
            "errors": [],
            "assets": [],
            "external": [],
            "fonts": {},
            "paragraphs": [],
            "unchecked": [{"tag": "canvas", "element": "canvas", "section": "a", "rect": sections[0]["rect"]}],
        }

    def filename(self, path):
        return str(path)

    def run(self, index, flags, width, height, query):
        for flag in flags:
            if flag.startswith("--screenshot="):
                Image.new("RGB", (width, height), self.color).save(flag.split("=", 1)[1])
            if flag.startswith("--print-to-pdf="):
                page = Canvas(flag.split("=", 1)[1])
                page.drawString(100, 500, "Alpha Beta")
                page.save()


@pytest.fixture
def project(tmp_path, monkeypatch):
    monkeypatch.setattr(builder, "Browser", Browser)
    (tmp_path / "deck.toml").write_text('format="html"\n[metadata]\ntitle="Test"\nauthor="Tests"')
    (tmp_path / "slides.py").write_text("""from slidekit.html import Document, html
def build(context):
    d=Document(context)
    s=d.section(id="a",title="Alpha")
    s.text(id="text",text="First")
    s.add(html('<canvas id="canvas"></canvas>'))
    d.section(id="b",title="Beta").text(id="second",text="Second")
    return d
""")
    return tmp_path


def build(project, **options):
    value = pipeline.build(project, **options)
    assert value["status"] == "built", value
    return Path(value["build"])


def record(run):
    return records.record_review(run, "visual,content,overview", "all", "試験", "試験用画像と本文", variant="all")


def test_review_carry_and_status(project, monkeypatch):
    first = build(project)
    status = records.review_status(first)
    assert "canvas" in summarize("review status", status)
    assert "2 ページ" in summarize("review status", status) and "節" not in summarize("review status", status)
    with pytest.raises(records.RecordError, match="standard"):
        records.record_review(first, "visual", "all", "試験", "画像", "fallback")
    assert len(record(first)["records"]) == 5
    monkeypatch.setattr(Browser, "version", "124")
    monkeypatch.setattr(Browser, "color", "silver")
    same = build(project)
    assert records.check_build(same, final=True)["exit_code"] == 0
    assert records.review_status(same)["summary"]["reviews"]["carried"] == 5
    changes = records.carry_reviews_auto(same)["environment_changes"]
    assert any(c["item"] == "ブラウザーの版" for c in changes)
    source = project / "slides.py"
    source.write_text(source.read_text().replace('text="Second"', 'text="Revised"'))
    changed = build(project)
    groups = records.review_status(changed)["reviews"]
    assert [(g["kind"], g["satisfied"]) for g in groups] == [("visual", 1), ("overview", 0), ("content", 1)]
    assert groups[-1]["pending"][0]["reason"] == "本文の変更"
    assert records.review_sheet(changed)["slides"] == ["b"]
    with pytest.raises(records.RecordError):
        records.review_sheet(changed, variant="fallback")
    manual = build(project, carry_from="none")
    assert len(records.carry_reviews(first, manual)["records"]) == 2


def test_export_and_check(project):
    run = build(project)
    assert records.check_build(run)["exit_code"] == 0
    assert records.check_build(run, final=True)["exit_code"] == 1
    assert records.export_build(run)["exit_code"] == 1
    exported = records.export_build(run, unreviewed=True)
    record_path = Path(exported["record"])
    adoption = json.loads(record_path.read_text())
    assert len(adoption["unreviewed"]) == 5
    assert set(adoption["artifacts"]) == {
        "document.pdf",
        *[p.relative_to(project).as_posix() for p in (project / "html").rglob("*") if p.is_file()],
    }
    assert all(file_hash(project / name) == digest for name, digest in adoption["artifacts"].items())
    record(run)
    assert records.export_build(run)["exit_code"] == 0
    assert "unreviewed" not in json.loads(record_path.read_text())
    assert run.name in [v["run_id"] for v in runs.clean_runs(load_project(project), keep=0)["protected"]]
    css = run / "html/assets/slidekit.css"
    css.write_bytes(b"edited")
    assert records.export_build(run, unreviewed=True)["exit_code"] == 2
    css.write_bytes((project / "html/assets/slidekit.css").read_bytes())
    (run / "html/extra").write_bytes(b"extra")
    assert records.check_build(run, final=True)["exit_code"] == 2


@pytest.mark.parametrize("error", [OSError, KeyboardInterrupt])
def test_directory_recovery(project, monkeypatch, error):
    first = build(project)
    records.export_build(first, unreviewed=True)
    html = project / "html"
    (html / "obsolete").write_text("old")
    old = (html / "index.html").read_bytes()
    path = project / "slides.py"
    path.write_text(path.read_text().replace("First", "Updated"))
    second = build(project)
    original = records.os.replace

    def interrupt(source, target):
        if Path(target) == project / "document.pdf":
            raise error("interrupted")
        return original(source, target)

    with monkeypatch.context() as m:
        m.setattr(records.os, "replace", interrupt)
        with pytest.raises(error):
            records.export_build(second, unreviewed=True)
    if error is KeyboardInterrupt:
        records._recover_pending(project / "out", str(project / "deck.toml"))
    assert (html / "index.html").read_bytes() == old and (html / "obsolete").is_file()
    exported = records.export_build(second, unreviewed=True)
    assert exported["exit_code"] == 0 and not (html / "obsolete").exists()
    assert (Path(exported["history"]) / "previous-html/obsolete").read_text() == "old"
    cleaned = runs.clean_runs(load_project(project), keep=0)
    assert len(cleaned["protected"]) == 2
    # HTML の実行を別の資料の実行と扱わない（採用していない実行は整理の候補になる）。
    assert not [v for v in cleaned["protected"] if {"other_project", "unknown_project"} & set(v["reason_codes"])]


def test_warning_acceptance_revoke_and_errors(project):
    path = project / "slides.py"
    original = path.read_text()
    path.write_text(original.replace('<canvas id="canvas"></canvas>', '<svg id="raw" width="10" height="10"></svg>'))
    run = build(project)
    warning = next(i for i in records.review_status(run)["warnings"]["pending"] if i["code"] == "html_missing_alt")
    assert records.export_build(run, unreviewed=True)["exit_code"] == 1
    accepted = records.accept_warnings(
        run, reviewer="試験", reason="許容の試験", diagnostic_ids=[warning["diagnostic_id"]]
    )
    assert records.review_status(run)["warnings"]["accepted"] == 1
    assert records.export_build(run, unreviewed=True)["exit_code"] == 0
    records.revoke_review(run, accepted["batch"], "試験", "取消の試験")
    assert records.review_status(run)["warnings"]["pending"]
    path.write_text(original.replace('id="second"', 'id="text"'))
    invalid = build(project)
    assert any(i.get("code") == "html_duplicate_id" for i in records.check_build(invalid)["issues"])
    assert records.export_build(invalid, unreviewed=True)["exit_code"] == 1


def test_input_below_destination(project):
    (project / "html").mkdir()
    asset = project / "html/input.txt"
    asset.write_text("input")
    with (project / "deck.toml").open("a") as stream:
        stream.write('\n[[inputs.documents]]\nid="src"\npath="html/input.txt"')
    with pytest.raises(ValueError, match="出力先"):
        load_project(project)


def test_published_example_matches_source():
    root = Path(__file__).resolve().parents[1] / "examples/binary_search_html"
    project = load_project(root / "src")
    assert pipeline.layout(project.path)["exit_code"] == 0
    output = generate(pipeline.construct(project)["document"])
    assert {
        p.relative_to(root / "html").as_posix(): p.read_bytes() for p in (root / "html").rglob("*") if p.is_file()
    } == dict(output.items())
    adopted = json.loads((root / "src/deliverables.json").read_text())
    assert "unreviewed" not in adopted
    assert all(file_hash(project.root / name) == digest for name, digest in adopted["artifacts"].items())
