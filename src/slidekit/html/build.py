"""HTML の構築、ブラウザーでの表示計測、確認用画像・PDF・生成記録。"""

from collections import Counter
import hashlib
import re
import tempfile
from pathlib import Path

from lxml import etree, html as dom

from .. import pipeline
from ..errors import failure_diagnostic
from ..files import json_digest, write_json
from ..pdf import open_pdf
from ..renderers import RendererError
from ..report import count_issues
from .browser import Browser, page_size
from .document import sources_of
from .generate import generate
from .images import render
from .inspection import diagnose


def _store(output, directory):
    for name, data in output.items():
        path = directory / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(data)
    return directory / "index.html"


def _environment(browser, layout, theme):
    agent = layout["page"]["user_agent"]
    match = re.search(r"Edg/([0-9.]+)", agent) or re.search(r"(?:Chrome|Chromium)/([0-9.]+)", agent)
    name = (
        "Edge"
        if "edg" in browser.path.name.lower()
        else "Chromium" if "chromium" in browser.path.name.lower() else "Chrome"
    )
    fonts = {}
    for role, data in layout["fonts"].items():
        available = {*data["available"], data["generic"]}
        chosen = next((name for name in data["candidates"] if name in available), None)
        if role in theme["font_files"]:
            chosen = "slidekit-" + role
        fonts[role] = {**data, "selected": chosen}
    return {
        "browser": {
            "name": name,
            "version": match[1] if match else agent,
            "executable": str(browser.path),
            "user_agent": agent,
        },
        "html_fonts": fonts,
    }


def evidence(output, project):
    hashes = {key: hashlib.sha256(value).hexdigest() for key, value in output.items()}

    def files(names):
        seen = set()
        todo = list(names)
        while todo:
            name = todo.pop()
            if name not in seen and name in hashes:
                seen.add(name)
                todo.extend(output.dependencies.get(name, ()))
        return {name: hashes[name] for name in sorted(seen)}

    common = files(
        [
            *output.section_assets.get(None, ()),
            *(p for p in hashes if p.startswith("assets/fonts/") or p in ("assets/slidekit.js", "assets/slidekit.css")),
        ]
    )
    root = dom.fromstring(output["index.html"].decode())
    common_hash = json_digest(
        [
            common,
            root.xpath("//head/link/@href"),
            root.xpath("//body/script/@src"),
            root.xpath("//script[@data-sk-capture]/text()"),
            root.get("lang"),
        ]
    )
    result = {}
    for sid, markup in output.sections.items():
        tree = dom.fragment_fromstring(markup)
        assets = files(output.section_assets.get(sid, ()))
        bib_items, sources = {}, {}
        documents = {d["id"]: d["path"] for d in project.config["inputs"]["documents"]}
        for value in tree.xpath(".//*[@data-sk-sources]/@data-sk-sources"):
            try:
                for src in sources_of(value, project):
                    key = src.get("bib_key")
                    if isinstance(key, str) and key in project.bibliography:
                        bib_items[key] = project.bibliography.digest(key)
                    key = src.get("document_id")
                    if isinstance(key, str) and key in documents:
                        sources[key] = project.input_files.get(documents[key])
            except ValueError:
                pass  # 出典の誤りは layout の診断にある。
        text = tree.xpath(".//text()[not(ancestor::style) and not(ancestor::script)]")
        formulas = [etree.tostring(n, encoding="unicode", with_tail=False) for n in tree.xpath(".//math|.//svg")]
        alts = tree.xpath(".//@alt|.//@aria-label|.//@data-sk-sources|.//a/@href")
        parts = {"page": json_digest([text, formulas, alts, assets]), "documents": sources, "bibliography": bib_items}
        result[sid] = (json_digest(parts), json_digest([markup, common_hash, assets]), parts)
    return result


def _verify_pdf(path, titles, document_title):
    def normalize(text):
        return "".join(text.split())

    with open_pdf(path) as document:
        text = normalize("".join(span.text for page in document for span in page.text_spans()))
    titles = [normalize(str(t)) for t in titles]
    contents = "".join(f"{number}.{title}" for number, title in enumerate(titles, 1))
    # 既定の表紙と番号付き目次の文字を、本文の見出しとして数えない。
    for prefix in (normalize(document_title) + contents, contents):
        if prefix and text.startswith(prefix):
            text = text[len(prefix) :]
            break
    for title, count in Counter(titles).items():
        if title and text.count(title) < count:
            raise RendererError(f"印刷用 PDF にページの見出しがありません: {title}")


class HTMLBuild(pipeline._Build):
    @property
    def exportable(self):
        return self.status == "built" and super().exportable

    def execute(self):
        with self.step("construct"):
            project = self.project
            scene = pipeline.construct(project)
            self.scene = pipeline._select(scene, self.spec, project)
            document = scene["document"]
            numbers = {p["id"]: p["number"] for p in self.scene["slides"]}
        with self.step("layout"):
            output = generate(document)
            self.issues.extend(i for i in output.issues if i["slide_id"] is None or i["slide_id"] in numbers)
            static = self.write_diagnostics(provisional=True)
            if self.stop_on_error and count_issues(static)["error"]:
                self.status = "stopped"
                return
            index = _store(output, self.run / "html")
            hashes = evidence(output, project)
            self.slides = [
                {
                    "id": sid,
                    "number": None if pipeline._unnumbered(self.scene) else number,
                    "content_hash": hashes[sid][0],
                    "content_parts": hashes[sid][2],
                    "visuals": {},
                }
                for sid, number in numbers.items()
            ]
            self.deck_hash = json_digest([(p["id"], p["content_hash"]) for p in self.slides])
            self.requirements = [
                {
                    "kind": "content",
                    "slide_id": p["id"],
                    "renderer": None,
                    "variant": None,
                    "evidence_hash": p["content_hash"],
                }
                for p in self.slides
            ]
        theme = project.theme["html"]
        with self.step("browser_measure"):
            browser = Browser(project.environment)
            layout = browser.measure(index, theme)
            self.environment = _environment(browser, layout, theme)
            self.layouts = layout
            write_json(self.run / "layout.json", layout)
        with self.step("browser_images"):
            directory = self.run / "renders/chrome/standard"
            pictures, contacts = render(browser, index, layout, numbers, directory, overview=not self.draft)
            write_json(self.run / "layout.json", layout)
            self.issues.extend(diagnose(layout, theme, output.locations, numbers))
            for page in self.slides:
                sid = page["id"]
                picture = pictures[sid]
                page["visuals"]["chrome:standard"] = {
                    "evidence_hash": hashes[sid][1],
                    "pixel_hash": picture["pixel_hash"],
                    "path": picture["path"].relative_to(self.run).as_posix(),
                }
                self.requirements.append(
                    {
                        "kind": "visual",
                        "slide_id": sid,
                        "renderer": "chrome",
                        "variant": "standard",
                        "evidence_hash": hashes[sid][1],
                    }
                )
            if contacts:
                self.requirements.append(
                    {
                        "kind": "overview",
                        "slide_id": None,
                        "renderer": "chrome",
                        "variant": "standard",
                        "evidence_hash": json_digest(
                            [project.config["metadata"]["title"], [hashes[p["id"]][1] for p in self.slides]]
                        ),
                    }
                )
            self.images = {
                "chrome:standard": [p["path"].relative_to(self.run).as_posix() for p in contacts or pictures.values()]
            }
        if not self.draft:
            with self.step("browser_pdf"):
                path = self.run / "deck.pdf"
                # 用紙の大きさは CSS の @page で決まる。1 ページが PDF の 1 ページになる（slidekit.css と capture.js）。
                browser.run(
                    index,
                    ["--no-pdf-header-footer", "--print-to-pdf=" + browser.filename(path)],
                    *page_size(theme),
                    "?sk-states=all",
                )
                _verify_pdf(path, [s.title for s in document.sections], project.config["metadata"]["title"])
        self.stage = "complete"
        self.status = "built"

    def result(self):
        result = super().result()
        selected = {p["id"] for p in self.slides}
        return {
            **result,
            "format": "html",
            "fallback": None,
            "paragraphs": [p for p in (self.layouts or {}).get("paragraphs", []) if p["section"] in selected],
        }


def doctor(project, progress):
    scene = None
    issues = []
    environment = {}
    stage = "construct"
    code = 0
    try:
        with progress.stage(stage):
            scene = pipeline.construct(project)
        stage = "layout"
        with progress.stage(stage):
            output = generate(scene["document"])
            issues.extend(output.issues)
        stage = "browser_measure"
        with progress.stage(stage), tempfile.TemporaryDirectory(prefix="slidekit-doctor-") as tmp:
            pipeline._check_output_locations(project)
            browser = Browser(project.environment)
            theme = project.theme["html"]
            layout = browser.measure(_store(output, Path(tmp)), theme)
            environment = _environment(browser, layout, theme)
            checks = diagnose(layout, theme, output.locations, {p["id"]: p["number"] for p in scene["slides"]})
            issues.extend(
                i
                for i in checks
                if i["code"]
                in {"html_font_unavailable", "html_asset_failed", "html_script_error", "html_external_request"}
            )
    except Exception as error:
        issues.append(failure_diagnostic(error, stage=stage, project=project))
        code = 2
    issues = pipeline._finish_issues(issues, scene)
    counts = count_issues(issues)
    code = code or int(counts["error"] > 0)
    return {
        "command": "doctor",
        "format": "html",
        "project": str(project.path),
        "status": "failed" if code else "passed",
        "environment": environment,
        "issues": issues,
        "counts": counts,
        "timings": progress.timings,
        "elapsed_seconds": progress.elapsed,
        "exit_code": code,
    }
