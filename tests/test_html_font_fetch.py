"""数式用フォントの取得、保存と HTML への同梱。通常の試験は合成した書体を使用する。"""

from concurrent.futures import ThreadPoolExecutor
from dataclasses import replace
import hashlib
from io import BytesIO
import json
import os
from pathlib import Path
from threading import Barrier
import tomllib
from types import SimpleNamespace
from urllib.error import URLError
from zipfile import ZipFile

import pytest

from slidekit import __version__, pipeline, report
from slidekit.cli import main
from slidekit.config import load_project
from slidekit.errors import InputError
from slidekit.html import font_fetch, generate
from synthetic_fonts import make_font

NAME = "noto-sans-math"


@pytest.fixture
def project(tmp_path):
    root = tmp_path / "document"
    root.mkdir()
    (root / "deck.toml").write_text('format = "html"\n[metadata]\ntitle = "Test"\nauthor = "Test"')
    (root / "slides.py").write_text(
        "from slidekit.html import Document\ndef build(context):\n"
        '    doc = Document(context)\n    doc.section(id="s", title="Test").equation(id="eq", expression="x")\n'
        "    return doc\n"
    )
    return root


@pytest.fixture
def archive(tmp_path, monkeypatch):
    template = font_fetch.RELEASES[NAME]
    face = make_font(tmp_path / "test.ttf", "Test", {"x": (600, 0, 700)}).read_bytes()
    license = b"Test license\n"
    stream = BytesIO()
    with ZipFile(stream, "w") as zipped:
        zipped.writestr(template.regular.member, face)
        zipped.writestr(template.license_file.member, license)
        zipped.writestr("unused.txt", "unused")
    data = stream.getvalue()

    def entry(member, value):
        return replace(member, size=len(value), sha256=hashlib.sha256(value).hexdigest())

    release = replace(
        template,
        size=len(data),
        sha256=hashlib.sha256(data).hexdigest(),
        regular=entry(template.regular, face),
        license_file=entry(template.license_file, license),
    )
    monkeypatch.setitem(font_fetch.RELEASES, NAME, release)
    monkeypatch.setattr(font_fetch, "_download", lambda _: data)
    return release, data, face, license


def forbid_network(*args, **kwargs):
    pytest.fail("取得処理が呼ばれた")


def test_fetch_and_bundle(project, archive, monkeypatch, capsys):
    release, _, face, license = archive
    theme = project / "styles/theme.toml"
    theme.parent.mkdir()
    theme.write_text("")
    deck = project / "deck.toml"
    deck.write_text('theme = "styles/theme.toml"\n' + deck.read_text())
    initial = deck.read_bytes()
    assert main(["fonts", "fetch", "--project", str(deck), "--json"]) == 0
    data = json.loads(capsys.readouterr().out)
    assert data["theme"] == str(theme) and data["status"] == "written"
    assert not theme.read_bytes() and deck.read_bytes() == initial
    folder = theme.parent / "fonts"
    assert {p.name: p.read_bytes() for p in folder.iterdir()} == {
        release.regular.filename: face,
        release.license_file.filename: license,
    }
    spec = tomllib.loads(data["settings"])["html"]["font_files"]["math"]
    assert spec == {"regular": "fonts/" + release.regular.filename, "license": "fonts/" + release.license_file.filename}
    monkeypatch.setattr(font_fetch, "_download", forbid_network)
    assert main(["fonts", "fetch", "--project", str(project), "--font", NAME]) == 0
    output = capsys.readouterr().out
    assert all(
        text in output
        for text in ("取得済み", release.family, release.version, release.license, release.url, data["settings"])
    )
    theme.write_text(data["settings"])
    assert pipeline.layout(project)["exit_code"] == 0
    html = generate(pipeline.construct(load_project(project))["document"])
    assert html["assets/fonts/math-regular.ttf"] == face
    assert html["assets/fonts/math-license.txt"] == license


def test_destination_relative_to_project_and_no_theme(project, archive, capsys):
    release = archive[0]
    name = "data/fonts"
    assert main(["fonts", "fetch", "--project", str(project), "--dir", name]) == 0
    output = capsys.readouterr().out
    assert 'theme = "theme.toml"' in output and f"{name}/{release.regular.filename}" in output
    assert not (project / "theme.toml").exists()
    assert (project / name / release.license_file.filename).is_file()


@pytest.mark.parametrize("existing", ["regular", "license_file"])
def test_partial_install_and_conflict(project, archive, existing, monkeypatch):
    release, _, face, license = archive
    directory = project / "fonts"
    directory.mkdir()
    path = directory / getattr(release, existing).filename
    path.write_bytes(b"different")
    with monkeypatch.context() as patch:
        patch.setattr(font_fetch, "_download", forbid_network)
        with pytest.raises(InputError, match="内容の異なる"):
            font_fetch.fetch(project, NAME)
    assert list(directory.iterdir()) == [path] and path.read_bytes() == b"different"
    path.write_bytes(face if existing == "regular" else license)
    assert font_fetch.fetch(project, NAME)["exit_code"] == 0
    assert len(list(directory.iterdir())) == 2


@pytest.mark.parametrize(
    "damage", ["archive-hash", "archive-size", "invalid-zip", "missing-member", "member-size", "member-hash"]
)
def test_corrupt_archive_saves_nothing(project, archive, damage, monkeypatch):
    release, data, _, _ = archive
    if damage == "archive-hash":
        release = replace(release, sha256="0" * 64)
    elif damage == "archive-size":
        release = replace(release, size=release.size + 1)
    elif damage == "invalid-zip":
        data = b"invalid"
        monkeypatch.setattr(font_fetch, "_download", lambda _: data)
        release = replace(release, size=len(data), sha256=hashlib.sha256(data).hexdigest())
    else:
        change = {
            "missing-member": {"member": "missing.txt"},
            "member-size": {"size": 1},
            "member-hash": {"sha256": "0" * 64},
        }
        release = replace(release, license_file=replace(release.license_file, **change[damage]))
    monkeypatch.setitem(font_fetch.RELEASES, NAME, release)
    with pytest.raises(InputError):
        font_fetch.fetch(project, NAME)
    assert not (project / "fonts").exists()


def test_network_failure_manual_install(project, monkeypatch, capsys):
    release = font_fetch.RELEASES[NAME]

    def offline(_):
        raise URLError("offline")

    monkeypatch.setattr(font_fetch, "_download", offline)
    args = ["fonts", "fetch", "--project", str(project)]
    assert main(args) == 2
    text = capsys.readouterr().out
    assert all(
        s in text
        for s in (
            "offline",
            "手で配置",
            release.url,
            release.regular.member,
            release.license_file.filename,
            "fonts/" + release.regular.filename,
            "[html.font_files.math]",
            "終了コード 2",
        )
    )
    assert main([*args, "--json"]) == 2
    result = json.loads(capsys.readouterr().out)
    assert result["files"]["regular"]["member"] == release.regular.member and result["source"] == release.url
    assert not (project / "fonts").exists()


@pytest.mark.parametrize("directory", ["..", "out/subdir", "html/fonts", "document.pdf", "deliverables.json"])
def test_protected_directories(project, directory, monkeypatch):
    monkeypatch.setattr(font_fetch, "_download", forbid_network)
    with pytest.raises(InputError, match="保存先"):
        font_fetch.fetch(project, NAME, directory)


def test_link_to_outside_and_deliverable_file(project, tmp_path, monkeypatch):
    monkeypatch.setattr(font_fetch, "_download", forbid_network)
    fonts = project / "fonts"
    fonts.mkdir()
    path = fonts / font_fetch.RELEASES[NAME].regular.filename
    path.symlink_to(tmp_path / "outside")
    with pytest.raises(InputError, match="範囲外"):
        font_fetch.fetch(project, NAME)
    path.unlink()
    with (project / "deck.toml").open("a") as stream:
        stream.write(f'\n[deliverables]\npdf = "fonts/{path.name}"')
    with pytest.raises(InputError, match="完成物"):
        font_fetch.fetch(project, NAME)


def test_invalid_requests_and_offline_layout(project, monkeypatch, capsys):
    monkeypatch.setattr(font_fetch, "_download", forbid_network)
    assert main(["fonts", "fetch", "--project", str(project), "--font", "unknown"]) == 2
    assert NAME in capsys.readouterr().out
    pptx = Path(__file__).resolve().parents[1] / "examples/binary_search/src"
    assert main(["fonts", "fetch", "--project", str(pptx)]) == 2
    assert "HTML" in capsys.readouterr().out
    assert pipeline.layout(project)["exit_code"] == 0


@pytest.mark.parametrize("existing_directory", [True, False])
def test_concurrent_fetch_keeps_both_files(project, archive, monkeypatch, existing_directory):
    release, data, face, license = archive
    folder = project / "fonts"
    if existing_directory:
        folder.mkdir()
    ready = Barrier(2)

    def download(_):
        ready.wait(timeout=10)
        return data

    monkeypatch.setattr(font_fetch, "_download", download)
    with ThreadPoolExecutor(max_workers=2) as pool:
        futures = [pool.submit(font_fetch.fetch, project, NAME) for _ in range(2)]
        assert all(future.result()["exit_code"] == 0 for future in futures)
    assert {p.name: p.read_bytes() for p in folder.iterdir()} == {
        release.regular.filename: face,
        release.license_file.filename: license,
    }


def test_destination_changed_while_downloading(project, archive, monkeypatch, tmp_path):
    outside = tmp_path / "outside"
    outside.mkdir()

    def download(_):
        (project / "fonts").symlink_to(outside, target_is_directory=True)
        return archive[1]

    monkeypatch.setattr(font_fetch, "_download", download)
    with pytest.raises(InputError, match="範囲外"):
        font_fetch.fetch(project, NAME)
    assert not list(outside.iterdir())


def test_existing_directory_without_hardlinks(project, archive, monkeypatch):
    import errno

    folder = project / "fonts"
    folder.mkdir()

    def unsupported(src, dest):
        raise OSError(errno.ENOTSUP, "hardlinks")

    monkeypatch.setattr(font_fetch.os, "link", unsupported)
    assert font_fetch.fetch(project, NAME)["status"] == "written"
    assert (folder / archive[0].regular.filename).read_bytes() == archive[2]
    assert (folder / archive[0].license_file.filename).read_bytes() == archive[3]


def test_save_failure_preserves_previous_files(project, archive, monkeypatch):
    folder = project / "fonts"
    folder.mkdir()
    other = folder / "other.txt"
    other.write_bytes(b"previous")
    real_link = os.link

    def fail_second(src, dest):
        if dest.name == archive[0].license_file.filename:
            raise OSError("full")
        real_link(src, dest)

    monkeypatch.setattr(font_fetch.os, "link", fail_second)
    with pytest.raises(InputError, match="full"):
        font_fetch.fetch(project, NAME)
    assert list(folder.iterdir()) == [other] and other.read_bytes() == b"previous"


@pytest.mark.parametrize("length", [None, "200"])
def test_download_limits_and_request(monkeypatch, length):
    release = replace(font_fetch.RELEASES[NAME], size=10)

    class Response(BytesIO):
        headers = {} if length is None else {"Content-Length": length}
        count = 0

        def read1(self, size):
            chunk = super().read1(size)
            self.count += len(chunk)
            return chunk

    response = Response(b"x" * 200)

    def connect(req, timeout):
        assert req.full_url == release.url
        assert req.header_items() == [("User-agent", f"slidekit/{__version__}")]
        assert 0 < timeout < 60
        return response

    monkeypatch.setattr(font_fetch, "build_opener", lambda _: SimpleNamespace(open=connect))
    with pytest.raises(InputError, match="大きさ"):
        font_fetch._download(release)
    assert response.count == (11 if length is None else 0)
    with pytest.raises(URLError, match="HTTPS"):
        font_fetch._download(replace(release, url="http://example.invalid/font"))
    with pytest.raises(URLError, match="HTTPS"):
        font_fetch._HTTPSRedirect().redirect_request(None, None, 302, "", {}, "http://example.invalid/font")


@pytest.mark.parametrize("command", ["doctor", "build"])
def test_math_font_next_operation(command, project):
    issue = {"severity": "warning", "code": "html_font_unavailable", "observations": [{"role": "body"}]}
    result = {
        "command": command,
        "status": "passed" if command == "doctor" else "built",
        "format": "html",
        "project": str(project / "deck.toml"),
        "issues": [issue],
        "exit_code": 0,
    }
    advice = "slidekit fonts fetch --project"
    assert advice not in report.summarize(command, result).split("次の操作")[-1]
    issue["observations"].append({"role": "math"})
    assert advice in report.summarize(command, result).split("次の操作")[-1]


@pytest.mark.network
@pytest.mark.skipif(os.environ.get("SLIDEKIT_TEST_NETWORK") != "1", reason="配布元に接続する任意の試験")
def test_fetch_from_publisher(project):
    release = font_fetch.RELEASES[NAME]
    result = font_fetch.fetch(project, NAME)
    assert result["exit_code"] == 0, result.get("message")
    for entry in (release.regular, release.license_file):
        data = (project / "fonts" / entry.filename).read_bytes()
        assert len(data) == entry.size and hashlib.sha256(data).hexdigest() == entry.sha256
