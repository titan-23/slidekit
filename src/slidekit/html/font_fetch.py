"""配布元と SHA-256 を固定した数式用フォントを、資料の入力として取得する。"""

from dataclasses import dataclass
import errno
import hashlib
from http.client import HTTPException
from io import BytesIO
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from time import monotonic
from urllib.error import URLError
from urllib.parse import urlsplit
from urllib.request import HTTPRedirectHandler, Request, build_opener
from zipfile import BadZipFile, ZipFile

from .. import __version__
from ..config import BUNDLED, load_project
from ..errors import InputError
from ..files import file_hash


@dataclass(frozen=True)
class Member:
    member: str
    filename: str
    size: int
    sha256: str


@dataclass(frozen=True)
class Release:
    family: str
    version: str
    license: str
    url: str
    size: int
    sha256: str
    regular: Member
    license_file: Member


RELEASES = {
    "noto-sans-math": Release(
        "Noto Sans Math",
        "3.000",
        "SIL Open Font License 1.1",
        "https://github.com/notofonts/math/releases/download/NotoSansMath-v3.000/NotoSansMath-v3.000.zip",
        2498094,
        "ac351837b41f8a897f020b97fb0f075ad574c1e9669fb5839ada1f92fd748356",
        Member(
            "NotoSansMath/unhinted/otf/NotoSansMath-Regular.otf",
            "NotoSansMath-Regular.otf",
            479308,
            "a3a3904ede36039d4ba8177ec0aa9cf90653e7c7927d74d766bf31ea26e2a7c1",
        ),
        Member(
            "OFL.txt",
            "NotoSansMath-OFL.txt",
            4380,
            "c9c63b8ed6cf76b2ce0c58b241acfc1195c2c928334c989c7047cbdac58773d9",
        ),
    )
}


def _require_https(url):
    if urlsplit(url).scheme != "https":
        raise URLError("取得元と転送先には HTTPS が必要です")


class _HTTPSRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        _require_https(newurl)
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def _download(release):
    _require_https(release.url)
    request = Request(release.url, headers={"User-Agent": f"slidekit/{__version__}"})
    deadline = monotonic() + 60
    with build_opener(_HTTPSRedirect()).open(request, timeout=15) as response:
        length = response.headers.get("Content-Length")
        if length is not None and length.strip() != str(release.size):
            raise InputError("アーカイブの大きさが一覧と一致しません")
        data = bytearray()
        while len(data) < release.size:
            if monotonic() >= deadline:
                raise TimeoutError("フォントの取得が制限時間を超えました")
            block = response.read1(min(65536, release.size - len(data)))
            if not block:
                break
            data.extend(block)
        # 長さのない応答でも、上限を超えた内容をバッファーに加えない。
        if length is None and len(data) == release.size and response.read1(1):
            raise InputError("アーカイブが大きさの上限を超えています")
    return data


def _members(release, data):
    if len(data) != release.size or hashlib.sha256(data).hexdigest() != release.sha256:
        raise InputError("アーカイブの大きさまたは SHA-256 が一覧と一致しません")
    contents = {}
    try:
        with ZipFile(BytesIO(data)) as archive:
            for entry in (release.regular, release.license_file):
                info = archive.getinfo(entry.member)
                if info.file_size != entry.size:
                    raise InputError(f"ファイルの大きさが一覧と一致しません: {entry.member}")
                value = archive.read(info)
                if len(value) != entry.size or hashlib.sha256(value).hexdigest() != entry.sha256:
                    raise InputError(f"ファイルの内容が一覧と一致しません: {entry.member}")
                contents[entry] = value
    except (BadZipFile, KeyError) as error:
        raise InputError(f"アーカイブを展開できません: {error}") from error
    return contents


def _existing(path, entry):
    if not path.exists() and not path.is_symlink():
        return False
    if not path.is_file() or path.stat().st_size != entry.size or file_hash(path) != entry.sha256:
        raise InputError(f"保存先に内容の異なるファイルがあります: {path}")
    return True


def _publish(staged, path):
    identity = staged.stat()
    try:
        os.link(staged, path)
        return identity
    except OSError as error:
        if error.errno not in (errno.EPERM, errno.ENOTSUP, errno.ENOSYS) and getattr(error, "winerror", None) != 1:
            raise
    # FAT などでハードリンクを作れない場合も、既存のファイルを置き換えない。
    stream = path.open("xb")
    try:
        with stream:
            stream.write(staged.read_bytes())
            return os.fstat(stream.fileno())
    except BaseException:
        path.unlink()
        raise


def _install(directory, contents):
    # 新しいディレクトリは 2 ファイルをそろえてから一度に公開する。
    parent = directory if directory.is_dir() else directory.parent
    parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix=".slidekit-fonts-", dir=parent) as work:
        staged = Path(work) / "fonts"
        staged.mkdir()
        for entry, value in contents.items():
            (staged / entry.filename).write_bytes(value)
        if not directory.exists():
            try:
                staged.rename(directory)
                return
            except OSError:
                if not directory.is_dir():
                    raise
        # 既存のディレクトリでは同名のファイルを置き換えず、今回追加した分だけを失敗時に戻す。
        added = []
        try:
            for entry in contents:
                path = directory / entry.filename
                try:
                    created = _publish(staged / entry.filename, path)
                except FileExistsError:
                    if not _existing(path, entry):
                        raise
                else:
                    added.append((path, created))
        except BaseException:
            for path, created in added:
                if path.exists() and os.path.samestat(path.stat(), created):
                    path.unlink()
            raise


def _check_destination(project, directory, files):
    outputs = [project.output_dir, *map(Path, project.config["deliverables"].values())]
    for path in (directory, *files):
        real = path.resolve()
        if not any(real.is_relative_to(root) for root in project.read_roots):
            raise InputError(f"保存先が inputs.read_roots の範囲外です: {path}")
        if any(
            real.is_relative_to(output) or (path != directory and output.is_relative_to(real)) for output in outputs
        ):
            raise InputError(f"保存先が実行保存先または完成物と重なっています: {path}")
    for parent in (directory, *directory.parents):
        if parent.exists():
            if not parent.is_dir():
                raise InputError(f"保存先はディレクトリで指定してください: {parent}")
            break


def fetch(project_path, name, directory=None):
    project = load_project(project_path)
    if project.config["format"] != "html":
        raise InputError("fonts fetch は HTML の資料で使用できます")
    if name not in RELEASES:
        raise InputError(f"取得できないフォント名です: {name}。使用できる名前: {', '.join(RELEASES)}")
    release = RELEASES[name]
    theme = project.config["theme"]
    theme = None if theme == BUNDLED["theme"][1] else Path(theme)
    base = theme.parent if theme else project.root
    directory = (base / "fonts" if directory is None else project.root / Path(directory).expanduser()).resolve()
    entries = {"regular": release.regular, "license": release.license_file}
    paths = {key: directory / entry.filename for key, entry in entries.items()}
    _check_destination(project, directory, paths.values())
    try:
        settings = ["[html.font_files.math]"]
        for key, path in paths.items():
            relative = Path(os.path.relpath(path, base)).as_posix()
            settings.append(f"{key} = {json.dumps(relative, ensure_ascii=False)}")
    except ValueError as error:
        raise InputError(f"テーマから保存先への相対パスを作成できません: {error}") from error
    result = {
        "command": "fonts fetch",
        "font": name,
        "family": release.family,
        "version": release.version,
        "license": release.license,
        "source": release.url,
        "archive_sha256": release.sha256,
        "files": {
            key: {"member": entry.member, "path": str(paths[key]), "sha256": entry.sha256}
            for key, entry in entries.items()
        },
        "theme": str(theme) if theme else None,
        "theme_setup": (
            None
            if theme
            else 'deck.toml と同じ場所に theme.toml を作成し、deck.toml の最上位に theme = "theme.toml" を指定してください。'
        ),
        "settings": "\n".join(settings),
    }
    try:
        present = [_existing(paths[key], entry) for key, entry in entries.items()]
    except OSError as error:
        raise InputError(f"保存先を確認できません: {error}") from error
    if all(present):
        return {**result, "status": "unchanged", "exit_code": 0}
    try:
        data = _download(release)
    except (OSError, HTTPException) as error:
        return {**result, "status": "failed", "message": f"取得に失敗しました: {error}", "exit_code": 2}
    try:
        contents = _members(release, data)
        _check_destination(project, directory, paths.values())
        _install(directory, contents)
    except OSError as error:
        raise InputError(f"フォントとライセンスを保存できません: {error}") from error
    return {**result, "status": "written", "exit_code": 0}
