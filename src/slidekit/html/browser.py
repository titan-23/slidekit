"""インストール済みの Chromium 系ブラウザーを専用の一時プロファイルで起動する。"""

import json
import math
import os
from pathlib import Path, PureWindowsPath
import platform
import re
import shutil
import signal
import subprocess
import tempfile
from urllib.parse import quote

from lxml import html as dom

from ..renderers import RendererError, _unix_path, _windows_path

TIMEOUT = 45
TILE_HEIGHT = 8192
MARGIN = 48
# ページの枠が本文の幅の外側に広がる量（slidekit.css の内側の余白 32px と枠線 1px）。MARGIN より小さくする。
PANEL_OUTSET = 33
MEASURE_ID = "slidekit-measurement"


def detect(environment):
    specified = environment.get("browser", {}).get("path")
    if specified:
        path = _unix_path(specified) if os.name != "nt" and PureWindowsPath(specified).drive else Path(specified)
        candidates = [path]
    else:
        candidates = [
            Path(p)
            for name in (
                "google-chrome",
                "google-chrome-stable",
                "chromium",
                "chromium-browser",
                "microsoft-edge",
                "chrome.exe",
                "msedge.exe",
            )
            if (p := shutil.which(name))
        ]
        if os.name == "nt" or "microsoft" in platform.release().lower():
            roots = (
                [Path(os.environ[k]) for k in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA") if k in os.environ]
                if os.name == "nt"
                else [Path("/mnt/c/Program Files"), Path("/mnt/c/Program Files (x86)")]
            )
            candidates += [
                root / suffix
                for suffix in (
                    "Google/Chrome/Application/chrome.exe",
                    "Microsoft/Edge/Application/msedge.exe",
                    "Chromium/Application/chrome.exe",
                )
                for root in roots
            ]
        if platform.system() == "Darwin":
            candidates += [
                Path(f"/Applications/{name}.app/Contents/MacOS/{name}")
                for name in ("Google Chrome", "Microsoft Edge", "Chromium")
            ]
    for path in candidates:
        if path.is_file() and os.access(path, os.X_OK):
            return path.absolute()
    raise RendererError(
        "Chrome、Edge または Chromium の実行ファイルを environment.toml の [browser] path に指定してください",
        code="renderer_missing",
    )


def page_height(theme):
    """ページ（枠）の高さ（px）。テーマの page_height_px。指定がなければ、枠の幅に対して 4:3 にする。"""
    specified = theme.get("page_height_px")
    if specified is not None:
        return math.ceil(specified)
    return round((math.ceil(theme["width_px"]) + 2 * PANEL_OUTSET) * 3 / 4)


def page_size(theme):
    """ウィンドウと印刷用の用紙の寸法（px）。用紙は、ページの枠の周囲に同じ幅の余白を取った大きさにする。"""
    width = math.ceil(theme["width_px"]) + 2 * MARGIN
    return width, page_height(theme) + 2 * (MARGIN - PANEL_OUTSET)


class Browser:
    def __init__(self, environment):
        self.path = detect(environment)
        self.windows_guest = os.name != "nt" and self.path.suffix.lower() == ".exe"
        self.temp = None
        if self.windows_guest:
            # 固定の環境変数を読む。資料のパスやブラウザーの引数をシェルに渡さない。
            command = shutil.which("cmd.exe") or "/mnt/c/Windows/System32/cmd.exe"
            result = subprocess.run(
                [command, "/d", "/u", "/c", "set TEMP"], cwd="/mnt/c", capture_output=True, check=True, timeout=10
            )
            values = dict(line.split("=", 1) for line in result.stdout.decode("utf-16-le").splitlines() if "=" in line)
            self.temp = _unix_path(values["TEMP"])

    def filename(self, path):
        return _windows_path(path) if self.windows_guest else str(path.resolve())

    def run(self, page, flags, width, height, query=""):
        url = page.resolve().as_uri()
        if self.windows_guest:
            windows = PureWindowsPath(self.filename(page)).as_posix()
            url = "file:" + ("" if windows.startswith("//") else "///") + quote(windows, safe="/:")
        directory = tempfile.TemporaryDirectory(prefix="slidekit-browser-", dir=self.temp, delete=False)
        work = Path(directory.name)
        proc = None
        try:
            profile = self.filename(work / "profile")
            flags = [
                "--headless=new",
                "--disable-gpu",
                "--no-first-run",
                "--no-default-browser-check",
                "--disable-background-networking",
                "--disable-component-update",
                "--disable-sync",
                "--proxy-server=127.0.0.1:9",
                "--proxy-bypass-list=<-loopback>",
                "--host-resolver-rules=MAP * ~NOTFOUND",
                "--hide-scrollbars",
                "--force-device-scale-factor=1",
                "--force-prefers-reduced-motion",
                "--virtual-time-budget=5000",
                f"--timeout={(TIMEOUT-1)*1000}",
                f"--user-data-dir={profile}",
                f"--window-size={width},{height}",
                *flags,
                url + query,
            ]
            if self.windows_guest:
                flags = [
                    "--enable-logging",
                    "--vmodule=webrtc_event_log_manager=1,platform_auth_provider_manager=1",
                    "--log-file=" + self.filename(work / "browser.log"),
                    *flags,
                ]
            proc = subprocess.Popen(
                [self.path, *flags], stdout=subprocess.PIPE, stderr=subprocess.PIPE, start_new_session=os.name != "nt"
            )
            try:
                out, err = proc.communicate(timeout=TIMEOUT)
            except BaseException as exc:
                self._stop(proc, work)
                if isinstance(exc, subprocess.TimeoutExpired):
                    raise RendererError("ブラウザーが制限時間を超えました", code="renderer_timeout") from exc
                raise
            if proc.returncode:
                raise RendererError("ブラウザーの起動に失敗しました: " + err.decode(errors="replace")[-800:])
            return out
        finally:
            if proc is None or proc.poll() is not None:
                directory.cleanup()

    def _stop(self, proc, work):
        if proc.poll() is not None:
            return
        try:
            if self.windows_guest or os.name == "nt":
                # WSL の Popen.pid は中継プロセス。専用ログから、この起動の Chrome 本体を識別する。
                pid = self._browser_pid(work / "browser.log") if self.windows_guest else str(proc.pid)
                if pid and proc.poll() is None:
                    command = shutil.which("taskkill.exe") or "/mnt/c/Windows/System32/taskkill.exe"
                    subprocess.run(
                        [command, "/PID", pid, "/FI", "IMAGENAME eq " + self.path.name, "/T", "/F"],
                        capture_output=True,
                        timeout=10,
                    )
            else:
                try:
                    os.killpg(proc.pid, signal.SIGKILL)
                except ProcessLookupError:
                    pass
            proc.communicate(timeout=10)
        except (OSError, subprocess.TimeoutExpired) as error:
            raise RendererError(
                f"制限時間内に専用ブラウザーの終了を確認できません。一時ファイルの保存先: {work}",
                code="renderer_timeout",
            ) from error

    @staticmethod
    def _browser_pid(log):
        if log.is_file():
            with log.open(encoding="utf-8", errors="replace") as lines:
                for line in lines:
                    if ":CONSOLE" in line:
                        break
                    match = re.match(
                        r"^\[(\d+):\d+:[\d/.]+:VERBOSE1:chrome[\\/]browser[\\/](?:media[\\/]webrtc[\\/]webrtc_event_log_manager|enterprise[\\/]platform_auth[\\/]platform_auth_provider_manager)\.cc:\d+\]",
                        line,
                    )
                    if match:
                        return match[1]
        return None

    def measure(self, index, theme):
        settings = json.dumps(theme["fonts"], ensure_ascii=True).replace("<", "\\u003c")
        script = (
            Path(__file__).with_name("measure.js").read_text(encoding="utf-8").replace("/*FONT_STACKS*/{}", settings)
        )
        source = index.read_bytes().replace(b"<head>", b"<head><script>" + script.encode() + b"</script>", 1)
        # 同じフォルダーに置き、相対 URL の基準を完成物とそろえる。
        with tempfile.NamedTemporaryFile(dir=index.parent, prefix=".measure-", suffix=".html", delete=False) as stream:
            copy = Path(stream.name)
        try:
            copy.write_bytes(source)
            data = self.run(copy, ["--dump-dom"], page_size(theme)[0], TILE_HEIGHT, "?sk-states=all")
        finally:
            copy.unlink(missing_ok=True)
        tree = dom.fromstring(data, parser=dom.HTMLParser(encoding="utf-8"))
        records = tree.xpath('//script[@type="application/json" and @id=$id]/text()', id=MEASURE_ID)
        if not records:
            raise RendererError("ブラウザーから計測結果を取得できません")
        return json.loads(records[-1])
