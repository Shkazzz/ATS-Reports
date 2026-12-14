"""Small DevTools client for an isolated, installed Chromium browser."""
import json
import os
import shutil
import subprocess
import sys
from contextlib import contextmanager
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Lock
from time import monotonic
from urllib.parse import urlsplit
from urllib.request import ProxyHandler, build_opener

from websockets.exceptions import WebSocketException
from websockets.sync.client import connect

from ats_core import check_server_limit, ensure_running, wait_for_request

_launch_lock = Lock()
TRANSPORT_ERRORS = (OSError, EOFError, WebSocketException)


def browser_paths():
    override = os.environ.get("ATS_BROWSER_EXE")
    if override:
        path = Path(override.strip('"'))
        if not path.is_absolute() or not path.is_file():
            raise ValueError("Укажите в ATS_BROWSER_EXE полный путь к установленному Edge или Chrome.")
        yield path
        return
    candidates = []
    if os.name == "nt":
        for variable in ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
            if base := os.environ.get(variable):
                candidates.extend(Path(base) / suffix for suffix in (
                    "Microsoft/Edge/Application/msedge.exe", "Google/Chrome/Application/chrome.exe",
                ))
        names = ("msedge.exe", "chrome.exe")
    else:
        names = ("microsoft-edge", "google-chrome", "chromium", "chromium-browser")
    candidates.extend(Path(path) for name in names if (path := shutil.which(name)))
    yield from (path for path in dict.fromkeys(candidates) if path.is_absolute() and path.is_file())


def launch_browser(executable, profile):
    args = [
        str(executable), "--headless", "--no-first-run", "--no-default-browser-check",
        "--disable-background-networking", "--remote-debugging-address=127.0.0.1",
        "--remote-debugging-port=0", f"--user-data-dir={profile}", "about:blank",
    ]
    options = dict(stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    if os.name != "nt":
        return subprocess.Popen(args, **options)
    options["creationflags"] = subprocess.CREATE_NO_WINDOW
    if not getattr(sys, "frozen", False):
        return subprocess.Popen(args, **options)

    # PyInstaller redirects DLL loading. The installed browser needs its own DLL search path.
    import ctypes
    from ctypes import wintypes

    kernel = ctypes.windll.kernel32
    kernel.GetDllDirectoryW.argtypes = (wintypes.DWORD, wintypes.LPWSTR)
    kernel.GetDllDirectoryW.restype = wintypes.DWORD
    kernel.SetDllDirectoryW.argtypes = (wintypes.LPCWSTR,)
    kernel.SetDllDirectoryW.restype = wintypes.BOOL
    with _launch_lock:
        length = kernel.GetDllDirectoryW(0, None)
        current = ctypes.create_unicode_buffer(length or 1)
        if length:
            kernel.GetDllDirectoryW(length, current)
        if not kernel.SetDllDirectoryW(None):
            raise OSError("Не удалось восстановить стандартный поиск библиотек для запуска браузера.")
        try:
            return subprocess.Popen(args, **options)
        finally:
            kernel.SetDllDirectoryW(current.value or None)


def browser_socket(process, profile, stop):
    opener = build_opener(ProxyHandler({}))
    deadline = monotonic() + 12
    while monotonic() < deadline:
        ensure_running(stop)
        if process.poll() is not None:
            raise OSError(f"Браузер завершился при запуске (код {process.returncode}).")
        try:
            port = int((profile / "DevToolsActivePort").read_text(encoding="ascii").splitlines()[0])
            with opener.open(f"http://127.0.0.1:{port}/json/list", timeout=1) as response:
                tabs = json.load(response)
            for tab in tabs:
                address = urlsplit(tab.get("webSocketDebuggerUrl", ""))
                if (tab.get("type") == "page" and address.scheme == "ws"
                        and address.hostname == "127.0.0.1" and address.port == port
                        and address.path.startswith("/devtools/page/")):
                    return connect(address.geturl(), proxy=None, open_timeout=2, close_timeout=1,
                                   max_size=12 * 1024 * 1024)
        except (ValueError, IndexError, *TRANSPORT_ERRORS):
            pass
        stop.wait(0.2)
    raise OSError("Браузер не открыл сеанс автоматизации. Возможно, запуск ограничен политикой терминала.")


@contextmanager
def browser_session(stop):
    errors = []
    for executable in browser_paths():
        ensure_running(stop)
        with TemporaryDirectory(prefix="ats-browser-", ignore_cleanup_errors=True) as temp:
            process, socket = None, None
            try:
                profile = Path(temp)
                try:
                    process = launch_browser(executable, profile)
                    socket = browser_socket(process, profile, stop)
                except TRANSPORT_ERRORS as error:
                    errors.append(f"{executable.name}: {error}")
                    continue
                yield socket
                return
            finally:
                if socket is not None:
                    try:
                        socket.send(json.dumps({"id": 0, "method": "Browser.close"}))
                        socket.close()
                    except TRANSPORT_ERRORS:
                        pass
                if process is not None:
                    try:
                        process.wait(timeout=2)
                    except subprocess.TimeoutExpired:
                        process.kill()
                        process.wait()
    detail = "; ".join(errors) or "Исполняемый файл браузера не найден."
    raise ValueError(f"Не удалось запустить установленный Edge или Chrome. {detail}")


class CatalogPage:
    def __init__(self, socket, valid_url, stop):
        self.socket, self.valid_url, self.stop = socket, valid_url, stop
        self.sequence = 0
        self.main_frame = None

    def command(self, method, params=None, timeout=16):
        ensure_running(self.stop)
        self.sequence += 1
        self.socket.send(json.dumps({"id": self.sequence, "method": method, "params": params or {}}))
        deadline = monotonic() + timeout
        while monotonic() < deadline:
            ensure_running(self.stop)
            try:
                message = json.loads(self.socket.recv(timeout=min(0.3, max(0, deadline - monotonic()))))
            except TimeoutError:
                continue
            if message.get("id") == self.sequence:
                if "error" in message:
                    raise ValueError(f"{method}: {message['error'].get('message', 'ошибка браузера')}")
                return message.get("result", {})
            if message.get("method") == "Network.responseReceived":
                self.check_response(message["params"])
        raise ValueError(f"Браузер не ответил на {method} за {timeout} с.")

    def check_response(self, event):
        response = event["response"]
        kind = event.get("type")
        if not self.valid_url(response["url"]):
            return
        main = kind == "Document" and event.get("frameId") == self.main_frame
        if main or kind in ("XHR", "Fetch"):
            retry_after = next((str(value) for key, value in response["headers"].items()
                                if key.lower() == "retry-after"), None)
            check_server_limit(response["status"], retry_after)
            if main and response["status"] >= 400:
                raise ValueError(f"Страница АТС в браузере вернула HTTP {response['status']}.")

    def evaluate(self, expression, *, await_promise=False, timeout=16):
        result = self.command("Runtime.evaluate", {
            "expression": expression, "returnByValue": True, "awaitPromise": await_promise,
        }, timeout)
        if error := result.get("exceptionDetails"):
            raise ValueError(error.get("exception", {}).get("description") or error.get("text") or "Ошибка сценария браузера.")
        return result["result"].get("value")

    def navigate(self, url):
        self.command("Page.enable")
        self.main_frame = self.command("Page.getFrameTree")["frameTree"]["frame"]["id"]
        self.command("Network.enable")
        wait_for_request(self.stop)
        result = self.command("Page.navigate", {"url": url}, timeout=25)
        if result.get("errorText"):
            raise ValueError(f"Браузер не смог открыть каталог АТС: {result['errorText']}")
        deadline = monotonic() + 25
        while monotonic() < deadline:
            state = self.evaluate("[location.href, document.readyState]")
            if state[0] != "about:blank":
                if not self.valid_url(state[0]):
                    raise ValueError("Браузер перенаправлен с АТС на другой сайт.")
                if state[1] in ("interactive", "complete"):
                    return
            self.stop.wait(0.2)
        raise ValueError("Страница каталога АТС не загрузилась за 25 с.")
