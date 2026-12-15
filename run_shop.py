"""Open the local shop in a clean app window once Uvicorn is listening (single-instance safe)."""

import faulthandler
import os
import shutil
import socket
import subprocess
import threading
import traceback
import webbrowser
from pathlib import Path

APP_URL = "http://127.0.0.1:8000/"


def log(message: str) -> None:
    print(message, flush=True)
    with Path(__file__).with_name("shop-startup.log").open("a", encoding="utf-8") as stream:
        print(message, file=stream)


def is_port_open(host: str = "127.0.0.1", port: int = 8000) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.settimeout(0.4)
        return sock.connect_ex((host, port)) == 0


def find_browser_exe() -> str | None:
    candidates = [
        shutil.which("msedge"),
        os.path.expandvars(r"%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe"),
        os.path.expandvars(r"%ProgramFiles%\Microsoft\Edge\Application\msedge.exe"),
        shutil.which("chrome"),
        os.path.expandvars(r"%ProgramFiles%\Google\Chrome\Application\chrome.exe"),
        os.path.expandvars(r"%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe"),
        os.path.expandvars(r"%LocalAppData%\Google\Chrome\Application\chrome.exe"),
    ]
    for path in candidates:
        if path and Path(path).exists():
            return path
    return None


def open_app_window(url: str = APP_URL) -> None:
    exe = find_browser_exe()
    if exe:
        try:
            subprocess.Popen([exe, f"--app={url}"], close_fds=True)
            return
        except OSError:
            pass
    webbrowser.open(url)


def open_when_ready(server) -> None:
    for _ in range(300):
        if server.started:
            faulthandler.cancel_dump_traceback_later()
            log(f"Shop ready at {APP_URL}")
            open_app_window(APP_URL)
            return
        threading.Event().wait(0.1)
    log("Server still starting after 30 seconds. Check the console for errors.")


if __name__ == "__main__":
    if is_port_open("127.0.0.1", 8000):
        log(f"Shop server already running at {APP_URL}; opening app window.")
        open_app_window(APP_URL)
        raise SystemExit(0)

    with Path(__file__).with_name("shop-startup.log").open("a", encoding="utf-8") as diagnostics:
        try:
            log("Starting the shop on port 8000...")
            import uvicorn
            import app

            server = uvicorn.Server(uvicorn.Config(app.app, host="127.0.0.1", port=8000))
            faulthandler.dump_traceback_later(25, file=diagnostics)
            threading.Thread(target=open_when_ready, args=(server,), daemon=True).start()
            server.run()
        except BaseException:
            traceback.print_exc(file=diagnostics)
            raise
        finally:
            faulthandler.cancel_dump_traceback_later()
