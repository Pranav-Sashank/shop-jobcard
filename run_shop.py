"""Silent single-instance launcher for Lakshmi Sahasra Tyre Zone Job Card app."""

from __future__ import annotations

import faulthandler
import os
import shutil
import socket
import subprocess
import sys
import threading
import traceback
from pathlib import Path
import webbrowser

APP_URL = "http://127.0.0.1:8000/"
BASE_DIR = Path(__file__).resolve().parent
LOG_PATH = BASE_DIR / "shop-startup.log"


def _ensure_stdio() -> None:
    """Redirect stdout/stderr when launched via pythonw.exe (where stdio is None)."""
    if sys.stdout is None or sys.stderr is None:
        log_stream = LOG_PATH.open("a", encoding="utf-8", buffering=1)
        if sys.stdout is None:
            sys.stdout = log_stream
        if sys.stderr is None:
            sys.stderr = log_stream


def log(message: str) -> None:
    try:
        print(message, flush=True)
    except Exception:
        pass
    try:
        with LOG_PATH.open("a", encoding="utf-8") as stream:
            print(message, file=stream)
    except OSError:
        pass


def is_port_open(host: str = "127.0.0.1", port: int = 8000) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.settimeout(0.35)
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


def silent_git_pull() -> None:
    """Pull latest updates silently in background-mode startup (non-fatal if offline)."""
    if not (BASE_DIR / ".git").exists() or not shutil.which("git"):
        return
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        subprocess.run(
            ["git", "-C", str(BASE_DIR), "pull", "--ff-only"],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=6,
            creationflags=flags,
            check=False,
        )
    except Exception:
        pass


def open_when_ready(server) -> None:
    for _ in range(300):
        if server.started:
            faulthandler.cancel_dump_traceback_later()
            log(f"Shop ready at {APP_URL}")
            open_app_window(APP_URL)
            return
        threading.Event().wait(0.1)
    log("Server still starting after 30 seconds. Check shop-startup.log for errors.")


if __name__ == "__main__":
    _ensure_stdio()
    bg_mode = "--bg" in sys.argv[1:]

    if is_port_open("127.0.0.1", 8000):
        if not bg_mode:
            open_app_window(APP_URL)
        raise SystemExit(0)

    if bg_mode:
        silent_git_pull()

    with LOG_PATH.open("a", encoding="utf-8") as diagnostics:
        try:
            log(f"Starting the shop on port 8000 ({'background' if bg_mode else 'interactive'})...")
            import uvicorn
            import app

            config = uvicorn.Config(app.app, host="127.0.0.1", port=8000, log_level="warning")
            server = uvicorn.Server(config)
            faulthandler.dump_traceback_later(25, file=diagnostics)
            if not bg_mode:
                threading.Thread(target=open_when_ready, args=(server,), daemon=True).start()
            server.run()
        except BaseException:
            traceback.print_exc(file=diagnostics)
            raise
        finally:
            faulthandler.cancel_dump_traceback_later()
