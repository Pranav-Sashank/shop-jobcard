"""Silent single-instance launcher and background auto-updater for Lakshmi Sahasra Tyre Zone."""

from __future__ import annotations

import faulthandler
import os
import shutil
import socket
import subprocess
import sys
import threading
import traceback
import webbrowser
from pathlib import Path

APP_URL = "http://127.0.0.1:8000/"
BASE_DIR = Path(__file__).resolve().parent
LOG_PATH = BASE_DIR / "shop-startup.log"
AUTO_UPDATE_INTERVAL_SECONDS = 300  # Check GitHub every 5 minutes when running in background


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


def _run_hidden(cmd: list[str], timeout: int = 10) -> subprocess.CompletedProcess[str]:
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    return subprocess.run(
        cmd,
        cwd=str(BASE_DIR),
        capture_output=True,
        text=True,
        timeout=timeout,
        creationflags=flags,
        check=False,
    )


def _git_available() -> bool:
    return (BASE_DIR / ".git").exists() and bool(shutil.which("git"))


def silent_git_pull() -> bool:
    """Pull latest fast-forward commits silently. Returns True if HEAD advanced."""
    if not _git_available():
        return False
    try:
        before = _run_hidden(["git", "rev-parse", "HEAD"], timeout=5)
        if before.returncode != 0:
            return False
        old_head = before.stdout.strip()

        fetch = _run_hidden(["git", "fetch", "origin", "main"], timeout=12)
        if fetch.returncode != 0:
            return False

        remote = _run_hidden(["git", "rev-parse", "origin/main"], timeout=5)
        if remote.returncode != 0:
            return False
        if remote.stdout.strip() == old_head:
            return False

        pull = _run_hidden(["git", "pull", "--ff-only", "origin", "main"], timeout=15)
        if pull.returncode != 0:
            log(f"Auto-update skipped (git pull failed): {pull.stderr.strip()}")
            return False

        after = _run_hidden(["git", "rev-parse", "HEAD"], timeout=5)
        new_head = after.stdout.strip()
        if new_head and new_head != old_head:
            log(f"Auto-updated repository from {old_head[:7]} to {new_head[:7]}.")
            diff = _run_hidden(["git", "diff", "--name-only", old_head, new_head], timeout=5)
            if "requirements.txt" in (diff.stdout or "").splitlines():
                log("requirements.txt changed; installing updated dependencies...")
                _run_hidden([sys.executable, "-m", "pip", "install", "-r", "requirements.txt"], timeout=60)
            return True
    except Exception as exc:
        log(f"Auto-update check error: {exc}")
    return False


def _auto_update_loop(server, stop_event: threading.Event, restart_flag: list[bool]) -> None:
    """Periodically check GitHub for new commits and trigger a clean server restart."""
    while not stop_event.wait(AUTO_UPDATE_INTERVAL_SECONDS):
        if silent_git_pull():
            log("Restarting server cleanly to apply pulled updates...")
            restart_flag[0] = True
            server.should_exit = True
            return


def _respawn_background() -> None:
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) | getattr(subprocess, "DETACHED_PROCESS", 0)
    args = [sys.executable, str(Path(__file__).resolve()), "--bg", "--respawn"]
    subprocess.Popen(args, cwd=str(BASE_DIR), creationflags=flags, close_fds=True)


def open_when_ready(server, open_browser: bool = True) -> None:
    for _ in range(300):
        if server.started:
            faulthandler.cancel_dump_traceback_later()
            log(f"Shop ready at {APP_URL}")
            if open_browser:
                open_app_window(APP_URL)
            return
        threading.Event().wait(0.1)
    log("Server still starting after 30 seconds. Check shop-startup.log for errors.")


if __name__ == "__main__":
    _ensure_stdio()
    bg_mode = "--bg" in sys.argv[1:]
    respawn_mode = "--respawn" in sys.argv[1:]

    if respawn_mode:
        for _ in range(40):
            if not is_port_open("127.0.0.1", 8000):
                break
            threading.Event().wait(0.2)

    if is_port_open("127.0.0.1", 8000):
        if not bg_mode:
            open_app_window(APP_URL)
        raise SystemExit(0)

    if bg_mode:
        silent_git_pull()

    restart_requested = [False]
    stop_updater = threading.Event()

    with LOG_PATH.open("a", encoding="utf-8") as diagnostics:
        try:
            log(f"Starting the shop on port 8000 ({'background' if bg_mode else 'interactive'})...")
            import uvicorn
            import app

            config = uvicorn.Config(app.app, host="127.0.0.1", port=8000, log_level="warning")
            server = uvicorn.Server(config)
            faulthandler.dump_traceback_later(25, file=diagnostics)
            threading.Thread(
                target=open_when_ready,
                args=(server, not bg_mode),
                daemon=True,
            ).start()
            threading.Thread(
                target=_auto_update_loop,
                args=(server, stop_updater, restart_requested),
                daemon=True,
            ).start()
            server.run()
        except BaseException:
            traceback.print_exc(file=diagnostics)
            raise
        finally:
            stop_updater.set()
            faulthandler.cancel_dump_traceback_later()

    if restart_requested[0]:
        threading.Event().wait(0.4)
        _respawn_background()
