from __future__ import annotations

import json
import os
import socket
import sys
import time
import urllib.request
from pathlib import Path


def is_frozen() -> bool:
    return bool(getattr(sys, "frozen", False))


def get_bundle_dir() -> Path:
    """Directory holding bundled read-only assets (recipes/, web/static/)."""
    if is_frozen() and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS).resolve()
    here = Path(__file__).resolve()
    candidate = here.parents[2]
    if (candidate / "recipes").exists() or (candidate / "pyproject.toml").exists():
        return candidate
    return Path.cwd().resolve()


def get_app_dir() -> Path:
    """Directory where the executable (or repo root in dev) lives."""
    if is_frozen():
        return Path(sys.executable).resolve().parent
    return get_bundle_dir()


def _default_user_data_dir() -> Path:
    if sys.platform == "darwin":
        return Path.home() / "Library" / "Application Support" / "OfficeWorkbench"
    if sys.platform.startswith("win"):
        local_app = os.environ.get("LOCALAPPDATA")
        return (Path(local_app) / "OfficeWorkbench") if local_app else (Path.home() / ".office-workbench")
    xdg = os.environ.get("XDG_DATA_HOME")
    return (Path(xdg) / "office-workbench") if xdg else (Path.home() / ".local" / "share" / "office-workbench")


def get_writable_data_dir(app_dir: Path | None = None) -> Path:
    """Return writable portable data dir next to exe, falling back to OS user data dir if read-only or inside a macOS .app."""
    target = (app_dir or get_app_dir()).resolve()
    # Inside macOS .app/Contents/MacOS bundle, never mutate bundle internals; store user runs in Application Support
    if app_dir is None and sys.platform == "darwin" and ".app/Contents/MacOS" in target.as_posix():
        fallback = _default_user_data_dir()
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback.resolve()

    probe = target / f".officewb_write_probe_{os.getpid()}"
    try:
        target.mkdir(parents=True, exist_ok=True)
        probe.write_bytes(b"ok")
        probe.unlink(missing_ok=True)
        return target
    except OSError:
        fallback = _default_user_data_dir()
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback.resolve()


def get_bundled_libreoffice_candidates() -> list[Path]:
    """Portable LibreOffice paths bundled alongside or inside the app."""
    roots = []
    for root in (get_app_dir(), get_bundle_dir()):
        r = root.resolve()
        if r not in roots:
            roots.append(r)

    candidates: list[Path] = []
    for root in roots:
        for rel in (
            Path("runtime") / "LibreOffice" / "program" / "soffice.com",
            Path("runtime") / "LibreOffice" / "program" / "soffice.exe",
            Path("runtime") / "LibreOffice" / "program" / "soffice",
            Path("runtime") / "LibreOffice.app" / "Contents" / "MacOS" / "soffice",
            Path("LibreOffice") / "program" / "soffice.com",
            Path("LibreOffice") / "program" / "soffice.exe",
            Path("LibreOffice") / "program" / "soffice",
        ):
            candidates.append(root / rel)
    return candidates


def is_port_free(host: str, port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.2)
        try:
            s.bind((host, port))
            return True
        except OSError:
            return False


def find_free_port(host: str = "127.0.0.1", preferred_port: int = 8765, max_tries: int = 35) -> int:
    for p in range(preferred_port, preferred_port + max_tries):
        if is_port_free(host, p):
            return p
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind((host, 0))
        return int(s.getsockname()[1])


def probe_workbench_url(url: str, timeout: float = 0.4) -> bool:
    try:
        req = urllib.request.Request(f"{url.rstrip('/')}/api/system/capabilities", method="GET")
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            if resp.status != 200:
                return False
            data = json.loads(resp.read().decode("utf-8"))
            return data.get("ai_enabled") is False and data.get("offline_mode") is True
    except Exception:
        return False


def detect_running_workbench(host: str = "127.0.0.1", start_port: int = 8765, count: int = 12) -> str | None:
    for p in range(start_port, start_port + count):
        if is_port_free(host, p):
            continue
        url = f"http://{host}:{p}"
        if probe_workbench_url(url):
            return url
    return None


def wait_until_ready(url: str, timeout_seconds: float = 15.0) -> bool:
    deadline = time.time() + timeout_seconds
    while time.time() < deadline:
        if probe_workbench_url(url, timeout=0.5):
            return True
        time.sleep(0.15)
    return False
