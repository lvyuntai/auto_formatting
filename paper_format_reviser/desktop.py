from __future__ import annotations

import os
import shutil
import subprocess
from glob import glob
from dataclasses import dataclass
from pathlib import Path

try:
    import winreg
except ImportError:  # pragma: no cover - non-Windows fallback
    winreg = None


@dataclass(frozen=True)
class DesktopApp:
    id: str
    name: str
    path: str | None
    available: bool
    is_default: bool = False

    def to_dict(self) -> dict[str, object]:
        return {
            "id": self.id,
            "name": self.name,
            "path": self.path,
            "available": self.available,
            "is_default": self.is_default,
        }


def _registry_app_path(exe_name: str) -> str | None:
    if winreg is None:
        return None
    key_path = rf"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{exe_name}"
    for root in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        try:
            with winreg.OpenKey(root, key_path) as key:
                value, _ = winreg.QueryValueEx(key, None)
                if value and Path(value).exists():
                    return value
        except OSError:
            continue
    return None


def _find_executable(exe_name: str, extra_patterns: list[str]) -> str | None:
    found = shutil.which(exe_name)
    if found:
        return found
    found = _registry_app_path(exe_name)
    if found:
        return found
    for pattern in extra_patterns:
        for item in glob(pattern, recursive=True):
            candidate = Path(item)
            if candidate.exists():
                return str(candidate.resolve())
    return None


def detect_desktop_apps() -> list[DesktopApp]:
    wps = _find_executable(
        "wps.exe",
        [
            "C:/Program Files*/Kingsoft/WPS Office/**/office6/wps.exe",
            "C:/Users/*/AppData/Local/Kingsoft/WPS Office/**/office6/wps.exe",
            "D:/Program Files*/Kingsoft/WPS Office/**/office6/wps.exe",
        ],
    )
    word = _find_executable(
        "WINWORD.EXE",
        [
            "C:/Program Files*/Microsoft Office/**/WINWORD.EXE",
            "C:/Program Files*/Microsoft Office/root/Office*/WINWORD.EXE",
            "D:/Program Files*/Microsoft Office/**/WINWORD.EXE",
        ],
    )
    libreoffice = _find_executable(
        "soffice.exe",
        [
            "C:/Program Files*/LibreOffice/program/soffice.exe",
            "D:/Program Files*/LibreOffice/program/soffice.exe",
        ],
    )
    return [
        DesktopApp("wps", "WPS Writer", wps, bool(wps)),
        DesktopApp("word", "Microsoft Word", word, bool(word)),
        DesktopApp("libreoffice", "LibreOffice Writer", libreoffice, bool(libreoffice)),
        DesktopApp("default", "Windows default DOCX app", None, os.name == "nt", is_default=True),
    ]


def preferred_app() -> DesktopApp | None:
    for app in detect_desktop_apps():
        if app.available:
            return app
    return None


def open_docx(path: str | Path, app_id: str | None = None) -> DesktopApp:
    docx_path = Path(path).resolve()
    if not docx_path.exists():
        raise FileNotFoundError(str(docx_path))

    apps = detect_desktop_apps()
    app = next((item for item in apps if item.id == app_id and item.available), None) if app_id else preferred_app()
    if app is None:
        raise RuntimeError("No desktop DOCX application is available.")

    if app.is_default:
        os.startfile(str(docx_path))  # type: ignore[attr-defined]
    else:
        subprocess.Popen([app.path, str(docx_path)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return app
