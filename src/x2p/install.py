"""Per-user installation of the portable build (no administrator rights, no extra tools).

install:   copy the app folder to %LOCALAPPDATA%\\Programs\\ExcelToPDF-Professional, add Start menu
           and desktop shortcuts, and register it under "Installed apps" (HKCU) so Windows can
           uninstall it. The updater keeps working there (the folder is writable).
uninstall: remove the shortcuts and the registration, then delete the folder after the app exits.

Every path that gets deleted is checked to be our own folder (fixed name, contains our exe).
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from . import __version__

APP_NAME = "Excel to PDF Professional"
FOLDER = "ExcelToPDF-Professional"
EXE = "ExcelToPDF.exe"
UNINSTALL_KEY = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\ExcelToPDFProfessional"


def default_target() -> Path:
    root = os.environ.get("X2P_INSTALL_ROOT") or os.path.join(
        os.environ.get("LOCALAPPDATA", str(Path.home() / "AppData" / "Local")), "Programs")
    return Path(root) / FOLDER


def shortcut_dirs() -> list[Path]:
    override = os.environ.get("X2P_SHORTCUT_DIR")          # tests
    if override:
        return [Path(override)]
    appdata = os.environ.get("APPDATA", str(Path.home() / "AppData" / "Roaming"))
    start = Path(appdata) / "Microsoft" / "Windows" / "Start Menu" / "Programs"
    return [start, Path.home() / "Desktop"]


def running_app_dir() -> Path | None:
    if not getattr(sys, "frozen", False):
        return None
    d = Path(sys.executable).resolve().parent
    return d if (d / EXE).is_file() and (d / "_internal").is_dir() else None


def is_installed_copy() -> bool:
    d = running_app_dir()
    return d is not None and d == default_target().resolve()


def _is_ours(folder: Path) -> bool:
    return folder.name == FOLDER and (folder / EXE).is_file()


def _shortcut(lnk: Path, target: Path) -> None:
    import win32com.client  # pywin32 ships with the app (Excel engine)
    shell = win32com.client.Dispatch("WScript.Shell")
    sc = shell.CreateShortcut(str(lnk))
    sc.TargetPath = str(target)
    sc.WorkingDirectory = str(target.parent)
    sc.IconLocation = str(target)
    sc.Description = APP_NAME
    sc.Save()


def _register(target: Path) -> None:
    import winreg
    size_kb = sum(f.stat().st_size for f in target.rglob("*") if f.is_file()) // 1024
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, os.environ.get("X2P_UNINSTALL_KEY", UNINSTALL_KEY)) as k:
        exe = str(target / EXE)
        for name, value in (("DisplayName", APP_NAME), ("DisplayVersion", __version__),
                            ("Publisher", APP_NAME), ("InstallLocation", str(target)),
                            ("DisplayIcon", exe), ("UninstallString", f'"{exe}" --uninstall')):
            winreg.SetValueEx(k, name, 0, winreg.REG_SZ, value)
        winreg.SetValueEx(k, "EstimatedSize", 0, winreg.REG_DWORD, int(size_kb))
        winreg.SetValueEx(k, "NoModify", 0, winreg.REG_DWORD, 1)
        winreg.SetValueEx(k, "NoRepair", 0, winreg.REG_DWORD, 1)


def install(source: Path | None = None, target: Path | None = None) -> Path:
    """Copy the app and create shortcuts + registration. Returns the installed exe."""
    source = source or running_app_dir()
    if source is None or not (source / EXE).is_file():
        raise RuntimeError("not_packaged")
    target = target or default_target()
    if source.resolve() != target.resolve():
        if target.exists():
            if not _is_ours(target):
                raise RuntimeError("target_not_ours")
            shutil.rmtree(target / "_internal", ignore_errors=True)   # no stale libraries
        shutil.copytree(source, target, dirs_exist_ok=True)
    exe = target / EXE
    for d in shortcut_dirs():
        d.mkdir(parents=True, exist_ok=True)
        _shortcut(d / f"{APP_NAME}.lnk", exe)
    _register(target)
    return exe


_REMOVER = r"""@echo off
set "PID=%~1"
set "DIR=%~2"
set /a N=0
:wait
tasklist /FI "PID eq %PID%" /NH 2>nul | find "%PID%" >nul
if not errorlevel 1 (
  set /a N+=1
  if %N% GEQ 60 exit /b 1
  ping -n 2 127.0.0.1 >nul
  goto wait
)
rmdir /s /q "%DIR%"
"""


def uninstall(target: Path | None = None, wait_pid: int | None = None) -> None:
    """Remove shortcuts and registration; delete the folder once this process has exited."""
    import winreg
    target = target or default_target()
    for d in shortcut_dirs():
        (d / f"{APP_NAME}.lnk").unlink(missing_ok=True)
    try:
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, os.environ.get("X2P_UNINSTALL_KEY", UNINSTALL_KEY))
    except OSError:
        pass
    if not _is_ours(target):
        return
    work = Path(tempfile.gettempdir()) / "x2p-uninstall"
    work.mkdir(parents=True, exist_ok=True)
    script = work / "remove.cmd"
    script.write_text(_REMOVER, encoding="ascii", newline="\r\n")
    flags = subprocess.CREATE_NEW_PROCESS_GROUP | subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
    subprocess.Popen(["cmd", "/c", str(script), str(wait_pid or os.getpid()), str(target)],
                     creationflags=flags, close_fds=True, cwd=str(work))
