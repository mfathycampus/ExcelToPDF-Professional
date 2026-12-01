"""LibreOffice Calc engine (default, free). The worker runs under LibreOffice's bundled
Python, because the `uno` module cannot be imported from a regular Python on Windows."""
from __future__ import annotations

import os
import shutil
import sys
from pathlib import Path
from typing import Any

from .base import Engine

WORKER = Path(__file__).with_name("lo_worker.py")


def find_soffice() -> Path | None:
    env = os.environ.get("X2P_SOFFICE")
    if env and Path(env).is_file():
        return Path(env)
    candidates: list[Path] = []
    if sys.platform == "win32":
        import winreg
        for hive, key in ((winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\LibreOffice\UNO\InstallPath"),
                          (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\LibreOffice\UNO\InstallPath"),
                          (winreg.HKEY_CURRENT_USER, r"SOFTWARE\LibreOffice\UNO\InstallPath")):
            try:
                with winreg.OpenKey(hive, key) as k:
                    candidates.append(Path(winreg.QueryValueEx(k, "")[0]) / "soffice.exe")
            except OSError:
                pass
        for base in (os.environ.get("ProgramFiles", r"C:\Program Files"),
                     os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")):
            candidates.append(Path(base) / "LibreOffice" / "program" / "soffice.exe")
    else:  # pragma: no cover
        candidates += [Path("/usr/bin/soffice"), Path("/usr/lib/libreoffice/program/soffice"),
                       Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")]
    which = shutil.which("soffice")
    if which:
        candidates.append(Path(which))
    for c in candidates:
        if c.is_file():
            return c
    return None


def find_lo_python(soffice: Path) -> Path | None:
    prog = soffice.parent
    for name in ("python.exe", "python"):
        if (prog / name).is_file():
            return prog / name
    if sys.platform != "win32":  # pragma: no cover - distro packages use system python3 + python3-uno
        return Path(shutil.which("python3") or "python3")
    return None


class LibreOfficeEngine(Engine):
    name = "libreoffice"
    display_name = "LibreOffice Calc"

    def __init__(self) -> None:
        self.soffice = find_soffice()
        self.python = find_lo_python(self.soffice) if self.soffice else None
        self._profile: Path | None = None

    def is_available(self) -> bool:
        return bool(self.soffice and self.python and WORKER.is_file())

    def prepare_job(self, job: dict[str, Any], workdir: Path) -> dict[str, Any]:
        job["soffice"] = str(self.soffice)
        job["profile_dir"] = str(self._profile or workdir / "lo_profile")
        return job

    def run(self, job, workdir, **kw):
        """A fresh LibreOffice profile costs ~30 s to create, so profiles are cached and reused
        (never the user's own profile; the worker rewrites the safety settings every run).
        A slot is locked for the job: concurrent jobs take another slot or a per-job profile.
        In the desktop app (KEEP_WARM) LibreOffice itself stays running between jobs."""
        if KEEP_WARM and _WARM.lock.acquire(blocking=False):
            try:
                return _WARM.run(self, job, workdir, **kw)
            finally:
                _WARM.lock.release()
        slot = _ProfileSlot.acquire()
        self._profile = slot.path if slot else None
        try:
            return super().run(job, workdir, **kw)
        finally:
            self._profile = None
            if slot:
                slot.release()

    def _command(self, job_path: Path, result_path: Path) -> list[str]:
        return [str(self.python), str(WORKER), str(job_path), str(result_path)]


KEEP_WARM = False   # set by the desktop app; the CLI starts and stops LibreOffice per job


class _Warm:
    """One LibreOffice instance kept alive for this app process (its profile slot stays locked)."""

    def __init__(self):
        import threading
        self.lock = threading.Lock()
        self.slot: _ProfileSlot | None = None
        self.pid: int | None = None

    def run(self, engine, job, workdir, **kw):
        if self.slot is None:
            self.slot = _ProfileSlot.acquire()
            if self.slot is None:
                return Engine.run(engine, job, workdir, **kw)
        engine._profile = self.slot.path
        job = dict(job, pipe=f"x2p_warm_{os.getpid()}_{self.slot.path.name}", keep_alive=True)
        try:
            result = Engine.run(engine, job, workdir, **kw)
        except BaseException:
            self.stop()          # unknown state after a failure, timeout or cancel: start fresh
            raise
        finally:
            engine._profile = None
        self.pid = result.get("soffice_pid") or self.pid
        if self.pid:
            (self.slot.path.parent / f"{self.slot.path.name}.pid").write_text(str(self.pid), encoding="ascii")
        return result

    def stop(self):
        if self.pid:
            from .base import kill_tree
            kill_tree(self.pid)
            self.pid = None
        if self.slot is not None:
            try:
                (self.slot.path.parent / f"{self.slot.path.name}.pid").unlink(missing_ok=True)
            except OSError:
                pass
            self.slot.release()
            self.slot = None


_WARM = _Warm()


def shutdown_warm() -> None:
    """Called when the app quits."""
    with _WARM.lock:
        _WARM.stop()


class _ProfileSlot:
    SLOTS = 3

    def __init__(self, path: Path, handle):
        self.path, self._h = path, handle

    @classmethod
    def acquire(cls) -> "_ProfileSlot | None":
        import tempfile
        base = Path(tempfile.gettempdir()) / "x2p-lo-profiles"
        try:
            base.mkdir(parents=True, exist_ok=True)
        except OSError:
            return None
        for i in range(cls.SLOTS):
            lock = base / f"slot{i}.lock"
            try:
                h = open(lock, "a+b")
            except OSError:
                continue
            try:
                if sys.platform == "win32":
                    import msvcrt
                    h.seek(0)
                    msvcrt.locking(h.fileno(), msvcrt.LK_NBLCK, 1)
                else:  # pragma: no cover
                    import fcntl
                    fcntl.flock(h.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            except OSError:
                h.close()
                continue
            _kill_orphan(base / f"slot{i}.pid")   # a warm LibreOffice left by a crashed app
            return cls(base / f"slot{i}", h)   # the OS drops the lock if this process dies
        return None

    def release(self) -> None:
        try:
            if sys.platform == "win32":
                import msvcrt
                self._h.seek(0)
                msvcrt.locking(self._h.fileno(), msvcrt.LK_UNLCK, 1)
        except OSError:
            pass
        finally:
            self._h.close()


def _kill_orphan(pid_file: Path) -> None:
    try:
        pid = int(pid_file.read_text(encoding="ascii").strip())
    except (OSError, ValueError):
        return
    from .base import kill_tree
    kill_tree(pid)
    pid_file.unlink(missing_ok=True)
