"""Per-user install/uninstall in isolated folders and a test registry key."""
import subprocess
import sys
import time
import winreg

import pytest

from x2p import install

TEST_KEY = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\ExcelToPDFProfessional-tests"


@pytest.fixture
def sandbox(tmp_path, monkeypatch):
    app = tmp_path / "unzipped" / "ExcelToPDF"
    (app / "_internal").mkdir(parents=True)
    (app / "ExcelToPDF.exe").write_bytes(b"MZ test")
    (app / "_internal" / "lib.dll").write_bytes(b"lib")
    monkeypatch.setenv("X2P_INSTALL_ROOT", str(tmp_path / "Programs"))
    monkeypatch.setenv("X2P_SHORTCUT_DIR", str(tmp_path / "shortcuts"))
    monkeypatch.setenv("X2P_UNINSTALL_KEY", TEST_KEY)
    yield app, tmp_path
    try:
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, TEST_KEY)
    except OSError:
        pass


def test_install_then_uninstall(sandbox):
    app, tmp = sandbox
    exe = install.install(source=app)
    target = tmp / "Programs" / "ExcelToPDF-Professional"
    assert exe == target / "ExcelToPDF.exe" and (target / "_internal" / "lib.dll").is_file()
    assert (tmp / "shortcuts" / "Excel to PDF Professional.lnk").is_file()
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, TEST_KEY) as k:
        assert winreg.QueryValueEx(k, "InstallLocation")[0] == str(target)
        assert winreg.QueryValueEx(k, "UninstallString")[0].endswith('" --uninstall')
    # uninstall waits for the given process to exit, then removes the folder
    waiter = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(1)"])
    install.uninstall(wait_pid=waiter.pid)
    assert not (tmp / "shortcuts" / "Excel to PDF Professional.lnk").exists()
    with pytest.raises(OSError):
        winreg.OpenKey(winreg.HKEY_CURRENT_USER, TEST_KEY)
    deadline = time.time() + 30
    while target.exists() and time.time() < deadline:
        time.sleep(0.5)
    assert not target.exists()


def test_never_deletes_a_folder_that_is_not_ours(sandbox, tmp_path):
    _app, tmp = sandbox
    other = tmp / "Programs" / "ExcelToPDF-Professional"
    other.mkdir(parents=True)
    (other / "keep.txt").write_text("user data")
    with pytest.raises(RuntimeError):
        install.install(source=sandbox[0], target=other)      # exists without our exe
    install.uninstall(target=other)
    time.sleep(3)
    assert (other / "keep.txt").is_file()
