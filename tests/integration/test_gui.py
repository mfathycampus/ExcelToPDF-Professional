"""GUI state: after each job finishes, the actions must be usable again (regression: they stayed
disabled because the result arrived while the worker thread was still shutting down)."""
import os
import time

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
QtWidgets = pytest.importorskip("PySide6.QtWidgets")

from conftest import available_engines  # noqa: E402


def _wait(app, cond, timeout=300):
    t0 = time.time()
    while not cond():
        app.processEvents()
        time.sleep(0.02)
        assert time.time() - t0 < timeout, "timed out"
    app.processEvents()


@pytest.fixture(scope="module")
def app():
    return QtWidgets.QApplication.instance() or QtWidgets.QApplication([])


def test_actions_enabled_after_inspect_and_preview(app, fixtures):
    if not available_engines():
        pytest.skip("no engine installed")
    from x2p.gui.main_window import MainWindow
    w = MainWindow()
    w.show()
    for _ in range(5):  # repeat: the original bug depended on thread timing
        w.open_file(str(fixtures["01_simple"]))
        assert w.runner.busy and not w.act_export.isEnabled() and w.act_cancel.isEnabled()
        _wait(app, lambda: not w.runner.busy)
        assert w.info is not None
        assert w.act_preview.isEnabled() and w.act_export.isEnabled() and w.act_open.isEnabled()
        assert not w.act_cancel.isEnabled() and not w.progress.isVisible()
    w.preview()
    assert w.runner.busy and w.progress.isVisible()
    _wait(app, lambda: not w.runner.busy)
    assert w.report is not None and w.report.temp_pdf
    assert w.act_preview.isEnabled() and w.act_export.isEnabled()
    assert not w.act_cancel.isEnabled()
    w.close()


def test_update_button_finds_new_release(app, monkeypatch, tmp_path):
    """Manual check runs off the UI thread, then offers the update and relabels the button."""
    import json
    import http.server
    import threading
    from functools import partial
    srv = tmp_path / "srv"
    srv.mkdir()
    (srv / "latest.json").write_text(json.dumps({"tag_name": "v99.0.0", "body": "", "html_url": "x", "assets": [
        {"name": "a-win64.zip", "browser_download_url": "x"}, {"name": "a-win64.zip.sha256", "browser_download_url": "x"}]}))
    handler = partial(http.server.SimpleHTTPRequestHandler, directory=str(srv))
    handler.log_message = lambda *a, **k: None
    httpd = http.server.ThreadingHTTPServer(("127.0.0.1", 0), handler)
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    monkeypatch.setenv("X2P_UPDATE_URL", f"http://127.0.0.1:{httpd.server_address[1]}/latest.json")
    from x2p.gui.main_window import MainWindow
    w = MainWindow()
    offered = []
    monkeypatch.setattr(w.updates, "_offer", offered.append)   # the real one opens a modal box
    w.updates.check(manual=True)
    _wait(app, lambda: offered, timeout=30)
    httpd.shutdown()
    assert offered[0].version == "99.0.0"
    assert "99.0.0" in w.act_update.text()
    w.close()


def test_template_panel_suggests_and_overrides(app, fixtures):
    from x2p.gui.main_window import MainWindow
    w = MainWindow()
    w.show()
    w.open_file(str(fixtures["06_wide_long"]))
    _wait(app, lambda: not w.runner.busy and w.info is not None)
    tp = w.template
    assert tp.isEnabled() and tp.sheet == w.info.sheets[0].name
    suggested_cols = tp.cols.text()
    assert tp.summary.text()                                   # parts / pages / fixed titles
    tp.cols.setText("")                                        # user: no fixed column
    tp.cols.editingFinished.emit()
    assert tp.templates[tp.sheet]["title_cols"] == ""
    opts = w._options()
    assert opts.templates[tp.sheet]["title_cols"] == ""
    tp.cols.setText("zz")                                      # invalid input is rejected
    tp.cols.editingFinished.emit()
    assert tp.error.text() and tp.templates[tp.sheet]["title_cols"] == ""
    tp.reset.click()
    assert tp.sheet not in tp.templates and tp.cols.text() == suggested_cols
    tp.shape.setCurrentIndex(tp.modes.index(__import__("x2p.models", fromlist=["LayoutMode"]).LayoutMode.ONE_PAGE))
    assert w._options().per_sheet_mode[tp.sheet].value == "one_page" and not tp.rows.isEnabled()
    w.close()


def test_template_is_remembered_for_the_same_kind_of_file(app, tmp_path):
    import shutil
    import sys
    from pathlib import Path
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "unit"))
    from test_core import _report_like
    from x2p.gui.main_window import MainWindow
    first = _report_like(tmp_path)
    w = MainWindow()
    w.settings.remove("file_templates")
    w.show()
    w.open_file(str(first))
    _wait(app, lambda: not w.runner.busy and w.info is not None)
    sig = w.info.sheets[0].header_signature
    assert sig
    w.template.cols.setText("A:B")
    w.template.cols.editingFinished.emit()
    w._remember_templates()                                   # what a successful export does
    w.close()
    nxt = tmp_path / "next_week.xlsx"                         # same columns, another file
    shutil.copy(first, nxt)
    w2 = MainWindow()
    w2.show()
    w2.open_file(str(nxt))
    _wait(app, lambda: not w2.runner.busy and w2.info is not None)
    assert w2.template.templates[w2.info.sheets[0].name]["title_cols"] == "A:B"
    assert w2._options().templates[w2.info.sheets[0].name]["title_cols"] == "A:B"
    w2.settings.remove("file_templates")
    w2.close()
