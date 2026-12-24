"""End-to-end GUI smoke test (skipped automatically when no display is available)."""
import time

import pytest

from inspector.scanner import scan_pdf


def _pump(app, seconds, until=None):
    end = time.time() + seconds
    while time.time() < end:
        app.update()
        if until and until():
            return True
        time.sleep(0.03)
    return False


@pytest.fixture(scope="module")
def _shared_app(tmp_path_factory):
    # One Tk root for the whole module: repeatedly creating/destroying roots is flaky on Windows.
    from tkinter import TclError
    from inspector.settings import Settings
    from inspector.ui.app import InspectorApp
    try:
        instance = InspectorApp(Settings(tmp_path_factory.mktemp("cfg") / "settings.json"))
    except TclError:
        pytest.skip("no display available")
    yield instance
    instance.destroy()


@pytest.fixture
def app(_shared_app):
    _shared_app.close_document()
    _shared_app._scanning = False
    return _shared_app


def test_open_filter_close(app, sample_pdf):
    app.load_pdf(sample_pdf)
    assert _pump(app, 10, lambda: app.result is not None)
    n = len(scan_pdf(sample_pdf).comments)
    assert len(app.tree.get_children()) == n
    assert app.stat_total.cget("text") == str(n)

    app.entry_search.insert(0, "free text")
    app._apply_filters()
    assert len(app.visible) == 1

    app.clear_filters()
    assert len(app.visible) == n

    app.close_document()
    assert app.result is None and not app.tree.get_children()


def test_password_pdf_requires_dialog(app, encrypted_pdf, monkeypatch):
    import inspector.ui.app as module
    monkeypatch.setattr(module, "ask_password", lambda *a, **k: "letmein")
    app.load_pdf(encrypted_pdf)
    assert _pump(app, 10, lambda: app.result is not None)
    assert [c.author for c in app.result.comments] == ["Budi"]


def test_invalid_pdf_shows_error(app, tmp_path, monkeypatch):
    from tkinter import messagebox
    shown = []
    monkeypatch.setattr(messagebox, "showerror", lambda *a, **k: shown.append(a))
    bad = tmp_path / "bad.pdf"
    bad.write_bytes(b"nope")
    app.load_pdf(str(bad))
    assert _pump(app, 10, lambda: bool(shown))
    assert app.result is None and not app._scanning
