"""Worker.deletions_inline: a call reads and writes with tracked deletions inline.

With changes shown in balloons, Word leaves deleted words out of the text and
counts a deleted paragraph as part of the next (measured on both platforms), so
the call's document is switched to deletions inline for the call, and back.
"""
import threading
from types import SimpleNamespace

from ms_word_mcp.backend import com, mac


class _View:
    def __init__(self, mode):
        self.MarkupMode = mode
        self.seen = []

    def __setattr__(self, name, value):
        if name == "MarkupMode" and hasattr(self, "seen"):
            self.seen.append(value)
        object.__setattr__(self, name, value)


def _windows_word(*modes):
    views = [_View(m) for m in modes]
    windows = SimpleNamespace(Count=len(views), Item=lambda i: SimpleNamespace(View=views[i - 1]))
    word = object.__new__(com.ComWord)
    word._local = threading.local()
    word.document = lambda: SimpleNamespace(Windows=windows)
    return word, views


def test_windows_balloons_are_switched_for_the_call_and_back():
    word, (view,) = _windows_word(com.BALLOON_REVISIONS)
    during = []
    with word.deletions_inline():
        during.append(view.MarkupMode)
    assert during == [com.MIXED_REVISIONS] and view.MarkupMode == com.BALLOON_REVISIONS
    assert view.seen == [com.MIXED_REVISIONS, com.BALLOON_REVISIONS]


def test_windows_other_views_are_left_alone():
    word, views = _windows_word(1, com.MIXED_REVISIONS, com.BALLOON_REVISIONS)
    with word.deletions_inline():
        assert [v.MarkupMode for v in views] == [1, 2, 2]
    assert [v.MarkupMode for v in views] == [1, 2, 0] and views[0].seen == views[1].seen == []


def test_windows_a_call_without_a_document_runs_as_it_is():
    word = object.__new__(com.ComWord)
    word._local = threading.local()

    def no_document():
        raise ValueError("No document is open in Word.")

    word.document = no_document
    ran = []
    with word.deletions_inline():
        ran.append(True)
    assert ran == [True]


def test_windows_balloons_come_back_when_the_call_fails():
    word, (view,) = _windows_word(com.BALLOON_REVISIONS)
    try:
        with word.deletions_inline():
            raise RuntimeError("the call failed")
    except RuntimeError:
        pass
    assert view.MarkupMode == com.BALLOON_REVISIONS


def _mac_word(monkeypatch, mode, name="/d/Report.docx"):
    from ms_word_mcp.tools import _vba

    view = _View(mode)
    asked = []

    class Remote:
        def __init__(self, document, path=""):
            asked.append((document, path))

        def __getattr__(self, attr):
            return getattr(view, attr)

        def __setattr__(self, attr, value):
            setattr(view, attr, value)

    monkeypatch.setattr(_vba, "Remote", Remote)
    word = object.__new__(mac.MacWord)
    word._local = threading.local()
    word._call_document_name = lambda: name
    return word, view, asked


def test_mac_balloons_are_switched_through_the_bridge_and_back(monkeypatch):
    word, view, asked = _mac_word(monkeypatch, mac.BALLOON_REVISIONS)
    with word.deletions_inline():
        assert view.MarkupMode == mac.MIXED_REVISIONS
    assert view.MarkupMode == mac.BALLOON_REVISIONS
    assert asked == [("/d/Report.docx", "Windows/Item(n1)/View")]


def test_mac_inline_is_left_alone_and_no_document_asks_nothing(monkeypatch):
    word, view, asked = _mac_word(monkeypatch, 1)
    with word.deletions_inline():
        pass
    assert view.seen == []
    word, view, asked = _mac_word(monkeypatch, mac.BALLOON_REVISIONS, name=None)
    with word.deletions_inline():
        pass
    assert asked == [] and view.seen == []


def test_mac_with_the_bridge_off_nothing_is_switched(monkeypatch):
    monkeypatch.setenv("WORD_VBA_BRIDGE", "off")
    word, view, asked = _mac_word(monkeypatch, mac.BALLOON_REVISIONS)
    with word.deletions_inline():
        pass
    assert asked == [] and view.MarkupMode == mac.BALLOON_REVISIONS


def test_mac_a_name_the_macros_do_not_know_is_resolved_first(monkeypatch):
    from ms_word_mcp.backend import bridge
    from ms_word_mcp.backend.documents import OpenDocument

    word, view, asked = _mac_word(monkeypatch, mac.BALLOON_REVISIONS, name="Report")
    from ms_word_mcp.tools import _vba

    plain = _vba.Remote

    class Strict(plain):
        def __getattr__(self, attr):
            if asked[-1][0] == "Report":
                raise bridge.BridgeError(bridge.NOT_FOUND + "Report")
            return super().__getattr__(attr)

    monkeypatch.setattr(_vba, "Remote", Strict)
    word.open_documents = lambda: [OpenDocument(1, "Report.docx", "/d/Report.docx")]
    with word.deletions_inline():
        assert view.MarkupMode == mac.MIXED_REVISIONS
    assert view.MarkupMode == mac.BALLOON_REVISIONS
    assert [a[0] for a in asked] == ["Report", "/d/Report.docx"]


# -- a PDF with markup is drawn as the user sees the document ---------------------------------------

def test_windows_the_users_balloons_are_back_while_the_markup_is_drawn():
    word, views = _windows_word(com.BALLOON_REVISIONS, 1)
    with word.deletions_inline():
        with word.user_view():
            assert [v.MarkupMode for v in views] == [com.BALLOON_REVISIONS, 1]
        assert [v.MarkupMode for v in views] == [com.MIXED_REVISIONS, 1]  # the rest of the call reads inline
    assert [v.MarkupMode for v in views] == [com.BALLOON_REVISIONS, 1] and views[1].seen == []


def test_mac_the_users_balloons_are_back_while_the_markup_is_drawn(monkeypatch):
    word, view, _ = _mac_word(monkeypatch, mac.BALLOON_REVISIONS)
    with word.deletions_inline():
        with word.user_view():
            assert view.MarkupMode == mac.BALLOON_REVISIONS
        assert view.MarkupMode == mac.MIXED_REVISIONS
    assert view.MarkupMode == mac.BALLOON_REVISIONS


def test_nothing_switched_means_nothing_to_put_back(monkeypatch):
    word, view, _ = _mac_word(monkeypatch, 1)
    with word.deletions_inline():
        with word.user_view():
            pass
    with word.user_view():  # outside a call
        pass
    assert view.seen == []


def test_a_pdf_with_markup_is_exported_in_the_users_view(monkeypatch, tmp_path):
    """Windows: ExportAsFixedFormat with markup runs inside user_view(), without it not."""
    import contextlib

    from ms_word_mcp import backend
    from ms_word_mcp.tools import documents

    state = {"inside": False}
    seen = []

    @contextlib.contextmanager
    def user_view():
        state["inside"] = True
        yield
        state["inside"] = False

    def export(OutputFileName, **kw):
        seen.append((kw["Item"], state["inside"]))
        open(OutputFileName, "wb").write(b"%PDF")

    doc = SimpleNamespace(ExportAsFixedFormat=export, ComputeStatistics=lambda what: 1,
                          FullName="C:/d/Report.docx", Name="Report.docx", Path="C:/d")
    fake = SimpleNamespace(document=lambda: doc, user_view=user_view)
    monkeypatch.setattr(backend, "word", fake)
    monkeypatch.setattr(documents, "names_of", lambda d: ("Report.docx", "C:/d/Report.docx"))
    documents._save_document_as_impl(str(tmp_path / "with.pdf"), False, markup=True)
    documents._save_document_as_impl(str(tmp_path / "without.pdf"), False, markup=False)
    assert seen == [(documents.WD_EXPORT_WITH_MARKUP, True), (documents.WD_EXPORT_CONTENT, False)]
