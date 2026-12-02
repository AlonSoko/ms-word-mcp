import json

import pytest

from ms_word_mcp.tools import _common, view


def answer(impl, *args):
    return json.loads(_common.run(impl, *args))


def test_zoom_to_120_and_fit_page_width(make_doc):
    doc = make_doc("a")
    out = answer(view._set_view_impl, 120, None, None)
    assert out["zoom"] == 120 and out["fit"] == "none" and "warnings" not in out
    out = answer(view._set_view_impl, None, "page_width", "print")
    assert out["fit"] == "page_width" and out["view"] == "print"
    assert doc.window.View.Zoom.PageFit == 2


def test_view_model_checks():
    with pytest.raises(ValueError):
        view.SetViewInput()
    with pytest.raises(ValueError):
        view.SetViewInput(zoom=120, fit="page_width")
    with pytest.raises(ValueError):
        view.SetViewInput(zoom=5)


def test_word_for_macs_other_names_for_a_view_read_as_that_view():
    assert view.MAC_SAME_VIEW == {"online_view": "web", "normal_view": "draft", "page_view": "print"}


def test_a_fit_that_needs_print_view_says_so():
    assert "need print view" in view.fit_warning("whole_page", "page_width")
    assert "need print view" in view.fit_warning("text_width", "page_width")
    assert view.fit_warning("page_width", "none") == "The fit reads back as 'none'."


def test_reading_view_is_refused_on_the_mac_before_anything_changes(monkeypatch):
    from ms_word_mcp.tools._common import MAC_IMPLS

    monkeypatch.setattr(view.backend, "word", None)  # touched only after the check
    with pytest.raises(ValueError, match="no reading view"):
        MAC_IMPLS[view._set_view_impl.__name__](120, None, "reading")


def test_following_edits_is_turned_off_and_on_while_the_server_runs(monkeypatch, make_doc):
    """Asked for in the conversation, not only at the server's start."""
    from types import SimpleNamespace

    monkeypatch.setattr(_common, "FOLLOW_EDITS", True)
    scrolled = []
    window = SimpleNamespace(ScrollIntoView=lambda rng, start: scrolled.append(rng))
    doc = SimpleNamespace(Windows=SimpleNamespace(Count=1, Item=lambda i: window))
    out = view.follow_edits_answer(False)
    assert out["follow_edits"] is False and "no longer scroll" in out["note"]
    _common.follow(doc, "here")
    assert scrolled == []
    assert view.follow_edits_answer(None)["follow_edits"] is False  # read, not changed
    assert view.follow_edits_answer(True)["follow_edits"] is True
    _common.follow(doc, "here")
    assert scrolled == ["here"]
    make_doc("a")
    assert answer(view._get_view_impl)["follow_edits"] is True


def test_the_mac_reads_the_setting_as_it_is_now(monkeypatch):
    from types import SimpleNamespace

    from ms_word_mcp.tools import mac

    monkeypatch.setattr(_common, "FOLLOW_EDITS", False)
    touched = []
    doc = SimpleNamespace(text_object=SimpleNamespace(
        end_of_content=SimpleNamespace(get=lambda: touched.append("read") or 100)))
    mac._scroll(doc, 10, 20)
    assert touched == []
