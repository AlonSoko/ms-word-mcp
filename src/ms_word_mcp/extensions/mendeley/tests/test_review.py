"""The Mendeley extension: what Codex found in its review of #50 (2026-12-02)."""

import asyncio
import json
import threading
import time
from pathlib import Path

import pytest

from ms_word_mcp.extensions import mendeley as M
from ms_word_mcp.extensions.mendeley import render as R

M_BIB = Path(__file__).parent / "data" / "sample.bib"
ENG = {"xml": "<style/>", "lang": "en-US", "name": "https://www.zotero.org/styles/ieee"}


def control(cid, text, start, version="v3", tag="tag"):
    data = M.new_citation([{"id": f"ref-{cid}", "title": cid}], text)
    data["citationID"] = cid
    return {"source": "control", "version": version, "data": data, "text": text, "start": start,
            "end": start + len(text), "tag": tag, "number": 1, "index": 1}


# -- titles in any script ----------------------------------------------------------------------

def test_titles_keep_their_letters_in_any_script():
    assert M.norm_title("日本の科学") != M.norm_title("中国の歴史")
    assert M.norm_title("Purinergic  Signalling: a Review") == "purinergic signalling a review"
    assert M.title_key("—") is None
    ids = {"title:" + M.norm_title("日本の科学"): "lib-jp"}
    assert M.library_id({"title": "中国の歴史"}, ids) is None
    assert M.library_id({"title": "日本の科学"}, ids) == "lib-jp"
    assert M.library_id({"title": "…"}, {"title:": "lib-empty"}) is None  # an empty title matches nothing
    items = [{"id": "a", "title": "日本の科学"}, {"id": "b", "title": "中国の歴史"}]
    assert M.in_library("中国の歴史", items)["id"] == "b"
    assert M.in_library("?!", [{"id": "c", "title": ""}]) is None


# -- network paths ------------------------------------------------------------------------------

def test_a_network_bib_file_or_style_file_is_refused_before_anything_asks_about_it(monkeypatch):
    from ms_word_mcp.tools import _common

    monkeypatch.setattr(_common, "ALLOW_NETWORK_PATHS", False)
    asked = []
    monkeypatch.setattr(M.os.path, "isfile", lambda p: asked.append(p) or False)
    with pytest.raises(ValueError, match="network path"):
        M.resolve(["Key2020"], {}, r"\\server\share\refs.bib")
    with pytest.raises(ValueError, match="network path"):
        M.find_answer([], "x", "//server/share/refs.bib", 5)
    with pytest.raises(R.Unavailable, match="network path"):
        R.style_xml(style_file=r"\\server\share\apa.csl")
    assert asked == []


# -- a reference found elsewhere that the document cites already --------------------------------

def test_a_bibtex_reference_already_cited_keeps_the_documents_id(monkeypatch):
    """Burnstock2006 (DOI 10.1038/sj.bjp.0706429) is cited already, by a library id
    this computer does not have: the key finds the document's copy."""
    monkeypatch.setattr(M, "library_ids", lambda: pytest.fail("not looked up"))
    doc = {"lib-elsewhere": {"id": "lib-elsewhere", "DOI": "10.1038/SJ.BJP.0706429", "title": "Purinergic signalling"}}
    items, notes = M.resolve(["Burnstock2006"], doc, str(M_BIB))
    assert [i["id"] for i in items] == ["lib-elsewhere"]
    assert "cited in the document already" in notes[0]


# -- render before writing ---------------------------------------------------------------------

@pytest.fixture
def word(monkeypatch):
    """The Word side of the citation tools, recorded."""
    log = []
    monkeypatch.setattr(M, "scan", lambda: {"style": {}, "citations": [], "notes": []})
    monkeypatch.setattr(M, "desktop_note_style", lambda *a: None)
    monkeypatch.setattr(M, "engine_style", lambda *a: ENG)
    monkeypatch.setattr(M.cc, "place", lambda *a: 10)
    monkeypatch.setattr(M.cc, "add", lambda *a: log.append(("add",) + a) or (11, 14))
    monkeypatch.setattr(M.cc, "remove", lambda *a: log.append(("remove",) + a))
    monkeypatch.setattr(M.cc, "update", lambda start, **k: log.append(("update", start, k)) or (start, start + 3))
    return log


def test_a_citation_that_cannot_be_rendered_is_not_inserted(monkeypatch, word):
    def fail(*a, **k):
        raise R.Unavailable("the en-US locale could not be had")

    monkeypatch.setattr(M, "resolve", lambda *a: ([{"id": "r", "title": "T"}], []))
    monkeypatch.setattr(R, "render", fail)
    with pytest.raises(ValueError, match="locale could not be had.*Nothing was changed"):
        M._insert_citation_impl(1, ["r"], None, None, "end", None, True, [])
    assert word == []


def test_a_citation_inserted_is_taken_out_again_when_rendering_fails_after_all(monkeypatch, word):
    monkeypatch.setattr(M, "resolve", lambda *a: ([{"id": "r", "title": "T"}], []))
    monkeypatch.setattr(R, "render", lambda *a, **k: {"texts": ["[1]"]})  # the preflight renders

    def fail(*a, **k):
        raise ValueError("Mendeley Cite's text cannot be rendered here: no. Nothing was changed.")

    monkeypatch.setattr(M, "settle", fail)
    with pytest.raises(ValueError, match="Nothing was changed"):
        M._insert_citation_impl(1, ["r"], None, None, "end", None, True, [])
    assert [w[0] for w in word] == ["add", "remove"] and word[1][1:] == (11, True)


def test_a_changed_citation_is_put_back_when_rendering_fails_after_all(monkeypatch, word):
    c = control("C1", "[1]", 20, tag="old-tag")
    monkeypatch.setattr(M, "scan", lambda: {"style": {}, "citations": [c], "notes": []})
    monkeypatch.setattr(R, "render", lambda *a, **k: {"texts": ["[1]"]})
    monkeypatch.setattr(M, "settle", lambda *a, **k: (_ for _ in ()).throw(ValueError("no. Nothing was changed.")))
    with pytest.raises(ValueError):
        M._set_citation_impl(1, [], [], [], None, True, "my own text")
    assert word[-1] == ("update", 20, {"tag": "old-tag", "text": "[1]"})


def test_a_deletion_that_cannot_renumber_is_refused_first(monkeypatch, word):
    c = control("C1", "[1]", 20)
    monkeypatch.setattr(M, "scan", lambda: {"style": {}, "citations": [c, control("C2", "[2]", 40)], "notes": []})

    def fail(*a, **k):
        raise R.Unavailable("citeproc-js could not be had")

    monkeypatch.setattr(R, "render", fail)
    with pytest.raises(ValueError, match="Nothing was changed"):
        M._delete_citation_impl(1, True)
    assert word == []


# -- settling: formatting, and two controls of one id ----------------------------------------------

@pytest.fixture
def settled(monkeypatch, word):
    formats = []
    monkeypatch.setattr(M, "_format_runs", lambda start, text, spans: formats.append((start, text, spans)))
    return formats


def test_a_refresh_takes_formatting_off_a_citation_whose_text_stays(monkeypatch, word, settled):
    """A superscript "1" becoming a plain "1": the text is the same, the formatting goes."""
    found = [control("C1", "1", 5)]
    monkeypatch.setattr(M, "citations", lambda: found)
    monkeypatch.setattr(M, "rendered", lambda f, e, changed=None: {0: ("1", [])})
    _, rewritten, _, _, _ = M.settle(None, ENG, True, full=True)
    assert settled == [(5, "1", [])] and rewritten == 0 and word == []
    settled.clear()
    M.settle(None, ENG, True)  # after an insertion: the others' formatting is not touched
    assert settled == []


def test_the_citation_changed_is_the_one_of_its_id_that_was_asked_for(monkeypatch, word, settled):
    """A tracked move leaves a deleted and an inserted control of one id."""
    found = [control("C1", "[1]", 5), control("C1", "[1]", 50)]
    monkeypatch.setattr(M, "citations", lambda: found)
    monkeypatch.setattr(M, "rendered", lambda f, e, changed=None: {0: ("[1]", []), 1: ("[1]", [])})
    mine, renumbered, stale, _, _ = M.settle("C1", ENG, False, occurrence=1)
    assert mine is found[1] and renumbered == 0
    assert [w[1] for w in word if w[0] == "update"] == [50]
    assert M.occurrence_of(found, found[1]) == 1 and M.occurrence_of(found, found[0]) == 0


# -- a Desktop footnote document and an in-text style ------------------------------------------------

def test_an_in_text_style_is_refused_for_desktop_footnote_citations(monkeypatch, tmp_path):
    doc = tmp_path / "thesis.docx"
    doc.write_bytes(b"")
    monkeypatch.setattr(M, "_document_file", lambda: (str(doc), True))
    monkeypatch.setattr(R, "style_info", lambda sid: {"id": sid, "title": "APA", "format": "author-date",
                                                      "locale": "en-US"})
    monkeypatch.setattr(M, "scan", lambda: {"style": {}, "citations": [{"source": "field"}],
                                            "notes": [{"story": 2}]})
    monkeypatch.setattr(M, "desktop_note_style", lambda s: ("<style/>", "Desktop",
                                                            "http://www.zotero.org/styles/chicago-note-bibliography",
                                                            "en-US"))
    monkeypatch.setattr(M, "settle", lambda *a, **k: pytest.fail("nothing is rendered"))
    with pytest.raises(ValueError, match="footnote_citations='to_text'.*Nothing was changed"):
        M._set_citation_style_impl("apa", None, False)


# -- the browser sign-in ---------------------------------------------------------------------------

def test_tools_without_word_run_outside_its_queue(monkeypatch):
    def boom():
        raise M.webapi.ApiError("No answer from Mendeley within 5 minutes")

    boom.__name__ = "_mendeley_sign_in_impl"
    monkeypatch.setattr(M.backend, "word", None)  # Word's queue is never asked
    out = json.loads(asyncio.run(M.off_word(boom)))
    assert out == {"error": "No answer from Mendeley within 5 minutes"}
    assert json.loads(asyncio.run(M.off_word(lambda: {"success": True}))) == {"success": True}


def test_a_new_sign_in_takes_the_place_of_one_still_waiting(monkeypatch, tmp_path):
    from ms_word_mcp.extensions.mendeley import webapi as W

    monkeypatch.setattr(W, "TOKEN_FILE", str(tmp_path / "token.json"))
    monkeypatch.setattr(W, "APP_FILE", str(tmp_path / "none.json"))
    monkeypatch.setenv("WORD_MENDELEY_CLIENT_ID", "12345")
    monkeypatch.delenv("WORD_MENDELEY_CLIENT_SECRET", raising=False)
    monkeypatch.setattr(W, "PORT", 8661)
    monkeypatch.setattr(W, "SIGN_IN_WAIT", 30)
    first = {}

    def wait():
        try:
            W.sign_in(open_browser=lambda url: None)  # never approved
        except W.ApiError as exc:
            first["error"] = str(exc)

    t = threading.Thread(target=wait)
    t.start()
    time.sleep(0.5)
    with pytest.raises(W.ApiError, match="No answer"):
        monkeypatch.setattr(W, "SIGN_IN_WAIT", 1)
        W.sign_in(open_browser=lambda url: None)  # the port was free for it
    t.join(5)
    assert not t.is_alive() and "newer sign-in" in first["error"]


# -- Codex's review of #52 (2026-12-06) ---------------------------------------------------------

def test_a_title_is_not_taken_from_a_work_whose_doi_is_another():
    ids = {"doi:10.1/a": "lib-a", "title:" + M.norm_title("Editorial"): "lib-a",
           "title:" + M.norm_title("Notes"): "lib-n"}
    assert M.library_id({"title": "Editorial", "DOI": "10.1/b"}, ids) is None
    assert M.library_id({"title": "Editorial", "DOI": "10.1/a"}, ids) == "lib-a"
    assert M.library_id({"title": "Editorial"}, ids) == "lib-a"
    assert M.library_id({"title": "Notes", "DOI": "10.1/c"}, ids) == "lib-n"  # it has no DOI to disagree
    ids["pmid:111"] = "lib-n"
    assert M.library_id({"title": "Notes", "PMID": "222"}, ids) is None


@pytest.mark.parametrize("text", ["@article{x, title", "@article{x, title = ", "@article{x, year = 2020, title"])
def test_a_bibtex_entry_cut_short_ends_the_reading(text):
    done = []
    t = threading.Thread(target=lambda: done.append(M.parse_bibtex(text)), daemon=True)
    t.start()
    t.join(5)
    assert done, "parse_bibtex did not return"
    assert [e["key"] for e in done[0]] == ["x"]


def test_a_saved_doc_or_rtf_is_read_without_settings(monkeypatch, tmp_path):
    path = tmp_path / "old.doc"
    path.write_bytes(b"\xd0\xcf\x11\xe0 not a zip")
    monkeypatch.setattr(M, "_document_file", lambda: (str(path), True))
    settings, why = M._settings()
    assert settings is None and "could not be read as a .docx" in why


def test_citations_are_listed_when_they_cannot_be_rendered(monkeypatch):
    def fails(*a, **k):
        raise ValueError("Mendeley Cite's text cannot be rendered here: offline. Nothing was changed.")
    monkeypatch.setattr(M, "rendered", fails)
    cite = {**control("c1", "[1]", 0), "format": "Mendeley Cite v3"}
    out = M.listing([cite], 1, 10, False, {}, ENG, None)
    assert out["success"] and out["count"] == 1 and "rendered_with" not in out
    assert out["after_refresh_note"].startswith("after_refresh is not predicted")


def test_a_sign_in_forgets_the_library_kept_for_the_last_account(monkeypatch, tmp_path):
    import urllib.parse
    import urllib.request

    from ms_word_mcp.extensions.mendeley import webapi as W

    monkeypatch.setattr(W, "TOKEN_FILE", str(tmp_path / "token.json"))
    monkeypatch.setattr(W, "APP_FILE", str(tmp_path / "none.json"))
    monkeypatch.setenv("WORD_MENDELEY_CLIENT_ID", "12345")
    monkeypatch.delenv("WORD_MENDELEY_CLIENT_SECRET", raising=False)
    monkeypatch.setattr(W, "PORT", 8661)
    monkeypatch.setattr(W, "REDIRECT", "http://localhost:8661/mendeley/callback")
    monkeypatch.setattr(W, "_LIBRARY", {"me": (time.time(), [{"id": "the-last-accounts"}])})

    def browser(url):
        q = dict(urllib.parse.parse_qsl(urllib.parse.urlsplit(url).query))

        def go():
            urllib.request.urlopen("http://127.0.0.1:8661/mendeley/callback").read()
            frag = urllib.parse.urlencode({"access_token": "tok", "expires_in": "3600", "state": q["state"]})
            urllib.request.urlopen(f"http://127.0.0.1:8661/mendeley/fragment?{frag}").read()
        threading.Thread(target=go).start()

    W.sign_in(open_browser=browser)
    assert W._LIBRARY == {}
