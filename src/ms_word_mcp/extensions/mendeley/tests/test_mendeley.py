"""The Mendeley extension: Mendeley Cite's format, its numbering, BibTeX references."""

import json
from pathlib import Path

import pytest
from pydantic import ValidationError

from ms_word_mcp.extensions import mendeley as M

BIB = str(Path(__file__).parent / "data" / "sample.bib")


def cite(*ids):
    return {"data": M.new_citation([{"id": i, "title": i} for i in ids], "[?]"), "text": "[?]"}


def test_a_tag_round_trips_as_mendeley_writes_it():
    data = M.new_citation([{"id": "abc", "type": "article-journal", "title": "Hitze–Wellen"}], "[1]")
    tag = M.encode_tag(data)
    assert tag.startswith(M.PREFIX) and len(tag[len(M.PREFIX):]) % 4 == 0
    assert M.decode_tag(tag) == data
    assert list(data) == ["citationID", "properties", "isEdited", "manualOverride", "citationItems"]
    assert list(data["citationItems"][0]) == ["id", "itemData", "isTemporary"]




def test_a_bibtex_file_gives_mendeleys_item_data():
    entries = {e["key"]: e for e in M.parse_bibtex(open(BIB, encoding="utf-8").read())}
    assert set(entries) == {"Burnstock2006", "Mucke2020", "Ebi2021", "WMO2026"}
    item = M.bib_to_item(entries["Mucke2020"], "id-1")
    assert item["author"][0] == {"family": "Mücke", "given": "Hans Guido", "parse-names": False,
                                 "dropping-particle": "", "non-dropping-particle": ""}
    assert (item["type"], item["container-title"], item["issue"], item["issued"]) == (
        "article-journal", "International Journal of Environmental Research and Public Health", "21",
        {"date-parts": [[2020, 11]]})
    assert M.bib_to_item(entries["WMO2026"], "w")["type"] == "webpage"
    assert M.label(M.bib_to_item(entries["Ebi2021"], "e")) == "Ebi et al., 2021"


def test_references_are_found_in_the_document_first_then_in_the_bibtex_file(monkeypatch):
    monkeypatch.setattr(M, "library_ids", lambda: {"doi:10.1038/sj.bjp.0706429": "lib-burnstock"})
    doc = {"doc-ebi": {"id": "doc-ebi", "DOI": "10.1016/S0140-6736(21)01208-3", "PMID": "1", "title": "x"}}
    items, notes = M.resolve(["10.1016/s0140-6736(21)01208-3", "Burnstock2006", "pmid:16402102", "Mucke2020"],
                             doc, BIB)
    assert [i["id"] for i in items][:2] == ["doc-ebi", "lib-burnstock"]
    assert len(items) == 3  # Burnstock named twice, cited once
    assert any("not in a Mendeley Reference Manager library" in n for n in notes)
    with pytest.raises(ValueError, match="Not found in the document or the BibTeX file: Nobody2030"):
        M.resolve(["Nobody2030"], doc, BIB)
    with pytest.raises(ValueError, match="give `bib_file`"):
        M.resolve(["Mucke2020"], doc, None)


def test_the_inputs_check_what_can_be_done():
    with pytest.raises(ValidationError, match="not both"):
        M.InsertCitationInput(index=1, references=["a"], after="x", before="y")
    with pytest.raises(ValidationError, match="full path"):
        M.InsertCitationInput(index=1, references=["a"], bib_file="refs.bib")
    with pytest.raises(ValidationError):
        M.InsertCitationInput(index=1, references=[])


def test_the_extension_declares_what_extensions_need():
    from ms_word_mcp import extensions

    assert all(hasattr(M, n) for n in extensions.REQUIRED) and M.NAME == "mendeley"



def _entry(key="Ebi2021", **extra):
    entries = {e["key"]: e for e in M.parse_bibtex(open(BIB, encoding="utf-8").read())}
    item = M.bib_to_item(entries[key], f"id-{key}")
    return {"id": item["id"], "itemData": item, "isTemporary": False, **extra}


def test_reference_details_as_mendeley_cite_writes_them():
    e = _entry()
    M.apply_details(e, M.ReferenceDetails(reference="x", locator="5", prefix="see"))
    assert M.ordered(e) == {"id": e["id"], "itemData": e["itemData"], "prefix": "see", "locator": "5",
                            "label": "page", "isTemporary": False}
    assert list(M.ordered(e)) == ["id", "itemData", "prefix", "locator", "label", "isTemporary"]
    assert M.is_edited([e]) and not M.is_edited([_entry()])
    M.apply_details(e, M.ReferenceDetails(reference="x", locator="", prefix="", suppress_author=True))
    assert {k for k in e if k in M.EXTRAS} == {"suppress-author"}
    with pytest.raises(ValueError, match="cannot both"):
        M.apply_details(e, M.ReferenceDetails(reference="x", author_only=True))


def test_a_reference_of_a_citation_is_found_by_id_doi_pmid_or_label():
    entries = [_entry("Ebi2021"), _entry("Burnstock2006")]
    assert M.find_in(entries, "id-Burnstock2006") == 1
    assert M.find_in(entries, "10.1016/S0140-6736(21)01208-3") == 0
    assert M.find_in(entries, "pmid:16402102") == 1
    assert M.find_in(entries, "ebi et al., 2021") == 0
    with pytest.raises(ValueError, match="not one of this citation's references"):
        M.find_in(entries, "Mucke2020")



def test_a_change_must_change_something():
    with pytest.raises(ValidationError, match="Nothing to change"):
        M.SetCitationInput(citation=1)
    assert M.SetCitationInput(citation=1, details=[{"reference": "a", "locator": "5"}]).details[0].label is None


def _db(path, sql):
    import sqlite3

    con = sqlite3.connect(path)
    con.executescript(sql)
    con.commit()
    con.close()


def test_the_library_database_is_read_only_in_a_format_this_version_knows(tmp_path, monkeypatch):
    good = str(tmp_path / "good.db")
    _db(good, "CREATE TABLE documents_fts_content (c0, c1, c2, c3, c4, c5, c6, c7, c8);"
              "INSERT INTO documents_fts_content VALUES ('1771ee88-64cd-34bd-93d3-63e0f5157890', "
              "'Hot weather and heat extremes', '', '', '', '', '', '', '10.1016/S0140-6736(21)01208-3 34237183');")
    monkeypatch.setattr(M, "library_databases", lambda: [good])
    ids = M.library_ids()
    assert ids["doi:10.1016/s0140-6736(21)01208-3"] == ids["pmid:34237183"] == "1771ee88-64cd-34bd-93d3-63e0f5157890"
    assert M.LIBRARY["state"] == "known" and M.library_note() is None
    newer = str(tmp_path / "newer.db")
    _db(newer, "CREATE TABLE documents (id, title);")
    monkeypatch.setattr(M, "library_databases", lambda: [newer])
    assert M.library_ids() == {} and M.LIBRARY["state"] == "unknown"
    assert "no documents_fts_content table" in M.library_note() and "newer Mendeley" in M.library_note()
    odd = str(tmp_path / "odd.db")
    _db(odd, "CREATE TABLE documents_fts_content (c0, c1, c8); INSERT INTO documents_fts_content VALUES (42, 't', '');")
    monkeypatch.setattr(M, "library_databases", lambda: [odd])
    M.library_ids()
    assert "not UUIDs" in M.library_note()
    monkeypatch.setattr(M, "library_databases", lambda: [])
    M.library_ids()
    assert M.LIBRARY["state"] == "none" and "No Mendeley Reference Manager library" in M.library_note()


def test_the_new_inputs():
    assert M.SetCitationInput(citation=1, own_text="").own_text == ""
    assert M.DeleteCitationInput(citation=2).renumber is False
    with pytest.raises(ValidationError):
        M.InsertBibliographyInput(after=-1)


DATA = Path(__file__).parent / "data"


def test_pubmeds_and_crossrefs_data_as_mendeley_keeps_a_reference():
    from ms_word_mcp.extensions.mendeley import online

    pubmed = online.to_item(json.loads((DATA / "pubmed_41192273.json").read_text(encoding="utf-8")), "PubMed")
    assert (pubmed["type"], pubmed["PMID"], pubmed["DOI"], pubmed["container-title"]) == (
        "article-journal", "41192273", "10.1016/j.psychres.2025.116802", "Psychiatry research")
    assert pubmed["author"][0] == {"family": "Bachellier", "given": "Léonard", "parse-names": False,
                                   "dropping-particle": "", "non-dropping-particle": ""}
    assert "accessed" not in pubmed and "source" not in pubmed
    crossref = online.to_item(json.loads((DATA / "doi_10.1038_sj.bjp.0706429.json").read_text(encoding="utf-8")),
                              "doi.org")
    assert (crossref["type"], crossref["title"], crossref["container-title"], crossref["issued"]) == (
        "article-journal", "Purinergic signalling", "British Journal of Pharmacology", {"date-parts": [[2006, 1]]})
    assert set(crossref) <= set(online.KEEP)


def test_a_pmid_found_nowhere_else_is_looked_up_only_when_asked(monkeypatch):
    from ms_word_mcp.extensions.mendeley import online

    asked = []

    def fetch(kind, value):
        asked.append((kind, value))
        return online.to_item(json.loads((DATA / "pubmed_41192273.json").read_text(encoding="utf-8")), "PubMed"), "PubMed"

    monkeypatch.setattr(online, "fetch", fetch)
    monkeypatch.setattr(M, "library_ids", lambda: {})
    with pytest.raises(ValueError, match="or `online` \\(a PMID or DOI looked up"):
        M.resolve(["41192273"], {}, None)
    assert asked == []
    items, notes = M.resolve(["41192273"], {}, None, online=True)
    assert asked == [("pmid", "41192273")] and items[0]["PMID"] == "41192273" and items[0]["id"]
    assert "from PubMed" in notes[0]

    def down(kind, value):
        raise online.Unavailable("api.ncbi.nlm.nih.gov could not be reached (timed out)")

    monkeypatch.setattr(online, "fetch", down)
    with pytest.raises(ValueError, match="could not be reached"):
        M.resolve(["41192273"], {}, None, online=True)


def test_a_style_to_render_with_or_a_clear_no(monkeypatch, tmp_path):
    monkeypatch.delenv(M.STYLE_SETTING, raising=False)
    with pytest.raises(ValueError, match="names none yet.*Give `style`"):
        M.engine_style({"format": "numeric", "source": "none found"}, None, None)
    with pytest.raises(ValueError, match="unsaved changes.*Give `style`"):
        M.engine_style({"format": "author-date", "why": "the saved file names B&P, but the document has unsaved changes"}, None, None)
    csl = tmp_path / "mine.csl"
    csl.write_text('<style xmlns="http://purl.org/net/xbiblio/csl" version="1.0"><info/></style>', encoding="utf-8")
    eng = M.engine_style({"format": "numeric", "locale": "de-DE"}, None, str(csl))
    assert (eng["lang"], eng["name"]) == ("de-DE", str(csl)) and "<style" in eng["xml"]
    with pytest.raises(ValueError, match="no style file"):
        M.engine_style({}, None, str(tmp_path / "missing.csl"))


def test_a_dependent_style_brings_its_parent_and_citeproc_is_checked(monkeypatch, tmp_path):
    from ms_word_mcp.extensions.mendeley import render

    monkeypatch.setenv("WORD_MENDELEY_CACHE", str(tmp_path))
    files = {render.STYLES.format("bp"): b'<style xmlns="http://purl.org/net/xbiblio/csl" default-locale="en-GB"><info><link href="http://www.zotero.org/styles/elsevier-x" rel="independent-parent"/></info></style>',
             render.STYLES.format("elsevier-x"): b'<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text"><info/><citation/></style>'}
    monkeypatch.setattr(render, "_download", lambda url: files[url] if url in files else (_ for _ in ()).throw(render.Unavailable(f"{url} answered 404")))
    xml = render.style_xml("https://www.zotero.org/styles/bp")
    assert 'class="in-text"' in xml and 'default-locale="en-GB"' in xml
    assert sorted(p.name for p in tmp_path.iterdir()) == ["style-bp.csl", "style-elsevier-x.csl"]
    with pytest.raises(render.Unavailable, match="not a style of the CSL repository"):
        render.style_name("https://example.com/styles/APA Style 7")
    monkeypatch.setattr(render, "_download", lambda url: b"// not citeproc")
    with pytest.raises(render.Unavailable, match="is not the release expected"):
        render.citeproc_source()
    assert not (tmp_path / f"citeproc-{render.CITEPROC_VERSION}.js").exists()


def test_rendered_html_as_a_citations_text():
    assert M._plain("[2, p. 5]") == ("[2, p. 5]", False)
    assert M._plain("(M&#38;M, <i>Nature</i>, 2020)") == ("(M&M, Nature, 2020)", True)
    assert M._plain("<sup>1,2</sup>") == ("1,2", True)



def test_web_requests_are_checked_by_the_operating_system_when_truststore_is_there(monkeypatch):
    import ssl
    import sys
    from types import SimpleNamespace

    from ms_word_mcp.extensions.mendeley import online

    made = []
    fake = SimpleNamespace(SSLContext=lambda proto: made.append(proto) or "os-checked")
    monkeypatch.setitem(sys.modules, "truststore", fake)
    assert online.tls_context() == "os-checked" and made == [ssl.PROTOCOL_TLS_CLIENT]
    monkeypatch.setitem(sys.modules, "truststore", None)
    assert isinstance(online.tls_context(), ssl.SSLContext)


def test_citeprocs_html_as_text_and_formatted_spans():
    from ms_word_mcp.extensions.mendeley import markup as K

    assert K.runs("(M&#38;M, <i>Nature</i>, 2020)") == ("(M&M, Nature, 2020)", [(6, 12, frozenset({"italic"}))])
    assert K.runs("<sup>1,2</sup>") == ("1,2", [(0, 3, frozenset({"superscript"}))])
    assert K.runs('<i>A <span style="font-style:normal;">B</span> C</i>')[1] == [
        (0, 2, frozenset({"italic"})), (3, 5, frozenset({"italic"}))]
    assert K.runs('<span style="font-variant:small-caps;">Smith</span>')[1] == [(0, 5, frozenset({"small_caps"}))]


def test_a_bibliography_entry_as_mendeley_cite_writes_it():
    from ms_word_mcp.extensions.mendeley import markup as K

    margin = ('<div class="csl-entry">\n    <div class="csl-left-margin">[126]</div><div class="csl-right-inline">'
              "Y. Zhang, Purinergic P2X7\nReceptors in <i>Psychiatric</i> Disorders. </div>\n  </div>")
    text, spans = K.entry(margin)
    assert text == "[126]\tY. Zhang, Purinergic P2X7 Receptors in Psychiatric Disorders."
    assert [text[a:b] for a, b, _ in spans] == ["Psychiatric"]
    text, spans = K.entry('<div class="csl-entry">Burnstock, G. (2006). <i>British Journal</i>, <i>147</i>, 1. </div>')
    assert text == "Burnstock, G. (2006). British Journal, 147, 1."
    assert [text[a:b] for a, b, _ in spans] == ["British Journal", "147"]


def test_journal_names_looked_up_as_mendeley_cite_looks_them_up():
    from ms_word_mcp.extensions.mendeley import render as R

    assert R.journal_key("British Journal of Pharmacology") == "british journal of pharmacology"
    assert R.journal_key("Molecular Biology Reports 2021 48:8") == "molecular biology reports 2021 488"
    assert R.journal_key("Proceedings of the IEEE: Ünïcode & More @ Home") == "proceedings of the ieee unicode and more at home"
    table = {"british journal of pharmacology": "Br. J. Pharmacol."}
    assert R.abbreviated({"container-title": "British Journal of Pharmacology"}, table)["container-title-short"] == "Br. J. Pharmacol."
    assert R.abbreviated({"container-title": "The Lancet", "container-title-short": "Lancet"}, table)["container-title-short"] == ""



def test_a_library_document_as_mendeley_cite_cites_it(monkeypatch):
    from ms_word_mcp.extensions.mendeley import render, webapi

    monkeypatch.setattr(render, "abbreviations", lambda: {"british journal of pharmacology": "Br. J. Pharmacol."})
    doc = {"id": "e37436cf-99fd-3796-b305-be73c529ba0c", "type": "journal", "title": "Purinergic signalling",
           "authors": [{"first_name": "Geoffrey", "last_name": "Burnstock"},
                       {"first_name": "Ludwig", "last_name": "van Beethoven"},
                       {"first_name": "Jean de", "last_name": "La Fontaine"}],
           "source": "British Journal of Pharmacology", "year": 2006, "month": 1, "pages": "172-181", "volume": "147",
           "identifiers": {"doi": "10.1038/sj.bjp.0706429", "pmid": "16402102"}, "websites": ["https://x.org/a"],
           "city": "London", "country": "UK", "issue": ""}
    item = webapi.to_item(doc)
    assert (item["type"], item["container-title-short"], item["issued"], item["page"], item["publisher-place"]) == (
        "article-journal", "Br. J. Pharmacol.", {"date-parts": [[2006, 1]]}, "172-181", "London, UK")
    assert (item["DOI"], item["PMID"], item["URL"]) == ("10.1038/sj.bjp.0706429", "16402102", "https://x.org/a")
    assert "issue" not in item  # the empty left out, as the add-in leaves it
    assert item["author"][1] == {"family": "Beethoven", "given": "Ludwig", "parse-names": False,
                                 "dropping-particle": "", "non-dropping-particle": "van"}
    assert item["author"][2]["dropping-particle"] == "de" and item["author"][2]["given"] == "Jean"
    book = webapi.to_item({"id": "b", "type": "book", "title": "T", "pages": "300", "type_": None})
    assert book["number-of-pages"] == "300" and "page" not in book


def test_a_reference_found_in_the_library(monkeypatch):
    items = [{"id": "lib-1", "title": "Purinergic signalling", "DOI": "10.1038/sj.bjp.0706429", "PMID": "16402102"}]
    monkeypatch.setattr(M, "library_items", lambda group: items)
    got, notes = M.resolve(["10.1038/SJ.BJP.0706429"], {}, None, library=True)
    assert got[0]["id"] == "lib-1" and "from the Mendeley library" in notes[0]
    assert M.resolve(["purinergic signalling"], {}, None, library=True)[0][0]["id"] == "lib-1"
    with pytest.raises(ValueError, match="or the Mendeley library"):
        M.resolve(["Nobody2030"], {}, None, library=True)


def test_the_add_in_cache_note_names_what_to_do():
    assert "edited in Mendeley" in M.ADD_IN_CACHE and "cache of its own" in M.ADD_IN_CACHE


def test_note_numbers_shorten_a_repeated_reference_as_mendeley_desktop_does():
    """Measured: Mendeley Desktop 1.19.8, Chicago (note), the same reference in notes 1-3."""
    pytest.importorskip("py_mini_racer", reason="the renderer needs mini-racer (ms-word-mcp[mendeley])")
    from ms_word_mcp.extensions.mendeley import render as R
    from ms_word_mcp.extensions.mendeley.tests import fixture as F

    style = (F.DATA / "desktop-styles" / "chicago-note-bibliography.csl").read_text(encoding="utf-8")
    item = F.items()["Burnstock2006"]
    cites = [{"citationID": f"C{i}", "citationItems": [{"id": "b", "itemData": {**item, "id": "b"}}]} for i in range(3)]
    texts = R.render(cites, style, notes=[1, 2, 3], abbreviate=False)["texts"]
    assert texts == ["Burnstock, “Purinergic Signalling.”", "Burnstock.", "Burnstock."]


def test_the_secret_free_sign_in_takes_the_token_from_the_fragment(monkeypatch, tmp_path):
    """The implicit flow: Mendeley sends the browser to the callback with the token
    after "#"; the page served there sends it on to the listener."""
    import os
    import threading
    import urllib.parse
    import urllib.request

    from ms_word_mcp.extensions.mendeley import webapi as W

    monkeypatch.setattr(W, "TOKEN_FILE", str(tmp_path / "token.json"))
    monkeypatch.setattr(W, "APP_FILE", str(tmp_path / "none.json"))
    monkeypatch.setenv("WORD_MENDELEY_CLIENT_ID", "12345")
    monkeypatch.delenv("WORD_MENDELEY_CLIENT_SECRET", raising=False)
    monkeypatch.setattr(W, "PORT", 8659)
    monkeypatch.setattr(W, "REDIRECT", "http://localhost:8659/mendeley/callback")
    seen = {}

    def browser(url):
        q = dict(urllib.parse.parse_qsl(urllib.parse.urlsplit(url).query))
        seen.update(q)

        def go():
            page = urllib.request.urlopen("http://127.0.0.1:8659/mendeley/callback").read().decode()
            seen["page"] = page
            frag = urllib.parse.urlencode({"access_token": "tok", "expires_in": "3600", "state": q["state"]})
            seen["done"] = urllib.request.urlopen(f"http://127.0.0.1:8659/mendeley/fragment?{frag}").read().decode()
        seen["thread"] = threading.Thread(target=go)
        seen["thread"].start()

    tok = W.sign_in(open_browser=browser)  # no secret: the implicit flow
    seen["thread"].join(5)  # sign_in can return before the page's answer has been read
    assert seen["response_type"] == "token" and seen["client_id"] == "12345"
    assert "location.hash" in seen["page"] and "Signed in" in seen["done"]
    assert tok["access_token"] == "tok" and tok["flow"] == "implicit" and "refresh_token" not in tok
    if os.name != "nt":  # Windows has no mode bits: the token is in the user's own profile
        assert oct(os.stat(W.TOKEN_FILE).st_mode & 0o777) == "0o600"


def test_with_no_app_set_the_sign_in_says_how_to_register_one(monkeypatch, tmp_path):
    """No app is built in: reading the library online is opt-in."""
    from ms_word_mcp.extensions.mendeley import webapi as W

    monkeypatch.setattr(W, "APP_FILE", str(tmp_path / "none.json"))
    monkeypatch.setattr(W, "TOKEN_FILE", str(tmp_path / "token.json"))
    monkeypatch.delenv("WORD_MENDELEY_CLIENT_ID", raising=False)
    monkeypatch.delenv("WORD_MENDELEY_CLIENT_SECRET", raising=False)
    assert not hasattr(W, "DEFAULT_CLIENT_ID")
    opened = []
    with pytest.raises(W.NotSignedIn) as exc:
        W.sign_in(open_browser=opened.append)
    assert not opened  # refused before any browser opens
    msg = str(exc.value)
    assert "dev.mendeley.com/myapps.html" in msg and W.REDIRECT in msg and "WORD_MENDELEY_CLIENT_ID" in msg
    assert "on this computer" in msg
    monkeypatch.setenv("WORD_MENDELEY_CLIENT_ID", "999")
    assert W.client_id() == "999"
