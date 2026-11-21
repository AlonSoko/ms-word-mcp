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


@pytest.mark.parametrize("numbers, text", [
    ([1], "[1]"), ([8, 7], "[7,8]"), ([21, 22, 23, 24, 25], "[21–25]"),
    ([45, 50, 51, 52], "[45,50–52]"), ([3, 3, 1], "[1,3]"),
])
def test_numbers_read_as_mendeley_writes_them(numbers, text):
    assert M.numbers_text(numbers) == text


def test_a_reference_is_numbered_where_it_is_first_cited():
    assert M.numbering([cite("a"), cite("b", "c"), cite("a", "d")]) == [[1], [2, 3], [1, 4]]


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


def test_numbers_take_the_styles_form():
    paren = {"format": "numeric", "open": "(", "close": ")", "separator": ", "}
    assert M.numbers_text([8, 7, 21, 22, 23], paren) == "(7, 8, 21–23)"
    bare = {"format": "numeric", "open": "", "close": "", "separator": ","}
    assert M.numbers_text([3, 1], bare) == "1,3"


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


def test_an_author_date_stand_in():
    a = _entry("Ebi2021", prefix="see", locator="5", label="page")
    b = _entry("Burnstock2006", **{"suppress-author": True})
    assert M.author_date_text([a, b]) == "(see Ebi et al., 2021, p. 5; 2006)"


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
    with pytest.raises(ValueError, match="`online` to look a PMID or DOI up"):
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
