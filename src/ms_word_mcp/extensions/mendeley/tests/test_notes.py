"""Mendeley Desktop documents in a note style (notes.py): what the fields hold,
as Mendeley Desktop 1.19.8 writes them (measured in its own documents)."""

import json
import os
import zipfile

import pytest

from ms_word_mcp.extensions.mendeley import formats as fmt
from ms_word_mcp.extensions.mendeley import notes as N
from ms_word_mcp.extensions.mendeley.tests import fixture as F

STYLES = F.DATA / "desktop-styles"
UUID = "e37436cf-99fd-3796-b305-be73c529ba0c"


def test_a_citation_field_as_desktop_writes_it():
    item = {"id": UUID, "title": "Purinergic signalling", "type": "article-journal", "DOI": "10.1038/x"}
    raw = N.raw_item(item, 1, {"locator": "175", "label": "page", "prefix": None})
    assert raw == {"id": "ITEM-1", "itemData": {"DOI": "10.1038/x", "id": "ITEM-1", "title": "Purinergic signalling",
                                                "type": "article-journal"},
                   "locator": "175", "uris": [f"http://www.mendeley.com/documents/?uuid={UUID}"]}
    assert list(raw["itemData"]) == sorted(raw["itemData"])  # Desktop's itemData keys are sorted
    assert N.raw_item(item, 2, {"locator": "3", "label": "chapter"})["label"] == "chapter"
    assert "uris" not in N.raw_item({**item, "id": "Burnstock2006"}, 1)  # no library id: not linked
    code = N.code([raw], 3, "<i>B</i>", "B", "(B)")
    assert code.startswith("ADDIN CSL_CITATION {")
    data = json.loads(code.split("CSL_CITATION ", 1)[1])
    assert list(data) == ["citationItems", "mendeley", "properties", "schema"]
    assert data["mendeley"] == {"formattedCitation": "<i>B</i>", "plainTextFormattedCitation": "B",
                                "previouslyFormattedCitation": "(B)"}
    assert data["properties"] == {"noteIndex": 3} and data["schema"] == N.SCHEMA
    assert fmt.parse_field(code)["data"]["citationItems"][0]["id"] == "ITEM-1"  # read back as a Desktop field


def test_spans_are_counted_as_word_counts():
    text, spans = N.spans("“𝒜” <i>Journal</i> 147 <b>x</b>")
    assert text == "“𝒜” Journal 147 x"
    assert spans == [(5, 12, "i"), (17, 18, "b")]  # 𝒜 is two UTF-16 units


def test_desktop_s_own_style_copy_comes_first(monkeypatch):
    monkeypatch.setenv("WORD_MENDELEY_DESKTOP_STYLES", str(STYLES))
    xml, source = N.desktop_style("http://www.zotero.org/styles/chicago-fullnote-bibliography")
    assert "Mendeley Desktop's own copy" in source and N.is_note_style(xml)
    assert "2018-07-04T00:14:05" in xml  # Desktop's copy, not today's repository


def test_citations_in_notes_come_in_their_notes_order():
    def field(story, note, begin, n):
        return {"story": story, "note": note, "begin": begin, "code": N.code([N.raw_item({"id": UUID, "title": f"T{n}"}, 1)], note, "", "", ""),
                "result": ""}
    listed = [field(2, 2, 90, 2), field(1, 0, 5, 0), field(2, 1, 10, 1),
              {"story": 1, "note": 0, "begin": 40, "code": "ADDIN Mendeley Bibliography CSL_BIBLIOGRAPHY ", "result": ""}]
    assert [(f["story"], f["note"]) for f in N.citation_fields(listed)] == [(2, 1), (2, 2), (1, 0)]
    assert [f["begin"] for f in N.bibliography_fields(listed)] == [40]


def _minimal_docx(path):
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="xml" ContentType="application/xml"/></Types>')
        z.writestr("_rels/.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
        z.writestr("word/document.xml", "<w:document xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'/>")


def test_a_property_written_as_desktop_writes_it(tmp_path):
    path = str(tmp_path / "d.docx")
    _minimal_docx(path)
    long = "http://www.zotero.org/styles/" + "x" * 300
    fmt.set_custom_property(path, N.STYLE_PROPERTY, long)
    fmt.set_custom_property(path, N.DOCUMENT_PROPERTY, "True")
    custom = fmt.saved_settings(path)["custom"]
    assert len(custom["Mendeley Citation Style_1"]) == 255 and fmt.joined(custom, N.STYLE_PROPERTY) == long
    assert custom["Mendeley Document_1"] == "True"
    fmt.set_custom_property(path, N.STYLE_PROPERTY, "http://www.zotero.org/styles/apa")
    custom = fmt.saved_settings(path)["custom"]
    assert "Mendeley Citation Style_2" not in custom and custom["Mendeley Document_1"] == "True"
    with zipfile.ZipFile(path) as z:
        assert "docProps/custom.xml" in z.read("_rels/.rels").decode()
        assert "custom-properties+xml" in z.read("[Content_Types].xml").decode()


def test_desktop_sorts_its_bibliography_as_its_own_string_comparison_does():
    """Measured: Desktop lists Burnstock 2017 ("Purinergic Signalling: Therapeutic
    Developments") before 2006 ("Purinergic signalling"); citeproc's own default
    comparison, which ignores punctuation, gives the other order."""
    pytest.importorskip("py_mini_racer", reason="the renderer needs mini-racer (ms-word-mcp[mendeley])")
    from ms_word_mcp.extensions.mendeley import render as R

    xml = (STYLES / "chicago-fullnote-bibliography.csl").read_text(encoding="utf-8")
    a = {"type": "article-journal", "title": "Purinergic signalling", "author": [{"family": "Burnstock", "given": "Geoffrey"}],
         "issued": {"date-parts": [["2006"]]}}
    b = {**a, "title": "Purinergic Signalling: Therapeutic Developments", "issued": {"date-parts": [["2017", "11"]]}}
    cites = [{"citationID": f"C{i}", "citationItems": [{"id": k, "itemData": {**d, "id": k}}]} for i, (k, d) in enumerate((("a", a), ("b", b)))]
    desk = R.render(cites, xml, notes=[1, 2], abbreviate=False, engine=R.DESKTOP_ENGINE, bibliography=True)["bibliography"]
    assert "Therapeutic" in desk[0] and "Therapeutic" not in desk[1]


def test_offline_a_desktop_style_is_known_by_its_copy(monkeypatch):
    """Measured in the offline bundle: setting Chicago notes failed when the
    repository could not be reached, though Desktop's copy was at hand."""
    from ms_word_mcp.extensions.mendeley import render as R

    monkeypatch.setenv("WORD_MENDELEY_DESKTOP_STYLES", str(STYLES))
    def offline(url):
        raise R.Unavailable(f"{url} could not be reached (no network)")
    monkeypatch.setattr(R, "_download", offline)
    monkeypatch.setattr(R, "_ABBR", {})
    xml, _ = N.desktop_style("chicago-fullnote-bibliography")
    facts = N.style_facts(xml, "chicago-fullnote-bibliography")
    assert facts["format"] == "note" and "Chicago" in facts["title"]


def test_offline_without_desktop_the_cached_copy_serves(monkeypatch, tmp_path):
    """The offline bundle on a computer without Desktop: the copy cached from the
    repository's history (desktop-style-<name>.csl) is used, nothing fetched."""
    from ms_word_mcp.extensions.mendeley import render as R

    monkeypatch.setattr(N, "style_folders", lambda: [])
    monkeypatch.setenv("WORD_MENDELEY_CACHE", str(tmp_path))
    (tmp_path / "desktop-style-chicago-fullnote-bibliography.csl").write_text(
        (STYLES / "chicago-fullnote-bibliography.csl").read_text(encoding="utf-8"), encoding="utf-8")
    monkeypatch.setattr(R, "_download", lambda url: (_ for _ in ()).throw(R.Unavailable("no network")))
    xml, source = N.desktop_style("chicago-fullnote-bibliography")
    assert N.is_note_style(xml) and "September 2022" in source and "may be older" in source
