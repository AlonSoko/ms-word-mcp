"""Mendeley's citation formats, every version (../FORMATS.md)."""

import json
import uuid

import pytest

from ms_word_mcp.extensions.mendeley import formats as fmt
from ms_word_mcp.extensions.mendeley.tests import fixture as F

DATA = {"citationID": "MENDELEY_CITATION_x", "properties": {"noteIndex": 0}, "isEdited": False,
        "manualOverride": {"isManuallyOverridden": False, "citeprocText": "[1]", "manualOverrideText": ""},
        "citationItems": [{"id": "a", "itemData": {"title": "Hitze"}, "isTemporary": False}]}


@pytest.mark.parametrize("tag, version", [
    (fmt.encode_v3(DATA), "v3"), (fmt.CITE + json.dumps(DATA), "v2"), (F.V1_ID, "v1"),
    (fmt.TEMP, "placeholder"), (fmt.BIBLIOGRAPHY, "bibliography"), ("SOMETHING_ELSE", None),
    ("MENDELEY_CITATION_v3_", None),
])
def test_a_tag_says_its_version_as_mendeley_cite_reads_it(tag, version):
    assert fmt.tag_version(tag) == version


def test_every_version_decodes_to_the_same_data():
    saved = [{**DATA, "citationID": F.V1_ID, "citationTag": F.V1_ID}]
    assert fmt.decode(fmt.encode_v3(DATA), None) == DATA
    assert fmt.decode(fmt.CITE + json.dumps(DATA), None) == DATA
    assert fmt.decode(F.V1_ID, saved) == {**DATA, "citationID": F.V1_ID}
    with pytest.raises(fmt.NoData, match="saved file"):
        fmt.decode(F.V1_ID, None)
    with pytest.raises(fmt.NoData, match="no citation of this id"):
        fmt.decode(F.V1_ID, [])
    with pytest.raises(fmt.NoData, match="placeholder"):
        fmt.decode(fmt.TEMP, None)


def test_desktop_fields_of_every_era():
    js = F.desktop_json({"title": "T", "DOI": "10.1/x"}, F.D_WMO, "4")
    newest = fmt.parse_field("ADDIN CSL_CITATION " + js)
    assert (newest["form"], newest["desktop_ids"], newest["edited"]) == ("json", [F.D_WMO], False)
    both = fmt.parse_field(f" ADDIN Mendeley Citation{{{F.D_EBI}}} CSL_CITATION " + js)
    assert (both["form"], both["desktop_ids"]) == ("ids+json", [F.D_EBI])
    first = fmt.parse_field(f"ADDIN Mendeley Citation{{{F.D_WMO}}};{{{F.D_EBI}}} Prev{{4,5}}")
    assert (first["form"], first["desktop_ids"], first["previous"], first["data"]) == (
        "ids", [F.D_WMO, F.D_EBI], "4,5", None)
    edited = fmt.parse_field(f"Mendeley Edited Citation{{{F.D_GONE}}} Prev{{9}}")
    assert edited["edited"] and edited["desktop_ids"] == [F.D_GONE]
    mac2011 = fmt.parse_field(f" PRINTDATE Mendeley Citation{{{F.D_BURN}}} CSL_CITATION " + js)
    assert mac2011["form"] == "ids+json"
    assert fmt.parse_field("ADDIN Mendeley Bibliography CSL_BIBLIOGRAPHY ") == {"kind": "bibliography"}
    assert fmt.parse_field(" PAGE ") is None and fmt.parse_field("ADDIN EN.CITE <EndNote/>") is None
    with pytest.raises(ValueError, match="cannot be read"):
        fmt.parse_field("ADDIN CSL_CITATION {not json")


def test_a_desktop_citation_becomes_what_mendeley_cite_makes_of_it():
    js = json.loads(F.desktop_json({"title": "T", "id": "ITEM-1"}, F.D_BURN, "3, p. 5",
                                   locator="5", label="page"))
    js["mendeley"]["manualFormatting"] = "3, page 5"
    field = {"kind": "citation", "form": "json", "edited": False, "desktop_ids": [F.D_BURN],
             "previous": None, "data": js}
    out = fmt.to_v3(field, "3, page 5", lambda legacy, item: fmt.converted_id(legacy), {}, "MENDELEY_CITATION_n")
    new_id = str(uuid.uuid5(uuid.UUID("937ff03c-b144-4ba6-aaf8-08bb63167c24"), F.D_BURN))
    assert list(out) == ["citationID", "citationItems", "properties", "isEdited", "manualOverride"]
    assert list(out["citationItems"][0]) == ["id", "itemData", "locator", "label", "uris",
                                             "isTemporary", "legacyDesktopId"]
    assert out["citationItems"][0]["id"] == out["citationItems"][0]["itemData"]["id"] == new_id
    assert out["isEdited"] is True
    assert out["manualOverride"] == {"citeprocText": "3, p. 5", "isManuallyOverridden": True,
                                     "manualOverrideText": "3, page 5"}


def test_the_oldest_desktop_citation_needs_its_data_from_elsewhere_in_the_document():
    field = fmt.parse_field(f"Mendeley Edited Citation{{{F.D_WMO}}} Prev{{4}}")
    out = fmt.to_v3(field, "4*", lambda legacy, item: "lib-wmo", {F.D_WMO: {"title": "WMO"}}, "c")
    assert out["citationItems"][0]["itemData"] == {"title": "WMO", "id": "lib-wmo"}
    assert out["manualOverride"] == {"citeprocText": "4", "isManuallyOverridden": True,
                                     "manualOverrideText": "4*"}
    with pytest.raises(fmt.NoData, match=F.D_WMO):
        fmt.to_v3(field, "4", lambda legacy, item: "x", {}, "c")


def test_what_the_saved_file_keeps(tmp_path):
    settings = fmt.saved_settings(str(F.build(tmp_path / "all.docx")))
    assert fmt.saved_citations(settings)[0]["citationID"] == F.V1_ID
    assert fmt.style(settings) == {"source": "Mendeley Desktop", "id": F.STYLE}
    cite = {"id": "https://www.zotero.org/styles/apa", "title": "APA", "format": "author-date"}
    both = {"add_in": {"MENDELEY_CITATIONS_STYLE": json.dumps(cite)}, "custom": settings["custom"]}
    assert fmt.style(both) == {"source": "Mendeley Cite", **cite}
    assert fmt.joined(settings["custom"], fmt.DESKTOP_STYLE) == F.STYLE
    code = fmt.joined(settings["custom"], F.BOOKMARK)
    assert len(code) > 255 and fmt.parse_field(code)["desktop_ids"] == [F.D_SMITH]


@pytest.mark.parametrize("texts, style", [
    (["[1]", "[7,8]", "[21–25]"], {"format": "numeric", "open": "[", "close": "]", "separator": ","}),
    (["(1)", "(7, 8)", "(3)"], {"format": "numeric", "open": "(", "close": ")", "separator": ", "}),
    (["1", "7,8"], {"format": "numeric", "open": "", "close": "", "separator": ","}),
    (["(Smith, 2021)", "(Ebi et al., 2021; Mücke & Litvinovitch, 2020)", "[1]"], {"format": "author-date"}),
    (["{Formatting Citation}"], None), ([], None),
])
def test_the_style_the_citations_show(texts, style):
    assert fmt.infer_style(texts) == style


def test_the_documents_style_from_its_file_and_its_text():
    cite = {"id": "https://www.zotero.org/styles/apa", "title": "APA", "format": "author-date"}
    settings = {"add_in": {"MENDELEY_CITATIONS_STYLE": json.dumps(cite)}, "custom": {}}
    out = fmt.document_style(settings, ["(Smith, 2021)"])
    assert (out["source"], out["title"], out["format"]) == ("Mendeley Cite", "APA", "author-date")
    assert "mismatch" not in out and "open" not in out
    stale = fmt.document_style(settings, ["[1]", "[2]"])
    assert "Mendeley Cite's refresh will rewrite them" in stale["mismatch"]
    numeric = {"add_in": {"MENDELEY_CITATIONS_STYLE": json.dumps({"title": "B&P", "format": "numeric"})}, "custom": {}}
    assert fmt.document_style(numeric, ["(1)", "(2, 3)"])["open"] == "("
    desktop = fmt.document_style({"add_in": {}, "custom": {f"{fmt.DESKTOP_STYLE}_1": F.STYLE}}, ["(Smith, 2021)"])
    assert (desktop["source"], desktop["id"], desktop["format"], desktop["format_from"]) == (
        "Mendeley Desktop", F.STYLE, "author-date", "the citations' text")
    nothing = fmt.document_style(None, [])
    assert (nothing["source"], nothing["format"], nothing["open"]) == ("none found", "numeric", "[")


def test_a_saved_file_older_than_the_document_gives_way_to_the_text():
    bp = {"title": "Biomedicine & Pharmacotherapy", "format": "numeric"}
    stale = {"add_in": {"MENDELEY_CITATIONS_STYLE": json.dumps(bp)}, "custom": {},
             "note": "Read from the file as last saved: the document has unsaved changes."}
    out = fmt.document_style(stale, ["(Burnstock, 2006)", "(see Mücke & Litvinovitch, 2020, p. 5)"])
    assert (out["format"], out["saved_style"]) == ("author-date", "Biomedicine & Pharmacotherapy")
    assert "unsaved changes" in out["why"] and "mismatch" not in out
    saved = dict(stale); saved.pop("note")
    assert fmt.document_style(saved, ["(Burnstock, 2006)"])["format"] == "numeric"



def test_mendeley_cites_style_written_into_a_file_that_has_its_settings(tmp_path):
    path = F.build(tmp_path / "with.docx")
    before = {n for n in __import__("zipfile").ZipFile(path).namelist()}
    assert fmt.set_add_in_settings(str(path), fmt.style_settings(
        "https://www.zotero.org/styles/apa", "APA Style 7th edition", "author-date", "en-US")) == "changed"
    settings = fmt.saved_settings(str(path))
    assert fmt.style(settings) == {"source": "Mendeley Cite", "id": "https://www.zotero.org/styles/apa",
                                   "title": "APA Style 7th edition", "format": "author-date",
                                   "defaultLocale": "en-US", "isLocaleCodeValid": True, "locale": "en-US"}
    assert fmt.saved_citations(settings)[0]["citationID"] == F.V1_ID  # the rest as it was
    assert {n for n in __import__("zipfile").ZipFile(path).namelist()} == before


def test_mendeley_cites_settings_added_to_a_file_that_has_none(tmp_path):
    import zipfile

    src = F.build(tmp_path / "full.docx")
    bare = tmp_path / "bare.docx"
    with zipfile.ZipFile(src) as z, zipfile.ZipFile(bare, "w") as out:
        for n in z.namelist():
            if "webextension" in n:
                continue
            data = z.read(n).decode("utf-8") if n.endswith((".xml", ".rels")) else z.read(n)
            if n == "_rels/.rels":
                data = __import__("re").sub(r'<Relationship[^>]*webextensiontaskpanes[^>]*/>', "", data)
            if n == "[Content_Types].xml":
                data = __import__("re").sub(r'<Override PartName="/word/webextensions/[^"]*"[^>]*/>', "", data)
            out.writestr(n, data)
    assert fmt.saved_settings(str(bare))["add_in"] == {}
    assert fmt.set_add_in_settings(str(bare), fmt.style_settings(
        "https://www.zotero.org/styles/nature", "Nature", "numeric", "en-GB")) == "added"
    assert fmt.style(fmt.saved_settings(str(bare)))["title"] == "Nature"
    names = zipfile.ZipFile(bare).namelist()
    assert {"word/webextensions/webextension1.xml", "word/webextensions/taskpanes.xml",
            "word/webextensions/_rels/taskpanes.xml.rels"} <= set(names)
    types = zipfile.ZipFile(bare).read("[Content_Types].xml").decode()
    assert "webextension1.xml" in types and "taskpanes.xml" in types
    assert "webextensiontaskpanes" in zipfile.ZipFile(bare).read("_rels/.rels").decode()
