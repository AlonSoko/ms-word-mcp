"""The Mendeley extension's live steps, run by scripts/live_check.py
(run_extension_steps) in a real Word, on Windows and the Mac."""

from __future__ import annotations

from ms_word_mcp import backend
from ms_word_mcp.extensions import mendeley as M
from ms_word_mcp.extensions.mendeley.tests import fixture as F
from ms_word_mcp.tools import content_controls as cc


def run(lc) -> None:
    """`lc` is scripts/live_check.py: step(), call_document and the tool modules."""
    import os

    # New documents name no style until Mendeley Cite sets one: the thesis's, a numeric one.
    os.environ.setdefault(M.STYLE_SETTING, "biomedicine-and-pharmacotherapy")
    citation_steps(lc)
    edit_steps(lc)
    lifecycle_steps(lc)
    online_steps(lc)
    library_steps(lc)
    desktop_note_steps(lc)
    refresh_steps(lc)
    protect_steps(lc)
    style_change_steps(lc)
    style_steps(lc)
    format_steps(lc)
    review_steps(lc)


def citation_steps(lc) -> None:
    """The Mendeley extension: real Mendeley Cite citations, from a BibTeX file."""
    bib = str(F.BIB)
    other = lc.step("a document for Mendeley citations", lc.documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = lc.call_document.set(other["full_name"])
    shown = lambda o: [c["text"] for c in o.get("citations", [])]  # noqa: E731
    try:
        made = lc.step("three paragraphs", lc.text._insert_paragraphs_impl,
                    [{"text": "Global warming harms health.", "style": "Normal"},
                     {"text": "Heat waves kill.", "style": "Normal"},
                     {"text": "Purines signal.", "style": "Normal"}], None, None)
        if "error" in made:
            return
        lc.step("a citation of a new reference, right after a word", M._insert_citation_impl, 1,
             ["Ebi2021"], "warming", None, "end", bib, False, [], undo="Insert citation",
             check=lambda o: o.get("text") == "[1]" and "no Mendeley bibliography" in " ".join(o.get("warnings", [])))
        lc.step("one of two references at the end of a paragraph", M._insert_citation_impl, 2,
             ["Mucke2020", "10.1038/sj.bjp.0706429"], None, None, "end", bib, False, [],
             undo="Insert citation", check=lambda o: o.get("text") == "[2,3]")
        lc.step("a reference cited again keeps its number and id", M._insert_citation_impl, 3,
             ["Ebi2021"], "Purines", None, "end", bib, False, [], undo="Insert citation",
             check=lambda o: o.get("text") == "[1]")
        lc.step("three citations of three references", M._list_citations_impl, 1, 50,
             check=lambda o: shown(o) == ["[1]", "[2,3]", "[1]"] and o["references"] == 3
             and (o["style"]["format"], o["style"]["open"], o["style"]["source"]) == ("numeric", "[", "the citations' text")
             and o["bibliography"] is False and "note" not in o)
        lc.step("the paragraphs read with them", lc.text._get_paragraphs_impl, 1, 3, False,
             check=lambda o: [p["text"] for p in o["paragraphs"]] ==
             ["Global warming[1] harms health.", "Heat waves kill.[2,3]", "Purines[1] signal."])
        lc.step("one before them all comes first", M._insert_citation_impl, 1, ["WMO2026"], None,
             "Global", "end", bib, False, [], undo="Insert citation",
             check=lambda o: o.get("text") == "[1]" and "3 other citation(s)" in " ".join(o.get("warnings", [])))
        lc.step("the others are listed as Mendeley's refresh will number them", M._list_citations_impl,
             1, 50, check=lambda o: shown(o) == ["[1]", "[1]", "[2,3]", "[1]"]
             and [c.get("after_refresh") for c in o["citations"]] == [None, "[2]", "[3,4]", "[2]"])
        lc.step("renumbered on request", M._insert_citation_impl, 2, ["Ebi2021"], "Heat", None,
             "end", bib, True, [], undo="Insert citation",
             check=lambda o: o.get("text") == "[2]" and o.get("renumbered") == 3)
        lc.step("every citation as the refresh will have it", M._list_citations_impl, 1, 50,
             check=lambda o: shown(o) == ["[1]", "[2]", "[2]", "[3,4]", "[2]"] and "note" not in o)
        lc.step("a reference found in the document and in the file", M._find_references_impl,
             "heat", bib, 10, check=lambda o: {(r["label"], r["source"]) for r in o["references"]}
             >= {("Ebi et al., 2021", "document"), ("Mücke & Litvinovitch, 2020", "document")})
        lc.step("a reference that is nowhere", M._insert_citation_impl, 1, ["Nobody2030"], None,
             None, "end", bib, False, [], check=lambda o: "Nobody2030" in o.get("error", ""))
        lc.step("a picture of the page", lc.screen._get_page_image_impl, 1, None,
             check=lambda o: o.get("page") == 1)
        lc.step("close the document for Mendeley citations", lc.documents._close_document_impl, False)
    finally:
        lc.call_document.reset(token)


def edit_steps(lc) -> None:
    """A citation changed in place: references added and taken out, a locator,
    a prefix, a new citation with a locator, and what is refused."""
    bib = str(F.BIB)
    other = lc.step("a document for changing citations", lc.documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = lc.call_document.set(other["full_name"])
    texts = lambda o: [c["text"] for c in o.get("citations", [])]  # noqa: E731
    try:
        lc.step("three paragraphs", lc.text._insert_paragraphs_impl,
                [{"text": "Heat harms.", "style": "Normal"}, {"text": "Germany adapts.", "style": "Normal"},
                 {"text": "Purines signal.", "style": "Normal"}], None, None)
        for index, key in ((1, "Ebi2021"), (2, "Mucke2020"), (3, "Burnstock2006")):
            lc.step(f"a citation of {key}", M._insert_citation_impl, index, [key], None, None, "end",
                    bib, False, [], undo="Insert citation")
        lc.step("a reference added to the first, the others renumbered", M._set_citation_impl, 1,
                ["Burnstock2006"], [], [], bib, True, None, undo="Change citation",
                check=lambda o: o.get("text") == "[1,2]" and o.get("added") == ["Burnstock, 2006"]
                and o.get("renumbered") == 2)
        lc.step("numbered as Mendeley Cite will", M._list_citations_impl, 1, 50,
                check=lambda o: texts(o) == ["[1,2]", "[3]", "[2]"] and "note" not in o)
        lc.step("one taken out of it", M._set_citation_impl, 1, [], ["Ebi et al., 2021"], [], None, True, None,
                undo="Change citation",
                check=lambda o: o.get("text") == "[1]" and o.get("removed") == ["Ebi et al., 2021"])
        lc.step("a page and a prefix for one", M._set_citation_impl, 2, [], [],
                [M.ReferenceDetails(reference="10.3390/IJERPH17217862", locator="5", prefix="see")],
                None, False, None, undo="Change citation",
                # As Mendeley Cite rendered it (measured): this style prints the prefix, not the page.
                check=lambda o: o.get("text") == "[see 2]" and o["references"][0].get("locator") == "5"
                and o["references"][0].get("locator_label") == "page" and o["references"][0]["label"].startswith("Mücke"))
        lc.step("read back as Mendeley Cite keeps it", M._list_citations_impl, 2, 1,
                check=lambda o: o["citations"][0]["references"][0].get("prefix") == "see"
                and "after_refresh" not in o["citations"][0]
                and M.citations()[1]["data"]["isEdited"] is True)
        lc.step("a new citation with a chapter", M._insert_citation_impl, 3, ["Mucke2020"], None, None,
                "start", bib, False, [M.ReferenceDetails(reference="Mucke2020", locator="3", label="chapter")],
                undo="Insert citation",
                check=lambda o: o.get("text") == "[2]" and o["references"][0].get("locator_label") == "chapter")
        lc.step("emptying a citation is refused", M._set_citation_impl, 1, [], ["Burnstock, 2006"], [],
                None, False, None, check=lambda o: "delete it instead" in o.get("error", ""))
        lc.step("a citation that is not there", M._set_citation_impl, 9, ["Ebi2021"], [], [], bib, False, None,
                check=lambda o: "There is no citation 9" in o.get("error", ""))
        lc.step("the paragraphs read with them", lc.text._get_paragraphs_impl, 1, 3, False,
                check=lambda o: [p["text"] for p in o["paragraphs"]]
                == ["Heat harms.[1]", "Germany adapts.[see 2]", "[2]Purines signal.[1]"])
        lc.step("a picture of the page", lc.screen._get_page_image_impl, 1, None,
                check=lambda o: o.get("page") == 1)
        lc.step("close the document for changing citations", lc.documents._close_document_impl, False)
    finally:
        lc.call_document.reset(token)


def lifecycle_steps(lc) -> None:
    """A citation's own text, a citation deleted, and the bibliography inserted."""
    bib = str(F.BIB)
    other = lc.step("a document for deleting and the bibliography", lc.documents._create_document_impl,
                    None, None)
    if "error" in other:
        return
    token = lc.call_document.set(other["full_name"])
    texts = lambda o: [c["text"] for c in o.get("citations", [])]  # noqa: E731
    try:
        lc.step("four paragraphs", lc.text._insert_paragraphs_impl,
                [{"text": t, "style": "Normal"} for t in ("Heat harms.", "Germany adapts.",
                                                         "Purines signal.", "References")], None, None)
        for index, key in ((1, "Ebi2021"), (2, "Mucke2020"), (3, "Burnstock2006")):
            lc.step(f"a citation of {key}", M._insert_citation_impl, index, [key], None, None, "end",
                    bib, False, [], undo="Insert citation")
        lc.step("a text of its own for the second", M._set_citation_impl, 2, [], [], [], None, False,
                "[2, Table 1]", undo="Change citation",
                check=lambda o: o.get("text") == "[2, Table 1]" and o.get("own_text") is True
                and o.get("style_text") == "[2]")
        lc.step("the first deleted, the rest renumbered but the one with its own text",
                M._delete_citation_impl, 1, True, undo="Delete citation",
                check=lambda o: o.get("deleted") == "[1]" and o.get("left") == 2
                and o.get("leaves_bibliography") == ["Ebi et al., 2021"] and o.get("renumbered") == 1)
        lc.step("its own text kept", M._list_citations_impl, 1, 50,
                check=lambda o: texts(o) == ["[2, Table 1]", "[2]"] and o["citations"][0].get("own_text") is True)
        lc.step("its own text taken off, its number back", M._set_citation_impl, 1, [], [], [], None, True,
                "", undo="Change citation", check=lambda o: o.get("text") == "[1]" and "own_text" not in o)
        lc.step("the bibliography inserted after the References heading", M._insert_bibliography_impl, 4,
                undo="Insert bibliography", check=lambda o: o.get("index") == 5 and "refresh" in o.get("next", ""))
        lc.step("a second bibliography refused", M._insert_bibliography_impl, 1,
                check=lambda o: "in paragraph 5" in o.get("error", ""))
        lc.step("the document has a bibliography", M._list_citations_impl, 1, 50,
                check=lambda o: o["bibliography"] is True and texts(o) == ["[1]", "[2]"])
        lc.step("a citation that is not there", M._delete_citation_impl, 5, False,
                check=lambda o: "There is no citation 5" in o.get("error", ""))
        lc.step("the paragraphs read as they should", lc.text._get_paragraphs_impl, 1, 5, False,
                check=lambda o: [p["text"] for p in o["paragraphs"]]
                == ["Heat harms.", "Germany adapts.[1]", "Purines signal.[2]", "References",
                    M.BIBLIOGRAPHY_TEXT])
        lc.step("a picture of the page", lc.screen._get_page_image_impl, 1, None,
                check=lambda o: o.get("page") == 1)
        lc.step("close the document for deleting and the bibliography", lc.documents._close_document_impl, False)
    finally:
        lc.call_document.reset(token)


def online_steps(lc) -> None:
    """References looked up on PubMed and doi.org (this needs the network)."""
    other = lc.step("a document for references looked up online", lc.documents._create_document_impl,
                    None, None)
    if "error" in other:
        return
    token = lc.call_document.set(other["full_name"])
    try:
        lc.step("a paragraph", lc.text._insert_paragraphs_impl,
                [{"text": "Heat sends people to psychiatric emergencies.", "style": "Normal"}], None, None)
        lc.step("a PMID nowhere else, not looked up unless asked", M._insert_citation_impl, 1, ["41192273"],
                None, None, "end", None, False, [],
                check=lambda o: "`online`" in o.get("error", ""))
        lc.step("the same, looked up on PubMed", M._insert_citation_impl, 1, ["41192273"], None, None, "end",
                None, False, [], True, undo="Insert citation",
                check=lambda o: o.get("text") == "[1]" and o["references"][0]["pmid"] == "41192273"
                and o["references"][0]["label"].startswith("Bachellier") and "from PubMed" in o["notes"][0])
        lc.step("a DOI found on doi.org", M._find_references_impl, "10.1038/sj.bjp.0706429", None, 5, True,
                check=lambda o: o["count"] == 1 and o["references"][0]["source"] == "doi.org"
                and o["references"][0]["title"] == "Purinergic signalling")
        lc.step("close the document for references looked up online", lc.documents._close_document_impl, False)
    finally:
        lc.call_document.reset(token)


def _flag(start: int, end: int, flag: str) -> bool:
    """A font property of the text from start to end, read from Word."""
    doc = backend.word.document()
    if backend.IS_MACOS:
        return bool(getattr(doc.create_range(start=start, end_=end).font_object, flag).get())
    return bool(getattr(doc.Range(start, end).Font, {"italic": "Italic", "superscript": "Superscript"}[flag]))


def refresh_steps(lc) -> None:
    """Formatted citations (a superscript style) and the bibliography written by the tool."""
    bib = str(F.BIB)
    other = lc.step("a document for refreshing", lc.documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = lc.call_document.set(other["full_name"])
    try:
        lc.step("three paragraphs", lc.text._insert_paragraphs_impl,
                [{"text": t, "style": "Normal"} for t in ("Heat harms.", "Purines signal.", "References")],
                None, None)
        lc.step("a citation in Nature's style, a superscript number", M._insert_citation_impl, 1, ["Ebi2021"],
                None, None, "end", bib, False, [], False, "nature", undo="Insert citation",
                check=lambda o: o.get("text") == "1" and _flag(*_span(M.citations()[0]), "superscript"))
        lc.step("two more", M._insert_citation_impl, 2, ["Burnstock2006", "Mucke2020"], None, None, "end", bib,
                False, [], False, "nature", undo="Insert citation",
                check=lambda o: o.get("text") == "2,3")
        lc.step("the bibliography's box", M._insert_bibliography_impl, 3, undo="Insert bibliography")
        lc.step("in Nature's style, journals abbreviated as Mendeley Cite abbreviates them",
                M._refresh_citations_impl, True, "nature", undo="Refresh citations",
                check=lambda o: "abbreviations" not in o["bibliography"]
                and "Br. J. Pharmacol. 147" in cc.controls(M.BIBLIOGRAPHY)[0]["text"]
                and "The Lancet 398" in cc.controls(M.BIBLIOGRAPHY)[0]["text"])
        out = lc.step("everything refreshed in APA: citations and the bibliography", M._refresh_citations_impl,
                      True, "apa", undo="Refresh citations",
                      check=lambda o: o.get("rewritten") == 2 and o["bibliography"]["entries"] == 3
                      and o["bibliography"]["first"].startswith("Burnstock, G. (2006). Purinergic signalling."))
        if "error" not in out:
            lc.step("citations no longer superscript, the journal italic", M._list_citations_impl, 1, 5, "apa",
                    check=lambda o: [c["text"] for c in o["citations"]]
                    == ["(Ebi et al., 2021)", "(Burnstock, 2006; Mücke & Litvinovitch, 2020)"]
                    and not _flag(*_span(M.citations()[0]), "superscript")
                    and _italic_journal())
        lc.step("the bibliography reads as APA's", lc.text._get_paragraphs_impl, 4, 6, False,
                check=lambda o: [p["text"][:22] for p in o["paragraphs"]]
                == ["Burnstock, G. (2006). ", "Ebi, K. L., Capon, A.,", "Mücke, H. G., & Litvin"])
        lc.step("a picture of the page", lc.screen._get_page_image_impl, 1, None,
                check=lambda o: o.get("page") == 1)
        lc.step("close the document for refreshing", lc.documents._close_document_impl, False)
    finally:
        lc.call_document.reset(token)


def _type_into(start: int) -> str:
    """Try to type "x" just inside a citation, as a person would: what Word did."""
    doc = backend.word.document()
    try:
        if backend.IS_MACOS:
            doc.create_range(start=start + 1, end_=start + 1).content.set("x")
        else:
            doc.Range(start + 1, start + 1).InsertAfter("x")
    except Exception as exc:  # noqa: BLE001 - refused, as wanted
        return f"refused: {str(exc)[:80]}"
    return "typed"


def protect_steps(lc) -> None:
    """Citations and the bibliography protected: typing into them refused, the tools still updating them."""
    bib = str(F.BIB)
    other = lc.step("a document for protecting citations", lc.documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = lc.call_document.set(other["full_name"])
    try:
        lc.step("three paragraphs", lc.text._insert_paragraphs_impl,
                [{"text": t, "style": "Normal"} for t in ("Heat harms.", "Purines signal.", "References")],
                None, None)
        lc.step("a citation", M._insert_citation_impl, 1, ["Ebi2021"], None, None, "end", bib, False, [], False,
                "nature", undo="Insert citation")
        lc.step("another", M._insert_citation_impl, 2, ["Burnstock2006"], None, None, "end", bib, False, [],
                False, "nature", undo="Insert citation")
        lc.step("the bibliography", M._insert_bibliography_impl, 3, undo="Insert bibliography")
        cc.update(cc.controls(M.BIBLIOGRAPHY)[0]["start"], lock_contents=True)  # as someone may have
        lc.step("protected, a locked bibliography unlocked", M._protect_citations_impl, True,
                undo="Protect citations",
                check=lambda o: o.get("protected") == 2 and o.get("already") == 0
                and "bibliography_unlocked" in o and not cc.controls(M.BIBLIOGRAPHY)[0]["lock_contents"])
        lc.step("listed as protected", M._list_citations_impl, 1, 5, "nature",
                check=lambda o: all(c.get("protected") for c in o["citations"]))
        record = lc.record
        first = M.citations()[0]
        outcome = _type_into(first["start"])
        record("typing into a protected citation is refused", M.citations()[0]["text"] == "1",
               {"attempt": outcome, "text": M.citations()[0]["text"]})
        lc.step("refreshed in APA while protected: new texts, formatted, still protected",
                M._refresh_citations_impl, True, "apa", undo="Refresh citations",
                check=lambda o: o["bibliography"]["entries"] == 2 and _italic_journal()
                and [c["text"] for c in M.citations()] == ["(Ebi et al., 2021)", "(Burnstock, 2006)"]
                and not _flag(*_span(M.citations()[0]), "superscript")
                and all(c["lock_contents"] for c in cc.controls(M.fmt.CITE)))
        lc.step("protected again: nothing to do", M._protect_citations_impl, True,
                check=lambda o: o.get("protected") == 0 and o.get("already") == 2)
        lc.step("unprotected", M._protect_citations_impl, False, undo="Protect citations",
                check=lambda o: o.get("unprotected") == 2)
        lc.step("close the document for protecting citations", lc.documents._close_document_impl, False)
    finally:
        lc.call_document.reset(token)


def style_change_steps(lc) -> None:
    """The citation style changed: everything rendered in it, and Mendeley Cite's settings in the file."""
    from ms_word_mcp.extensions.mendeley import formats as fmt

    bib = str(F.BIB)
    path = str(lc.test_folder() / "mendeley-style-change.docx")
    import os

    if os.path.exists(path):
        os.remove(path)
    other = lc.step("a saved document for changing the style", lc.documents._create_document_impl, None, path)
    if "error" in other:
        return
    token = lc.call_document.set(other["full_name"])
    try:
        lc.step("two paragraphs and a heading", lc.text._insert_paragraphs_impl,
                [{"text": t, "style": "Normal"} for t in ("Heat harms.", "Purines signal.", "References")],
                None, None)
        lc.step("a citation", M._insert_citation_impl, 1, ["Ebi2021"], None, None, "end", bib, False, [], False,
                "biomedicine-and-pharmacotherapy", undo="Insert citation")
        lc.step("another", M._insert_citation_impl, 2, ["Burnstock2006"], None, None, "end", bib, False, [],
                False, "biomedicine-and-pharmacotherapy", undo="Insert citation")
        lc.step("the bibliography", M._insert_bibliography_impl, 3, undo="Insert bibliography")
        lc.step("unsaved changes refused without save", M._set_citation_style_impl, "apa", None, False,
                check=lambda o: "unsaved changes" in o.get("error", ""))
        lc.step("the style changed to APA, saving first", M._set_citation_style_impl, "apa", None, True,
                check=lambda o: o.get("style") == "APA Style 7th edition" and o.get("format") == "author-date"
                and "added" in o.get("settings", "") and o["bibliography"]["entries"] == 2)
        lc.step("reopened, its citations in APA", M._list_citations_impl, 1, 5,
                check=lambda o: [c["text"] for c in o["citations"]] == ["(Ebi et al., 2021)", "(Burnstock, 2006)"]
                and o["style"].get("title") == "APA Style 7th edition" and o["style"]["source"] == "Mendeley Cite"
                and "note" not in o)
        lc.record("Mendeley Cite's settings in the file name APA",
                  fmt.style(fmt.saved_settings(path)).get("id") == "https://www.zotero.org/styles/apa",
                  fmt.style(fmt.saved_settings(path)))
        lc.step("and back, the settings changed in place", M._set_citation_style_impl,
                "biomedicine-and-pharmacotherapy", "en-US", False,
                check=lambda o: o.get("format") == "numeric" and "now name it" in o.get("settings", "")
                and [c["text"] for c in M.citations()] == ["[1]", "[2]"])
        lc.step("close the document for changing the style", lc.documents._close_document_impl, False)
    finally:
        lc.call_document.reset(token)


def _span(c: dict) -> tuple[int, int]:
    return c["start"], c["end"]


def _italic_journal() -> bool:
    """The first entry's journal name ("British Journal of Pharmacology") is italic."""
    box = cc.controls(M.BIBLIOGRAPHY)[0]
    first = box["text"].split("\r")[0] if "\r" in box["text"] else box["text"]
    at = box["text"].find("British Journal of Pharmacology")
    return at >= 0 and _flag(box["start"] + at, box["start"] + at + 10, "italic")


def style_steps(lc) -> None:
    """An author-date style (APA): citations rendered as Mendeley Cite renders them."""
    bib = str(F.BIB)
    other = lc.step("a document for an author-date style", lc.documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = lc.call_document.set(other["full_name"])
    texts = lambda o: [c["text"] for c in o.get("citations", [])]  # noqa: E731
    try:
        lc.step("two paragraphs", lc.text._insert_paragraphs_impl,
                [{"text": "Heat harms.", "style": "Normal"}, {"text": "Purines signal.", "style": "Normal"}],
                None, None)
        lc.step("a citation in APA", M._insert_citation_impl, 1, ["Ebi2021"], None, None, "end", bib, False,
                [], False, "apa", undo="Insert citation",
                check=lambda o: o.get("text") == "(Ebi et al., 2021)" and o.get("rendered_with") == "apa")
        lc.step("two references in one, ordered as APA orders them", M._insert_citation_impl, 2,
                ["Mucke2020", "Burnstock2006"], None, None, "end", bib, True,
                [M.ReferenceDetails(reference="Burnstock2006", locator="12", prefix="see")], False, "apa",
                undo="Insert citation",
                check=lambda o: o.get("text") == "(see Burnstock, 2006, p. 12; Mücke & Litvinovitch, 2020)")
        lc.step("the style read as author-date, nothing to change at the refresh", M._list_citations_impl,
                1, 50, "apa",
                check=lambda o: o["style"]["format"] == "author-date" and "note" not in o
                and texts(o) == ["(Ebi et al., 2021)", "(see Burnstock, 2006, p. 12; Mücke & Litvinovitch, 2020)"])
        lc.step("without a style, what Mendeley Cite will show is said not to be predicted",
                M._list_citations_impl, 1, 50, None, "/nowhere/missing.csl",
                check=lambda o: "no style file" in o.get("after_refresh_note", "") and o["count"] == 2)
        lc.step("close the document for an author-date style", lc.documents._close_document_impl, False)
    finally:
        lc.call_document.reset(token)


def _superscript(start: int, end: int) -> bool:
    """Whether the text from start to end is superscript (formatting kept)."""
    doc = backend.word.document()
    if backend.IS_MACOS:
        return bool(doc.create_range(start=start, end_=end).font_object.superscript.get())
    return bool(doc.Range(start, end).Font.Superscript)


def format_steps(lc) -> None:
    """Mendeley's older formats: Mendeley Cite v1/v2, Mendeley Desktop's fields,
    its exported bookmarks and bibliography, read and upgraded to v3."""
    folder = lc.test_folder()
    folder.mkdir(exist_ok=True)
    path = F.build(folder / "mendeley-every-format.docx")
    opened = lc.step("a document with Mendeley citations of every format", lc.documents._open_document_impl,
                  str(path), False, True)
    if "error" in opened:
        return
    token = lc.call_document.set(opened["full_name"])
    formats = lambda o: [c.get("format", "Mendeley Cite v3") for c in o.get("citations", [])]  # noqa: E731
    try:
        lc.step("every format read, in order, the style Mendeley Desktop's", M._list_citations_impl, 1, 50,
             check=lambda o: formats(o) == [f for f, _ in F.EXPECTED]
             and (o["style"]["source"], o["style"].get("id")) == ("Mendeley Desktop", F.STYLE)
             and o["formats"].get("Mendeley Desktop bibliography") == 1
             and "footnotes" in o.get("in_notes", "") and "word_upgrade_citations" in o.get("upgrade", ""))
        lc.step("a v1 citation's references from the saved file, a v2's from its tag", M._list_citations_impl,
             2, 2, check=lambda o: [c["references"][0]["title"][:12] for c in o["citations"]]
             == ["Heat Extreme", "Purinergic s"])
        lc.step("what cannot be read is said, not guessed", M._list_citations_impl, 4, 5,
             check=lambda o: "placeholder" in o["citations"][0]["problem"]
             and F.D_GONE in o["citations"][4]["problem"]
             and o["citations"][3]["references"][0]["title"].startswith("WMO"))
        up = lc.step("upgraded to Mendeley Cite's format", M._upgrade_citations_impl, True, True, "leave",
                  undo="Upgrade citations",
                  check=lambda o: (o.get("upgraded"), o.get("converted"), o.get("bookmarks"),
                                   o.get("bibliographies")) == (2, 4, 1, 1)
                  and len(o.get("skipped", [])) == 2 and F.STYLE in o.get("style", "")
                  and sum(o["reference_ids"].values()) == 4 and o["reference_ids"].get("document") == 2)
        if "error" in up:
            return
        lc.step("now all Mendeley Cite v3 but the two that cannot be", M._list_citations_impl, 1, 50,
             check=lambda o: formats(o) == ["Mendeley Cite v3"] * 3 + ["Mendeley Cite placeholder"]
             + ["Mendeley Cite v3"] * 3 + ["Mendeley Desktop field (ids)"] + ["Mendeley Cite v3"] * 2
             and o["bibliography"] is True)
        lc.step("the text is as it was, its formatting too", lc.text._get_paragraphs_impl, 5, 10, False,
             check=lambda o: [p["text"] for p in o["paragraphs"]] ==
             ["Desktop json4", "Desktop ids and json1", "Desktop ids only4", "Desktop ids nowhere9, edited",
              "Word 20113, p. 5", "Exported (Smith, 2021)"]
             and all(_superscript(c["start"], c["end"]) for c in cc.controls(F.fmt.V3)[3:6]))
        lc.step("a converted citation keeps the id the document cites it by", M._list_citations_impl, 6, 1,
             check=lambda o: o["citations"][0]["references"][0]["id"] == "lib-ebi")
        lc.step("upgrading again changes nothing, and says footnote citations block Mendeley Cite",
                M._upgrade_citations_impl, True, True, "leave",
                check=lambda o: "skipped" in o and not o.get("converted") and not o.get("upgraded")
                and "refuses to update" in o.get("in_notes", ""))
        lc.step("footnote citations made plain text, as Mendeley Cite asks", M._upgrade_citations_impl,
                True, True, "to_text", undo="Upgrade citations",
                check=lambda o: o.get("footnote_citations") == 1 and "in_notes" not in o
                and "reopen" in o.get("next", ""))
        lc.step("no citation left in a footnote", M._list_citations_impl, 1, 50,
                check=lambda o: "in_notes" not in o)
        lc.step("a picture of the page", lc.screen._get_page_image_impl, 1, None,
             check=lambda o: o.get("page") == 1)
        lc.step("close the document of every format", lc.documents._close_document_impl, False)
    finally:
        lc.call_document.reset(token)


def library_steps(lc):
    """The online library: only when signed in (word_mendeley_sign_in), else said."""
    from ms_word_mcp.extensions.mendeley import webapi

    try:
        webapi.access_token()
    except webapi.NotSignedIn as exc:
        print(f"SKIPPED library steps: {exc}")
        return
    lc.step("the Mendeley groups", M._list_mendeley_groups_impl, check=lambda o: "groups" in o)
    other = lc.step("a document for citing from the library", lc.documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = lc.call_document.set(other["full_name"])
    try:
        lc.step("two paragraphs", lc.text._insert_paragraphs_impl,
                [{"text": "Purinergic signalling matters.", "style": "Normal"},
                 {"text": "Heat harms health.", "style": "Normal"}], None, None)
        lc.step("found in the library", M._find_references_impl, "Burnstock purinergic", None, 5, False, True,
                check=lambda o: any(r.get("source") == "library" for r in o["references"]))
        lc.step("cited by its DOI from the library", M._insert_citation_impl, 1, ["10.1038/sj.bjp.0706429"],
                None, None, "end", None, True, [], False, "nature", None, True, undo="Insert citation",
                check=lambda o: o["text"] == "1" and "from the Mendeley library" in o["notes"][0]
                and "cache of its own" in o["add_in_cache"])
        lc.step("cited by its title from the library", M._insert_citation_impl, 2,
                ["Heat Extremes, Public Health Impacts, and Adaptation Policy in Germany"],
                None, None, "end", None, True, [], False, "nature", None, True, undo="Insert citation",
                check=lambda o: o["text"] == "2")
        shorts = [e["itemData"].get("container-title-short") for c in M.citations() for e in c["data"]["citationItems"]]
        lc.record("abbreviated as Mendeley Cite abbreviates",
                  shorts == ["Br. J. Pharmacol.", "Int. J. Environ. Res. Public Health"], shorts)
        lc.step("an unknown group refused", M._find_references_impl, "x", None, 5, False, False, "No Such Group",
                check=lambda o: "No Mendeley group" in o.get("error", ""))
        group = next((g for g in webapi.groups() if webapi.documents(g["id"])), None)
        if group is None:
            print("SKIPPED group steps: the signed-in account has no group with references")
        else:
            doc = webapi.documents(group["id"])[0]
            title = doc.get("title", "")
            lc.step(f"found in the group '{group['name']}'", M._find_references_impl, title, None, 5, False, False,
                    group["name"], check=lambda o: any(r.get("id") == doc["id"] for r in o["references"]))
            lc.step("cited from the group: the group's own id and its groupId", M._insert_citation_impl, 2, [title],
                    None, None, "end", None, True, [], False, "nature", None, False, group["name"],
                    undo="Insert citation",
                    check=lambda o: o["references"][0]["id"] == doc["id"] and "from the Mendeley group" in o["notes"][0])
            ids = [(e["id"], e["itemData"].get("groupId")) for c in M.citations() for e in c["data"]["citationItems"]]
            lc.record("the group's reference keeps its group", (doc["id"], group["id"]) in ids, ids)
        lc.step("close the document for citing from the library", lc.documents._close_document_impl, False)
    finally:
        lc.call_document.reset(token)


def desktop_note_steps(lc) -> None:
    """A note style (Chicago notes): Mendeley Desktop's citations in footnotes,
    rendered with Desktop's own copy of the style (test data), the references
    from the BibTeX file, so that nothing is fetched."""
    import os
    import re
    import zipfile

    bib = str(F.BIB)
    path = str(lc.test_folder() / "mendeley-desktop-notes.docx")
    if os.path.exists(path):
        os.remove(path)
    was = os.environ.get("WORD_MENDELEY_DESKTOP_STYLES")
    os.environ["WORD_MENDELEY_DESKTOP_STYLES"] = str(F.DATA / "desktop-styles")
    other = lc.step("a saved document for footnote citations", lc.documents._create_document_impl, None, path)
    if "error" in other:
        return
    token = lc.call_document.set(other["full_name"])
    notes_of = lambda o: [(c["note"], c["text"]) for c in o.get("note_citations", [])]  # noqa: E731
    try:
        lc.step("four paragraphs", lc.text._insert_paragraphs_impl,
                [{"text": t, "style": "Normal"} for t in ("Heat kills.", "Policy helps.", "Heat again.", "Sources")],
                None, None)
        lc.step("a note style makes it a Mendeley Desktop document", M._set_citation_style_impl,
                "chicago-fullnote-bibliography", None, True,
                check=lambda o: o.get("format") == "note" and "Mendeley Desktop" in o.get("desktop", ""))
        lc.step("a citation in a footnote, in full", M._insert_citation_impl, 1, ["Ebi2021"], None, None, "end",
                bib, False, [], undo="Insert citation",
                check=lambda o: o.get("note") == 1 and "Desktop's own copy" in o.get("style_from", "")
                and o["text"].startswith("Kristie L. Ebi") and "Lancet" in o["text"])
        lc.step("another reference in the next", M._insert_citation_impl, 2, ["Mucke2020"], None, None, "end",
                bib, False, [], undo="Insert citation", check=lambda o: o.get("note") == 2)
        lc.step("the first again, shortened, with a page", M._insert_citation_impl, 3, ["Ebi2021"], None, None,
                "end", bib, False, [M.ReferenceDetails(reference="Ebi2021", locator="700")], undo="Insert citation",
                check=lambda o: o.get("note") == 3 and o["text"].startswith("Ebi et al.") and o["text"].endswith("700."))
        lc.step("one before them all renumbers them", M._insert_citation_impl, 1, ["Burnstock2006"], None, None,
                "start", bib, False, [], undo="Insert citation",
                check=lambda o: o.get("note") == 1 and o.get("renumbered") == 3)
        listed = lc.step("listed by note", M._list_citations_impl, 1, 50,
                         check=lambda o: [n for n, _ in notes_of(o)] == [1, 2, 3, 4]
                         and notes_of(o)[1][1].startswith("Kristie L. Ebi")  # still the first, so in full
                         and notes_of(o)[3][1].startswith("Ebi et al."))
        made = lc.step("a Desktop bibliography, as Desktop makes it", M._insert_bibliography_impl, 4,
                       check=lambda o: o.get("entries") == 3)
        if "error" not in made:  # read through Word: a Word whose default is single spacing writes no w:line
            lc.step("the bibliography single-spaced, as Desktop lays it", lc.text._get_paragraphs_impl,
                    made["index"], made["index"] + 2, True,
                    check=lambda o: [p["line_spacing_rule"] for p in o["paragraphs"]] == ["single"] * 3)
        lc.step("a second is refused", M._insert_bibliography_impl, 4,
                check=lambda o: "already" in o.get("error", ""))
        lc.step("refreshed: nothing to change", M._refresh_citations_impl, True,
                check=lambda o: o.get("rewritten") == 0 and o.get("bibliography", {}).get("entries") == 3)
        codes = [f["code"] for f in lc.fields.field_list("CSL_BIBLIOGRAPHY")]
        lc.record("the bibliography's code is Desktop's, beginning with ADDIN", codes == [M.DESKTOP_BIBLIOGRAPHY], codes)
        lc.step("save", lc.documents._save_document_impl)
        lc.step("an in-text style is refused for footnote citations", M._set_citation_style_impl, "apa", None,
                False, check=lambda o: "footnote_citations='to_text'" in o.get("error", "")
                and "Nothing was changed" in o["error"])
        with zipfile.ZipFile(path) as z:
            notes_xml = z.read("word/footnotes.xml").decode("utf-8")
            body = z.read("word/document.xml").decode("utf-8")
            custom = fmt_saved(path)
        italic = ["".join(re.findall(r"<w:t(?: [^>]*)?>([^<]*)</w:t>", r)) for r in re.findall(r"<w:r[ >].*?</w:r>", notes_xml, re.S)
                  if "<w:i/>" in r and "<w:t" in r]
        lc.record("journals in italics in the notes", any("Lancet" in t for t in italic), italic)
        lc.record("the bibliography laid out as Desktop lays it (hanging 24 pt)",
                  body.count('<w:ind w:left="480" w:hanging="480"/>') >= 3, None)
        lc.record("the file names the style and the document as Desktop's",
                  custom.get("Mendeley Citation Style_1", "").endswith("chicago-fullnote-bibliography")
                  and custom.get("Mendeley Document_1") == "True", custom)
        lc.step("close the document for footnote citations", lc.documents._close_document_impl, False)
    finally:
        lc.call_document.reset(token)
        if was is None:
            os.environ.pop("WORD_MENDELEY_DESKTOP_STYLES", None)
        else:
            os.environ["WORD_MENDELEY_DESKTOP_STYLES"] = was


def fmt_saved(path: str) -> dict:
    from ms_word_mcp.extensions.mendeley import formats as fmt

    return fmt.saved_settings(path)["custom"]


PLAIN_NUMBERS = """<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" default-locale="en-US">
  <info><title>Plain numbers</title><id>plain-numbers</id><updated>2026-12-03T00:00:00+00:00</updated></info>
  <citation><layout delimiter=","><text variable="citation-number"/></layout></citation>
  <bibliography><layout><text variable="citation-number" suffix=". "/><text variable="title"/></layout></bibliography>
</style>
"""


class _failing_after:
    """The renderer failing from its (calls+1)-th render on, while in the block:
    a render that worked before the document was changed and fails after."""

    def __init__(self, calls: int):
        self.calls, self.seen = calls, 0

    def __enter__(self):
        from ms_word_mcp.extensions.mendeley import render as R

        self.real = R.render

        def render(*a, **k):
            self.seen += 1
            if self.seen > self.calls:
                raise R.Unavailable("the locale could not be had (made to fail by the live check)")
            return self.real(*a, **k)

        R.render = render
        return self

    def __exit__(self, *exc):
        from ms_word_mcp.extensions.mendeley import render as R

        R.render = self.real


def review_steps(lc) -> None:
    """What Codex's review of #50 found, in a real Word: a citation that cannot be
    rendered leaves nothing behind; a refresh takes formatting off a citation
    whose text stays; a footnote style named with nothing cited gives way to an
    in-text one."""
    import os

    bib = str(F.BIB)
    folder = lc.test_folder()
    plain = folder / "plain-numbers.csl"
    plain.write_text(PLAIN_NUMBERS, encoding="utf-8")
    path = str(folder / "mendeley-review.docx")
    if os.path.exists(path):
        os.remove(path)
    other = lc.step("a saved document for the review's fixes", lc.documents._create_document_impl, None, path)
    if "error" in other:
        return
    token = lc.call_document.set(other["full_name"])
    try:
        lc.step("two paragraphs", lc.text._insert_paragraphs_impl,
                [{"text": "Heat harms.", "style": "Normal"}, {"text": "Purines signal.", "style": "Normal"}],
                None, None)
        with _failing_after(0):
            lc.step("a citation that cannot be rendered is not inserted", M._insert_citation_impl,
                    1, ["Ebi2021"], None, None, "end", bib, False, [], False, "nature", undo="Insert citation",
                    check=lambda o: "Nothing was changed" in o.get("error", "") and M.citations() == [])
        with _failing_after(1):
            lc.step("one whose rendering fails once inserted is taken out again",
                    M._insert_citation_impl, 1, ["Ebi2021"], None, None, "end", bib, False, [],
                    False, "nature", undo="Insert citation",
                    check=lambda o: "Nothing was changed" in o.get("error", "") and M.citations() == []
                    and cc.controls() == [])
        first = lc.step("a citation in Nature, superscript", M._insert_citation_impl, 1, ["Ebi2021"], None, None,
                        "end", bib, False, [], False, "nature", undo="Insert citation",
                        check=lambda o: o.get("text") == "1" and _superscript(*_span(M.citations()[0])))
        if "error" in first:
            return
        with _failing_after(1):
            lc.step("a text of its own whose rendering fails is put back", M._set_citation_impl,
                    1, [], [], [], None, False, "see 1", False, "nature", undo="Change citation",
                    check=lambda o: "Nothing was changed" in o.get("error", "")
                    and [c["text"] for c in M.citations()] == ["1"] and not M.own(M.citations()[0]))
        lc.step("refreshed in a style of plain numbers: the same text, no longer superscript",
                M._refresh_citations_impl, False, None, str(plain), undo="Refresh citations",
                check=lambda o: o.get("rewritten") == 0 and [c["text"] for c in M.citations()] == ["1"]
                and not _superscript(*_span(M.citations()[0])))
        lc.step("close the document for the review's fixes", lc.documents._close_document_impl, False)
    finally:
        lc.call_document.reset(token)

    path = str(folder / "mendeley-review-styles.docx")
    if os.path.exists(path):
        os.remove(path)
    was = os.environ.get("WORD_MENDELEY_DESKTOP_STYLES")
    os.environ["WORD_MENDELEY_DESKTOP_STYLES"] = str(F.DATA / "desktop-styles")
    other = lc.step("a saved document for a footnote style, then an in-text one",
                    lc.documents._create_document_impl, None, path)
    if "error" in other:
        return
    token = lc.call_document.set(other["full_name"])
    try:
        lc.step("a paragraph", lc.text._insert_paragraphs_impl, [{"text": "Heat harms.", "style": "Normal"}],
                None, None)
        lc.step("a footnote style, nothing cited yet", M._set_citation_style_impl,
                "chicago-fullnote-bibliography", None, True, check=lambda o: o.get("format") == "note")
        lc.step("then APA: the footnote style goes", M._set_citation_style_impl, "apa", None, True,
                check=lambda o: o.get("format") == "author-date" and "desktop_style_removed" in o)
        lc.record("the file names no Desktop footnote style",
                  "Mendeley Citation Style_1" not in fmt_saved(path), fmt_saved(path))
        lc.step("a citation now in APA, in the text", M._insert_citation_impl, 1, ["Ebi2021"], None, None, "end",
                bib, False, [], undo="Insert citation",
                check=lambda o: o.get("text") == "(Ebi et al., 2021)" and "note" not in o)
        lc.step("close the document for a footnote style, then an in-text one",
                lc.documents._close_document_impl, False)
    finally:
        lc.call_document.reset(token)
        if was is None:
            os.environ.pop("WORD_MENDELEY_DESKTOP_STYLES", None)
        else:
            os.environ["WORD_MENDELEY_DESKTOP_STYLES"] = was
