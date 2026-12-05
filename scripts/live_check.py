"""Run the tools against a real Word, in a scratch document, and report.

    uv run python scripts/live_check.py

Creates a new document saved in the temp folder, runs each tool on it, checks
what Word reads back, exports a PDF next to it, and closes the document. It
touches no other document. Each step prints PASS or FAIL with the tool's
answer, and the run ends with the counts.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from ms_word_mcp import backend  # noqa: E402
from ms_word_mcp.backend import call_document  # noqa: E402
from ms_word_mcp.tools import (  # noqa: E402
    _common, checks, comments, documents, edit, equations, fields, formatting, links, lists, notes, page,
    references, revisions, screen, selection, shapes, tables, text)

results: list[tuple[str, bool]] = []


def step(label, impl, *args, undo=None, check=lambda out: "error" not in out):
    out = json.loads(_common.run(impl, *args, undo=undo))
    try:
        ok = bool(check(out))
    except (KeyError, IndexError, TypeError):
        ok = False
    return record(label, ok, out)


def record(label, ok, out):
    """A step's result, from a tool's answer or from what the script worked out."""
    results.append((label, ok))
    print(f"{'PASS' if ok else 'FAIL'}  {label}")
    text = json.dumps(out, ensure_ascii=False)
    # A failure is printed whole, its warnings first, so nothing that
    # explains it is cut off.
    if not ok and isinstance(out, dict) and "warnings" in out:
        print("      warnings: " + json.dumps(out["warnings"], ensure_ascii=False))
    print("      " + (text if not ok else text[:600]))
    return out


def test_folder() -> Path:
    """.word-test/ in the repository (ignored by git): the live check's files."""
    folder = Path(__file__).resolve().parent.parent / ".word-test"
    folder.mkdir(exist_ok=True)
    return folder


def main() -> int:
    # A Windows console or a redirected file may be cp932 or the like, which
    # cannot write the math characters the equation steps answer.
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(errors="backslashreplace")
    stamp = time.strftime("%Y%m%d-%H%M%S")
    # Inside the repository (.word-test/, ignored by git), so nothing outside
    # the project is read or written. Word for Mac, being sandboxed, asks once
    # to be allowed into the folder. The pictures of pages go there too.
    folder = test_folder()
    os.environ.setdefault("WORD_MAC_FILES_DIR", str(folder))
    path = str(folder / f"ms-word-mcp-live-{stamp}.docx")
    backend.word.start()
    try:
        created = step("create and save", documents._create_document_impl, None, path,
                       check=lambda o: o.get("full_name", "").lower().endswith(".docx"))
        if "error" in created:
            return 1
        token = call_document.set(created["full_name"])
        try:
            run_steps(path)
        finally:
            step("close", documents._close_document_impl, True)
            call_document.reset(token)
    finally:
        backend.word.stop()
    passed = sum(ok for _, ok in results)
    print(f"\n{passed} of {len(results)} steps passed. Document: {path}")
    return 0 if passed == len(results) else 1


def run_steps(path: str) -> None:
    step("insert paragraphs", text._insert_paragraphs_impl, [
        {"text": "ms-word-mcp live check", "style": "Title"},
        {"text": "見出し 1 の段落", "style": "Heading 1"},
        {"text": "本文です。English text and 日本語 in one paragraph.", "style": "Normal"},
        {"text": "Second heading", "style": "Heading 2"},
        {"text": "Another body paragraph with the word cat.", "style": None},
    ], None, None, undo="Insert paragraphs",
        check=lambda o: [p["index"] for p in o.get("inserted", [])] == [1, 2, 3, 4, 5])
    step("outline", text._get_outline_impl,
         check=lambda o: [h["level"] for h in o.get("headings", [])][-2:] == [1, 2])
    step("paragraphs with detail", text._get_paragraphs_impl, 1, 5, True,
         check=lambda o: len(o.get("paragraphs", [])) == 5)
    step("three fonts and a color", formatting._format_text_impl, 3, None, None,
         {"latin_font": "Segoe UI", "east_asian_font": "BIZ UDPゴシック",
          "complex_script_font": "Arial", "size": 11, "color": "#1F4E79"},
         undo="Format text", check=lambda o: "warnings" not in o
         and o["read_back"][0]["color"] == "#1F4E79")
    step("latin-only East Asian font warns", formatting._format_text_impl, 3, None, None,
         {"east_asian_font": "Segoe UI"}, undo="Format text",
         check=lambda o: any("east_asian_font" in w for w in o.get("warnings", [])))
    step("bold a match", formatting._format_text_impl, 3, None, "English",
         {"bold": True}, undo="Format text", check=lambda o: o.get("ranges") == 1)
    step("emphasis dots, spacing, scaling", formatting._format_text_impl, 3, None, "日本語",
         {"emphasis_mark": "dot_above", "character_spacing": 1, "scaling": 90},
         undo="Format text", check=lambda o: "warnings" not in o)
    step("line spacing 1.5 lines", formatting._set_paragraph_format_impl, 3, 5,
         {"alignment": "justify", "line_spacing_rule": "multiple", "line_spacing": 1.5,
          "space_before": 6, "space_after": 6, "snap_to_grid": False},
         undo="Paragraph format",
         check=lambda o: o["paragraphs"][0].get("line_spacing_lines") == 1.5
         and "warnings" not in o)
    step("line spacing exactly 18 pt", formatting._set_paragraph_format_impl, 5, None,
         {"line_spacing_rule": "exactly", "line_spacing": 18}, undo="Paragraph format",
         check=lambda o: o["paragraphs"][0].get("line_spacing_pt") == 18)
    step("Japanese spacing in lines and characters", formatting._set_paragraph_format_impl,
         3, None, {"space_before_lines": 0.5, "first_line_indent_chars": 1,
                   "east_asian_line_breaking": True, "hanging_punctuation": True},
         undo="Paragraph format", check=lambda o: "warnings" not in o)
    # Word for Mac cannot create a style through its scripting; the VBA
    # bridge can. Without it the check is that it says so, and the steps after
    # it use Body Text.
    no_bridge = sys.platform == "darwin" and not _bridge_usable()
    style = "Body Text" if no_bridge else "MCP 本文"
    if no_bridge:
        step("creating a style is refused on the Mac", formatting._set_style_impl,
             "MCP 本文", "paragraph", None, None, None, None, None, None, None, None,
             check=lambda o: "Styles pane" in o.get("error", ""))
    step("right-to-left paragraph and tab stops", formatting._set_paragraph_format_impl,
         5, None, {"direction": "right_to_left",
                   "tab_stops": [{"position": 72, "alignment": "left", "leader": "none"},
                                 {"position": 200, "alignment": "right",
                                  "leader": "dots"}]},
         undo="Paragraph format",
         check=lambda o: (o["paragraphs"][0].get("direction") == "right_to_left"
                          and len(o["paragraphs"][0].get("tab_stops", [])) == 2)
         if not no_bridge else len(o.get("warnings", [])) == 2)
    step("back to left-to-right, no tab stops", formatting._set_paragraph_format_impl,
         5, None, {"direction": "left_to_right", "tab_stops": []}, undo="Paragraph format",
         check=lambda o: "error" not in o)
    step("define a paragraph style", formatting._set_style_impl, style,
         None if no_bridge else "paragraph", "Normal", None, {"east_asian_font": "BIZ UDPゴシック", "size": 10.5,
                          "color": "#333333"},
         {"first_line_indent_chars": 1, "space_after_lines": 0.5,
          "line_spacing_rule": "exactly", "line_spacing": 18},
         None, None, None, None, undo="Define style",
         check=lambda o: "warnings" not in o and "error" not in o)
    # Read twice on the Mac: there a style added as a linked one took the
    # cursor's formatting when its borders were read (word_get_style).
    for _ in range(2):
        step("the new style takes nothing from where the cursor was",
             formatting._get_style_impl, style,
             check=lambda o: o["style"]["font"].get("character_spacing") == 0
             # The theme's body font, named in Word's own language.
             and o["style"]["font"].get("latin_font") in ("+本文のフォント", "+Body"))
    step("read the style back", formatting._get_style_impl, style,
         check=lambda o: o["style"]["paragraph"]["line_spacing_pt"] == 18
         and o["style"]["font"]["size"] == 10.5)
    step("change Heading 1 by its English name", formatting._set_style_impl, "Heading 1",
         None, None, None, {"color": "#1F4E79"},
         {"space_before": 12, "keep_with_next": True}, None, None, None, None,
         undo="Define style", check=lambda o: "warnings" not in o)
    step("apply the style", formatting._apply_style_impl, 3, None, style, False,
         undo="Apply style", check=lambda o: "error" not in o and "warnings" not in o)
    step("insert list items", text._insert_paragraphs_impl, [
        {"text": "First point", "style": None}, {"text": "Second point", "style": None},
        {"text": "A sub-point", "style": None}], None, None, undo="Insert paragraphs",
        check=lambda o: len(o.get("inserted", [])) == 3)
    step("red square bullets, own positions", lists._apply_list_impl, 6, 8, [
        {"level": 1, "bullet": "■", "font": {"color": "#C00000", "size": 9},
         "number_position": 0, "text_position": 14},
        {"level": 2, "bullet": "・", "font": {"color": "#1F4E79"},
         "number_position": 14, "text_position": 28}], None, False, undo="Apply list",
        check=lambda o: "warnings" not in o and o["paragraphs"][0]["list_string"] == "■")
    step("sub-point to level 2", lists._set_list_level_impl, 8, None, 2, undo="List level",
         check=lambda o: o["paragraphs"][0].get("list_string") == "・")
    step("read the list back", lists._get_list_impl, 6,
         check=lambda o: o["levels"][0]["font"]["color"] == "#C00000")
    step("numbered list in full-width digits", lists._apply_list_impl, 6, 7, [
        {"level": 1, "number_style": "arabic_full_width", "number_format": "（%1）"}],
        None, False, undo="Apply list",
        check=lambda o: [p.get("list_string") for p in o["paragraphs"]] == ["（１）", "（２）"])
    step("remove the list", lists._remove_list_impl, 6, 8, undo="Remove list",
         check=lambda o: all(p["list"] == "none" for p in o["paragraphs"]))
    step("delete the list items", text._delete_paragraphs_impl, 6, 8,
         undo="Delete paragraphs", check=lambda o: o.get("paragraphs") == 5)
    step("apply Heading 2", formatting._apply_style_impl, 5, None, "Heading 2", True,
         undo="Apply style", check=lambda o: "warnings" not in o)
    step("rewrite a paragraph", text._set_paragraph_text_impl, 4, "Rewritten heading",
         undo="Rewrite paragraph",
         check=lambda o: o.get("paragraph", {}).get("text") == "Rewritten heading")
    step("undo the rewrite in one step", edit._undo_impl, 1,
         check=lambda o: o.get("undone") == 1)
    step("the rewrite is gone", text._get_paragraphs_impl, 4, 4, False,
         check=lambda o: o["paragraphs"][0]["text"] == "Second heading")
    step("find and replace", text._find_replace_impl, "cat", "dog", False, True, False,
         undo="Replace", check=lambda o: o.get("replaced") == 1)
    step("delete a paragraph", text._delete_paragraphs_impl, 5, None,
         undo="Delete paragraphs", check=lambda o: o.get("paragraphs") == 4)
    step("styles in use", formatting._list_styles_impl, True, "text",
         check=lambda o: len(o.get("styles", [])) >= 3)
    step("every table style", formatting._list_styles_impl, False, "table",
         check=lambda o: len(o.get("styles", [])) >= 20
         and all(s["type"] == "table" for s in o["styles"]))
    step("document info", text._get_document_info_impl,
         check=lambda o: o.get("paragraphs") == 4)
    # Equations, fields and tables of contents last: they add paragraphs. The
    # document is now: 1 title, 2 Heading 1, 3 body, 4 Heading 2.
    step("numbered equation from LaTeX", equations._insert_equation_impl,
         r"\int_0^\infty e^{-x^2}\,dx = \frac{\sqrt{\pi}}{2}", "latex", True, "Equation",
         None, None, undo="Insert equation",
         check=lambda o: o.get("index") == 5 and o.get("number") == "1"
         and "▒" in o.get("word_reads_it_as", ""))
    step("second numbered equation, from UnicodeMath", equations._insert_equation_impl,
         "a^2+b^2=c^2", "unicodemath", True, "Equation", None, None, undo="Insert equation",
         check=lambda o: o.get("index") == 6 and o.get("number") == "2")
    step("a numbered equation above them renumbers", equations._insert_equation_impl,
         r"E=mc^2", "latex", True, "Equation", None, 5, undo="Insert equation",
         check=lambda o: o.get("index") == 5 and o.get("number") == "1")
    step("list the equations", equations._list_equations_impl,
         check=lambda o: [e.get("number") for e in o.get("equations", [])]
         == ["1", "2", "3"])
    step("TOC 1 by its English name", formatting._get_style_impl, "TOC 1",
         check=lambda o: o.get("success") is True)
    step("zero characters of indent on a style also zeroes its points",
         formatting._set_style_impl, "Heading 2", None, None, None, None,
         {"first_line_indent_chars": 0}, None, None, None, None, undo="Define style",
         check=lambda o: o["style"]["paragraph"].get("first_line_indent") == 0
         and "warnings" not in o)
    step("read an equation back", equations._get_equation_impl, 6,
         check=lambda o: "√" in o.get("unicodemath", ""))
    step("page number at the end", text._insert_paragraphs_impl,
         [{"text": "Page ", "style": None}], None, None, undo="Insert paragraphs",
         check=lambda o: o["inserted"][0]["index"] == 8)
    step("PAGE field", fields._insert_field_impl, 8, "PAGE", "end", None,
         undo="Insert field", check=lambda o: o.get("result") == "1")
    step("table of contents for part of the document", fields._insert_toc_impl, None,
         None, 1, 3, True, False, 2, 4, undo="Insert table of contents",
         check=lambda o: "bookmark" in o and o.get("entries") == 2)
    step("table of contents at the start", fields._insert_toc_impl, 0, None, 1, 3, True,
         True, None, None, undo="Insert table of contents",
         check=lambda o: o.get("index") == 1 and o.get("entries", 0) >= 2)
    step("list the fields", fields._list_fields_impl, None, None,
         check=lambda o: {"TOC", "SEQ", "PAGE"} <= {f["kind"] for f in o["fields"]})
    step("update the equation numbers", fields._update_fields_impl, "numbers", None, None,
         undo="Update fields", check=lambda o: o.get("updated") == 3)
    step("update the tables of contents' page numbers", fields._update_fields_impl,
         "page_numbers", None, None, undo="Update fields",
         check=lambda o: o.get("updated") == 2)
    step("update every field", fields._update_fields_impl, "all", None, None,
         undo="Update fields", check=lambda o: o.get("updated", 0) >= 6)
    step("text with a caret after the equations", text._insert_paragraphs_impl,
         [{"text": "Then x^2 grows.", "style": None}], None, None,
         undo="Insert paragraphs", check=lambda o: "error" not in o)
    step("replace text that follows equations", text._find_replace_impl, "x^2",
         "x squared", True, False, False, undo="Replace",
         check=lambda o: o.get("replaced") == 1 and "warnings" not in o)
    step("the replacement landed where it was found", text._get_outline_impl,
         check=lambda o: all("squared" not in h["text"] for h in o["headings"]))
    full = json.loads(_common.run(text._get_outline_impl, True))
    step("the outline from Word's heading list is the one from every paragraph",
         text._get_outline_impl, False,
         check=lambda o: o["headings"] == full["headings"] and len(o["headings"]) >= 2)
    run_table_steps()
    run_toc_empty_steps()
    run_table_more_steps()
    run_style_numbering_steps()
    run_style_language_steps()
    run_list_of_figures_steps()
    run_equation_edit_steps()
    run_equation_reference_steps()
    run_inline_equation_steps()
    run_picture_and_page_steps(Path(path).parent)
    run_review_steps()
    run_heading_number_steps()
    run_remove_ruby_steps()
    run_tate_chu_yoko_steps()
    run_picture_bullet_steps()
    run_border_steps()
    run_note_steps()
    run_comment_steps()
    run_check_steps()
    run_section_steps()
    run_selection_steps()
    run_pdf_steps()
    run_bridge_steps()
    run_find_bridge_steps()
    run_mac_gap_steps()
    run_revision_steps()
    run_balloon_steps()
    run_link_steps()
    run_shape_steps()
    run_view_steps()
    run_group_steps()
    run_header_shape_steps()
    run_header_shape_section_steps()
    run_move_anchor_steps()
    run_content_control_steps()
    run_bridge_pipe_steps()
    run_caption_steps()
    run_unlink_field_steps()
    run_note_field_steps()
    run_direction_steps()
    run_style_direction_steps()
    run_complex_language_steps()
    run_extension_steps()
    run_chapter_number_steps()
    run_floating_picture_steps(Path(path).parent)
    run_safety_steps(Path(path).parent)
    step("picture of page 1", screen._get_page_image_impl, 1, None,
         check=lambda o: o.get("width") == 1200 and os.path.getsize(o["path"]) > 10000)
    step("picture of the page a paragraph is on", screen._get_page_image_impl, None, 5,
         check=lambda o: o.get("page", 0) >= 1 and os.path.exists(o["path"]))
    step("save", documents._save_document_impl)
    pdf = os.path.splitext(path)[0] + ".pdf"
    step("export PDF", documents._save_document_as_impl, pdf, True,
         check=lambda o: o.get("bytes", 0) > 0)


def run_review_steps() -> None:
    """What a code review found: spaces, many matches, ruby, look-alike headings.

    In a document of its own, so the paragraph numbers are short and nothing
    above moves.
    """
    other = step("a document for the review's cases", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("headings, and a body paragraph with a heading's words",
                    text._insert_paragraphs_impl,
                    [{"text": "Intro", "style": "Heading 1"},
                     {"text": "Next", "style": "Heading 1"},
                     {"text": "Next", "style": None},
                     {"text": "\u3000indented, with spaces after  ", "style": None},
                     {"text": "aa aa x", "style": None},
                     {"text": "zeta " * 520, "style": None},
                     {"text": "swap me", "style": None},
                     {"text": "漢字と文章", "style": None}], None, None)
        if "error" in made:
            return
        step("an equation that adds marks to the text", equations._insert_equation_impl,
             "E=mc^2", "latex", True, "Equation", 1, None)
        step("the body paragraph gets outline level 1", formatting._set_paragraph_format_impl,
             4, 4, {"outline_level": "1"}, undo="Paragraph format")
        step("the outline holds the heading, not the body paragraph", text._get_outline_impl, False,
             check=lambda o: [h["index"] for h in o["headings"]] == [1, 3])
        step("leading and trailing spaces are written", text._get_paragraphs_impl, 5, 5, False,
             check=lambda o: o["paragraphs"][0]["text"] == "\u3000indented, with spaces after  ")
        step("a search ending in a space", text._find_replace_impl, "aa ", "b ", False, False,
             False, undo="Replace", check=lambda o: o.get("replaced") == 2)
        step("only the spaces searched for went", text._get_paragraphs_impl, 6, 6, False,
             check=lambda o: o["paragraphs"][0]["text"] == "b b x")
        # One call may run out of time (Windows: 433 of these in a call) and says
        # so; calling again does the rest.
        replaced = 0
        for call_number in range(1, 6):
            out = step(f"more than 500 matches, call {call_number}", text._find_replace_impl,
                       "zeta", "eta", True, False, False, undo="Replace",
                       check=lambda o: o.get("replaced", 0) > 0
                       and (o.get("complete", True) or "Call again" in o["warnings"][-1]))
            replaced += out.get("replaced", 0)
            if out.get("complete", True):
                break
        step("all 520 were replaced", text._find_replace_impl, "zeta", None, True, False, False,
             check=lambda o: o.get("matches") == 0 and replaced == 520)
        step("a replacement beyond the basic plane reads back", text._find_replace_impl, "swap me",
             "\U0001F600 done", True, False, False, undo="Replace",
             check=lambda o: o.get("replaced") == 1 and "warnings" not in o)
        step("ruby to keep", page._add_ruby_impl, 9, [{"text": "漢字", "ruby": "かんじ"}], "center",
             None, undo="Add ruby", check=lambda o: len(o.get("ruby", [])) == 1)
        step("a changed reading with a span that is not there is refused", page._add_ruby_impl, 9,
             [{"text": "漢字", "ruby": "カンジ"}, {"text": "ない", "ruby": "x"}], "center", None,
             undo="Add ruby", check=lambda o: "Nothing was changed" in o.get("error", ""))
        step("the old reading is still there", text._get_paragraphs_impl, 9, 9, False,
             check=lambda o: [r["ruby"] for r in o["paragraphs"][0].get("ruby", [])] == ["かんじ"])
        step("close the document of the review's cases", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_picture_bullet_steps() -> None:
    """A bulleted list whose bullet is a picture."""
    other = step("a document for picture bullets", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    picture = Path(tempfile.mkdtemp()) / "live-bullet.png"
    rows = [b"".join(b"\xd0\x30\x30" if (x - 8) ** 2 + (y - 8) ** 2 <= 49 else b"\xff\xff\xff"
                     for x in range(16)) for y in range(16)]
    picture.write_bytes(screen.png(16, 16, rows))
    try:
        made = step("three items", text._insert_paragraphs_impl,
                    [{"text": t, "style": "Normal"} for t in ("Apples", "Pears", "Plums")],
                    None, None)
        if "error" in made:
            return
        step("a red dot as their bullet", lists._apply_list_impl, 1, 3,
             [{"level": 1, "picture": str(picture)}], None, False, undo="Apply list",
             check=lambda o: [p.get("list") for p in o.get("paragraphs", [])]
             == ["picture_bullet"] * 3 and "warnings" not in o)
        step("each reads as a picture bullet", lists._get_list_impl, 2,
             check=lambda o: o["paragraph"].get("list") == "picture_bullet")
        step("the text is as it was", text._get_paragraphs_impl, 1, 3, False,
             check=lambda o: [p["text"] for p in o["paragraphs"]] == ["Apples", "Pears", "Plums"])
        step("a picture that is not there is refused", lists._apply_list_impl, 1, 1,
             [{"level": 1, "picture": str(picture) + ".missing"}], None, False,
             check=lambda o: "There is no picture" in o.get("error", ""))
        step("a picture of the page", screen._get_page_image_impl, 1, None,
             check=lambda o: o.get("page") == 1)
        step("close the document for picture bullets", documents._close_document_impl, False)
    finally:
        call_document.reset(token)
        shutil.rmtree(picture.parent, ignore_errors=True)


def run_remove_ruby_steps() -> None:
    """Ruby taken off some words, then off all of them."""
    other = step("a document for removing ruby", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("a paragraph of Japanese", text._insert_paragraphs_impl,
                    [{"text": "漢字と仮名と読み方。", "style": "Normal"}], None, None)
        if "error" in made:
            return
        step("ruby on three words", page._add_ruby_impl, 1,
             [{"text": "漢字", "ruby": "かんじ"}, {"text": "仮名", "ruby": "かな"},
              {"text": "読", "ruby": "よ"}], "center", None, undo="Add ruby",
             check=lambda o: len(o.get("ruby", [])) == 3)
        step("one word's taken off", page._remove_ruby_impl, 1, ["仮名"], undo="Remove ruby",
             check=lambda o: o.get("removed") == ["仮名"] and "warnings" not in o
             and [r["text"] for r in o.get("ruby", [])] == ["漢字", "読"]
             and o.get("text") == "漢字と仮名と読み方。")
        step("a word without ruby is said to have none", page._remove_ruby_impl, 1,
             ["仮名", "漢字"], undo="Remove ruby",
             check=lambda o: o.get("removed") == ["漢字"]
             and "仮名 had no ruby" in " ".join(o.get("warnings", [])))
        step("a word that is not there is refused, nothing taken off", page._remove_ruby_impl, 1,
             ["ない", "読"], check=lambda o: "Nothing was changed" in o.get("error", ""))
        step("the rest taken off", page._remove_ruby_impl, 1, None, undo="Remove ruby",
             check=lambda o: o.get("removed") == ["読"] and not o.get("ruby")
             and o.get("text") == "漢字と仮名と読み方。")
        step("no ruby left to take off", page._remove_ruby_impl, 1, None,
             check=lambda o: "has no ruby" in o.get("error", ""))
        step("the paragraph reads as plain text", text._get_paragraphs_impl, 1, 1, False,
             check=lambda o: o["paragraphs"][0]["text"] == "漢字と仮名と読み方。"
             and not o["paragraphs"][0].get("ruby"))
        step("ruby again, then the paragraph rewritten while tracking", page._add_ruby_impl, 1,
             [{"text": "漢字", "ruby": "かんじ"}], "center", None, undo="Add ruby")
        step("tracking on, for a deletion", revisions._set_track_changes_impl, True,
             undo="Track changes")
        step("the old text, ruby and all, now a deletion", text._set_paragraph_text_impl, 1,
             "新しい文。", undo="Set paragraph")
        step("tracking off again", revisions._set_track_changes_impl, False, undo="Track changes")
        step("a reading on deleted text is not taken off", page._remove_ruby_impl, 1, None,
             check=lambda o: "has no ruby" in o.get("error", ""))
        step("the deletion is still a deletion", text._get_paragraphs_impl, 1, 1, False,
             check=lambda o: o["paragraphs"][0]["text"] == "新しい文。"
             and o["paragraphs"][0].get("deleted_text") == "漢字と仮名と読み方。")
        step("close the document for removing ruby", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_tate_chu_yoko_steps() -> None:
    """Numbers set across in vertical Japanese text (tate-chu-yoko)."""
    other = step("a document for tate-chu-yoko", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("a line of Japanese with numbers", text._insert_paragraphs_impl,
                    [{"text": "令和7年12月20日に、第15回の会を開く。", "style": "Normal"}],
                    None, None)
        if "error" in made:
            return
        step("vertical text", page._set_page_setup_impl, None,
             {"text_direction": "vertical"}, undo="Set page setup")
        step("12 set across, fitted to the line", formatting._format_text_impl, 1, None, "12", {},
             "fit_in_line", undo="Format text",
             check=lambda o: o.get("ranges") == 1 and "warnings" not in o
             and o["read_back"][0].get("horizontal_in_vertical") == "fit_in_line")
        step("20 and 15 across, the line widened", formatting._format_text_impl, 1, None, "20",
             {}, "resize_line", undo="Format text",
             check=lambda o: o["read_back"][0].get("horizontal_in_vertical") == "resize_line")
        step("with a font change in the same call", formatting._format_text_impl, 1, None, "15",
             {"bold": True}, "fit_in_line", undo="Format text",
             check=lambda o: o["read_back"][0].get("horizontal_in_vertical") == "fit_in_line"
             and o["read_back"][0].get("bold") is True)
        step("a picture of the page", screen._get_page_image_impl, 1, None,
             check=lambda o: o.get("page") == 1)
        step("12 set back", formatting._format_text_impl, 1, None, "12", {}, "none",
             undo="Format text",
             check=lambda o: o["read_back"][0].get("horizontal_in_vertical") == "none")
        step("the text is as it was", text._get_paragraphs_impl, 1, 1, False,
             check=lambda o: o["paragraphs"][0]["text"] == "令和7年12月20日に、第15回の会を開く。")
        step("close the document for tate-chu-yoko", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_heading_number_steps() -> None:
    """Numbered headings through linked list levels, and a read that runs out of time."""
    other = step("a document for numbered headings", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        heads = [("Intro", "Heading 1"), ("Body", None), ("Scope", "Heading 2"),
                 ("Aim", "Heading 2"), ("Method", "Heading 1"), ("Steps", "Heading 2")]
        made = step("headings and body text", text._insert_paragraphs_impl,
                    [{"text": t, "style": s} for t, s in heads], None, None)
        if "error" in made:
            return
        step("number the first heading, with levels linked to the heading styles",
             lists._apply_list_impl, 1, 1,
             [{"level": 1, "number_style": "arabic", "number_format": "%1",
               "linked_style": "Heading 1"},
              {"level": 2, "number_style": "arabic", "number_format": "%1.%2",
               "linked_style": "Heading 2"}], None, False,
             undo="Apply list", check=lambda o: o["paragraphs"][0]["list_string"] == "1")
        wanted = {1: "1", 3: "1.1", 4: "1.2", 5: "2", 6: "2.1"}
        for index, number in wanted.items():
            step(f"heading {index} is numbered {number}", lists._get_list_impl, index,
                 check=lambda o, n=number: o["paragraph"].get("list_string") == n)
        step("body text is not numbered", lists._get_list_impl, 2,
             check=lambda o: o["paragraph"]["list"] == "none")
        step("a heading added later takes the next number", text._insert_paragraphs_impl,
             [{"text": "Later", "style": "Heading 2"}], None, None, undo="Insert paragraphs")
        step("and reads 2.2", lists._get_list_impl, 7,
             check=lambda o: o["paragraph"].get("list_string") == "2.2")
        step("a numbered list after the headings", text._insert_paragraphs_impl,
             [{"text": t, "style": "Normal"} for t in ("a", "b", "c", "d")], None, None,
             undo="Insert paragraphs")
        step("numbered 1 to 4", lists._apply_list_impl, 8, 11,
             [{"level": 1, "number_style": "arabic", "number_format": "%1."}], None, False,
             undo="Apply list", check=lambda o: o["paragraphs"][3]["list_string"] == "4.")
        if backend.IS_MACOS:
            step("starting over is refused on the Mac", lists._restart_numbering_impl, 10,
                 check=lambda o: "Nothing was changed" in o.get("error", ""))
        else:
            step("start over at the third", lists._restart_numbering_impl, 10,
                 undo="Restart numbering",
                 check=lambda o: "warnings" not in o and o["paragraph"]["list_string"] == "1."
                 and o["next"]["list_string"] == "2.")
        step("the ones before keep their numbers", lists._get_list_impl, 9,
             check=lambda o: o["paragraph"]["list_string"] == "2.")
        step("the headings keep theirs", lists._get_list_impl, 7,
             check=lambda o: o["paragraph"]["list_string"] == "2.2")
        limit = text.READ_SECONDS
        text.READ_SECONDS = -1.0
        try:
            step("a read out of time answers what it has", text._get_paragraphs_impl, 1, 3, False,
                 check=lambda o: len(o["paragraphs"]) == 1 and o["complete"] is False
                 and "start=2" in o["more"])
        finally:
            text.READ_SECONDS = limit
        step("close the document of numbered headings", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_border_steps() -> None:
    """Paragraph borders and background colors, directly and through a style."""
    other = step("a document for borders", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("three paragraphs", text._insert_paragraphs_impl,
                    [{"text": "ruled", "style": None}, {"text": "plain", "style": None},
                     {"text": "styled", "style": "Heading 1"}], None, None)
        if "error" in made:
            return
        rule = {"style": "single", "width": 1.5, "color": "#1F4E79"}
        step("a rule under a paragraph, and a background", formatting._set_paragraph_format_impl,
             1, 1, {"borders": {"bottom": rule}, "shading": "#DDEEFF"}, undo="Paragraph format",
             check=lambda o: "warnings" not in o and o["paragraphs"][0]["borders"]["bottom"] == rule
             and o["paragraphs"][0]["shading"] == "#DDEEFF")
        step("the next paragraph is untouched", formatting._set_paragraph_format_impl, 2, 2,
             {"borders": {"bottom": {"style": "none"}}, "shading": "none"}, undo="Paragraph format",
             check=lambda o: "warnings" not in o and o["paragraphs"][0]["borders"] == {}
             and o["paragraphs"][0]["shading"] is None)
        step("a border and a background come off", formatting._set_paragraph_format_impl, 1, 1,
             {"borders": {"bottom": {"style": "none"}}, "shading": "none"}, undo="Paragraph format",
             check=lambda o: "warnings" not in o and o["paragraphs"][0]["borders"] == {}
             and o["paragraphs"][0]["shading"] is None)
        double = {"style": "double", "width": 0.75, "color": "#C00000"}
        step("a style holds a border and a background", formatting._set_style_impl,
             "Heading 1", False, None, None, None,
             {"borders": {"top": double}, "shading": "#FFEEDD"}, None, None, None, None,
             undo="Set style",
             check=lambda o: "warnings" not in o
             and o["style"]["paragraph"]["borders"]["top"] == double
             and o["style"]["paragraph"]["shading"] == "#FFEEDD")
        step("close the document of borders", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_revision_steps() -> None:
    """Tracked changes, and what the text tools answer while tracking is on."""
    other = step("a document for tracked changes", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("paragraphs to review", text._insert_paragraphs_impl,
                    [{"text": "Alpha beta gamma", "style": "Normal"},
                     {"text": "二段落目の本文", "style": "Normal"},
                     {"text": "Third cat and cat", "style": "Normal"},
                     {"text": "Fourth", "style": "Normal"}], None, None)
        if "error" in made:
            return
        step("tracking on", revisions._set_track_changes_impl, True, undo="Track changes",
             check=lambda o: (o["tracking"], o["count"]) == (True, 0))
        step("a rewrite reads back as Word shows it", text._set_paragraph_text_impl, 1,
             "Rewritten 𠮷", undo="Set paragraph",
             check=lambda o: "warnings" not in o and o["paragraph"]["text"] == "Rewritten 𠮷"
             and o["paragraph"]["deleted_text"] == "Alpha beta gamma"
             and o["was"] == "Alpha beta gamma")
        step("a deleted paragraph is no warning", text._delete_paragraphs_impl, 2, None,
             undo="Delete paragraphs",
             check=lambda o: "warnings" not in o and o["paragraphs"] == 4 and "note" in o)
        step("and keeps its place, marked", text._get_paragraphs_impl, 2, 2, False,
             check=lambda o: o["paragraphs"][0]["text"] == ""
             and o["paragraphs"][0]["deleted"] is True
             and o["paragraphs"][0]["deleted_text"] == "二段落目の本文")
        step("replacing while tracking", text._find_replace_impl, "cat", "dog", False, True,
             False, undo="Find and replace", check=lambda o: o["replaced"] == 2)
        step("the text marked deleted is not found again", text._find_replace_impl, "cat", None,
             False, True, False, check=lambda o: o["matches"] == 0)
        step("the replaced paragraph reads clean", text._get_paragraphs_impl, 3, 3, False,
             check=lambda o: o["paragraphs"][0]["text"] == "Third dog and dog")
        step("the changes in order", revisions._list_revisions_impl, 1, 100,
             check=lambda o: o["tracking"] is True and o["count"] == 7
             and [r["number"] for r in o["revisions"]] == list(range(1, 8))
             and {r["kind"] for r in o["revisions"]} == {"insert", "delete"}
             and all(r["author"] and r["date"] for r in o["revisions"]))
        step("one at a time says what follows", revisions._list_revisions_impl, 1, 1,
             check=lambda o: len(o["revisions"]) == 1 and "start=2" in o["more"])
        step("a change that is not there is refused", revisions._accept_revisions_impl, [99],
             False, check=lambda o: "There is no change 99" in o["error"])
        step("rejecting the rewrite", revisions._reject_revisions_impl, [1, 2], False,
             undo="Reject changes", check=lambda o: (o["rejected"], o["left"]) == (2, 5))
        step("brings the old text back", text._get_paragraphs_impl, 1, 1, False,
             check=lambda o: o["paragraphs"][0]["text"] == "Alpha beta gamma"
             and "deleted_text" not in o["paragraphs"][0])
        step("a tracked format change", formatting._format_text_impl, 1, 1, "Alpha",
             {"bold": True}, undo="Format text")
        step("a tracked paragraph format change", formatting._set_paragraph_format_impl, 1, 1,
             {"alignment": "center"}, undo="Format paragraphs")
        step("each change has its own number", revisions._list_revisions_impl, 1, 100,
             check=lambda o: [r["number"] for r in o["revisions"]]
             == list(range(1, o["count"] + 1)) and o["revisions"][0]["kind"] != "delete")
        step("accepting every change", revisions._accept_revisions_impl, None, True,
             undo="Accept changes", check=lambda o: o["left"] == 0 and o["paragraphs"] == 3)
        step("leaves the text as it was marked", text._get_paragraphs_impl, 1, None, False,
             check=lambda o: [p["text"] for p in o["paragraphs"]]
             == ["Alpha beta gamma", "Third dog and dog", "Fourth"])
        step("tracking off", revisions._set_track_changes_impl, False, undo="Track changes",
             check=lambda o: o["tracking"] is False)
        ruby = step("a paragraph with ruby", text._insert_paragraphs_impl,
                    [{"text": "OLD and NEW", "style": "Normal"}], None, None)
        if "error" not in ruby:
            at = ruby["inserted"][0]["index"]
            step("two words get ruby", page._add_ruby_impl, at,
                 [{"text": "OLD", "ruby": "o"}, {"text": "NEW", "ruby": "n"}], "center", None,
                 undo="Add ruby", check=lambda o: len(o["ruby"]) == 2)
            step("tracking on again", revisions._set_track_changes_impl, True,
                 undo="Track changes", check=lambda o: o["tracking"] is True)
            step("ruby marked deleted reads as words, apart", text._set_paragraph_text_impl, at,
                 "Plain", undo="Set paragraph",
                 check=lambda o: o["paragraph"]["text"] == "Plain"
                 and o["paragraph"]["deleted_text"] == "OLD and NEW"
                 and "ruby" not in o["paragraph"])
            step("tracking off again", revisions._set_track_changes_impl, False,
                 undo="Track changes", check=lambda o: o["tracking"] is False)
        pair = step("two paragraphs with the same word", text._insert_paragraphs_impl,
                    [{"text": "cat one xyz", "style": "Normal"},
                     {"text": "cat two xyz", "style": "Normal"}], None, None)
        if "error" not in pair:
            first = pair["inserted"][0]["index"]
            step("tracking on for two paragraphs", revisions._set_track_changes_impl, True,
                 undo="Track changes", check=lambda o: o["tracking"] is True)
            # The old text stays as a deletion beside the new: the second match
            # is further on than the first replacement's length says.
            step("replacing in two paragraphs names both", text._find_replace_impl, "cat",
                 "dog", True, True, False, undo="Find and replace",
                 check=lambda o: o["replaced"] == 2 and o["paragraphs"] == [first, first + 1])
            step("a word deleted in two pieces", text._find_replace_impl, "x", "", True,
                 False, False, undo="Find and replace", check=lambda o: o["replaced"] == 2)
            step("and the rest of it", text._find_replace_impl, "yz", "", True, False, False,
                 undo="Find and replace", check=lambda o: o["replaced"] == 2)
            step("is not found across the two deletions", text._find_replace_impl, "xyz",
                 None, True, False, False, check=lambda o: o["matches"] == 0)
            step("tracking off for two paragraphs", revisions._set_track_changes_impl, False,
                 undo="Track changes", check=lambda o: o["tracking"] is False)
        step("close the document of changes", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_note_steps() -> None:
    """Footnotes and endnotes: where the mark lands, the numbers, and the text."""
    other = step("a document for notes", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("two paragraphs for notes", text._insert_paragraphs_impl,
                    [{"text": "Alpha beta gamma.", "style": "Normal"},
                     {"text": "日本語の本文です。", "style": "Normal"}], None, None)
        if "error" in made:
            return
        step("a footnote at the end of a paragraph", notes._insert_note_impl, 1, "脚注 𠮷 first",
             "footnote", None, undo="Insert footnote",
             check=lambda o: (o["number"], o["index"], o["text"]) == (1, 1, "脚注 𠮷 first"))
        step("a footnote before it takes number 1", notes._insert_note_impl, 1, "earlier",
             "footnote", "Alpha", undo="Insert footnote",
             check=lambda o: (o["number"], o["index"], o["text"]) == (1, 1, "earlier"))
        step("the marks are in the text where they were put", text._get_paragraphs_impl, 1, 1,
             False, check=lambda o: o["paragraphs"][0]["text"] == "Alpha\x02 beta gamma.\x02")
        step("an endnote after some Japanese text", notes._insert_note_impl, 2, "文末脚注",
             "endnote", "本文", undo="Insert endnote",
             check=lambda o: (o["number"], o["index"], o["text"]) == (1, 2, "文末脚注"))
        step("the Japanese paragraph holds its mark", text._get_paragraphs_impl, 2, 2, False,
             check=lambda o: o["paragraphs"][0]["text"] == "日本語の本文\x02です。")
        step("the footnotes in order, and both counts", notes._list_notes_impl, "footnote", 1, 100,
             check=lambda o: [(n["number"], n["text"]) for n in o["notes"]]
             == [(1, "earlier"), (2, "脚注 𠮷 first")]
             and (o["footnotes"], o["endnotes"]) == (2, 1))
        step("one note at a time says what follows", notes._list_notes_impl, "footnote", 1, 1,
             check=lambda o: len(o["notes"]) == 1 and "start=2" in o["more"])
        step("a note's text changes", notes._set_note_impl, 2, "changed", "footnote",
             undo="Change footnote",
             check=lambda o: (o["number"], o["text"]) == (2, "changed"))
        step("text that is not there is refused", notes._insert_note_impl, 1, "no", "footnote",
             "nowhere", check=lambda o: "is not in paragraph 1" in o["error"])
        step("a note that is not there is refused", notes._delete_note_impl, 9, "footnote",
             check=lambda o: "There is no footnote 9" in o["error"])
        step("deleting a note renumbers the next", notes._delete_note_impl, 1, "footnote",
             undo="Delete footnote", check=lambda o: (o["deleted"], o["left"]) == (1, 1))
        step("the one left is number 1, its mark in place", notes._list_notes_impl, "footnote",
             1, 100, check=lambda o: [(n["number"], n["text"]) for n in o["notes"]]
             == [(1, "changed")])
        step("and the deleted mark is gone", text._get_paragraphs_impl, 1, 1, False,
             check=lambda o: o["paragraphs"][0]["text"] == "Alpha beta gamma.\x02")
        step("close the document of notes", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_balloon_steps() -> None:
    """Changes shown in balloons: Word leaves deleted words out of the text and
    counts a deleted paragraph as part of the next, so a call switches its
    document to deletions inline, and back after it (Worker.deletions_inline)."""
    from ms_word_mcp.tools import _vba

    other = step("a document shown with balloons", documents._create_document_impl, None, None)
    if "error" in other:
        return
    name = other["full_name"]
    token = call_document.set(name)
    try:
        view = _vba.Remote(name, "Windows/Item(n1)/View")
        try:
            view.MarkupMode = 0
        except Exception as exc:  # noqa: BLE001 - no bridge: nothing to test here
            record("balloons set on the window", False, str(exc))
            return
        step("a read in balloons", text._get_paragraphs_impl, 1, 1, False)
        saved, mode = _vba.Remote(name).Saved, view.MarkupMode
        record("the switch leaves the document unchanged, and balloons back",
               bool(saved) and mode == 0, {"Saved": saved, "MarkupMode": mode})
        step("three paragraphs", text._insert_paragraphs_impl,
             [{"text": t, "style": "Normal"} for t in ("First", "Second to go", "Words to strike out stay.")],
             None, None)
        step("track changes on", revisions._set_track_changes_impl, True, undo="Track changes")
        step("paragraph 2 deleted", text._delete_paragraphs_impl, 2, 2, undo="Delete paragraphs")
        step("words of paragraph 3 deleted", text._find_replace_impl, "to strike out ", "", True, False,
             False, undo="Find and replace", check=lambda o: o.get("replaced") == 1)
        step("track changes off", revisions._set_track_changes_impl, False, undo="Track changes")
        step("the deleted paragraph keeps its place, and the deleted words read",
             text._get_paragraphs_impl, 1, 3, False,
             check=lambda o: o.get("count") == 3
             and [(p["text"], p.get("deleted_text"), p.get("deleted")) for p in o["paragraphs"]]
             == [("First", None, None), ("", "Second to go", True), ("Words stay.", "to strike out ", None)])
        step("with detail too", text._get_paragraphs_impl, 3, 3, True,
             check=lambda o: o["paragraphs"][0].get("deleted_text") == "to strike out ")
        folder = test_folder()
        folder.mkdir(exist_ok=True)
        # Saved under another name in the call: the balloons come back on the
        # document under its new name (the Mac's bridge knows it by name).
        renamed = folder / "balloons-renamed.docx"
        if renamed.exists():
            renamed.unlink()
        saved = step("saved under another name, in balloons", documents._save_document_as_impl,
                     str(renamed), True, None, None, False,
                     check=lambda o: o.get("bytes", 0) > 0 and o.get("document"))
        if "error" not in saved:
            name = saved["document"]
            call_document.reset(token)
            token = call_document.set(name)
            view = _vba.Remote(name, "Windows/Item(n1)/View")
            mode = view.MarkupMode
            record("balloons back on the document under its new name", mode == 0, {"MarkupMode": mode})
        # A PDF with markup is drawn as the user sees the document: deletions in
        # balloons in the margin here, struck through in the text in the next
        # (each is looked at, the two compared).
        step("a PDF with markup, drawn in balloons", documents._save_document_as_impl,
             str(folder / "balloons-markup.pdf"), True, None, None, True,
             check=lambda o: o.get("markup") is True and o.get("bytes", 0) > 0)
        mode = view.MarkupMode
        record("the window is in balloons again after the calls", mode == 0, {"MarkupMode": mode})
        view.MarkupMode = 2
        step("the same with deletions inline, drawn inline", documents._save_document_as_impl,
             str(folder / "inline-markup.pdf"), True, None, None, True,
             check=lambda o: o.get("markup") is True and o.get("bytes", 0) > 0)
    finally:
        # Closed whatever failed above, so the steps after these do not land on it.
        step("close the document shown with balloons", documents._close_document_impl, False)
        call_document.reset(token)


def run_comment_steps() -> None:
    """Comments: what they are about, their order, replies and done, deleting."""
    other = step("a document for comments", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("two paragraphs for comments", text._insert_paragraphs_impl,
                    [{"text": "Alpha beta gamma.", "style": "Normal"},
                     {"text": "日本語の本文 𠮷 です。", "style": "Normal"}], None, None)
        if "error" in made:
            return
        step("a comment on a whole paragraph", comments._add_comment_impl, 2, "コメント 𠮷", None,
             undo="Add comment",
             check=lambda o: (o["number"], o["index"], o["on"], o["text"], o["count"])
             == (1, 2, "日本語の本文 𠮷 です。", "コメント 𠮷", 1) and o["author"])
        step("a comment on some text takes number 1", comments._add_comment_impl, 1, "Which beta?",
             "beta", undo="Add comment",
             check=lambda o: (o["number"], o["index"], o["on"], o["text"]) == (1, 1, "beta", "Which beta?"))
        step("the commented text reads as it was", text._get_paragraphs_impl, 1, 2, False,
             check=lambda o: [p["text"] for p in o["paragraphs"]]
             == ["Alpha beta gamma.", "日本語の本文 𠮷 です。"])
        step("the comments in order", comments._list_comments_impl, 1, 100,
             check=lambda o: [(c["number"], c["index"], c["on"], c["text"]) for c in o["comments"]]
             == [(1, 1, "beta", "Which beta?"), (2, 2, "日本語の本文 𠮷 です。", "コメント 𠮷")]
             and all(c["date"] for c in o["comments"]))
        step("a picture of the page with its comments", screen._get_page_image_impl, 1, None,
             check=lambda o: o.get("width") == 1200 and os.path.getsize(o["path"]) > 5000)
        step("and the comments are all still there", comments._list_comments_impl, 1, 100,
             check=lambda o: o["count"] == 2)
        step("one comment at a time says what follows", comments._list_comments_impl, 1, 1,
             check=lambda o: len(o["comments"]) == 1 and "start=2" in o["more"])
        step("text that is not there is refused", comments._add_comment_impl, 1, "no", "nowhere",
             check=lambda o: "is not in paragraph 1" in o["error"])
        step("a comment that is not there is refused", comments._delete_comments_impl, [9], False,
             check=lambda o: "There is no comment 9" in o["error"])
        if backend.IS_MACOS and not _bridge_usable():
            step("without the bridge a reply says why", comments._reply_to_comment_impl, 1, "x",
                 check=lambda o: "no replies" in o["error"] and "cannot be used" in o["error"])
            step("without the bridge done says why", comments._resolve_comment_impl, 1, True,
                 check=lambda o: "no done state" in o["error"])
        else:
            step("a reply follows its comment", comments._reply_to_comment_impl, 1, "Agreed ✓",
                 undo="Reply to comment",
                 check=lambda o: (o["number"], o["reply_to"], o["text"], o["count"]) == (2, 1, "Agreed ✓", 3))
            step("a reply to the reply goes to the comment", comments._reply_to_comment_impl, 2, "And?",
                 undo="Reply to comment", check=lambda o: o["reply_to"] == 1 and o["count"] == 4)
            step("a comment is marked done", comments._resolve_comment_impl, 1, True,
                 undo="Resolve comment", check=lambda o: o["done"] is True)
            step("the list says which are done and what each reply answers",
                 comments._list_comments_impl, 1, 100,
                 check=lambda o: [(c["number"], c.get("reply_to")) for c in o["comments"]]
                 == [(1, None), (2, 1), (3, 1), (4, None)]
                 and (o["comments"][0]["done"], o["comments"][3]["done"]) == (True, False))
            step("deleting a comment takes its replies", comments._delete_comments_impl, [1], False,
                 undo="Delete comments",
                 check=lambda o: (o["deleted"], o["left"]) == (3, 1) and "replies" in o["note"])
        step("every comment goes", comments._delete_comments_impl, None, True,
             undo="Delete comments", check=lambda o: o["left"] == 0)
        step("and the text is as it was", text._get_paragraphs_impl, 1, 2, False,
             check=lambda o: [p["text"] for p in o["paragraphs"]]
             == ["Alpha beta gamma.", "日本語の本文 𠮷 です。"])
        made = step("a paragraph for a comment beside a deletion", text._insert_paragraphs_impl,
                    [{"text": "cat and dog", "style": "Normal"}], None, None)
        if "error" not in made:
            at = made["inserted"][0]["index"]
            step("tracking on, to rewrite it", revisions._set_track_changes_impl, True,
                 undo="Track changes")
            step("rewritten: its old cat is now a deletion", text._set_paragraph_text_impl, at,
                 "a cat", undo="Set paragraph")
            step("tracking off", revisions._set_track_changes_impl, False, undo="Track changes")
            step("a comment on cat goes on the cat that is there", comments._add_comment_impl, at,
                 "Which cat?", "cat", undo="Add comment", check=lambda o: o["on"] == "cat")
            step("the changes accepted", revisions._accept_revisions_impl, None, True,
                 undo="Accept changes")
            step("the comment is still on its cat", comments._list_comments_impl, 1, 100,
                 check=lambda o: [(c["index"], c["on"]) for c in o["comments"]] == [(at, "cat")])
            step("and goes", comments._delete_comments_impl, None, True, undo="Delete comments",
                 check=lambda o: o["left"] == 0)
        step("close the document of comments", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_check_steps() -> None:
    """Spelling in the language the text is marked with, and the health check."""
    other = step("a document for checks", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("paragraphs with slips", text._insert_paragraphs_impl,
                    [{"text": "Thiss sentense has erors.", "style": "Normal"},
                     {"text": "TODO: write the the end.", "style": "Normal"},
                     {"text": "", "style": "Normal"}, {"text": "", "style": "Normal"},
                     {"text": "日本語の本文です。", "style": "Normal"}], None, None)
        if "error" in made:
            return
        before = step("the language the text is checked in", checks._check_spelling_impl, 50)
        print(f"      (marked as {before.get('language')} before word_set_language)")
        step("marked as English", checks._set_language_impl, "english_us", 1, 4,
             undo="Set language", check=lambda o: (o["language"], o["start"], o["end"])
             == ("english_us", 1, 4))
        step("the misspelled words, with their paragraphs", checks._check_spelling_impl, 50,
             check=lambda o: {"Thiss", "sentense", "erors"} <= {w["word"] for w in o["misspelled"]}
             and all(w["paragraphs"] == [1] for w in o["misspelled"] if w["word"] in ("Thiss", "erors"))
             and o["language"] in ("english_us", "mixed"))
        step("the Japanese paragraph is marked Japanese", checks._set_language_impl, "japanese", 5,
             None, undo="Set language", check=lambda o: o["language"] == "japanese")
        step("a span that is not there is refused", checks._set_language_impl, "japanese", 1, 99,
             check=lambda o: "not all in the document" in o["error"])
        step("the health check finds the slips", checks._check_document_impl, 100,
             check=lambda o: {"placeholder", "repeated_word", "blank_paragraphs"} <= set(o["counts"])
             and o["paragraphs"] == 5)
        step("close the document of checks", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_section_steps() -> None:
    """Section breaks, and a header of several paragraphs in each section."""
    other = step("a document for sections", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("three paragraphs for sections", text._insert_paragraphs_impl,
                    [{"text": "Chapter one.", "style": "Normal"},
                     {"text": "Chapter two.", "style": "Normal"},
                     {"text": "第三章。", "style": "Normal"}], None, None)
        if "error" in made:
            return
        step("a header of two paragraphs", page._set_header_footer_impl, "header", None, "primary",
             1, None, [{"text": "Example Ltd", "alignment": "left"},
                       {"text": "1 Main Street · page {page}", "alignment": "right"}],
             undo="Set header or footer",
             check=lambda o: o["paragraphs"] == 2
             and re.fullmatch(r"Example Ltd\r1 Main Street · page \d+", o["reads"]))
        step("a section break after paragraph 1", page._insert_section_break_impl, 1, "next_page",
             undo="Insert section break",
             check=lambda o: (o["section"], o["sections"], o["starts_at"], o["paragraphs"])
             == (2, 2, 3, 4))
        step("the paragraphs after it moved down by one", text._get_paragraphs_impl, 3, 4, False,
             check=lambda o: [p["text"] for p in o["paragraphs"]] == ["Chapter two.", "第三章。"])
        step("section 2 gets a header of its own", page._set_header_footer_impl, "header",
             "Second part", "primary", 2, "center", None, undo="Set header or footer",
             check=lambda o: o["reads"] == "Second part" and "its own header" in o["note"])
        step("each section's header reads back", page._get_headers_footers_impl,
             check=lambda o: len(o["sections"]) == 2
             and o["sections"][0]["header"]["primary"]["text"].startswith("Example Ltd\r")
             and o["sections"][1]["header"]["primary"]["text"] == "Second part")
        step("a continuous break after the last paragraph", page._insert_section_break_impl, 4,
             "continuous", undo="Insert section break",
             check=lambda o: (o["section"], o["sections"], o["starts_at"], o["paragraphs"]) == (3, 3, 5, 5)
             and "empty paragraph" in o["note"])
        step("three sections in the page setup", page._get_page_setup_impl,
             check=lambda o: len(o["sections"]) == 3)
        step("a paragraph that is not there is refused", page._insert_section_break_impl, 99,
             "next_page", check=lambda o: "There is no paragraph 99" in o["error"])
        step("close the document of sections", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def _select(full_name, start, end):
    """Select [start, end) in a document, as the user would: only the live check
    moves the selection, never a tool."""
    def select():
        app = backend.word.get_app()
        if backend.IS_MACOS:
            doc = next(d for d in app.documents.get() if d.name.get() == full_name)
            doc.activate_object()
            # No `select` command; the selection's own bounds are set.
            app.selection.selection_start.set(start)
            app.selection.selection_end.set(end)
        else:
            doc = app.Documents.Item(full_name)
            doc.Activate()
            doc.Range(start, end).Select()
        return {"success": True}
    return backend.word.execute(select)


def run_selection_steps() -> None:
    """What the user has selected, read back."""
    other = step("a document for the selection", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("three paragraphs for the selection", text._insert_paragraphs_impl,
                    [{"text": "First.", "style": "Normal"},
                     {"text": "Second paragraph 𠮷.", "style": "Normal"},
                     {"text": "第三段落。", "style": "Normal"}], None, None)
        if "error" in made:
            return
        name = other["full_name"]
        _select(name, 7, 27)  # 𠮷 is two places in Word's count
        step("a selection in one paragraph", selection._get_selection_impl,
             check=lambda o: (o["start"], o["end"], o["text"], o["story"], o["empty"])
             == (2, 2, "Second paragraph 𠮷.", "main", False))
        _select(name, 3, 31)
        step("a selection across paragraphs", selection._get_selection_impl,
             check=lambda o: (o["start"], o["end"]) == (1, 3) and o["text"].startswith("st.\r"))
        _select(name, 28, 28)
        step("the cursor alone", selection._get_selection_impl,
             check=lambda o: o["empty"] is True and o["text"] == "" and (o["start"], o["end"]) == (3, 3)
             and "cursor is in paragraph 3" in o["note"])
        third = step("a second document", documents._create_document_impl, None, None)
        if "error" not in third:
            _select(name, 0, 6)
            call_document.reset(token)
            token = call_document.set(third["full_name"])
            step("a selection in another document says how to reach it",
                 selection._get_selection_impl,
                 check=lambda o: o["text"] == "First." and f"document={name!r}" in o["note"])
            step("close the second document", documents._close_document_impl, False)
            call_document.reset(token)
            token = call_document.set(name)
        step("close the document of the selection", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def _pdf_text(path):
    """The text of a PDF, on the Mac (PDFKit); None elsewhere."""
    if not backend.IS_MACOS:
        return None
    import Quartz
    from Foundation import NSURL

    return str(Quartz.PDFDocument.alloc().initWithURL_(NSURL.fileURLWithPath_(path)).string())


def run_pdf_steps() -> None:
    """A PDF of some pages, as it will print or with its comments drawn."""
    other = step("a document for PDFs", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    folder = references.CONTAINER if backend.IS_MACOS else tempfile.gettempdir()
    stamp = time.strftime("%H%M%S")
    try:
        made = step("three pages for PDFs", text._insert_paragraphs_impl,
                    [{"text": "Page one.", "style": "Normal"}, {"text": "Page two.", "style": "Normal"},
                     {"text": "Page three.", "style": "Normal"}], None, None)
        if "error" in made:
            return
        step("a break before page two", page._insert_section_break_impl, 1, "next_page")
        step("a break before page three", page._insert_section_break_impl, 3, "next_page")
        step("a comment on page one", comments._add_comment_impl, 1, "REVIEWNOTE on page one", None)
        whole = os.path.join(folder, f"ms-word-mcp-print-{stamp}.pdf")
        step("a PDF as it will print", documents._save_document_as_impl, whole, True, None, None, False,
             check=lambda o: o["markup"] is False and o["bytes"] > 0
             and (_pdf_text(whole) is None or ("Page one" in _pdf_text(whole)
                                               and "REVIEWNOTE" not in _pdf_text(whole))))
        marked = os.path.join(folder, f"ms-word-mcp-markup-{stamp}.pdf")
        step("a PDF with its comments drawn", documents._save_document_as_impl, marked, True, None, None,
             True, check=lambda o: o["markup"] is True and o["document"] == other["full_name"]
             and (_pdf_text(marked) is None or "REVIEWNOTE" in _pdf_text(marked)))
        part = os.path.join(folder, f"ms-word-mcp-pages-{stamp}.pdf")
        step("pages two to three", documents._save_document_as_impl, part, True, 2, 3, False,
             check=lambda o: o["pages"] == [2, 3]
             and (_pdf_text(part) is None or ("Page two" in _pdf_text(part)
                                              and "Page one" not in _pdf_text(part))))
        step("a page that is not there is refused", documents._save_document_as_impl,
             os.path.join(folder, f"ms-word-mcp-none-{stamp}.pdf"), True, 4, None, False,
             check=lambda o: "There is no page 4" in o["error"])
        step("and the comment is still in the document", comments._list_comments_impl, 1, 10,
             check=lambda o: o["count"] == 1)
        for path in (whole, marked, part):
            if os.path.exists(path):
                os.remove(path)
        step("close the document of PDFs", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def _bridge_usable() -> bool:
    """Whether the VBA bridge works in this Word (it is loaded on first use)."""
    from ms_word_mcp.backend.bridge import Unavailable

    def ping():
        try:
            from ms_word_mcp.backend.bridge import VERSION

            return backend.word.vba.call(backend.word.get_app(), "Ping") == [VERSION]
        except Unavailable:
            return False
    return backend.word.execute(ping)


def run_bridge_steps() -> None:
    """Paragraphs read by the VBA bridge, against the same read without it."""
    other = step("a document for the bridge", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        items = [{"text": "Bridge heading", "style": "Heading 1"},
                 {"text": "English, 日本語 and 𠮷 in one paragraph.", "style": "Normal"},
                 {"text": "A bold red paragraph.", "style": "Normal"},
                 {"text": "Words to strike out stay here.", "style": "Normal"},
                 {"text": "Second heading", "style": "Heading 2"}]
        items += [{"text": f"Body paragraph {i} with a few words in it.", "style": "Normal"}
                  for i in range(1, 196)]
        made = step("200 paragraphs for the bridge", text._insert_paragraphs_impl, items, None, None)
        if "error" in made:
            return
        step("one of them bold and red", formatting._format_text_impl, 3, None, None,
             {"bold": True, "color": "#C00000"}, undo="Format text")
        step("a table after them", tables._insert_table_impl, [["a", "b"], ["c", "d"]], 5, None,
             None, None, None, None, None, None, None, undo="Insert table")
        step("track changes on", revisions._set_track_changes_impl, True, undo="Track changes")
        step("a tracked deletion", text._find_replace_impl, "to strike out ", "", True, False,
             False, undo="Find and replace", check=lambda o: o["replaced"] == 1)
        step("track changes off", revisions._set_track_changes_impl, False, undo="Track changes")
        _bridge_usable()  # loaded on first use
        if step("the bridge is loaded", documents._get_app_info_impl,
                check=lambda o: o["vba_bridge"] == "on"
                and o["vba_bridge_version"] == backend.bridge.VERSION).get("vba_bridge") != "on":
            step("close the document of the bridge", documents._close_document_impl, False)
            return
        timed = {}

        def read(on, detail):
            os.environ["WORD_VBA_BRIDGE"] = "on" if on else "off"
            began = time.monotonic()
            out = json.loads(_common.run(text._get_paragraphs_impl, 1, 200, detail))
            timed[(on, detail)] = time.monotonic() - began
            return out
        try:
            for detail in (False, True):
                fast, slow = read(True, detail), read(False, detail)
                differ = [(a, b) for a, b in zip(fast["paragraphs"], slow["paragraphs"]) if a != b]
                if backend.IS_MACOS and detail:
                    # The Mac's old read gives fewer fields and colors as RGB;
                    # the bridge gives Windows' fields. Compared without detail.
                    keep = ("index", "text", "style", "outline_level", "table", "deleted_text")
                    differ = [(a, b) for a, b in differ
                              if {k: a.get(k) for k in keep} != {k: b.get(k) for k in keep}]
                # The old read stops itself after 40 s and says so (`complete`
                # false): the Mac's with detail can (measured, 150 of 200 on
                # 2026-12-01). What it read is compared.
                slow_whole = len(slow["paragraphs"]) == 200 or slow.get("complete") is False
                record(f"the bridge reads as before{' with detail' if detail else ''}",
                       len(fast["paragraphs"]) == 200 and slow_whole and not differ,
                       {"paragraphs": [len(fast["paragraphs"]), len(slow["paragraphs"])],
                        "differ": differ[:3], "seconds": [round(timed[(True, detail)], 2),
                                                          round(timed[(False, detail)], 2)]})
        finally:
            os.environ.pop("WORD_VBA_BRIDGE", None)
        step("the tracked deletion reads as struck out", text._get_paragraphs_impl, 4, 4, True,
             check=lambda o: o["paragraphs"][0].get("deleted_text") == "to strike out "
             and "fonts" in o["paragraphs"][0])
        step("close the document of the bridge", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_find_bridge_steps() -> None:
    """word_find_replace through the VBA bridge: 3,000 matches in one call."""
    other = step("a document for many matches", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        items = [{"text": "An equation comes first.", "style": "Normal"}]
        items += [{"text": f"alpha zeta beta zeta gamma zeta {i}", "style": "Normal"}
                  for i in range(1, 1001)]
        items += [{"text": "Then x^2 grows.", "style": "Normal"}]
        made = step("1,000 paragraphs of three matches each", text._insert_paragraphs_impl, items,
                    None, None)
        if "error" in made:
            return
        step("an equation before them", equations._insert_equation_impl, "E=mc^2", "latex", True,
             "Equation", 1, None)
        if not _bridge_usable():
            record("the bridge loads", False, {"vba_bridge": "off"})
            step("close the document of many matches", documents._close_document_impl, False)
            return
        timed, counted = {}, {}
        try:
            for on in (True, False):
                os.environ["WORD_VBA_BRIDGE"] = "on" if on else "off"
                began = time.monotonic()
                counted[on] = json.loads(_common.run(text._find_replace_impl, "zeta", None, True,
                                                     False, False))
                timed[on] = round(time.monotonic() - began, 2)
        finally:
            os.environ.pop("WORD_VBA_BRIDGE", None)
        fast, slow = counted[True], counted[False]
        record("counted as before", fast.get("matches") == 3000 and "complete" not in fast
               and fast.get("paragraphs") == slow.get("paragraphs")
               and (slow.get("matches") == 3000 or slow.get("complete") is False),
               {"matches": [fast.get("matches"), slow.get("matches")],
                "complete": [fast.get("complete", True), slow.get("complete", True)],
                "seconds": [timed[True], timed[False]]})
        step("a wildcard search", text._find_replace_impl, "z?ta", None, True, False, True,
             check=lambda o: o.get("matches") == 3000)
        began = time.monotonic()
        out = step("all 3,000 replaced in one call", text._find_replace_impl, "zeta", "omega", True,
                   False, False, undo="Replace",
                   check=lambda o: o.get("replaced") == 3000 and "complete" not in o
                   and "warnings" not in o)
        record("how long it took", True, {"seconds": round(time.monotonic() - began, 2)})
        step("none is left", text._find_replace_impl, "zeta", None, True, False, False,
             check=lambda o: o.get("matches") == 0)
        step("the paragraphs read as replaced", text._find_replace_impl,
             "alpha omega beta omega gamma omega 1000", None, True, False, False,
             check=lambda o: o.get("matches") == 1)
        if "error" not in out:
            step("one undo takes the replacement back", edit._undo_impl, 1,
                 check=lambda o: o.get("undone") == 1)
            step("and every match is back", text._find_replace_impl, "zeta", None, True, False,
                 False, check=lambda o: o.get("matches") == 3000)
        after = step("text after the equation", text._find_replace_impl, "x^2", "x squared", True,
                     False, False, undo="Replace",
                     check=lambda o: o.get("replaced") == 1 and "warnings" not in o)
        if after.get("paragraphs"):
            step("lands where it was found", text._get_paragraphs_impl, after["paragraphs"][0],
                 after["paragraphs"][0], False,
                 check=lambda o: o["paragraphs"][0]["text"] == "Then x squared grows.")
        step("close the document of many matches", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_mac_gap_steps() -> None:
    """What Word for Mac's scripting lacks, through the VBA bridge there; on
    Windows the same steps run over COM, so the answers can be compared."""
    other = step("a document for the gaps", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("three paragraphs for the gaps", text._insert_paragraphs_impl,
                    [{"text": "English and مرحبا بالعالم", "style": "Normal"},
                     {"text": "Name\tValue", "style": "Normal"},
                     {"text": "Plain.", "style": "Normal"}], None, None)
        if "error" in made:
            return
        if backend.IS_MACOS and not _bridge_usable():
            record("the bridge loads", False, {"vba_bridge": "off"})
            return
        step("complex-script size and an underline color", formatting._format_text_impl, 1, None,
             None, {"size_complex_script": 16, "underline": "single", "underline_color": "#C00000"},
             undo="Format text",
             check=lambda o: "warnings" not in o
             and o["read_back"][0].get("size_complex_script") == 16
             and o["read_back"][0].get("underline_color") == "#C00000")
        # The side given too: a left-aligned paragraph (Normal in English Word;
        # Japanese Word's is justified) would flip to the right and say so.
        step("right to left", formatting._set_paragraph_format_impl, 1, None,
             {"direction": "right_to_left", "alignment": "right"}, undo="Paragraph format",
             check=lambda o: "warnings" not in o
             and o["paragraphs"][0].get("direction") == "right_to_left"
             and o["paragraphs"][0].get("alignment") == "right")
        step("tab stops", formatting._set_paragraph_format_impl, 2, None,
             {"tab_stops": [{"position": 72, "alignment": "left", "leader": "none"},
                            {"position": 200, "alignment": "right", "leader": "dots"}]},
             undo="Paragraph format",
             check=lambda o: "warnings" not in o
             and [t["position"] for t in o["paragraphs"][0]["tab_stops"]] == [72, 200]
             and o["paragraphs"][0]["tab_stops"][1]["leader"] == "dots")
        step("tab stops cleared", formatting._set_paragraph_format_impl, 2, None,
             {"tab_stops": []}, undo="Paragraph format",
             check=lambda o: o["paragraphs"][0]["tab_stops"] == [])
        name = f"MCP Gap {time.strftime('%H%M%S')}"
        step("a new paragraph style", formatting._set_style_impl, name, "paragraph", "Normal", None,
             {"size": 11, "size_complex_script": 13, "color": "#1F4E79"},
             {"space_after": 6, "tab_stops": [{"position": 36, "alignment": "center",
                                               "leader": "none"}]},
             True, 5, None, None, undo="Define style",
             check=lambda o: o.get("created") is True and "warnings" not in o)
        step("it reads back with what the Mac could not read before", formatting._get_style_impl,
             name, check=lambda o: (o["style"]["quick_style"], o["style"]["priority"]) == (True, 5)
             and o["style"]["font"]["size_complex_script"] == 13
             and [t["position"] for t in o["style"]["paragraph"]["tab_stops"]] == [36]
             and o["style"]["base_style"] is not None)
        step("a new character style", formatting._set_style_impl, name + " C", "character", None,
             None, {"bold": True}, None, None, None, None, None, undo="Define style",
             check=lambda o: o.get("created") is True and "warnings" not in o)
        step("the paragraph style applied", formatting._apply_style_impl, 3, None, name, False,
             undo="Apply style", check=lambda o: "warnings" not in o)
        table = step("a table of two columns", tables._insert_table_impl,
                     [["a", "b"], ["c", "d"]], 3, None, None, None, None, None, None, None, None,
                     undo="Insert table")
        if "error" not in table:
            n = table["table"]
            step("a column in the middle", tables._insert_columns_impl, n, 1, None, [["x", "y"]],
                 undo="Insert table columns",
                 check=lambda o: o["columns"] == 3 and o["cells"] == [["a", "x", "b"], ["c", "y", "d"]])
            step("two at the right", tables._insert_columns_impl, n, None, 2, None,
                 undo="Insert table columns",
                 check=lambda o: o["columns"] == 5 and o["inserted_columns"] == [4, 5])
        step("a box", shapes._insert_shape_impl, "rectangle", 1, 120.0, 60.0,
             {"name": "Gap box", "text": "Inside", "alt_text": "A blue box",
              "vertical_anchor": "middle"}, undo="Insert shape",
             check=lambda o: "warnings" not in o and o.get("alt_text") == "A blue box")
        step("its alt text changed", shapes._set_shape_impl, "Gap box",
             {"alt_text": "日本語の説明 𠮷"}, undo="Change shape",
             check=lambda o: "warnings" not in o and o.get("alt_text") == "日本語の説明 𠮷")
        step("listed with its alt text", shapes._list_shapes_impl, 1, 50,
             check=lambda o: [s.get("alt_text") for s in o["shapes"]] == ["日本語の説明 𠮷"])
        step("close the document of the gaps", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_link_steps() -> None:
    """Hyperlinks to addresses and bookmarks, and the user's own bookmarks."""
    other = step("a document for links", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    url = "https://example.com/a?b=1&c=2"
    try:
        made = step("two paragraphs for links", text._insert_paragraphs_impl,
                    [{"text": "Alpha beta gamma.", "style": "Normal"},
                     {"text": "日本語の本文です。", "style": "Normal"}], None, None)
        if "error" in made:
            return
        step("a bookmark over Japanese text", links._add_bookmark_impl, "本文_1", 2, "本文",
             undo="Add bookmark",
             check=lambda o: (o["name"], o["index"], o["text"], o["empty"])
             == ("本文_1", 2, "本文", False) and "note" not in o)
        step("a bookmark over a whole paragraph", links._add_bookmark_impl, "Whole", 1, None,
             undo="Add bookmark", check=lambda o: o["text"] == "Alpha beta gamma.")
        step("the same name moves it, and says so", links._add_bookmark_impl, "Whole", 2, None,
             undo="Add bookmark",
             check=lambda o: o["index"] == 2 and "moved" in o["note"])
        step("bookmarks in the order of the text", links._list_bookmarks_impl,
             check=lambda o: sorted(b["name"] for b in o["bookmarks"]) == ["Whole", "本文_1"])
        step("a link over some text", links._insert_hyperlink_impl, 1, url, None, "gamma", None,
             None, undo="Insert hyperlink",
             check=lambda o: (o["number"], o["index"], o["text"], o["address"])
             == (1, 1, "gamma", url))
        step("a link before it takes number 1, past a field", links._insert_hyperlink_impl, 1,
             "https://example.com/b", None, "beta", None, "A tip", undo="Insert hyperlink",
             check=lambda o: (o["number"], o["text"], o["screen_tip"]) == (1, "beta", "A tip"))
        step("a new link at the end, to a bookmark", links._insert_hyperlink_impl, 1, None,
             "本文_1", None, " 続き", None, undo="Insert hyperlink",
             check=lambda o: (o["number"], o["text"], o["address"], o["bookmark"])
             == (3, " 続き", None, "本文_1"))
        step("the paragraph reads as text", text._get_paragraphs_impl, 1, 1, False,
             check=lambda o: o["paragraphs"][0]["text"] == "Alpha beta gamma. 続き")
        step("a bookmark that is not there is refused", links._insert_hyperlink_impl, 2, None,
             "Nope", None, None, None, check=lambda o: "no bookmark named 'Nope'" in o["error"])
        step("the links in order", links._list_hyperlinks_impl, 1, 100,
             check=lambda o: [h["text"] for h in o["hyperlinks"]] == ["beta", "gamma", " 続き"])
        step("a link's address, text and tip change", links._set_hyperlink_impl, 2,
             "https://example.com/new", None, "GAMMA", "New tip", undo="Change hyperlink",
             check=lambda o: (o["address"], o["text"], o["screen_tip"])
             == ("https://example.com/new", "GAMMA", "New tip"))
        step("a tip comes off", links._set_hyperlink_impl, 2, None, None, None, "",
             undo="Change hyperlink", check=lambda o: o["screen_tip"] is None)
        step("a bookmark link goes to an address", links._set_hyperlink_impl, 3,
             "https://example.com/z", None, None, None, undo="Change hyperlink",
             check=lambda o: (o["address"], o["bookmark"]) == ("https://example.com/z", None))
        step("an address link becomes a bookmark link, its tip kept", links._set_hyperlink_impl,
             1, None, "Whole", None, None, undo="Change hyperlink",
             check=lambda o: (o["number"], o["text"], o["address"], o["bookmark"], o["screen_tip"])
             == (1, "beta", None, "Whole", "A tip"))
        step("the paragraph has not moved", text._get_paragraphs_impl, 1, 1, False,
             check=lambda o: o["paragraphs"][0]["text"] == "Alpha beta GAMMA. 続き")
        step("a link comes off, its text stays", links._remove_hyperlink_impl, 2,
             undo="Remove hyperlink",
             check=lambda o: (o["removed"], o["text_kept"], o["left"]) == (2, "GAMMA", 2))
        step("and the paragraph still reads the same", text._get_paragraphs_impl, 1, 1, False,
             check=lambda o: o["paragraphs"][0]["text"] == "Alpha beta GAMMA. 続き")
        step("a link that is not there is refused", links._remove_hyperlink_impl, 9,
             check=lambda o: "There is no hyperlink 9" in o["error"])
        step("a bookmark is deleted", links._delete_bookmark_impl, "Whole",
             undo="Delete bookmark", check=lambda o: (o["deleted"], o["left"]) == ("Whole", 1))
        step("a bookmark that is not there is refused", links._delete_bookmark_impl, "Whole",
             check=lambda o: "no bookmark named 'Whole'" in o["error"])
        step("close the document of links", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_view_steps() -> None:
    """Zoom, fits and view types, in a document of its own."""
    from ms_word_mcp.tools import view

    other = step("a document for the view", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        step("some text to show", text._insert_paragraphs_impl,
             [{"text": "A view. " * 60, "style": "Normal"}], None, None)
        step("print view", view._set_view_impl, None, None, "print",
             check=lambda o: o.get("view") == "print" and "warnings" not in o)
        step("zoom 150", view._set_view_impl, 150, None, None,
             check=lambda o: o.get("zoom") == 150 and o.get("fit") == "none")
        for fit in ("whole_page", "page_width", "text_width"):
            step(f"fit {fit}", view._set_view_impl, None, fit, None,
                 check=lambda o, fit=fit: o.get("fit") == fit and "warnings" not in o)
        step("back to a fixed zoom", view._set_view_impl, 90, None, None,
             check=lambda o: o.get("zoom") == 90 and o.get("fit") == "none")
        for kind in ("web", "draft", "outline", "print"):
            step(f"{kind} view", view._set_view_impl, None, None, kind,
                 check=lambda o, kind=kind: o.get("view") == kind and "warnings" not in o)
        step("a whole page in draft view says it needs print view", view._set_view_impl,
             None, "whole_page", "draft",
             check=lambda o: "need print view" in " ".join(o.get("warnings", [])))
        if backend.IS_MACOS:
            step("reading view is refused on the Mac, saying why", view._set_view_impl, None, None,
                 "reading", check=lambda o: "no reading view" in o.get("error", ""))
        else:
            step("reading view", view._set_view_impl, None, None, "reading",
                 check=lambda o: o.get("view") == "reading")
        step("print view again", view._set_view_impl, 100, None, "print",
             check=lambda o: o.get("view") == "print" and o.get("zoom") == 100)
        step("the view read back", view._get_view_impl,
             check=lambda o: (o.get("view"), o.get("zoom")) == ("print", 100))
        # Not a call into Word: the server's own setting, changed in a conversation.
        off = view.follow_edits_answer(False)
        record("following edits turned off in the conversation", off["follow_edits"] is False, off)
        step("and read with the view", view._get_view_impl,
             check=lambda o: o.get("follow_edits") is False)
        on = view.follow_edits_answer(True)
        record("and on again", on["follow_edits"] is True, on)
        step("close the document for the view", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_shape_steps() -> None:
    """Shapes, text boxes and lines, and text that shares a paragraph with an anchor."""
    other = step("a document for shapes", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    insert = shapes._insert_shape_impl
    change = shapes._set_shape_impl
    try:
        made = step("paragraphs for shapes", text._insert_paragraphs_impl,
                    [{"text": "Alpha beta gamma delta epsilon.", "style": "Normal"},
                     {"text": "二つ目の段落です。", "style": "Normal"},
                     {"text": "Third paragraph.", "style": "Normal"},
                     {"text": "Fourth paragraph.", "style": "Normal"}], None, None)
        if "error" in made:
            return
        step("a shape where it was asked for, from the page", insert, "rounded_rectangle", 2,
             150.0, 60.0, {"name": "箱", "left": 200.0, "top": 300.0, "horizontal_from": "page",
                           "vertical_from": "page", "fill": "#FF8040", "line_color": "#102030",
                           "line_weight": 2.5, "text": "中身\nSecond", "alignment": "center",
                           "font": {"size": 9.0, "bold": True, "color": "#FFFFFF"},
                           "corner_radius": 0.5, "rotation": 15.0},
             undo="Insert shape",
             check=lambda o: (o["name"], o["kind"], o["index"], o["left"], o["top"], o["width"],
                              o["height"], o["horizontal_from"], o["vertical_from"], o["wrap"],
                              o["fill"], o["line_color"], o["line_weight"], o["text"],
                              o["rotation"], o["page"])
             == ("箱", "rounded_rectangle", 2, 200.0, 300.0, 150.0, 60.0, "page", "page", "square",
                 "#FF8040", "#102030", 2.5, "中身\nSecond", 15.0, 1) and "warnings" not in o)
        step("the default place is the margin and the paragraph", insert, "oval", 3, 80.0, 40.0,
             {"name": "Oval"}, undo="Insert shape",
             check=lambda o: (o["index"], o["left"], o["top"], o["horizontal_from"],
                              o["vertical_from"], o["wrap"]) == (3, 0.0, 0.0, "margin",
                                                                 "paragraph", "square"))
        step("a name in use is refused", insert, "oval", 3, 80.0, 40.0, {"name": "箱"},
             check=lambda o: "already named" in o["error"])
        step("centered between the margins", change, "Oval", {"left": "center",
                                                              "horizontal_from": "margin"},
             undo="Change shape", check=lambda o: (o["left"], o["horizontal_from"])
             == ("center", "margin"))
        step("a center cannot be moved by points", change, "Oval", {"dleft": 5.0},
             check=lambda o: "It is at center" in o["error"])
        step("placed, then moved by points", change, "Oval", {"left": 100.0, "top": 10.0},
             undo="Change shape", check=lambda o: (o["left"], o["top"]) == (100.0, 10.0))
        step("moved by points from where it is", change, "Oval", {"dleft": 20.0, "dtop": -5.0},
             undo="Change shape", check=lambda o: (o["left"], o["top"]) == (120.0, 5.0))
        for wrap in ("behind", "front", "tight", "through", "top_and_bottom", "square"):
            step(f"wrap {wrap}", change, "Oval", {"wrap": wrap}, undo="Change shape",
                 check=lambda o, wrap=wrap: o["wrap"] == wrap and "warnings" not in o)
        step("the side and distance of the wrap", change, "Oval",
             {"wrap_side": "left", "wrap_distance": 9.0}, undo="Change shape")
        step("to the back among shapes", change, "Oval", {"z_order": "back"}, undo="Change shape",
             check=lambda o: o["z"] == 1)
        step("to the front among shapes", change, "Oval", {"z_order": "front"},
             undo="Change shape", check=lambda o: o["z"] == 2)
        step("the kind changes, and it still answers by name", change, "Oval",
             {"kind": "right_arrow", "fill": "none", "line_dash": "dash"}, undo="Change shape",
             check=lambda o: (o["kind"], o["fill"], o["line_dash"]) == ("right_arrow", "none", "dash"))
        step("a number finds the first in reading order", change, 1, {"name": "First"},
             undo="Change shape", check=lambda o: (o["name"], o["number"]) == ("First", 1))
        step("off the page warns", change, "Oval", {"left": 590.0, "horizontal_from": "page"},
             undo="Change shape",
             check=lambda o: any("runs off the page" in w for w in o["warnings"]))
        step("back on the page", change, "Oval", {"left": 100.0}, undo="Change shape",
             check=lambda o: "warnings" not in o)
        step("a text box in vertical text", shapes._insert_text_box_impl, 3, 60.0, 150.0,
             {"name": "縦", "text": "縦書きです", "orientation": "vertical", "left": 300.0,
              "top": 100.0, "horizontal_from": "page", "vertical_from": "page"},
             undo="Insert text box",
             check=lambda o: (o["kind"], o["text"], o["orientation"], o["left"], o["top"])
             == ("text_box", "縦書きです", "vertical", 300.0, 100.0) and "warnings" not in o)
        step("much text in a small box", change, "縦", {"orientation": "horizontal",
                                                       "text": "長い文章です。" * 40},
             undo="Change shape",
             check=lambda o: not backend.IS_MACOS
             or any("does not fit" in w for w in o["warnings"]))
        step("the text's lines closed up", change, "縦", {
            "text": "二行\n目です", "paragraph": {"snap_to_grid": False, "space_after": 0.0,
                                                "line_spacing_rule": "exactly", "line_spacing": 14.0}},
             undo="Change shape", check=lambda o: not any("reads" in w or "read back" in w
                                                          for w in o.get("warnings", [])))
        step("a line from left to right", shapes._insert_line_impl, 4, 72.0, 500.0, 300.0, 550.0,
             {"name": "Line", "horizontal_from": "page", "vertical_from": "page",
              "line_color": "#C00000", "line_weight": 2.0, "end_arrow": "triangle",
              "line_dash": "dash"},
             undo="Insert line",
             check=lambda o: (o["kind"], o["left"], o["top"], o["width"], o["height"], o["wrap"],
                              o["line_color"], o["end_arrow"], o["line_dash"])
             == ("line", 72.0, 500.0, 228.0, 50.0, "front", "#C00000", "triangle", "dash"))
        step("a line drawn backwards lands in the same box", shapes._insert_line_impl, 4, 300.0,
             650.0, 72.0, 600.0, {"name": "Back", "horizontal_from": "page",
                                  "vertical_from": "page"},
             undo="Insert line",
             check=lambda o: (o["left"], o["top"], o["width"], o["height"]) ==
             (72.0, 600.0, 228.0, 50.0))
        step("a line holds no text", change, "Line", {"text": "x"},
             check=lambda o: "A line holds no text" in o["error"])
        step("the shapes in reading order, with their text", shapes._list_shapes_impl, 1, 50,
             check=lambda o: o["count"] == 5 and o["shapes"][0]["name"] == "First"
             and o["shapes"][0]["text"] == "中身\nSecond"
             and [s["index"] for s in o["shapes"]] == sorted(s["index"] for s in o["shapes"]))
        if not backend.IS_MACOS or _bridge_usable():
            step("alternative text", change, "Line", {"alt_text": "矢印"}, undo="Change shape",
                 check=lambda o: o["alt_text"] == "矢印")
            step("vertical anchor", change, "First", {"vertical_anchor": "top"},
                 undo="Change shape")
        else:
            step("alternative text says it cannot", change, "Line", {"alt_text": "矢印"},
                 undo="Change shape",
                 check=lambda o: any("no alternative text" in w for w in o["warnings"]))
            step("a vertical anchor says it cannot", change, "First",
                 {"vertical_anchor": "top"}, undo="Change shape",
                 check=lambda o: any("no vertical_anchor" in w for w in o["warnings"]))

        step("a shape anchored to the paragraph with the text", insert, "rectangle", 1, 40.0, 20.0,
             {"name": "Anchor", "left": 300.0, "top": 0.0}, undo="Insert shape",
             check=lambda o: o["index"] == 1)
        step("the anchor is not in its text", text._get_paragraphs_impl, 1, 1, False,
             check=lambda o: o["paragraphs"][0]["text"] == "Alpha beta gamma delta epsilon.")
        step("a match past an anchor: format", formatting._format_text_impl, 1, None, "beta",
             {"bold": True}, undo="Format text",
             check=lambda o: o["read_back"][0]["text"] == "beta")
        step("a match past an anchor: link", links._insert_hyperlink_impl, 1,
             "https://example.com", None, "gamma", None, None, undo="Insert hyperlink",
             check=lambda o: o["text"] == "gamma")
        step("a match past an anchor: bookmark", links._add_bookmark_impl, "Spot", 1, "delta",
             undo="Add bookmark", check=lambda o: o["text"] == "delta")
        step("a note after text past an anchor", notes._insert_note_impl, 1, "A note", "footnote",
             "epsilon", undo="Insert note")
        step("the note landed after that word", text._get_paragraphs_impl, 1, 1, False,
             check=lambda o: "epsilon\x02" in o["paragraphs"][0]["text"])
        step("a field in place of text past an anchor", fields._insert_field_impl, 1,
             'QUOTE "Omega"', "end", "Alpha", undo="Insert field")
        step("the field took that word's place", text._get_paragraphs_impl, 1, 1, False,
             check=lambda o: o["paragraphs"][0]["text"].startswith("Omega beta"))
        step("rewriting a paragraph keeps the shape anchored at its start",
             text._set_paragraph_text_impl, 3, "Rewritten text.", undo="Rewrite paragraph",
             check=lambda o: o["paragraph"]["text"] == "Rewritten text." and "warnings" not in o)
        step("and it is still there", shapes._list_shapes_impl, 1, 50,
             check=lambda o: "縦" in [s["name"] for s in o["shapes"]])
        step("deleting the paragraph says the shapes went", text._delete_paragraphs_impl, 3, None,
             undo="Delete paragraphs",
             check=lambda o: any("floating shape" in w for w in o["warnings"]))
        step("deleting a shape by name", shapes._delete_shape_impl, "Back", undo="Delete shape",
             check=lambda o: o["deleted"] == "Back")
        step("a shape that is not there is refused", shapes._delete_shape_impl, "Back",
             check=lambda o: "no shape named" in o["error"])
        if not backend.IS_MACOS:
            before = step("before a shape and its undo", shapes._list_shapes_impl, 1, 50)
            step("a new shape", insert, "five_point_star", 2, 40.0, 40.0, {"name": "Gone"},
                 undo="Insert shape", check=lambda o: o["name"] == "Gone")
            step("one undo takes it back", edit._undo_impl, 1)
            step("and it is gone", shapes._list_shapes_impl, 1, 50,
                 check=lambda o, n=before.get("count"): o["count"] == n)
    finally:
        step("close the document for shapes", documents._close_document_impl, False)
        call_document.reset(token)


def run_floating_picture_steps(folder: Path) -> None:
    """Pictures out of the text and back, behind it and over it, and cropped."""
    other = step("a document for floating pictures", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    picture = folder / "live-floating.png"
    picture.write_bytes(screen.png(60, 30, [b"\x40\x80\xc0" * 60] * 30))
    change = shapes._set_shape_impl
    set_picture = references._set_picture_impl
    try:
        made = step("paragraphs for floating pictures", text._insert_paragraphs_impl,
                    [{"text": "Alpha beta gamma.", "style": "Normal"},
                     {"text": "二つ目の段落です。", "style": "Normal"},
                     {"text": "Third paragraph.", "style": "Normal"}], None, None)
        if "error" in made:
            return
        step("a floating picture behind the text", shapes._insert_floating_picture_impl,
             str(picture), 2, 120.0, None,
             {"name": "背景", "wrap": "behind", "left": 100.0, "top": 200.0,
              "horizontal_from": "page", "vertical_from": "page", "alt_text": "青い箱"},
             undo="Insert floating picture",
             check=lambda o: (o["kind"], o["name"], o["index"], o["wrap"], o["left"], o["top"],
                              o["width"], o["height"], o["horizontal_from"])
             == ("picture", "背景", 2, "behind", 100.0, 200.0, 120.0, 60.0, "page")
             and "warnings" not in o)
        step("faded to go behind the text", change, "背景",
             {"brightness": 0.85, "contrast": 0.15}, undo="Change shape",
             check=lambda o: (o["brightness"], o["contrast"]) == (0.85, 0.15))
        step("it added no paragraph, and left the text", text._get_paragraphs_impl, 2, 2, False,
             check=lambda o: o["paragraphs"][0]["text"] == "二つ目の段落です。" and o["count"] == 3)
        pic = step("a picture in the text", references._insert_picture_impl, str(picture), 3,
                   None, 150.0, None, None, "Inline box", undo="Insert picture",
                   check=lambda o: o["width"] == 150.0)
        step("cropped by points as it is shown", set_picture, pic.get("picture", 1), None, None,
             None, None, {"crop_left": 10.0}, undo="Change picture",
             check=lambda o: abs(o["width"] - 140.0) < 0.6)
        step("and the crop taken away", set_picture, pic.get("picture", 1), None, None, None,
             None, {"crop_left": 0.0}, undo="Change picture",
             check=lambda o: abs(o["width"] - 150.0) < 0.6)
        step("a picture in the text is faded too", set_picture, pic.get("picture", 1), None, None,
             None, None, {"brightness": 0.7, "contrast": 0.3}, undo="Change picture",
             check=lambda o: (o["brightness"], o["contrast"]) == (0.7, 0.3))
        step("out of the text, with text round it", set_picture, pic.get("picture", 1), None, None,
             None, None, {"wrap": "square", "left": 40.0, "top": 10.0, "name": "Moved"},
             undo="Change picture",
             check=lambda o: (o["now"], o["kind"], o["name"], o["wrap"], o["left"], o["top"],
                              o["horizontal_from"], o["vertical_from"])
             == ("floating", "picture", "Moved", "square", 40.0, 10.0, "margin", "paragraph")
             and o["brightness"] == 0.7)
        step("no picture is left in the text", references._list_pictures_impl,
             check=lambda o: o["pictures"] == [])
        step("the floating ones are listed in reading order", shapes._list_shapes_impl, 1, 50,
             check=lambda o: [(s["name"], s["kind"]) for s in o["shapes"]]
             == [("背景", "picture"), ("Moved", "picture")])
        step("a floating picture is cropped too", change, "Moved", {"crop_top": 6.0},
             undo="Change shape",
             check=lambda o: o["cropped"] is True and o["height"] < 75.0)
        step("the crop comes off a floating picture", change, "Moved", {"crop_top": 0.0},
             undo="Change shape", check=lambda o: "cropped" not in o)
        step("moved in front of the text", change, "背景", {"wrap": "front"}, undo="Change shape",
             check=lambda o: o["wrap"] == "front" and abs(o["left"] - 100.0) < 0.6)
        step("a drawn shape cannot be cropped", shapes._insert_shape_impl, "rectangle", 1, 40.0,
             20.0, {"name": "Box", "crop_left": 1.0},
             check=lambda o: "Only a picture" in o["error"])
        step("and the failed shape did not stay", shapes._list_shapes_impl, 1, 50,
             check=lambda o: o["count"] == 2)
        step("back into the text", change, "Moved", {"wrap": "inline"}, undo="Change shape",
             check=lambda o: (o["now"], o["alt_text"]) == ("inline", "Inline box"))
        step("it is a picture in the text again", references._list_pictures_impl,
             check=lambda o: len(o["pictures"]) == 1
             and o["pictures"][0]["alt_text"] == "Inline box")
        step("a floating picture is deleted by name", shapes._delete_shape_impl, "背景",
             undo="Delete shape", check=lambda o: (o["deleted"], o["left"]) == ("背景", 0))
    finally:
        picture.unlink(missing_ok=True)
        step("close the document for floating pictures", documents._close_document_impl, False)
        call_document.reset(token)


def _macro_setting():
    app = backend.word.get_app()
    value = app.automation_security.get() if backend.IS_MACOS else app.AutomationSecurity
    return {"success": True, "value": str(value)}


_common.MAC_IMPLS[_macro_setting.__name__] = _macro_setting


def _make_saved(path: str, words: str) -> None:
    made = step(f"a saved document saying {words!r}", documents._create_document_impl, None, path)
    if "error" in made:
        return
    token = call_document.set(made["full_name"])
    try:
        step("its words", text._insert_paragraphs_impl, [{"text": words, "style": "Normal"}],
             None, None)
        step("save it", documents._save_document_impl)
    finally:
        step("close it", documents._close_document_impl, True)
        call_document.reset(token)


def run_safety_steps(folder: Path) -> None:
    """Macros stay off while a file opens; fields that reach outside are refused.

    No such field is made here: Word stops on a dialog of its own when one is
    updated, and a live check nobody is watching would wait there.
    """
    place = Path(references.CONTAINER) if backend.IS_MACOS else folder
    outer = str(place / "live-safety.docx")
    _make_saved(outer, "The document.")
    before = step("the macro setting before opening", _macro_setting)
    opened = step("open a document", documents._open_document_impl, outer, False, True,
                  check=lambda o: "error" not in o)
    step("the macro setting is put back", _macro_setting,
         check=lambda o, was=before.get("value"): o["value"] == was)
    if "error" in opened:
        return
    token = call_document.set(opened["full_name"])
    insert = fields._insert_field_impl
    try:
        step("a field that reaches outside is refused", insert, 1, 'INCLUDETEXT "a.docx"', "end",
             None, check=lambda o: "are refused" in o["error"])
        step("in small letters, and quoted, too", insert, 1, '"ddeauto" x', "end", None,
             check=lambda o: "are refused" in o["error"])
        step("nothing was inserted", text._get_paragraphs_impl, 1, 1, False,
             check=lambda o: o["paragraphs"][0]["text"] == "The document.")
        step("an ordinary field still goes in", insert, 1, "NUMPAGES", "end", None,
             undo="Insert field", check=lambda o: "error" not in o)
    finally:
        step("close the document", documents._close_document_impl, False)
        call_document.reset(token)
        Path(outer).unlink(missing_ok=True)


def run_picture_and_page_steps(folder: Path) -> None:
    picture = folder / "live-picture.png"
    picture.write_bytes(screen.png(60, 30, [b"\x40\x80\xc0" * 60] * 30))
    pic = step("a picture, 150 pt wide, height in proportion", references._insert_picture_impl,
               str(picture), None, None, 150.0, None, "center", "A blue box",
               undo="Insert picture",
               check=lambda o: o["width"] == 150 and abs(o["height"] - 75) < 1)
    picture.unlink()
    if "error" in pic:
        return
    step("picture read back", references._list_pictures_impl,
         check=lambda o: o["pictures"][-1]["alt_text"] == "A blue box")
    step("a picture wider than the text warns", references._set_picture_impl, pic["picture"],
         900.0, None, None, None, {}, undo="Change picture",
         check=lambda o: "right margin" in " ".join(o.get("warnings", [])))
    step("and back", references._set_picture_impl, pic["picture"], 150.0, None, None, None, {},
         undo="Change picture", check=lambda o: "warnings" not in o)
    cap = step("a caption under the picture", references._insert_caption_impl, "A blue box",
               "Figure", ": ", pic["picture"], None, None, None, undo="Insert caption",
               check=lambda o: o["number"] == "1" and o["text"] == "Figure 1: A blue box")
    tab = step("a table caption in another label, in Japanese", references._insert_caption_impl,
               "売上", "表", " ", None, 2, None, None, undo="Insert caption",
               check=lambda o: o["number"] == "1" and o["text"] == "表 1 売上")
    step("captions are listed", references._list_captions_impl,
         check=lambda o: {"Figure", "表", "Equation"} <= {c["label"] for c in o["captions"]})
    para = step("a paragraph to refer from", text._insert_paragraphs_impl,
                [{"text": "As PLACEHOLDER shows, and SECOND, and on page .", "style": "Normal"}], None, None,
                undo="Insert paragraphs", check=lambda o: "error" not in o)
    if "error" in cap or "error" in para:
        return
    at = para["inserted"][0]["index"]
    # The table's caption went in above the figure's, so its number is asked again.
    figure = next(c["index"] for c in
                  json.loads(_common.run(references._list_captions_impl))["captions"]
                  if c["label"] == "Figure")
    step("a reference to the figure", references._insert_cross_reference_impl, at, figure,
         "label_and_number", "end", "PLACEHOLDER", undo="Insert cross-reference",
         check=lambda o: o["result"] == "Figure 1")
    table_caption = next(c["index"] for c in
                         json.loads(_common.run(references._list_captions_impl))["captions"]
                         if c["label"] == "表")
    step("a second reference in the paragraph", references._insert_cross_reference_impl, at,
         table_caption, "label_and_number", "end", "SECOND", undo="Insert cross-reference",
         check=lambda o: o.get("result") == "表 1")
    step("both references are in one piece", fields._list_fields_impl, at, at,
         check=lambda o: [f["kind"] for f in o["fields"]] == ["REF", "REF"]
         and all(f["code"].count("REF") == 1 for f in o["fields"]))
    step("a reference to its page", references._insert_cross_reference_impl, at, figure,
         "page", "end", None, undo="Insert cross-reference",
         check=lambda o: o["result"].isdigit())
    step("a heading has no number to refer to", references._insert_cross_reference_impl, at, 4,
         "number", "end", None, undo="Insert cross-reference",
         check=lambda o: "no number" in o.get("error", ""))
    equation = next(c for c in json.loads(_common.run(references._list_captions_impl))["captions"]
                    if c["label"] == "Equation")
    step("a reference to an equation's number", references._insert_cross_reference_impl, at,
         equation["index"], "number", "end", None, undo="Insert cross-reference",
         check=lambda o: o.get("result") == equation["number"])
    earlier = step("a figure caption above renumbers the others",
                   references._insert_caption_impl, "Earlier", "Figure", ": ", None, None, 2, None,
                   undo="Insert caption", check=lambda o: o["number"] == "1")
    if "error" not in earlier:
        step("a caption before a table's first cell stays out of the table",
             tables._list_tables_impl,
             check=lambda o: all(not t["first_row"][0].startswith(("Figure", "表"))
                                 for t in o["tables"]))
        step("the reference followed", text._get_paragraphs_impl, at + 1, at + 1, False,
             undo=None, check=lambda o: "Figure 2" in o["paragraphs"][0]["text"])
    step("a header", page._set_header_footer_impl, "header", "Live check", "primary", 1, "right", None,
         undo="Set header or footer", check=lambda o: o["reads"] == "Live check")
    step("a footer with the page number and count", page._set_header_footer_impl, "footer",
         "Page {page} of {pages}", "primary", 1, "center", None, undo="Set header or footer",
         check=lambda o: re.fullmatch(r"Page \d+ of \d+", o["reads"]))
    step("a first page of its own", page._set_header_footer_impl, "header", "", "first", 1, None,
         None, undo="Set header or footer", check=lambda o: o["reads"] == "")
    step("roman page numbers from 5", page._set_page_numbers_impl, 1, "lowercase_roman", 5, None,
         undo="Set page numbering",
         check=lambda o: o["style"] == "lowercase_roman" and o["start_at"] == 5)
    step("back to arabic from 1", page._set_page_numbers_impl, 1, "arabic", 1, None,
         undo="Set page numbering", check=lambda o: o["style"] == "arabic")
    step("headers and footers read back", page._get_headers_footers_impl,
         check=lambda o: o["sections"][0]["header"]["primary"]["text"] == "Live check"
         and o["sections"][0]["header"]["first"]["text"] == "")
    step("not a first page of its own", page._set_page_setup_impl, None,
         {"different_first_page": False}, undo="Set page setup",
         check=lambda o: o["sections"][0]["different_first_page"] is False)
    step("A4, margins of 72", page._set_page_setup_impl, None,
         {"paper": "a4", "top_margin": 72.0, "bottom_margin": 72.0}, undo="Set page setup",
         check=lambda o: o["sections"][0]["paper"] == "a4"
         and o["sections"][0]["margins"]["top"] == 72 and "warnings" not in o)
    step("vertical text keeps the page upright", page._set_page_setup_impl, None,
         {"text_direction": "vertical"}, undo="Set page setup",
         check=lambda o: o["sections"][0]["text_direction"] == "vertical"
         and o["sections"][0]["orientation"] == "portrait" and "warnings" not in o)
    step("back to horizontal", page._set_page_setup_impl, None,
         {"text_direction": "horizontal"}, undo="Set page setup",
         check=lambda o: o["sections"][0]["text_direction"] == "horizontal"
         and o["sections"][0]["orientation"] == "portrait")
    step("no table floats after the change of direction", _tables_float,
         check=lambda o: o["float"] == [False] * o["tables"] and o["tables"] >= 2)
    step("two columns, and back to one", page._set_page_setup_impl, None, {"columns": 2},
         undo="Set page setup", check=lambda o: o["sections"][0]["columns"] == 2)
    step("one column", page._set_page_setup_impl, None, {"columns": 1}, undo="Set page setup",
         check=lambda o: o["sections"][0]["columns"] == 1)
    ruby = step("a paragraph for ruby", text._insert_paragraphs_impl,
                [{"text": "漢字と日本語の文章です。", "style": "Normal"}], None, None,
                undo="Insert paragraphs", check=lambda o: "error" not in o)
    if "error" not in ruby:
        at = ruby["inserted"][0]["index"]
        step("ruby on two words", page._add_ruby_impl, at,
             [{"text": "漢字", "ruby": "かんじ"}, {"text": "文章", "ruby": "ぶんしょう"}], "center", None,
             undo="Add ruby",
             check=lambda o: o["text"] == "漢字と日本語の文章です。"
             and [r["ruby"] for r in o["ruby"]] == ["かんじ", "ぶんしょう"])
        step("ruby next to existing ruby", page._add_ruby_impl, at,
             [{"text": "日本語", "ruby": "にほんご"}], "center", 5, undo="Add ruby",
             check=lambda o: len(o["ruby"]) == 3 and o["text"] == "漢字と日本語の文章です。")
        step("ruby can be changed", page._add_ruby_impl, at,
             [{"text": "漢字", "ruby": "カンジ"}], "center", None, undo="Add ruby",
             check=lambda o: o["text"] == "漢字と日本語の文章です。" and len(o["ruby"]) == 3
             and o["ruby"][0]["ruby"] == "カンジ")
        step("a paragraph with ruby can be rewritten", text._set_paragraph_text_impl, at,
             "Rewritten after ruby.", undo="Rewrite",
             check=lambda o: o["paragraph"]["text"] == "Rewritten after ruby.")
        step("text that is not there changes nothing", page._add_ruby_impl, at,
             [{"text": "ない", "ruby": "x"}], "center", None, undo="Add ruby",
             check=lambda o: "Nothing was changed" in o.get("error", ""))


def _tables_float():
    doc = backend.word.document()
    if backend.IS_MACOS:
        from appscript import k

        n = int(doc.count(each=k.table))
        return {"tables": n,
                "float": [bool(doc.tables[i].row_options.wrap_around_text.get())
                          for i in range(1, n + 1)]}
    n = doc.Tables.Count
    return {"tables": n, "float": [bool(doc.Tables.Item(i).Rows.WrapAroundText)
                                   for i in range(1, n + 1)]}


_common.MAC_IMPLS[_tables_float.__name__] = _tables_float


def _active_document():
    return {"name": backend.word.get_app().active_document.name.get()}


_common.MAC_IMPLS[_active_document.__name__] = _active_document  # a Mac-only check


def run_toc_empty_steps() -> None:
    """A table of contents of a document without headings says it lists none."""
    other = step("a document without headings", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        step("body text only", text._insert_paragraphs_impl,
             [{"text": "Body.", "style": "Normal"}, {"text": "More body.", "style": "Normal"}],
             None, None)
        for hyperlinks, page_numbers in ((True, True), (False, False)):
            step(f"a table of no headings warns (hyperlinks {hyperlinks}, page numbers {page_numbers})",
                 fields._insert_toc_impl, 0, None, 1, 3, hyperlinks, page_numbers, None, None,
                 undo="Insert table of contents",
                 check=lambda o: o.get("entries") == 0 and "lists no headings" in o["warnings"][0])
        made = step("a Normal paragraph given outline level 2", text._insert_paragraphs_impl,
                    [{"text": "Outlined body", "style": "Normal"}], None, None)
        if "error" not in made:
            at = made["inserted"][0]["index"]
            step("its outline level", formatting._set_paragraph_format_impl, at, None,
                 {"outline_level": "2"})
            step("a table without hyperlinks or page numbers lists it, without a warning",
                 fields._insert_toc_impl, None, None, 1, 3, False, False, None, None,
                 undo="Insert table of contents",
                 check=lambda o: o.get("entries") == 1 and "warnings" not in o
                 and o["first_entries"][0].startswith("Outlined body"))
            step("back to body text", formatting._set_paragraph_format_impl, at, None,
                 {"outline_level": "body_text"})
        step("a heading", text._insert_paragraphs_impl, [{"text": "Chapter", "style": "Heading 1"}],
             None, None)
        for hyperlinks, page_numbers in ((True, True), (False, False)):
            step(f"a table of one heading lists it (hyperlinks {hyperlinks}, page numbers "
                 f"{page_numbers})", fields._insert_toc_impl, None, None, 1, 3, hyperlinks,
                 page_numbers, None, None, undo="Insert table of contents",
                 check=lambda o: o.get("entries") == 1 and "warnings" not in o
                 and o["first_entries"][0].startswith("Chapter"))
        step("close the document without headings", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_table_more_steps() -> None:
    """Borders one side at a time, sorting and splitting a cell, in a document
    that is not the active one."""
    other = step("a document for borders and sorting", documents._create_document_impl, None,
                 None)
    if "error" in other:
        return
    front = step("another document in front", documents._create_document_impl, None, None)
    token = call_document.set(other["full_name"])
    try:
        made = step("a paragraph before the table", text._insert_paragraphs_impl,
                    [{"text": "Prices", "style": "Normal"}], None, None)
        if "error" in made:
            return
        t = step("a table with a heading row", tables._insert_table_impl,
                 [["Item", "Qty"], ["Pear", "10"], ["Apple", "3"], ["Fig", "25"], ["日本", "7"]],
                 1, None, 1, None, None, None, None, None, None, undo="Insert table")
        if "error" in t:
            return
        n = t["table"]
        step("a double rule under the heading row", tables._format_cells_impl, n, 1, 1, 1, None,
             None, None, None, None, None, None, None,
             {"bottom": {"style": "double", "width": 1.5, "color": "#1F4E79"}},
             undo="Format table cells",
             check=lambda o: "warnings" not in o
             and o["first_cell_reads"]["borders"]["bottom"] == {
                 "style": "double", "width": 1.5, "color": "#1F4E79"})
        step("no lines between the body rows, a box around them", tables._format_cells_impl, n, 2,
             None, 1, None, None, None, None, None, None, None, None,
             {"inside_horizontal": {"style": "none"}, "left": {"style": "single", "width": 0.5},
              "right": {"style": "single", "width": 0.5},
              "bottom": {"style": "single", "width": 0.5}},
             undo="Format table cells",
             check=lambda o: "warnings" not in o and o["cells"] == 8
             and "bottom" not in o["first_cell_reads"]["borders"]
             and o["first_cell_reads"]["borders"]["left"]["width"] == 0.5)
        step("sorted by quantity, largest first, the heading row kept", tables._sort_table_impl, n,
             [{"column": 2, "order": "descending", "kind": "number"}], None, undo="Sort table",
             check=lambda o: o["header_kept"] is True
             and [r[0] for r in o["cells"]] == ["Item", "Fig", "Pear", "日本", "Apple"])
        step("sorted by name", tables._sort_table_impl, n,
             [{"column": 1, "order": "ascending", "kind": "text"}], True, undo="Sort table",
             check=lambda o: o["cells"][0] == ["Item", "Qty"]
             and [r[0] for r in o["cells"]][1:4] == ["Apple", "Fig", "Pear"])
        step("a column past the last is refused", tables._sort_table_impl, n,
             [{"column": 5, "order": "ascending", "kind": "text"}], None,
             check=lambda o: "There is no column 5" in o.get("error", ""))
        step("a cell split in two", tables._split_cell_impl, n, 2, 2, 1, 2,
             undo="Split table cell",
             check=lambda o: len(o["cells"][1]) == 3 and len(o["cells"][2]) == 2)
        step("a cell that is not there is refused", tables._split_cell_impl, n, 9, 1, 1, 2,
             check=lambda o: "There is no cell at row 9" in o.get("error", ""))
        step("and nothing was split", tables._get_table_impl, n, 1,
             check=lambda o: [len(r) for r in o["cells"]] == [2, 3, 2, 2, 2])
        step("bold across the uneven rows skips what is not there", tables._format_cells_impl, n,
             1, None, 3, 3, None, True, None, None, None, None, None, None,
             undo="Format table cells",
             check=lambda o: o["cells"] == 1 and "no cell of their own" in o["warnings"][0])
        if backend.IS_MACOS and "error" not in front:
            step("the other document is still the active one", _active_document,
                 check=lambda o: o["name"] == front["name"])
        step("close the document for borders and sorting", documents._close_document_impl, False)
    finally:
        call_document.reset(token)
    if "error" not in front:
        token = call_document.set(front["full_name"])
        try:
            step("close the document in front", documents._close_document_impl, False)
        finally:
            call_document.reset(token)


def run_style_numbering_steps() -> None:
    """A style's numbering: read it, join another style's at a level, take it off."""
    other = step("a document for numbered styles", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("headings at three levels", text._insert_paragraphs_impl,
                    [{"text": "Intro", "style": "Heading 1"}, {"text": "Part", "style": "Heading 2"},
                     {"text": "Deep", "style": "Heading 3"}, {"text": "Body.", "style": "Normal"},
                     {"text": "Next", "style": "Heading 1"}], None, None)
        if "error" in made:
            return
        step("Heading 1 and 2 numbered", lists._apply_list_impl, 1, 1,
             [{"level": 1, "number_style": "arabic", "number_format": "%1.",
               "linked_style": "Heading 1"},
              {"level": 2, "number_style": "arabic", "number_format": "%1.%2",
               "linked_style": "Heading 2"},
              {"level": 3, "number_style": "arabic", "number_format": "%1.%2.%3"}], None, False,
             undo="Apply list")
        if backend.IS_MACOS and not _bridge_usable():
            record("the bridge loads", False, {"vba_bridge": "off"})
            return
        step("Heading 1's numbering reads back", formatting._get_style_impl, "Heading 1",
             check=lambda o: o["style"]["numbering"]["level"] == 1
             and o["style"]["numbering"]["number_format"] == "%1."
             and len(o["style"]["numbering"]["linked_styles"]) == 2)
        step("Heading 3 has none yet", formatting._get_style_impl, "Heading 3",
             check=lambda o: o["style"].get("numbering") is None)
        step("Heading 3 joins Heading 1's numbering at level 3", formatting._set_style_impl,
             "Heading 3", None, None, None, None, None, None, None, None, None,
             {"like": "Heading 1", "level": 3}, undo="Define style",
             check=lambda o: "warnings" not in o and o["style"]["numbering"]["level"] == 3
             and o["style"]["numbering"]["number_format"] == "%1.%2.%3"
             and len(o["style"]["numbering"]["linked_styles"]) == 3)
        step("its paragraph is numbered 1.1.1", lists._get_list_impl, 3,
             check=lambda o: o["paragraph"]["list_string"] == "1.1.1")
        step("its numbering taken off", formatting._set_style_impl, "Heading 3", None, None, None,
             None, None, None, None, None, None, "none", undo="Define style",
             check=lambda o: "warnings" not in o and o["style"].get("numbering") is None)
        step("and the paragraph with it", lists._get_list_impl, 3,
             check=lambda o: o["paragraph"]["list"] == "none")
        step("the headings around it keep theirs", lists._get_list_impl, 5,
             check=lambda o: o["paragraph"]["list_string"] == "2.")
        step("joining a style that has no numbering is refused", formatting._set_style_impl,
             "Heading 3", None, None, None, None, None, None, None, None, None,
             {"like": "Body Text", "level": 2},
             check=lambda o: "has no numbering to join" in o.get("error", ""))
        step("close the document for numbered styles", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_style_language_steps() -> None:
    """A style's language: set it, turn checking off and on again."""
    other = step("a document for a style's language", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("a quote to set the language of", text._insert_paragraphs_impl,
                    [{"text": "Colour and behaviour.", "style": "Normal"},
                     {"text": "A quote in British English.", "style": "Quote"}], None, None)
        if "error" in made:
            return
        step("Quote's language reads", formatting._get_style_impl, "Quote",
             check=lambda o: "language" in o["style"] and "east_asian_language" in o["style"])
        step("Quote in British English, its East Asian text in Japanese", formatting._set_style_impl,
             "Quote", None, None, None, None, None, None, None, None, None, None, "english_uk",
             "japanese", undo="Define style",
             check=lambda o: "warnings" not in o
             and (o["style"]["language"], o["style"]["east_asian_language"]) == ("english_uk",
                                                                                 "japanese"))
        step("checking off for Quote", formatting._set_style_impl, "Quote", None, None, None, None,
             None, None, None, None, None, None, "no_proofing", None, undo="Define style",
             check=lambda o: "warnings" not in o and o["style"]["language"] == "no_proofing")
        step("and on again, in American English", formatting._set_style_impl, "Quote", None, None,
             None, None, None, None, None, None, None, None, "english_us", None, undo="Define style",
             check=lambda o: "warnings" not in o and o["style"]["language"] == "english_us")
        step("a character style takes a language too", formatting._set_style_impl, "Strong",
             None, None, None, None, None, None, None, None, None, None, "english_uk", None,
             undo="Define style", check=lambda o: o["style"].get("language") == "english_uk")
        step("close the document for a style's language", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_list_of_figures_steps() -> None:
    """Lists of figures and of tables, built from captions, and brought up to date."""
    other = step("a document for lists of figures", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("paragraphs to caption", text._insert_paragraphs_impl,
                    [{"text": "Lists", "style": "Heading 1"}, {"text": "A chart.", "style": "Normal"},
                     {"text": "A photo.", "style": "Normal"}, {"text": "Some data.", "style": "Normal"}],
                    None, None)
        if "error" in made:
            return
        step("a figure caption", references._insert_caption_impl, "Sales by year", "Figure", ": ",
             None, None, 2, None, undo="Insert caption", check=lambda o: o.get("number") == "1")
        step("a second figure caption", references._insert_caption_impl, "The team", "Figure",
             ": ", None, None, 4, None, undo="Insert caption", check=lambda o: o.get("number") == "2")
        step("a table caption", references._insert_caption_impl, "Results", "Table", ": ", None,
             None, 6, None, undo="Insert caption", check=lambda o: o.get("number") == "1")
        step("a list of figures after the heading", fields._insert_list_of_figures_impl, "Figure", 1,
             None, True, True, undo="Insert list of figures",
             check=lambda o: o.get("entries") == 2 and "warnings" not in o
             and "Sales by year" in o["first_entries"][0] and '\\c "Figure"' in o["code"])
        step("a list of tables before the first caption", fields._insert_list_of_figures_impl,
             "Table", None, 3, False, True, undo="Insert list of figures",
             check=lambda o: o.get("entries") == 1 and "Results" in o["first_entries"][0])
        step("a list of a label no caption has says so", fields._insert_list_of_figures_impl,
             "Chart", None, None, True, True, undo="Insert list of figures",
             check=lambda o: o.get("entries") == 0 and "no caption is labeled 'Chart'" in o["warnings"][0])
        count = json.loads(_common.run(text._get_document_info_impl))["paragraphs"]
        step("a third figure caption", references._insert_caption_impl, "Later", "Figure", ": ",
             None, None, count, None, undo="Insert caption",
             check=lambda o: o.get("number") == "3")
        # The list of figures starts in paragraph 2, after the heading.
        step("only the paragraphs of the list of figures brought up to date",
             fields._update_fields_impl, "tables_of_contents", 1, 3, undo="Update fields",
             check=lambda o: o.get("updated", 0) >= 1)
        step("and it holds the third", text._find_replace_impl, "Later", None, True,
             False, False, check=lambda o: o.get("matches", 0) >= 2)
        step("a fourth figure caption", references._insert_caption_impl, "Latest", "Figure", ": ",
             None, None, json.loads(_common.run(text._get_document_info_impl))["paragraphs"], None,
             undo="Insert caption", check=lambda o: o.get("number") == "4")
        step("every field of paragraphs 1 to 3 brought up to date", fields._update_fields_impl,
             "all", 1, 3, undo="Update fields", check=lambda o: o.get("updated", 0) >= 1)
        step("and the list holds the fourth", text._find_replace_impl, "Latest", None, True,
             False, False, check=lambda o: o.get("matches", 0) >= 2)
        step("the lists brought up to date", fields._update_fields_impl, "tables_of_contents", None,
             None, undo="Update fields", check=lambda o: o.get("updated", 0) >= 2)
        step("the list of figures holds the third", text._find_replace_impl, "Later", None, True,
             False, False, check=lambda o: o.get("matches", 0) >= 2)
        step("close the document for lists of figures", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_equation_edit_steps() -> None:
    """Changing an equation in place: its number and its neighbours' stay."""
    other = step("a document for changing equations", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("a paragraph before them", text._insert_paragraphs_impl,
                    [{"text": "Equations", "style": "Heading 1"}], None, None)
        if "error" in made:
            return
        first = step("equation (1)", equations._insert_equation_impl, "E=mc^2", "latex", True,
                     "Equation", 1, None, undo="Insert equation",
                     check=lambda o: o.get("number") == "1")
        step("equation (2)", equations._insert_equation_impl, "a^2+b^2=c^2", "latex", True,
             "Equation", 2, None, undo="Insert equation", check=lambda o: o.get("number") == "2")
        step("an equation with no number", equations._insert_equation_impl, "x+y", "latex",
             False, "Equation", 3, None, undo="Insert equation")
        if "error" in first:
            return
        step("equation (1) changed", equations._set_equation_impl, 2,
             "\\frac{a}{b}=\\sqrt{c}", "latex", undo="Change equation",
             check=lambda o: o.get("number") == "1" and "warnings" not in o
             and o["word_reads_it_as"].startswith("█(") and o["word_reads_it_as"].endswith("#(1) )")
             and "√" in o["word_reads_it_as"])
        step("the numbers stay (1) and (2)", equations._list_equations_impl,
             check=lambda o: [e.get("number") for e in o["equations"]][:2] == ["1", "2"])
        step("and it reads back as changed", equations._get_equation_impl, 2,
             check=lambda o: "√" in o["unicodemath"] and "mc" not in o["unicodemath"])
        step("the one with no number changed", equations._set_equation_impl, 4, "x-y", "unicodemath",
             undo="Change equation",
             check=lambda o: "number" not in o and o["word_reads_it_as"] == "𝑥−𝑦")
        step("a picture of the page with the changed equation", screen._get_page_image_impl, 1,
             None, check=lambda o: o.get("page") == 1)
        step("a paragraph with no equation is refused", equations._set_equation_impl, 1, "a",
             "unicodemath", check=lambda o: "holds no equation" in o.get("error", ""))
        step("close the document for changing equations", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_equation_reference_steps() -> None:
    """References to numbered equations, as text, and text after a last equation."""
    other = step("a document for equation references", documents._create_document_impl, None,
                 None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("a paragraph to refer from", text._insert_paragraphs_impl,
                    [{"text": "By ", "style": "Normal"}], None, None)
        if "error" in made:
            return
        step("equation (1)", equations._insert_equation_impl, "E=mc^2", "latex", True, "Equation",
             1, None, undo="Insert equation")
        step("equation (2), the last paragraph", equations._insert_equation_impl, "a^2+b^2=c^2",
             "latex", True, "Equation", 2, None, undo="Insert equation")
        step("text after the last equation stays text", text._insert_paragraphs_impl,
             [{"text": "Then text.", "style": None}], None, None, undo="Insert paragraphs",
             check=lambda o: o["inserted"][0]["text"] == "Then text.")
        step("and is not an equation", equations._list_equations_impl,
             check=lambda o: [e["index"] for e in o["equations"]] == [2, 3])
        step("a reference to (2) by its number", references._insert_cross_reference_impl, 1, 3,
             "number", "end", None, undo="Insert cross-reference",
             check=lambda o: o.get("result") == "2" and "CHARFORMAT" in o.get("code", ""))
        step("a reference to (1) as the equation shows it", references._insert_cross_reference_impl,
             1, 2, "label_and_number", "end", None, undo="Insert cross-reference",
             check=lambda o: o.get("result") == "(1)")
        step("the references are text, not equations", equations._list_equations_impl,
             check=lambda o: [e["index"] for e in o["equations"]] == [2, 3])
        step("the paragraph reads them", text._get_paragraphs_impl, 1, 1, False,
             check=lambda o: o["paragraphs"][0]["text"] == "By 2(1)")
        step("an equation above them", equations._insert_equation_impl, "z=0", "latex", True,
             "Equation", 1, None, undo="Insert equation", check=lambda o: o.get("number") == "1")
        step("the references brought up to date", fields._update_fields_impl, "all", None, None,
             undo="Update fields")
        step("they follow their equations", text._get_paragraphs_impl, 1, 1, False,
             check=lambda o: o["paragraphs"][0]["text"] == "By 3(2)")
        step("still no equation in the text", equations._list_equations_impl,
             check=lambda o: [e["index"] for e in o["equations"]] == [2, 3, 4])
        step("a picture of the page", screen._get_page_image_impl, 1, None,
             check=lambda o: o.get("page") == 1)
        step("close the document for equation references", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_group_steps() -> None:
    """Grouping shapes and ungrouping them."""
    other = step("a document for grouping", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("a paragraph for the shapes", text._insert_paragraphs_impl,
                    [{"text": "A diagram.", "style": "Normal"}], None, None)
        if "error" in made:
            return
        insert = shapes._insert_shape_impl
        # Not at 0: two shapes at the margin's edge group to a hair left of it,
        # which Word reads as its named position (wdShapeLeft, -999998), and a
        # named position cannot be moved by a number (measured on Windows).
        for name, kind, left in (("A", "rectangle", 30.0), ("B", "oval", 180.0), ("C", "rectangle", 330.0)):
            step(f"shape {name}", insert, kind, 1, 100.0, 50.0, {"name": name, "left": left, "top": 20.0},
                 undo="Insert shape", check=lambda o: "error" not in o)
        if backend.IS_MACOS and not _bridge_usable():
            record("the bridge loads", False, {"vba_bridge": "off"})
            return
        step("A and B grouped by name", shapes._group_shapes_impl, ["A", "B"], "Pair",
             undo="Group shapes",
             check=lambda o: o.get("kind") == "group" and o.get("name") == "Pair"
             and sorted(o.get("members", [])) == ["A", "B"])
        step("the group is one shape in the list, with its members", shapes._list_shapes_impl, 1, 50,
             check=lambda o: o["count"] == 2 and any(s.get("members") and sorted(s["members"]) == ["A", "B"]
                                                     for s in o["shapes"]))
        # A group's place reads within a point of its shapes' (the outline's width).
        step("the group moves as one", shapes._set_shape_impl, "Pair", {"dleft": 30.0},
             undo="Change shape",
             check=lambda o: isinstance(o.get("left"), float) and abs(o["left"] - 60.0) <= 1.0)
        step("a picture of the grouped shapes", screen._get_page_image_impl, 1, None,
             check=lambda o: o.get("page") == 1)
        step("a shape that is not a group is not ungrouped", shapes._ungroup_shape_impl, "C",
             check=lambda o: "not a group" in o.get("error", ""))
        step("the group ungrouped", shapes._ungroup_shape_impl, "Pair", undo="Ungroup shape",
             check=lambda o: sorted(o.get("shapes", [])) == ["A", "B"] and o.get("count") == 3)
        step("two shapes grouped by number", shapes._group_shapes_impl, [1, 2], None,
             undo="Group shapes", check=lambda o: o.get("kind") == "group" and len(o["members"]) == 2)
        step("and ungrouped", shapes._ungroup_shape_impl, 1, undo="Ungroup shape",
             check=lambda o: len(o.get("shapes", [])) == 2)
        step("close the document for grouping", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def _plain(math: str) -> str:
    """Word's math letters (𝐸, 𝑚) as plain ones, without spaces."""
    import unicodedata

    return unicodedata.normalize("NFKC", math).replace(" ", "")


def run_inline_equation_steps() -> None:
    """Equations among a paragraph's words."""
    other = step("a document for inline equations", documents._create_document_impl, None,
                 None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("a paragraph with a placeholder", text._insert_paragraphs_impl,
                    [{"text": "Energy follows, where X is the mass: ", "style": "Normal"}],
                    None, None)
        if "error" in made:
            return
        step("an equation at the end of the text", equations._insert_inline_equation_impl, 1,
             "E=mc^2", "latex", "end", None, undo="Insert equation",
             check=lambda o: o.get("inline") is True and o.get("nth") == 1
             and "warnings" not in o)
        step("an equation in place of the placeholder", equations._insert_inline_equation_impl,
             1, "m_0", "latex", "end", "X", undo="Insert equation",
             check=lambda o: o.get("inline") is True and o.get("nth") == 1)
        step("both listed in the paragraph, inline, in order", equations._list_equations_impl,
             check=lambda o: [(e["index"], e["nth"], e["display"]) for e in o["equations"]]
             == [(1, 1, False), (1, 2, False)])
        step("the words around them stay", text._get_paragraphs_impl, 1, 1, False,
             check=lambda o: o["paragraphs"][0]["text"].startswith("Energy follows, where ")
             and " is the mass: " in o["paragraphs"][0]["text"]
             and "X" not in o["paragraphs"][0]["text"])
        step("the second read on its own", equations._get_equation_impl, 1, 2,
             check=lambda o: o.get("inline") is True
             and _plain(o.get("unicodemath", "")) == "E=mc^2")
        step("the first changed", equations._set_equation_impl, 1, "m_1", "latex", 1,
             undo="Change equation", check=lambda o: o.get("inline") is True)
        step("it reads as changed", equations._get_equation_impl, 1, 1,
             check=lambda o: _plain(o.get("unicodemath", "")) == "m_1")
        step("and the second as it was", equations._get_equation_impl, 1, 2,
             check=lambda o: _plain(o.get("unicodemath", "")) == "E=mc^2")
        step("the words still there", text._get_paragraphs_impl, 1, 1, False,
             check=lambda o: o["paragraphs"][0]["text"].startswith("Energy follows, where ")
             and " is the mass: " in o["paragraphs"][0]["text"])
        step("an equation that is not there", equations._get_equation_impl, 1, 3,
             check=lambda o: "not 3" in o.get("error", ""))
        step("a display equation", equations._insert_equation_impl, "a^2+b^2=c^2", "latex",
             False, "Equation", None, None, undo="Insert equation")
        step("no inline equation in a display one", equations._insert_inline_equation_impl, 2,
             "x", "latex", "end", None,
             check=lambda o: "display equation" in o.get("error", ""))
        step("a picture of the page", screen._get_page_image_impl, 1, None,
             check=lambda o: o.get("page") == 1)
        step("close the document for inline equations", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_header_shape_section_steps() -> None:
    """Shapes in the headers of two sections, each answered with its own section."""
    other = step("a document of two sections", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        step("two paragraphs", text._insert_paragraphs_impl,
             [{"text": "One.", "style": "Normal"}, {"text": "Two.", "style": "Normal"}], None, None)
        step("a section break", page._insert_section_break_impl, 1, "next_page")
        step("section 1's header", page._set_header_footer_impl, "header", "First", "primary", 1,
             None, None)
        step("section 2's own header", page._set_header_footer_impl, "header", "Second", "primary",
             2, None, None)
        for n in (1, 2):
            step(f"a shape in section {n}'s header", shapes._insert_shape_impl, "oval", 1, 20.0,
                 20.0, {"name": f"S{n}", "header_footer": {"part": "header", "which": "primary",
                                                          "section": n}},
                 undo="Insert shape", check=lambda o, n=n: (o.get("in") or {}).get("section") == n)
        step("each listed with its section", shapes._list_shapes_impl, 1, 50,
             check=lambda o: {x["name"]: (x.get("in") or {}).get("section") for x in o["shapes"]}
             == {"S1": 1, "S2": 2})
        step("close the document of two sections", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_header_shape_steps() -> None:
    """Shapes in headers and footers."""
    other = step("a document for header shapes", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("a paragraph of body text", text._insert_paragraphs_impl,
                    [{"text": "Body text.", "style": "Normal"}], None, None)
        if "error" in made:
            return
        step("a header", page._set_header_footer_impl, "header", "Company", "primary", 1, None,
             None, undo="Set header or footer")
        step("a shape in the body", shapes._insert_shape_impl, "rectangle", 1, 80.0, 40.0,
             {"name": "Box", "left": 0.0, "top": 20.0}, undo="Insert shape",
             check=lambda o: o.get("number") == 1 and "in" not in o)
        step("a shape in the header", shapes._insert_shape_impl, "oval", 1, 60.0, 30.0,
             {"name": "Logo", "left": 380.0, "top": 0.0,
              "header_footer": {"part": "header", "which": "primary", "section": 1}},
             undo="Insert shape",
             check=lambda o: o.get("in") == {"part": "header", "which": "primary", "section": 1}
             and o.get("name") == "Logo" and o.get("index") == 1)
        step("a line in the footer", shapes._insert_line_impl, 1, 0.0, 0.0, 300.0, 0.0,
             {"name": "Rule", "header_footer": {"part": "footer", "which": "primary",
                                                "section": 1}},
             undo="Insert line",
             check=lambda o: (o.get("in") or {}).get("part") == "footer")
        step("all three listed, the body's first", shapes._list_shapes_impl, 1, 50,
             check=lambda o: [(x["name"], (x.get("in") or {}).get("part")) for x in o["shapes"]]
             == [("Box", None), ("Logo", "header"), ("Rule", "footer")])
        step("the header's shape moved", shapes._set_shape_impl, "Logo", {"dleft": 20.0},
             undo="Change shape", check=lambda o: o.get("left") == 400.0 and "in" in o)
        step("the header's shape by its number", shapes._set_shape_impl, 2, {"fill": "#C00000"},
             undo="Change shape", check=lambda o: o.get("name") == "Logo"
             and o.get("fill") == "#C00000")
        step("a header paragraph that is not there", shapes._insert_shape_impl, "oval", 5, 20.0,
             20.0, {"header_footer": {"part": "header", "which": "primary", "section": 1}},
             check=lambda o: "not 5" in o.get("error", ""))
        step("a first-page header the section does not have", shapes._insert_shape_impl, "oval",
             1, 20.0, 20.0, {"header_footer": {"part": "header", "which": "first", "section": 1}},
             check=lambda o: "word_set_header_footer" in o.get("error", ""))
        step("a header's shape is not grouped with the body's", shapes._group_shapes_impl,
             ["Box", "Logo"], None, check=lambda o: "grouping is for shapes in the body"
             in o.get("error", ""))
        step("a picture of the page", screen._get_page_image_impl, 1, None,
             check=lambda o: o.get("page") == 1)
        step("the header's shape deleted", shapes._delete_shape_impl, "Logo",
             undo="Delete shape", check=lambda o: o.get("left") == 2)
        step("two left", shapes._list_shapes_impl, 1, 50,
             check=lambda o: [x["name"] for x in o["shapes"]] == ["Box", "Rule"])
        picture = Path(tempfile.mkdtemp()) / "live-header-picture.png"
        picture.write_bytes(screen.png(60, 30, [b"\x40\x80\xc0" * 60] * 30))
        in_header = {"part": "header", "which": "primary", "section": 1}
        step("a floating picture in the header (on the Mac through the bridge)",
             shapes._insert_floating_picture_impl, str(picture), 1, 40.0, None,
             {"name": "Mark", "left": 200.0, "top": 0.0, "alt_text": "Mark",
              "header_footer": in_header},
             undo="Insert floating picture",
             check=lambda o: o.get("kind") == "picture" and o.get("in") == in_header
             and o.get("width") == 40.0 and o.get("height") == 20.0
             and o.get("left") == 200.0 and o.get("alt_text") == "Mark")
        step("a picture of the header with it", screen._get_page_image_impl, 1, None,
             check=lambda o: o.get("page") == 1)
        step("close the document for header shapes", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_chapter_number_steps() -> None:
    """Captions and equations numbered with their chapter: Figure 2.1, (2.1)."""
    other = step("a document for chapter numbers", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    chapter = {"level": 1, "separator": "."}
    try:
        made = step("two chapters", text._insert_paragraphs_impl,
                    [{"text": "Intro", "style": "Heading 1"}, {"text": "See the chart.", "style": "Normal"},
                     {"text": "Method", "style": "Heading 1"}, {"text": "Two charts.", "style": "Normal"}],
                    None, None)
        if "error" in made:
            return
        step("the chapters numbered", lists._apply_list_impl, 1, 1,
             [{"level": 1, "number_style": "arabic", "number_format": "%1",
               "linked_style": "Heading 1"}], None, False, undo="Apply list",
             check=lambda o: o["paragraphs"][0]["list_string"] == "1")
        step("a caption in chapter 1", references._insert_caption_impl, "Sales", "Figure", ": ",
             None, None, 2, None, chapter, undo="Insert caption",
             check=lambda o: o.get("number") == "1.1" and "warnings" not in o
             and references.no_marks(o.get("text")) == "Figure 1.1: Sales")
        # 1 Intro, 2 text, 3 Figure 1.1, 4 Method, 5 text
        step("a caption in chapter 2 counts from 1", references._insert_caption_impl, "Costs",
             "Figure", ": ", None, None, 5, None, chapter, undo="Insert caption",
             check=lambda o: o.get("number") == "2.1")
        step("and the next one in it", references._insert_caption_impl, "Profit", "Figure", ": ",
             None, None, 6, None, chapter, undo="Insert caption",
             check=lambda o: o.get("number") == "2.2" and references.no_marks(o.get("text")) == "Figure 2.2: Profit")
        step("the captions listed with their chapters", references._list_captions_impl,
             check=lambda o: [c["number"] for c in o["captions"]] == ["1.1", "2.1", "2.2"])
        step("a reference to Figure 2.2", references._insert_cross_reference_impl, 5, 7,
             "label_and_number", "end", None, undo="Insert cross-reference",
             check=lambda o: references.no_marks(o.get("result")) == "Figure 2.2")
        step("and to its number", references._insert_cross_reference_impl, 5, 7, "number", "end",
             None, undo="Insert cross-reference", check=lambda o: references.no_marks(o.get("result")) == "2.2")
        step("a numbered equation in chapter 2", equations._insert_equation_impl, "E=mc^2",
             "latex", True, "Equation", 7, None, chapter, undo="Insert equation",
             check=lambda o: o.get("number") == "2.1" and "warnings" not in o)
        step("the equation listed with its chapter", equations._list_equations_impl,
             check=lambda o: [e.get("number") for e in o["equations"]] == ["2.1"])
        step("the equation changed, its number with the chapter kept", equations._set_equation_impl,
             8, "E=m c^2", "latex", undo="Change equation",
             check=lambda o: o.get("number") == "2.1" and "warnings" not in o)
        step("and listed as before", equations._list_equations_impl,
             check=lambda o: [e.get("number") for e in o["equations"]] == ["2.1"])
        step("a reference to (2.1)", references._insert_cross_reference_impl, 5, 8,
             "label_and_number", "end", None, undo="Insert cross-reference",
             check=lambda o: references.no_marks(o.get("result")) == "(2.1)")
        step("the referring paragraph reads them", text._get_paragraphs_impl, 5, 5, False,
             check=lambda o: references.no_marks(o["paragraphs"][0]["text"]) == "Two charts.Figure 2.22.2(2.1)")
        step("chapters by a heading level the document does not have warn",
             references._insert_caption_impl, "Cover", "Table", ": ", None, None, 8, None,
             {"level": 2, "separator": "-"}, undo="Insert caption",
             check=lambda o: "numbered Heading 2" in " ".join(o.get("warnings", [])))
        step("a picture of the page", screen._get_page_image_impl, 1, None,
             check=lambda o: o.get("page") == 1)
        step("close the document for chapter numbers", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_move_anchor_steps() -> None:
    """Shapes moved to another paragraph: anchored there, with their place and look."""
    other = step("a document for moving anchors", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        words = ["One.", "Two.", "Three.", "Four."]
        made = step("four paragraphs", text._insert_paragraphs_impl,
                    [{"text": t, "style": "Normal"} for t in words], None, None)
        if "error" in made:
            return
        step("A in paragraph 1", shapes._insert_shape_impl, "oval", 1, 60.0, 30.0,
             {"name": "A", "left": 100.0, "top": 0.0, "fill": "#C00000"}, undo="Insert shape")
        step("B in paragraph 1 too", shapes._insert_shape_impl, "rectangle", 1, 60.0, 30.0,
             {"name": "B", "left": 200.0, "top": 0.0}, undo="Insert shape")
        step("a text box T in paragraph 2", shapes._insert_text_box_impl, 2, 120.0, 30.0,
             {"name": "T", "left": 300.0, "top": 0.0, "text": "Note"}, undo="Insert text box")
        where = lambda o: {x["name"]: x["index"] for x in o["shapes"]}  # noqa: E731
        step("A moved to paragraph 3, as it was", shapes._set_shape_impl, "A", {"anchor_to": 3},
             undo="Change shape",
             check=lambda o: (o.get("name"), o.get("index"), o.get("left"), o.get("fill"))
             == ("A", 3, 100.0, "#C00000"))
        step("B stays in paragraph 1", shapes._list_shapes_impl, 1, 50,
             check=lambda o: where(o) == {"A": 3, "B": 1, "T": 2} and o["count"] == 3)
        step("B moved to paragraph 4 and filled in one call", shapes._set_shape_impl, "B",
             {"anchor_to": 4, "fill": "#00A000"}, undo="Change shape",
             check=lambda o: (o.get("index"), o.get("fill")) == (4, "#00A000"))
        step("T moved back to paragraph 1, with its text", shapes._set_shape_impl, "T",
             {"anchor_to": 1}, undo="Change shape",
             check=lambda o: o.get("index") == 1 and o.get("text") == "Note")
        step("to the paragraph it is in already", shapes._set_shape_impl, "T", {"anchor_to": 1},
             undo="Change shape", check=lambda o: o.get("index") == 1)
        step("three shapes, each where it was sent", shapes._list_shapes_impl, 1, 50,
             check=lambda o: where(o) == {"T": 1, "A": 3, "B": 4} and o["count"] == 3)
        step("the text is as it was", text._get_paragraphs_impl, 1, 4, False,
             check=lambda o: [p["text"] for p in o["paragraphs"]] == words)
        step("a paragraph put first", text._insert_paragraphs_impl,
             [{"text": "Zero.", "style": "Normal"}], None, 1, undo="Insert paragraphs")
        step("the shapes go with their paragraphs", shapes._list_shapes_impl, 1, 50,
             check=lambda o: where(o) == {"T": 2, "A": 4, "B": 5})
        step("a picture of the page", screen._get_page_image_impl, 1, None,
             check=lambda o: o.get("page") == 1)
        step("a header", page._set_header_footer_impl, "header", "Head", "primary", 1, None,
             None, undo="Set header or footer")
        step("a shape in the header", shapes._insert_shape_impl, "oval", 1, 20.0, 20.0,
             {"name": "H", "header_footer": {"part": "header", "which": "primary", "section": 1}},
             undo="Insert shape")
        step("is not moved into the body", shapes._set_shape_impl, "H", {"anchor_to": 1},
             check=lambda o: "moves a shape of the body" in o.get("error", ""))
        step("close the document for moving anchors", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_content_control_steps() -> None:
    """Content controls: inserted, read, changed, locked and deleted."""
    from ms_word_mcp.tools import content_controls as cc

    other = step("a document for content controls", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    long_tag = "ADDIN_DATA_" + "QUJDRA==" * 2500
    try:
        made = step("two paragraphs", text._insert_paragraphs_impl,
                    [{"text": "Dear reader, the date is here.", "style": "Normal"},
                     {"text": "שלום עולם", "style": "Normal"}], None, None)
        if "error" in made:
            return
        step("a control right after a word, with a tag and a title",
             cc._insert_content_control_impl, 1, "21 November", "plain_text", "date-field",
             "Date", False, False, "the date is", None, "end", None, undo="Insert content control",
             check=lambda o: (o.get("text"), o.get("tag"), o.get("title"), o.get("type"))
             == ("21 November", "date-field", "Date", "plain_text"))
        step("the paragraph reads with it", text._get_paragraphs_impl, 1, 1, False,
             check=lambda o: o["paragraphs"][0]["text"] == "Dear reader, the date is21 November here.")
        step("a control with a 20,000-character tag", cc._insert_content_control_impl, 1, "[1]",
             "rich_text", long_tag, "", False, False, "reader", None, "end", None,
             undo="Insert content control", check=lambda o: o.get("tag_length") == len(long_tag))
        step("a control with a Hebrew tag and text", cc._insert_content_control_impl, 2, "טקסט",
             "rich_text", "תג-עברי", "כותרת", False, False, None, None, "end", None,
             undo="Insert content control",
             check=lambda o: (o.get("tag"), o.get("title"), o.get("text")) == ("תג-עברי", "כותרת", "טקסט"))
        step("three listed in order, the long tag whole on request",
             cc._list_content_controls_impl, None, 1, 50, True,
             check=lambda o: o["count"] == 3 and o["controls"][0]["tag"] == long_tag
             and [c["index"] for c in o["controls"]] == [1, 1, 2])
        step("only those of a tag prefix", cc._list_content_controls_impl, "date-", 1, 50, False,
             check=lambda o: o["count"] == 1 and o["controls"][0]["text"] == "21 November")
        step("its text changed", cc._set_content_control_impl, 1, "date-", "22 November", None,
             None, None, None, undo="Change content control",
             check=lambda o: o.get("text") == "22 November" and o.get("tag") == "date-field")
        step("its contents locked", cc._set_content_control_impl, 1, "date-", None, None, None,
             True, True, undo="Change content control",
             check=lambda o: o.get("lock_contents") is True and o.get("lock_control") is True)
        step("a locked control takes a new text and stays locked", cc._set_content_control_impl,
             1, "date-", "23 November", None, None, None, None, undo="Change content control",
             check=lambda o: o.get("text") == "23 November" and o.get("lock_contents") is True)
        step("a control that is not there", cc._set_content_control_impl, 9, None, "x", None,
             None, None, None, check=lambda o: "There is no content control 9" in o.get("error", ""))
        step("a picture of the page", screen._get_page_image_impl, 1, None,
             check=lambda o: o.get("page") == 1)
        step("the locked one deleted, its text kept", cc._delete_content_control_impl, 1, "date-",
             True, undo="Delete content control",
             check=lambda o: o.get("left") == 2 and o.get("kept_text") == "23 November")
        step("the Hebrew one deleted with its text", cc._delete_content_control_impl, 2, None,
             False, undo="Delete content control", check=lambda o: o.get("left") == 1)
        step("the text reads as it should", text._get_paragraphs_impl, 1, 2, False,
             check=lambda o: [p["text"] for p in o["paragraphs"]]
             == ["Dear reader[1], the date is23 November here.", "שלום עולם"])
        step("a third paragraph, a part of it bold", text._insert_paragraphs_impl,
             [{"text": "Keep this bold part as it is.", "style": "Normal"}], None, None)
        step("the part made bold", formatting._format_text_impl, 3, None, "bold part",
             {"bold": True}, undo="Format text")
        made = step("a control around text already there", cc._insert_content_control_impl, 3, "",
                    "rich_text", "wrapped", "", False, False, None, None, "end", "bold part",
                    undo="Insert content control",
                    check=lambda o: (o.get("text"), o.get("tag")) == ("bold part", "wrapped"))
        if "error" not in made:
            step("its text kept its formatting", cc._list_content_controls_impl, "wrapped", 1, 5,
                 False, check=lambda o: o["count"] == 1
                 and _bold(cc.controls("wrapped")[0]["start"], cc.controls("wrapped")[0]["end"]))
        step("the paragraph reads as before", text._get_paragraphs_impl, 3, 3, False,
             check=lambda o: o["paragraphs"][0]["text"] == "Keep this bold part as it is.")
        step("close the document for content controls", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def _bold(start: int, end: int) -> bool:
    """Whether the text from start to end is bold, read from Word."""
    doc = backend.word.document()
    if backend.IS_MACOS:
        return bool(doc.create_range(start=start, end_=end).font_object.bold.get())
    return bool(doc.Range(start, end).Font.Bold)


def run_unlink_field_steps() -> None:
    """Fields turned into their text, chosen by type or by what their code holds."""
    other = step("a document for fields to unlink", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("three paragraphs", text._insert_paragraphs_impl,
                    [{"text": "First: ", "style": "Normal"}, {"text": "Second: ", "style": "Normal"},
                     {"text": "Page ", "style": "Normal"}], None, None)
        if "error" in made:
            return
        for index, code in ((1, 'QUOTE "Alpha"'), (2, 'QUOTE "Beta"'), (3, "PAGE")):
            step(f"a {code.split()[0]} field in paragraph {index}", fields._insert_field_impl, index,
                 code, "end", None, undo="Insert field")
        step("the QUOTE fields made text, the PAGE field kept", fields._unlink_fields_impl, "quote",
             None, True, undo="Unlink fields",
             check=lambda o: o.get("unlinked") == 2
             and [(f["index"], f["text"]) for f in o["fields"]] == [(1, "Alpha"), (2, "Beta")])
        step("one field left", fields._list_fields_impl, None, None,
             check=lambda o: [f["kind"] for f in o["fields"]] == ["PAGE"])
        step("the text is as it was", text._get_paragraphs_impl, 1, 3, False,
             check=lambda o: [p["text"] for p in o["paragraphs"]] == ["First: Alpha", "Second: Beta", "Page 1"])
        step("by what the code holds", fields._unlink_fields_impl, None, "PAGE", True,
             undo="Unlink fields", check=lambda o: o.get("unlinked") == 1)
        step("none left to unlink is said", fields._unlink_fields_impl, "QUOTE", None, True,
             check=lambda o: "No field" in o.get("error", ""))
        step("close the document for fields to unlink", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def _note_field_add(at, code, text_, spans=()):
    return {"success": True, **fields.note_field_add(at, code, text_, list(spans))}


def _field_set(story, begin, code, text_, spans=()):
    return {"success": True, **fields.field_set(story, begin, code, text_, list(spans))}


def _fields_holding(has):
    return {"success": True, "fields": fields.field_list(has)}


for _impl in (_note_field_add, _field_set, _fields_holding):  # one body for both platforms
    _common.mac_impl(_impl)(_impl)
del _impl


def _footnote_runs(path: str) -> list[tuple[str, bool]]:
    """(text, italic) of each run in the saved file's footnotes, in order."""
    import re
    import zipfile

    with zipfile.ZipFile(path) as z:
        if "word/footnotes.xml" not in z.namelist():
            return []
        xml = z.read("word/footnotes.xml").decode("utf-8")
    out = []
    for run in re.findall(r"<w:r[ >].*?</w:r>", xml, re.S):
        texts = "".join(re.findall(r"<w:t(?: [^>]*)?>([^<]*)</w:t>", run))
        if texts:
            out.append((texts, bool(re.search(r"<w:i/>|<w:i w:val=\"(?:1|true)\"/>", run))))
    return out


def _note_fields_path() -> str:
    """Where the notes' test document is saved: on the Mac in Word's own
    container (no sandbox prompt), elsewhere in the temporary folder."""
    if sys.platform == "darwin":
        folder = os.path.expanduser("~/Library/Containers/com.microsoft.Word/Data/Documents/ms-word-mcp-tests")
    else:
        folder = os.path.join(tempfile.gettempdir(), "ms-word-mcp-tests")
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, "note-fields.docx")
    if os.path.exists(path):
        os.remove(path)
    return path


def run_note_field_steps() -> None:
    """A field in a new footnote, and a field's code and formatted result
    replaced (what Mendeley Desktop's footnote citations need)."""
    path = _note_fields_path()
    other = step("a document for fields in notes", documents._create_document_impl, None, path)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    code = 'ADDIN TEST_FIELD {"n":1}'
    try:
        made = step("two paragraphs", text._insert_paragraphs_impl,
                    [{"text": "One.", "style": "Normal"}, {"text": "Two.", "style": "Normal"}], None, None)
        if "error" in made:
            return
        from ms_word_mcp.tools import content_controls as cc

        at = cc.place(1, None, None, "end")
        step("a field in a new footnote after 'One.'", _note_field_add,
             at, code, "Smith, Journal of Tests.", [(7, 23, "i")], undo="Insert note field",
             check=lambda o: o["note"] == 1 and o["story"] == 2)
        at2 = cc.place(2, None, None, "end")
        step("another after 'Two.'", _note_field_add, at2, code.replace("1", "2"), "Ibid.",
             undo="Insert note field", check=lambda o: o["note"] == 2)
        listed = step("both listed with their notes' numbers", _fields_holding, "TEST_FIELD",
                      check=lambda o: [(f["story"], f["note"], f["code"], f["result"]) for f in o["fields"]]
                      == [(2, 1, code, "Smith, Journal of Tests."), (2, 2, code.replace("1", "2"), "Ibid.")])
        step("the notes read as the fields' text", notes._list_notes_impl, "footnote", 1, 10,
             check=lambda o: [n["text"] for n in o["notes"]] == ["Smith, Journal of Tests.", "Ibid."])
        first = listed["fields"][0] if "fields" in listed else {"begin": -1}
        step("the first field's code and text replaced, italics moved", _field_set,
             2, first["begin"], code.replace("1", "3"), "Smith, “A Title,” 12.", [(7, 17, "i")],
             undo="Set field", check=lambda o: o["note"] == 1)
        step("read back", _fields_holding, "TEST_FIELD",
             check=lambda o: [(f["note"], f["code"], f["result"]) for f in o["fields"]]
             == [(1, code.replace("1", "3"), "Smith, “A Title,” 12."), (2, code.replace("1", "2"), "Ibid.")])
        step("save", documents._save_document_impl)
        runs = _footnote_runs(path)
        italic = "".join(t for t, i in runs if i)
        record("the italics are where the spans put them", italic == "“A Title,”", runs)
        step("a field that is not there is said", _field_set, 2, 99999, None, "x",
             check=lambda o: "No field" in o.get("error", ""))
        step("close the document for fields in notes", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_direction_steps() -> None:
    """Right-to-left paragraphs: an alignment given with the direction stays as asked,
    and a direction alone that flips the side says so (Word keeps a paragraph's
    start or end alignment when its direction changes)."""
    other = step("a document for paragraph direction", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        made = step("three Hebrew paragraphs", text._insert_paragraphs_impl,
                    [{"text": t, "style": "Normal"} for t in ("שלום אחד.", "שלום שתיים.", "שלום שלוש.")],
                    None, None)
        if "error" in made:
            return
        step("all three aligned right", formatting._set_paragraph_format_impl, 1, 3, {"alignment": "right"},
             check=lambda o: [p["alignment"] for p in o["paragraphs"]] == ["right"] * 3)
        step("right to left and right in one call: still right", formatting._set_paragraph_format_impl, 1,
             None, {"direction": "right_to_left", "alignment": "right"},
             check=lambda o: o["paragraphs"][0]["alignment"] == "right" and "warnings" not in o)
        step("reading the style", formatting._get_style_impl, "Normal")
        record("leaves paragraph 1's right to left as it was (Word for Mac reset it when a style's "
               "borders were read through Apple Events)", _directions(1) == [0], _directions(1))
        # Whether a right-aligned paragraph turns left with its direction differs
        # from one Word to another (not on Word 16.0.20625 or 16.114 here, where
        # w:jc stays right): the warning comes when it does, and only then.
        step("right to left alone: a flip is said when there is one",
             formatting._set_paragraph_format_impl, 2, None, {"direction": "right_to_left"},
             check=lambda o: ("side flips" in " ".join(o.get("warnings", [])))
             == (o["paragraphs"][0]["alignment"] != "right"))
        step("left to right again with an alignment: as asked", formatting._set_paragraph_format_impl, 2,
             None, {"direction": "left_to_right", "alignment": "center"},
             check=lambda o: o["paragraphs"][0]["alignment"] == "center" and "warnings" not in o)
        step("a picture of the page", screen._get_page_image_impl, 1, None,
             check=lambda o: o.get("page") == 1)
        step("close the document for paragraph direction", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_style_direction_steps() -> None:
    """A style made right to left: the paragraphs that only have it follow it. Word
    keeps them as they were, writing the old direction on each, unless the tool gives
    them the new one (measured on both platforms)."""
    other = step("a document for a style's direction", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        step("three Hebrew paragraphs in Normal", text._insert_paragraphs_impl,
             [{"text": t, "style": "Normal"} for t in ("שלום אחד.", "שלום שתיים.", "שלום שלוש.")], None, None)
        step("Normal right to left", formatting._set_style_impl, "Normal", False, None, None, None,
             {"direction": "right_to_left"}, None, None, None, None, None, None, None)
        record("its paragraphs follow it", _directions(3) == [0, 0, 0], _directions(3))
        step("paragraph 3 left to right of its own", formatting._set_paragraph_format_impl, 3, None,
             {"direction": "left_to_right"})
        step("aligned right: right (Word sets it mirrored where the style's direction differs)",
             formatting._set_paragraph_format_impl, 3, None, {"alignment": "right"},
             check=lambda o: o["paragraphs"][0]["alignment"] == "right" and "warnings" not in o)
        step("aligned left: left", formatting._set_paragraph_format_impl, 3, None, {"alignment": "left"},
             check=lambda o: o["paragraphs"][0]["alignment"] == "left" and "warnings" not in o)
        step("a picture of the page", screen._get_page_image_impl, 1, None,
             check=lambda o: o.get("page") == 1)
        step("close the document for a style's direction", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def _directions(count: int) -> list:
    """Each paragraph's ReadingOrder (0 right to left), as Word's object model reads it."""
    if backend.IS_MACOS:
        from ms_word_mcp.tools import _vba, mac as m

        full = m._full(backend.word.document())
        return _vba.batch(full, [("get", f"Paragraphs/Item(n{i})/Format", "ReadingOrder")
                                 for i in range(1, count + 1)])
    doc = backend.word.document()
    return [int(doc.Paragraphs.Item(i).Format.ReadingOrder) for i in range(1, count + 1)]


def run_complex_language_steps() -> None:
    """Hebrew and Arabic are complex-script languages: Word keeps them apart from
    the language of Latin-script text, and a style cannot have them."""
    other = step("a document for complex-script languages", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        step("a Hebrew and an Arabic paragraph", text._insert_paragraphs_impl,
             [{"text": "שלום עולם.", "style": "Normal"}, {"text": "مرحبا بالعالم.", "style": "Normal"}],
             None, None)
        step("Hebrew marked as Hebrew", checks._set_language_impl, "hebrew", 1, 1,
             check=lambda o: o.get("language") == "hebrew" and "complex-script" in o.get("note", ""))
        step("Arabic marked as Arabic", checks._set_language_impl, "arabic", 2, 2,
             check=lambda o: o.get("language") == "arabic")
        record("a style refuses Hebrew, saying what to do",
               _refused(lambda: formatting.SetStyleInput(style="Normal", language="hebrew")),
               None)
        step("close the document for complex-script languages", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def _refused(make) -> bool:
    try:
        make()
    except Exception as exc:  # noqa: BLE001 - the input's own refusal
        return "word_set_language" in str(exc)
    return False


def run_bridge_pipe_steps() -> None:
    """A "|" in what the bridge reads back (a content control's title, text and
    tag; a field's code and result) goes encoded: it separates an answer's fields
    (Codex, on #46)."""
    from ms_word_mcp.tools import content_controls as cc

    other = step("a document for pipes", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        step("two paragraphs", text._insert_paragraphs_impl,
             [{"text": "Control: ", "style": "Normal"}, {"text": "Field: ", "style": "Normal"}], None, None)
        step("a control whose title, text and tag hold a pipe", cc._insert_content_control_impl, 1, "x|y",
             "rich_text", "t|1", "A|B", False, False, None, None, "end", None, undo="Insert content control")
        step("read back as written", cc._list_content_controls_impl, None, 1, 10, True,
             check=lambda o: [(c.get("title"), c.get("text"), c.get("tag")) for c in o.get("controls", [])]
             == [("A|B", "x|y", "t|1")])
        step('a field QUOTE "A|B"', fields._insert_field_impl, 2, 'QUOTE "A|B"', "end", None,
             undo="Insert field")
        step("listed whole", fields._list_fields_impl, None, None,
             check=lambda o: any("A|B" in f.get("code", "") for f in o.get("fields", [])))
        step("and turned into its text", fields._unlink_fields_impl, "QUOTE", None, True,
             undo="Unlink fields", check=lambda o: o.get("unlinked") == 1)
        step("the paragraph reads it", text._get_paragraphs_impl, 2, 2, False,
             check=lambda o: o["paragraphs"][0]["text"] == "Field: A|B")
        step("close the document for pipes", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_caption_steps() -> None:
    """Windows: a document never saved and exported to a PDF answers an empty Name
    and FullName; the bridge finds it by its window's caption, as the server names
    it (Codex, on #47)."""
    if backend.IS_MACOS:
        return
    from ms_word_mcp.tools import _vba

    other = step("a document never saved", documents._create_document_impl, None, None)
    if "error" in other:
        return
    token = call_document.set(other["full_name"])
    try:
        step("a paragraph", text._insert_paragraphs_impl, [{"text": "Find me here.", "style": "Normal"}],
             None, None)
        pdf = os.path.join(tempfile.gettempdir(), "ms-word-mcp-caption.pdf")
        step("exported to a PDF", documents._save_document_as_impl, pdf, True,
             check=lambda o: o.get("bytes", 0) > 0)
        from ms_word_mcp.backend.com import names_of

        name = names_of(backend.word.document())[1]
        try:
            got = _vba.Remote(name, "Content").Text
            record(f"the bridge finds it by its caption ({name!r})", "Find me here." in got, got)
        except Exception as exc:  # noqa: BLE001 - the step's own failure
            record(f"the bridge finds it by its caption ({name!r})", False, str(exc))
        step("find and replace works on it", text._find_replace_impl, "Find", "Found", False, False, False,
             undo="Find and replace", check=lambda o: o.get("replaced") == 1)
        try:
            os.remove(pdf)
        except OSError:
            pass
        step("close the document never saved", documents._close_document_impl, False)
    finally:
        call_document.reset(token)


def run_extension_steps() -> None:
    """Each extension's own live steps: extensions/<name>/tests/live.py, whose
    run(lc) gets this module for step(), call_document and the tool modules.
    Only the extensions WORD_EXTENSIONS names, as the server loads them (Codex,
    on #49): WORD_EXTENSIONS=mendeley runs Mendeley's."""
    import importlib

    from ms_word_mcp import extensions

    modules = extensions.available()
    chosen, _ = extensions.wanted(os.getenv(extensions.SETTING), list(modules))
    for name in sorted(chosen):
        module = modules[name]
        needs = extensions.unmet(module)
        if needs:
            record(f"extension {name}: what it needs is installed", False, "; ".join(needs))
            continue
        try:
            live = importlib.import_module(f"{module.__name__}.tests.live")
        except ModuleNotFoundError as exc:
            if exc.name not in (f"{module.__name__}.tests", f"{module.__name__}.tests.live"):
                raise  # something live.py imports is missing: say so
            continue  # an extension without live steps
        print(f"--- extension: {name}")
        live.run(sys.modules[__name__])


def run_table_steps() -> None:
    t = step("table at the end, bold heading row, numbers on the right",
             tables._insert_table_impl,
             [["Item", "Qty", "Price"], ["Apple", "3", "1.20"], ["Pear", "10", "0.80"]],
             None, None, 1, None, None, None, None, None, [None, "right", "right"],
             undo="Insert table",
             check=lambda o: (o["rows"], o["columns"], o["header_rows"]) == (3, 3, 1)
             and o["cells"][1] == ["Apple", "3", "1.20"])
    if "error" in t:
        return
    n = t["table"]
    step("paragraphs in a table carry its number", text._get_paragraphs_impl,
         t["paragraphs"]["first"] + 1, t["paragraphs"]["first"] + 1, False,
         check=lambda o: o["paragraphs"][0].get("table") == n)
    second = step("a table right after it stays a table of its own",
                  tables._insert_table_impl, [["A", "B"], ["1", "2"]],
                  t["paragraphs"]["last"], None, 0, None, None, None, None, None, None,
                  undo="Insert table", check=lambda o: o["table"] == n + 1)
    before = json.loads(_common.run(text._get_paragraphs_impl, 3, 3, False))
    mid = step("a styled table before paragraph 3 leaves no empty paragraph",
               tables._insert_table_impl, [["Key", "Value"], ["x", "1"]], None, 3, 1,
               "Light Grid", None, [120.0, 80.0], None, "center", None,
               undo="Insert table", check=lambda o: o["style"] and o["table"] == 1)
    if "error" not in mid:
        n += 1
        after = json.loads(_common.run(text._get_paragraphs_impl,
                                       mid["paragraphs"]["last"] + 1,
                                       mid["paragraphs"]["last"] + 1, False))
        results.append(("the paragraph after the table is the one it was put before",
                         after["paragraphs"][0]["text"] == before["paragraphs"][0]["text"]))
        print(f"{'PASS' if results[-1][1] else 'FAIL'}  {results[-1][0]}")
        step("a table inside a cell is refused", tables._insert_table_impl, [["no"]], None,
             mid["paragraphs"]["first"] + 1, 0, None, None, None, None, None, None,
             undo="Insert table", check=lambda o: "inside a table" in o.get("error", ""))
    step("write a block of cells", tables._set_cells_impl, n, 2, 2, [["4", None], ["12"]],
         undo="Write table cells",
         check=lambda o: o["written"] == 2 and o["cells"][0][1] == "4")
    step("shade the heading row", tables._format_cells_impl, n, 1, 1, 1, None,
         "#D9E2F3", None, None, None, None, "center", "center", undo="Format table cells",
         check=lambda o: o["cells"] == 3 and o["first_cell_reads"]["shading"] == "#D9E2F3")
    step("rows at the bottom are data, not headings", tables._insert_rows_impl, n, None,
         None, [["Plum", "7", "0.50"], ["Fig", "2", "2.10"]], undo="Insert table rows",
         check=lambda o: o["rows"] == 5 and o["cells"][1][0] == "Fig")
    step("still one heading row", tables._get_table_impl, n, 1,
         check=lambda o: o["header_rows"] == 1 and o["cells"][4][0] == "Fig")
    step("delete a row", tables._delete_rows_impl, n, 4, None, undo="Delete table rows",
         check=lambda o: o["rows"] == 4)
    if backend.IS_MACOS and not _bridge_usable():
        step("adding a column is refused on the Mac", tables._insert_columns_impl, n, 1,
             None, [["Unit", "kg", "kg", "kg"]], undo="Insert table columns",
             check=lambda o: "cannot add a column" in o.get("error", ""))
    else:
        step("add a column", tables._insert_columns_impl, n, 1, None,
             [["Unit", "kg", "kg", "kg"]], undo="Insert table columns",
             check=lambda o: o["columns"] == 4 and o["cells"][0][1] == "Unit")
        step("delete the column", tables._delete_columns_impl, n, 2, None,
             undo="Delete table columns", check=lambda o: o["columns"] == 3)
    step("widths, centred, Medium Shading 1 Accent 1", tables._set_table_impl, n,
         "Medium Shading 1 Accent 1", None, None, [120.0, 60.0, 60.0], None, "center",
         undo="Change table", check=lambda o: o["style"] and o["header_rows"] == 1)
    step("columns wider than the text warn", tables._set_table_impl, n, None, None, None,
         [300.0, 120.0, 120.0], None, None, undo="Change table",
         check=lambda o: "right margin" in " ".join(o.get("warnings", [])))
    step("and back", tables._set_table_impl, n, None, None, None, [120.0, 60.0, 60.0],
         None, None, undo="Change table", check=lambda o: "warnings" not in o)
    step("merge the last row's first two cells", tables._merge_cells_impl, n, 4, 1, 4, 2,
         "Total", undo="Merge table cells",
         check=lambda o: o["merged_cell"] == "Total" and len(o["cells"][3]) == 2)
    step("unshade, and bold, italic, color and size", tables._format_cells_impl, n, 2, 2, 1,
         1, "none", True, True, "#C00000", 12.0, None, None, undo="Format table cells",
         check=lambda o: o["cells"] == 1 and o["first_cell_reads"]["shading"] is None
         and o["first_cell_reads"]["bold"] is True)
    if "error" not in mid:
        step("merge down a column", tables._merge_cells_impl, 1, 1, 1, 2, 1, None,
             undo="Merge table cells", check=lambda o: len(o["cells"][1]) == 1)
        step("read a table merged down a column", tables._get_table_impl, 1, 1,
             check=lambda o: o["rows"] == 2 and o["cells"][1] == ["1"])
        step("restyle it", tables._set_table_impl, 1, "Light Grid", None, None, None, None,
             None, undo="Change table", check=lambda o: o["style"])
        step("rows of it are added or refused with a reason", tables._insert_rows_impl, 1,
             None, 1, None, undo="Insert table rows",
             check=lambda o: "error" not in o or "merged down a column" in o["error"])
    other = step("another document becomes the active one",
                 documents._create_document_impl, None, None,
                 check=lambda o: "error" not in o)
    if "error" not in other:
        step("add a row in a document that is not the active one",
             tables._insert_rows_impl, n, 1, None, [["Kiwi", "1", "0.30"]],
             undo="Insert table rows", check=lambda o: o["cells"][0][0] == "Kiwi")
        step("merge in it", tables._merge_cells_impl, n, 2, 2, 2, 3, None,
             undo="Merge table cells", check=lambda o: "error" not in o)
        if backend.IS_MACOS:
            step("the other document is still the active one", _active_document,
                 check=lambda o: o["name"] == other["name"])
        token = call_document.set(other["full_name"])
        try:
            step("close the other document", documents._close_document_impl, False)
        finally:
            call_document.reset(token)
    step("list the tables", tables._list_tables_impl,
         check=lambda o: len(o["tables"]) == 3 and o["tables"][1]["first_row"][0] == "Item")
    if "error" not in second:
        step("delete a table", tables._delete_table_impl, n + 1, undo="Delete table",
             check=lambda o: o["tables"] == 2)


if __name__ == "__main__":
    raise SystemExit(main())
