"""The Mac halves of the tools, over Apple Events (appscript).

Each function here takes the same arguments as the COM implementation it is
registered for, and answers the same shape. What Word for Mac does
differently was measured first; see docs/PROBES.md. In short:

- A reference such as `paragraphs[3].text_object` is asked for again every
  time it is used, so a range found by `execute find` cannot be read through
  it. Text is searched in Python and ranges are made with `create range`.
- Counting asks `count each paragraph`, which needs the 8-byte integer fix in
  backend/mac.py.
- Word positions count UTF-16 units, so offsets into Python strings are
  converted (an emoji is one Python character and two Word characters).

appscript is imported inside the functions, so this module loads anywhere.
"""

from __future__ import annotations

import contextlib
import os
import subprocess
import uuid
import time

from .. import backend
from . import documents, edit, formatting
from . import shapes as shapes_tools
from . import text as text_tools
from ._common import mac_impl
from . import _props as P
from ._word import BUILTIN_STYLES, expand_ruby, inside_spans, spacing_in_lines, tracked_text

MAX_PARAGRAPHS_PER_READ = text_tools.MAX_PARAGRAPHS_PER_READ

ALIGN_K = {"left": "align_paragraph_left", "center": "align_paragraph_center",
           "right": "align_paragraph_right", "justify": "align_paragraph_justify",
           "distribute": "align_paragraph_distribute"}
LINE_K = {"single": "line_space_single", "one_and_half": "line_space1_pt5",
          "double": "line_space_double", "at_least": "line_space_at_least",
          "exactly": "line_space_exactly", "multiple": "line_space_multiple"}
LINE_CODES = {"single": 0, "one_and_half": 1, "double": 2, "at_least": 3, "exactly": 4,
              "multiple": 5}


def _k():
    from appscript import k

    return k


def _name(value) -> str:
    """An appscript keyword's name (k.line_space_single -> line_space_single)."""
    return getattr(value, "name", None) or str(value).removeprefix("k.")


def _from_k(mapping: dict, value):
    name = _name(value)
    for key, kname in mapping.items():
        if kname == name:
            return key
    return name


def _u16(s: str, i: int) -> int:
    """Word's position for Python index `i` into `s` (UTF-16 units)."""
    return len(s[:i].encode("utf-16-le")) // 2


def _font_name(value):
    """A font name as Windows gives it: Word for Mac adds " ()" to theme fonts."""
    if not isinstance(value, str) or not value:
        return None
    return value[:-3] if value.endswith(" ()") else value


def _clean(content) -> str:
    return (content or "").rstrip("\r\x07") if isinstance(content, str) else ""


def _count(doc) -> int:
    return int(doc.count(each=_k().paragraph))


def _para(doc, index: int):
    count = _count(doc)
    if not 1 <= index <= count:
        raise ValueError(f"There is no paragraph {index}: the document has {count} "
                         "paragraphs (numbered from 1).")
    return doc.paragraphs[index]


def _span(doc, start: int, end: int | None) -> tuple[int, int]:
    count = _count(doc)
    end = start if end is None else end
    if end < start:
        raise ValueError(f"end ({end}) comes before start ({start}).")
    if not 1 <= start <= count or end > count:
        raise ValueError(f"Paragraphs {start} to {end} are not all in the document: it "
                         f"has {count} paragraphs (numbered from 1).")
    return start, end


def _bounds(doc, index: int) -> tuple[int, int]:
    rng = doc.paragraphs[index].text_object
    return rng.start_of_content.get(), rng.end_of_content.get()


def _style_value(doc, name: str):
    """What to set `style` to: a built-in enumerator, or the document's own style.

    Word for Mac names its built-in style enumerators after the English names,
    with some spaces dropped ("style heading1", "style toc1", "style list
    paragraph"), so the spellings are tried in turn and checked with Word.
    """
    key = " ".join(name.lower().split())
    if key in BUILTIN_STYLES:
        k = _k()
        for spelling in (key.replace(" ", "_"), key.replace(" ", ""),
                         "_".join(key.split()[:-1]) + key.split()[-1]
                         if len(key.split()) > 1 else key):
            enum = getattr(k, "style_" + spelling)
            try:
                doc.Word_styles[enum].name_local.get()
                return enum
            except Exception:  # noqa: BLE001 - not this spelling
                continue
    style = doc.Word_styles[name]
    try:
        style.name_local.get()
    except Exception:  # noqa: BLE001
        raise ValueError(
            f"No style called '{name}' in this document. Use a built-in style's English "
            "name (Normal, Heading 1, Title, Body Text, Caption, TOC 1, Header...: every "
            "Word built-in style), or a name word_list_styles gives.") from None
    return style


def _has_revisions(doc) -> bool:
    """Whether the document holds any tracked change: one question, however many."""
    return int(doc.count(each=_k().revision)) > 0


#: Word's answer for a change past the last one of a range.
NO_SUCH_OBJECT = -1728


def _deletions(rng) -> list[tuple[int, int]]:
    """(start, end) of each tracked deletion that touches a text range.

    Asked of the range by number until Word says there is no such change: a
    range's numbers cost the same anywhere in the document. Going through the
    document's numbers took 75 s for 200 changes, each slower the further along;
    the range's whole list at once took 5.9 s for 30 and ran past the timeout
    for 81, leaving Word busy; counting a range's changes answers 0
    (docs/PROBES.md). Keep the range small: a paragraph, or a match.
    """
    k = _k()
    out, i = [], 1
    while True:
        revision = rng.revisions[i]
        try:
            kind = revision.revision_type.get()
        except Exception as exc:  # noqa: BLE001 - the end, or a real failure
            if getattr(exc, "errornumber", None) == NO_SUCH_OBJECT:
                return out
            raise
        if kind in (k.revision_delete, k.revision_move_from):
            text = revision.text_object
            out.append((text.start_of_content.get(), text.end_of_content.get()))
        i += 1


def _visible(doc, index: int, content, spans) -> tuple[str, dict]:
    """A paragraph's text without its tracked deletions (_word.tracked_text)."""
    if not spans:
        return content, {}
    start, end = _bounds(doc, index)
    within = [s for s in spans if s[0] < end and s[1] > start]
    if not within:
        return content, {}
    return tracked_text(lambda a, b: doc.create_range(start=a, end_=b).content.get(),
                        start, end, within)


def _info(doc, index: int, detail: bool = False, spans=None) -> dict:
    """`spans`: the tracked deletions around it, when the caller knows them."""
    p = doc.paragraphs[index]
    spans = _deletions(p.text_object) if spans is None else spans
    text, tracked = _visible(doc, index, p.text_object.content.get(), spans)
    out = {"index": index, "text": _clean(text), "style": p.style.name_local.get(), **tracked}

    def fields():
        rng = p.text_object
        codes = [rng.fields[i].field_code for i in range(1, int(rng.count(each=_k().field)) + 1)]
        return [(c.content.get(), bool(spans) and inside_spans(
            c.start_of_content.get(), c.end_of_content.get(), spans)) for c in codes]

    expand_ruby(out, fields)
    level = _name(p.paragraph_format.outline_level.get())
    if level != "outline_level_body_text":
        out["outline_level"] = int(level.rsplit("level", 1)[1])
    if detail:
        fmt = p.paragraph_format
        font = p.text_object.font_object
        rule = _from_k(LINE_K, fmt.line_spacing_rule.get())
        spacing = fmt.line_spacing.get()
        out["alignment"] = _from_k(ALIGN_K, fmt.alignment.get())
        flags = P.mac_read(font, [p for p in P.FONT_PROPS
                                  if p.name in ("bold", "italic", "color")])
        out["fonts"] = {"latin": _font_name(font.ascii_name.get()),
                        "east_asian": _font_name(font.east_asian_name.get()),
                        "complex_script": _font_name(font.complex_script_name.get()),
                        "size": font.font_size.get(), **flags}
        out["line_spacing_rule"] = rule
        lines = spacing_in_lines(LINE_CODES.get(rule), spacing)
        if lines is not None:
            out["line_spacing_lines"] = lines
        else:
            out["line_spacing_pt"] = spacing
        out["space_before"] = fmt.space_before.get()
        out["space_after"] = fmt.space_after.get()
    return out


# -- documents ------------------------------------------------------------------

def _full(doc) -> str:
    """The document's POSIX path, or its name if it has never been saved.

    Word for Mac's `full name` is an HFS path ("Macintosh HD:Users:…").
    """
    full = doc.posix_full_name.get()
    return full if isinstance(full, str) and full else doc.name.get()


def _summary(doc) -> dict:
    full = _full(doc)
    return {"name": doc.name.get(), "full_name": full,
            "saved": bool(doc.saved.get()),
            "read_only": bool(doc.read_only.get()) or _kept_read_only(full)}


def _kept_read_only(full_name) -> bool:
    """Whether word_open_document opened this file with read_only (see open_document)."""
    from ..backend.documents import full_name_key

    return full_name_key(full_name) in backend.word.kept_read_only


def _refuse_saving_over(doc, what: str) -> None:
    if _kept_read_only(_full(doc)):
        raise ValueError(
            f"'{doc.name.get()}' was opened with read_only, so {what} would write over the "
            "file. Nothing was saved. Save a copy with word_save_document_as and another "
            "path, or open the file again without read_only to change it.")


@mac_impl(documents._get_app_info_impl)
def get_app_info():
    word = backend.word
    app = word.get_app()
    docs = word.open_documents()
    return {"success": True, "version": app.version.get(), "build": None,
            "platform": backend.PLATFORM_NAME,
            "documents": [{"index": d.index, "name": d.name, "full_name": d.full_name}
                          for d in docs],
            "active_document": docs[0].full_name if docs else None,
            "target_document": word.target_full_name,
            "started_by_server": word.launched_by_us,
            "vba_bridge": documents.vba_bridge_state(word),
            "vba_bridge_version": documents.vba_bridge_version(word),
            "extensions": documents.extensions_state()}


@mac_impl(documents._list_documents_impl)
def list_documents():
    word = backend.word
    app = word.get_app()
    return {"success": True,
            "documents": [{"index": d.index, **_summary(app.documents[d.index])}
                          for d in word.open_documents()],
            "target_document": word.target_full_name}


@mac_impl(documents._activate_document_impl)
def activate_document(document):
    return documents._activate_document_impl(document)


#: Word's own folder on the Mac, where its sandbox always lets it create files.
WORD_FOLDER = os.path.expanduser("~/Library/Containers/com.microsoft.Word/Data/Documents")


def _sandbox_refusal(exc: Exception, path: str) -> str | None:
    """What to do, when Word for Mac refused to create a file (-1708): it is sandboxed,
    and makes new files only in folders it has been let into (measured: a folder of
    another app's temporary files, where it had saved before)."""
    if "-1708" not in str(exc):
        return None
    return (f"Word for Mac could not create '{path}' (error -1708): it is sandboxed, and makes new "
            f"files only in folders it has been let into. Save in Word's own folder ({WORD_FOLDER}), "
            "or in a folder you have saved to once from Word's Save dialog.")


@mac_impl(documents._create_document_impl)
def create_document(template, save_as):
    if template:
        raise ValueError("A template is not supported on macOS yet. Leave `template` "
                         "out, or open the template with word_open_document.")
    if save_as and os.path.exists(save_as):
        raise ValueError(f"'{save_as}' already exists. Choose another name; nothing "
                         "was created.")
    word = backend.word
    app = word.get_app(allow_launch=True)
    doc = app.create_new_document()
    name = doc.name.get()
    if save_as:
        try:
            app.documents[name].save_as(file_name=save_as, file_format=_k().format_document)
        except Exception as exc:  # noqa: BLE001 - a sandbox refusal is said as one
            why = _sandbox_refusal(exc, save_as)
            if why is None:
                raise
            # Not left open: the target stays where it was, and a step after this one
            # would edit that document thinking it the new one (seen in an agent's run).
            app.documents[name].close(saving=_k().no)
            raise ValueError(why + " Nothing was created: the new document was closed, and "
                                   "calls without `document` still go to the one they went to.") from exc
        if not os.path.exists(save_as):
            raise RuntimeError(f"Word answered without error, but there is no file at "
                               f"'{save_as}'.")
        name = os.path.basename(save_as)
    target = app.documents[name]
    word.target_full_name = _full(target)
    return {"success": True, **_summary(target),
            "note": "This document is now the target of calls without `document`."}


@mac_impl(documents._save_document_impl)
def save_document():
    doc = backend.word.document()
    if not doc.path.get():
        raise ValueError("This document has never been saved, so it has no file to save "
                         "to. Use word_save_document_as with a full path.")
    _refuse_saving_over(doc, "saving it")
    doc.save()
    return {"success": True, **_summary(doc)}


@mac_impl(documents._close_document_impl)
def close_document(save):
    word = backend.word
    doc = word.document()
    name, full_name = doc.name.get(), _full(doc)
    if save is None and not doc.saved.get():
        raise ValueError(f"'{name}' has unsaved changes. Pass save=true to save them or "
                         "save=false to discard them.")
    if save:
        _refuse_saving_over(doc, "closing it with save=true")
    doc.close(saving=_k().yes if save else _k().no)
    _forget_read_only(full_name)
    if word.target_full_name == full_name:
        word.target_full_name = None
    return {"success": True, "closed": full_name}


# -- reading ---------------------------------------------------------------------

@mac_impl(text_tools._get_document_info_impl)
def get_document_info():
    k = _k()
    doc = backend.word.document()
    setup = doc.page_setup
    return {"success": True, **_summary(doc), "paragraphs": _count(doc),
            "pages": doc.compute_statistics(statistic=k.statistic_pages),
            "words": doc.compute_statistics(statistic=k.statistic_words),
            "characters": doc.compute_statistics(statistic=k.statistic_characters),
            "page": {"width_pt": setup.page_width.get(),
                     "height_pt": setup.page_height.get(),
                     "margins_pt": {"top": setup.top_margin.get(),
                                    "bottom": setup.bottom_margin.get(),
                                    "left": setup.left_margin.get(),
                                    "right": setup.right_margin.get()}},
            "track_revisions": bool(doc.track_revisions.get())}


def _fast_outline(doc, count: int):
    """text_tools._fast_outline on the Mac: Word's heading list, each read back."""
    from ._outline import locate_headings, split_texts

    k = _k()
    items = list(doc.get_cross_reference_items(reference_type=k.reference_type_heading)
                 or [])
    if not items:
        return []

    texts, levels, styles = {}, {}, {}
    heading_styles = {_style_object(doc, f"Heading {n}").name_local.get() for n in range(1, 10)}

    def is_heading(i):
        if i not in styles:
            styles[i] = doc.paragraphs[i].style.name_local.get()
        return styles[i] in heading_styles

    def read_text(i):
        if i not in texts:
            texts[i] = (doc.paragraphs[i].text_object.content.get()
                        if 1 <= i <= count else None)
        return texts[i]

    def read_level(i):
        if i not in levels:
            level = _name(doc.paragraphs[i].paragraph_format.outline_level.get())
            levels[i] = (None if level == "outline_level_body_text"
                         else int(level.rsplit("level", 1)[1]))
        return levels[i]

    found = locate_headings(items, split_texts(doc.text_object.content.get() or ""),
                            read_text, read_level, is_heading)
    if found is None:
        return None
    # The text, level and style were all read to place each heading.
    return [{"index": i, "level": levels[i], "text": _clean(texts[i]),
             "style": styles[i]} for i in found]


@mac_impl(text_tools._get_outline_impl)
def get_outline(every_paragraph=False):
    doc = backend.word.document()
    count = _count(doc)
    if not every_paragraph:
        headings = _fast_outline(doc, count)
        if headings is not None:
            return {"success": True, "paragraphs": count, "headings": headings}
    headings = []
    for i in range(1, count + 1):
        level = _name(doc.paragraphs[i].paragraph_format.outline_level.get())
        if level != "outline_level_body_text":
            info = _info(doc, i)
            headings.append({"index": i, "level": info.get("outline_level"),
                             "text": info["text"], "style": info["style"]})
    return {"success": True, "paragraphs": count, "headings": headings}


@mac_impl(text_tools._get_paragraphs_impl)
def get_paragraphs(start, end, detail):
    doc = backend.word.document()
    began = time.monotonic()
    count = _count(doc)
    if start > count:
        raise ValueError(f"The document has {count} paragraphs; start is {start}.")
    last = min(count, end if end is not None else start + MAX_PARAGRAPHS_PER_READ - 1,
               start + MAX_PARAGRAPHS_PER_READ - 1)
    from .tables import mac_mark_tables

    changes = _has_revisions(doc)
    read = text_tools.bridge_paragraphs(lambda: _full(doc), start, last, detail, changes, began,
                                        lambda i: _info(doc, i, False, None))
    if read is None:
        read = []
        # Paragraph by paragraph, so a read that runs out of time stops within
        # its budget; a document with no changes need not ask for each.
        spans = None if changes else []
        for i in range(start, last + 1):
            read.append(_info(doc, i, detail, spans))
            if time.monotonic() > began + text_tools.READ_SECONDS:
                break
    out = {"success": True, "paragraphs": read, "count": count}
    mac_mark_tables(doc, read)
    text_tools.finish_reading(out, last, count)
    return out


# -- writing ---------------------------------------------------------------------

def _in_table(doc, index: int) -> bool:
    """`get range information` answers text: 'true' or 'false' (measured)."""
    return str(doc.paragraphs[index].text_object.get_range_information(
        information_type=_k().with_in_table)).lower() == "true"


def _scroll(doc, start: int, end: int) -> None:
    """Scroll the document's window to about where [start, end) is.

    Word for Mac has no `scroll into view`. Setting the window's `vertical
    percent scrolled` moves the view (measured by pictures of the window:
    50 showed page 4 of 17), although reading it back answers 0. The place is
    the edit's share of the document's characters, so it is near the edit
    rather than on it. The user's selection is not touched.
    """
    from ._common import FOLLOW_EDITS

    if not FOLLOW_EDITS:
        return
    try:
        total = doc.text_object.end_of_content.get()
        if total > 0:
            doc.active_window.vertical_percent_scrolled.set(
                max(0, min(100, round(100 * start / total))))
    except Exception:  # noqa: BLE001 - the edit landed either way
        pass


@mac_impl(text_tools._insert_paragraphs_impl)
def insert_paragraphs(paragraphs, after, before):
    doc = backend.word.document()
    count = _count(doc)
    texts = [p["text"].replace("\n", "\v") for p in paragraphs]
    if before is not None:
        _para(doc, before)
        at = before
    elif after is not None:
        if after > count:
            raise ValueError(f"There is no paragraph {after}: the document has {count}.")
        at = after + 1
    else:
        at = count + 1
    if at > count:
        start, end = _bounds(doc, count)
        if count == 1 and _clean(doc.paragraphs[1].text_object.content.get()) == "":
            first = 1
            doc.create_range(start=start, end_=start).content.set("\r".join(texts))
        elif int(doc.paragraphs[count].text_object.count(each=_k().math_object)):
            # Text put before an equation's paragraph mark goes into the
            # equation (measured). Word for Mac's scripting has no paragraph
            # after a mark (`insert paragraph` at the end: -1708); VBA has.
            from . import _vba

            why = _vba.usable()
            if why:
                raise ValueError(
                    "The document ends with an equation, and Word for Mac's scripting puts "
                    "text after it inside the equation; ms-word-mcp's VBA bridge, which can "
                    f"put it after, cannot be used with this Word ({why}). Insert the text "
                    "before the equation, or add an empty paragraph after it in Word first. "
                    "Nothing was inserted.")
            _vba.Remote(_full(doc), "Paragraphs/Last/Range").call("InsertParagraphAfter")
            first = count + 1
            new_start, _ = _bounds(doc, first)
            doc.create_range(start=new_start, end_=new_start).content.set("\r".join(texts))
            fresh = doc.create_range(start=new_start, end_=doc.text_object.end_of_content.get())
            fresh.font_object.reset()
            fresh.paragraph_format.reset()
        else:
            first = count + 1
            doc.create_range(start=end - 1, end_=end - 1).content.set(
                "\r" + "\r".join(texts))
    else:
        first = at
        start, _ = _bounds(doc, at)
        try:
            if at > 1 and _in_table(doc, at) and not _in_table(doc, at - 1):
                # At the start of a table's first cell the text would go into
                # the cell, so it takes the way round below.
                raise LookupError
            doc.create_range(start=start, end_=start).content.set("\r".join(texts) + "\r")
        except Exception:  # noqa: BLE001 - measured below
            # Measured on Word 16.114: text set at the start of a paragraph that
            # holds an equation is refused (-1708). The new paragraphs go in
            # at the end of the paragraph before instead; they then take that
            # paragraph's formatting, so a style is set on each below. Word
            # can also answer an error and insert all the same (a Sonnet run
            # got its paragraph twice), so the fallback runs only when nothing
            # was inserted.
            now = _count(doc)
            if now == count + len(texts):
                pass  # inserted all the same: nothing more to do
            elif now != count or at == 1:
                raise
            else:
                _, prev_end = _bounds(doc, at - 1)
                doc.create_range(start=prev_end - 1, end_=prev_end - 1).content.set(
                    "\r" + "\r".join(texts))
                paragraphs = [{**item, "style": item.get("style") or "Normal"}
                              for item in paragraphs]
    # A style goes on each run of paragraphs that share it, and the text is
    # read back in one call: a call or more a paragraph took 57 s for 1,000
    # paragraphs (docs/PROBES.md, Reading).
    for style, a, b in text_tools.style_runs(paragraphs):
        rng = doc.create_range(start=_bounds(doc, first + a)[0],
                               end_=_bounds(doc, first + b)[1])
        rng.style.set(_style_value(doc, style))
        rng.font_object.reset()
    last = first + len(texts) - 1
    span = doc.create_range(start=_bounds(doc, first)[0], end_=_bounds(doc, last)[1])
    got = (span.content.get() or "").split("\r")
    looks: dict = {}
    written, warnings = [], []
    for offset, item in enumerate(paragraphs):
        index = first + offset
        key = item.get("style")
        if key not in looks:  # the style and level, read once for each style given
            info = _info(doc, index)
            looks[key] = {k: info[k] for k in ("style", "outline_level") if k in info}
        now = _clean(got[offset]) if offset < len(got) else ""
        if now != texts[offset]:
            warnings.append(f"Paragraph {index} reads back as {now!r}, not "
                            f"{texts[offset]!r}.")
        written.append({"index": index, "text": now, **looks[key]})
    if written:
        _scroll(doc, *_bounds(doc, last))
    out = {"success": True, "inserted": written, "paragraphs": _count(doc)}
    if warnings:
        out["warnings"] = warnings
    return out


@mac_impl(text_tools._set_paragraph_text_impl)
def set_paragraph_text(index, text):
    doc = backend.word.document()
    _para(doc, index)
    start, end = _bounds(doc, index)
    content = doc.paragraphs[index].text_object.content.get()
    old = _clean(_visible(doc, index, content, _deletions(doc.paragraphs[index].text_object))[0])
    value = text.replace("\n", "\v")
    shapes = int(doc.count(each=_k().shape))
    hidden = max(0, end - start - _u16(content, len(content)))
    # A shape anchored at the paragraph's start stays; its anchor is not text.
    kept = shapes_tools.mac_leading_anchors(doc, start, end, hidden)
    # To the paragraph's real end: a field hides its code from the text, and
    # a range that stopped inside one was refused (-1708, seen in a trial).
    doc.create_range(start=start + kept, end_=end - 1).content.set(value)
    info = _info(doc, index)
    _scroll(doc, *_bounds(doc, index))
    out = {"success": True, "paragraph": info, "was": old}
    warnings = text_tools.lost_shapes(shapes - int(doc.count(each=_k().shape)))
    if info["text"] != value:
        warnings.append(f"It reads back as {info['text']!r}.")
    if warnings:
        out["warnings"] = warnings
    return out


@mac_impl(text_tools._delete_paragraphs_impl)
def delete_paragraphs(start, end):
    doc = backend.word.document()
    start, end = _span(doc, start, end)
    before = _count(doc)
    shapes = int(doc.count(each=_k().shape))
    tracked = _has_revisions(doc)
    removed = [_clean(_visible(
        doc, i, doc.paragraphs[i].text_object.content.get(),
        _deletions(doc.paragraphs[i].text_object) if tracked else [])[0])
        for i in range(start, end + 1)]
    tracking = bool(doc.track_revisions.get())
    first, _ = _bounds(doc, start)
    _, last = _bounds(doc, end)
    if end == before and start > 1:
        first -= 1
    if end == before and start == 1:
        last -= 1  # the document's last paragraph mark stays
    try:
        doc.create_range(start=first, end_=last).content.set("")
    except Exception as exc:  # noqa: BLE001 - said in words below
        raise ValueError(
            f"Word refused to delete paragraphs {start} to {end} "
            f"({str(exc).splitlines()[0].strip()}). A paragraph that holds the end of a "
            "field, such as a table of contents, cannot be deleted while the field is "
            "there: delete the whole table of contents first (or leave that "
            "paragraph). Nothing was deleted.") from None
    after = _count(doc)
    out = {"success": True, "deleted": end - start + 1, "texts": removed,
           "paragraphs": after}
    warnings = text_tools.lost_shapes(shapes - int(doc.count(each=_k().shape)))
    if tracking:
        out["note"] = text_tools.TRACKED_DELETE
    elif before - after != end - start + 1 and not (start == 1 and end == before):
        warnings.append(f"The document went from {before} to {after} paragraphs.")
    if warnings:
        out["warnings"] = warnings
    return out


def _matches(doc, find, match_case, whole_word):
    return _matches_until(doc, find, match_case, whole_word, None)[0]


def _live(doc, found, deadline):
    """The matches not in text marked as a tracked deletion, and whether all were checked.

    Each is asked about at its own place. One not reached in time is left out,
    not assumed to be live: it could be replaced a second time.
    """
    if not found or not _has_revisions(doc):
        return found, True
    live = []
    for start, end in found:
        if time.monotonic() > deadline:
            return live, False
        if not inside_spans(start, end, _deletions(doc.create_range(start=start, end_=end))):
            live.append((start, end))
    return live, True


def _matches_until(doc, find, match_case, whole_word, deadline):
    """(start, end) of each match in Word positions, and whether all were checked.

    Found in the document's text in Python, then checked with Word: an
    equation holds characters the text does not show, so after one the
    positions in the text fall behind Word's (measured: 46 characters of
    text, 49 in Word, with one equation; a replacement went into a heading).
    Each match is read back at its place and looked for a little further on
    when it is not there; one that cannot be found is left out.
    """
    import re

    content = doc.text_object.content.get() or ""
    # Word's characters the text does not show, in all: no match is further
    # off than this.
    hidden = max(0, doc.text_object.end_of_content.get() - _u16(content, len(content)))
    pattern = re.escape(find)
    if whole_word:
        pattern = rf"(?<!\w){pattern}(?!\w)"
    flags = 0 if match_case else re.IGNORECASE
    # With nothing hidden and no cell marks (two characters in the text, one
    # in Word) the text's positions are Word's: reading each back costs 33 ms
    # on a 1,000-paragraph document (measured) and could only agree.
    exact = hidden == 0 and "\x07" not in content
    found, drift = [], 0
    units, counted = 0, 0  # counted as it goes: from the top each time, it adds up
    for m in re.finditer(pattern, content, flags):
        units += _u16(content[counted:m.start()], m.start() - counted)
        counted = m.start()
        start = units + drift
        length = _u16(m.group(0), len(m.group(0)))
        if exact:
            found.append((start, start + length))
        else:
            for shift in range(0, hidden - drift + 1):
                at = start + shift
                try:
                    text = doc.create_range(start=at, end_=at + length).content.get() or ""
                except Exception:  # noqa: BLE001 - half of a math character: not here
                    continue
                if (text == m.group(0)) if match_case else (text.lower() == m.group(0).lower()):
                    found.append((at, at + length))
                    drift += shift
                    break
        if deadline is not None and time.monotonic() > deadline:
            return found, False
    return found, True


def _index_at(doc, position: int) -> int:
    return int(doc.create_range(start=0, end_=position + 1).count(each=_k().paragraph))


@mac_impl(text_tools._find_replace_impl)
def find_replace(find, replace, match_case, whole_word, wildcards):
    doc = backend.word.document()
    began = time.monotonic()
    # Through the VBA bridge when it is there: Word's own search, wildcards
    # too, and one undo step. Without it, the text is searched in Python.
    out = text_tools.bridge_find_replace(lambda: _full(doc), find, replace, match_case,
                                         whole_word, wildcards, began)
    if out is not None:
        out.pop("_first", None)
        return out
    if wildcards:
        raise ValueError("Wildcards on macOS need ms-word-mcp's VBA bridge, which cannot be "
                         "used with this Word (word_get_app_info says why). Search for "
                         "plain text instead.")
    found, searched_all = _matches_until(doc, find, match_case, whole_word,
                                         began + text_tools.SEARCH_SECONDS)
    until = began + text_tools.WORK_SECONDS
    if replace is None or not found:
        # The whole call's time: a match in a deletion takes four questions to rule out.
        found, checked = _live(doc, found, until)
        searched_all = searched_all and checked
        listed = found[:text_tools.LISTED_MATCHES]
        out = {"success": True, "matches": len(found),
               "paragraphs": sorted({_index_at(doc, s) for s, _ in listed})}
        text_tools.replace_outcome(out, len(listed), searched_all, None, find, None)
        return out
    value = replace.replace("\n", "\v")
    # Paragraph numbers are taken before replacing, where the matches still are:
    # with tracking on, the old text stays as a deletion beside the new.
    tracked = _has_revisions(doc)
    if tracked:
        # Which matches are live is known only once each is checked, just
        # before it is replaced: the matches are the ones replaced, numbered
        # then, and with the time run out there may be more.
        at = {}

        def number(start):
            at[start] = _index_at(doc, start)

        replaced, ran_out = _check_and_replace(doc, found, value, until, True, number)
        live = replaced
        searched_all = searched_all and not ran_out
    else:
        # With no changes every match is live: the first ones are numbered at
        # once, as on Windows, whether or not the time lets them be replaced.
        at = {s: _index_at(doc, s) for s, _ in found[:text_tools.LISTED_MATCHES]}
        replaced, ran_out = _check_and_replace(doc, found, value, until, False)
        live = found
    starts = [s for s, _ in live[:text_tools.LISTED_MATCHES]]
    out = {"success": True, "matches": len(live),
           "paragraphs": sorted({at[s] for s in starts}),
           "replaced": len(replaced)}
    if searched_all and not ran_out and time.monotonic() < until:
        left, _ = _matches_until(doc, find, match_case, whole_word, until)
        left, _ = _live(doc, left, until)
        if left and find.lower() not in value.lower():
            out["warnings"] = [f"{len(left)} matches are still there after replacing."]
    text_tools.replace_outcome(out, len(starts), searched_all, len(replaced), find, replace)
    if tracked and ran_out and not replaced:
        out["warnings"][-1] = (
            "The time for one call ran out while checking the matches against text marked "
            "as a tracked deletion, before any was replaced, and calling again would do the "
            "same. Narrow the search (match_case, whole_word, or a longer text), or accept "
            "or reject the tracked changes first.")
    return out


def _check_and_replace(doc, found, value, until, tracked, before=None):
    """Replace each match not in a tracked deletion, from the last back.

    Each is checked just before it is replaced, so a call whose time runs out
    has still replaced the ones it checked, and calling again goes on from
    there; checking them all first could take the whole call each time and
    replace nothing. From the last back, a replacement moves no match still to
    come. `before(start)` is called just before each is replaced. Answers the
    replaced (start, end), in document order, as they were before, and whether
    the time ran out.

    A limit: with tracking on, the text replaced stays as a deletion, and the
    next call checks it again (about four questions each) before it reaches
    what is left, so each call gets less far; a call that gets nowhere says so.
    """
    replaced = []
    for start, end in reversed(found):
        if time.monotonic() > until:
            return replaced[::-1], True
        if tracked and inside_spans(start, end,
                                    _deletions(doc.create_range(start=start, end_=end))):
            continue
        if before is not None:
            before(start)
        doc.create_range(start=start, end_=end).content.set(value)
        replaced.append((start, end))
    return replaced[::-1], False


# -- formatting ------------------------------------------------------------------

TABS_ON_MAC = ("tab_stops was not applied: Word for Mac's scripting cannot make tab "
               "stops (measured: -1708), and ms-word-mcp's VBA bridge, which makes them, "
               "cannot be used with this Word ({why}). It works on Windows.")


def _bridged(doc, path: str, props, spec: dict, refused: dict, got: dict) -> None:
    """Set and read back, through the VBA bridge, the given properties Word
    for Mac's scripting lacks (Prop.mac None): COM's names and values, on
    the object at `path` (tools/_vba.py). Without the bridge they stay refused,
    saying why."""
    from . import _vba

    missing = [p for p in props if p.mac is None and p.com and p.name in spec]
    if not missing:
        return
    if any(p.name == "direction" for p in missing) and "alignment" in spec:
        # The direction flips the side the scripting has just set: the alignment
        # is set again after it (P.direction_first), as on Windows.
        missing += [p for p in props if p.name == "alignment"]
    why = _vba.usable()
    if why:
        for p in missing:
            if p.name in refused:
                refused[p.name] = _vba.NEEDS_BRIDGE.format(why=why)
        return
    obj = _vba.Remote(_full(doc), path)
    for p in missing:
        refused.pop(p.name, None)
    refused.update(P.com_apply(obj, missing, spec))
    got.update(P.com_read(obj, missing))


def _bridged_read(doc, path: str, props, spec: dict, got: dict) -> None:
    """Read back, through the VBA bridge, the given properties the scripting
    lacks, without setting them again: _bridged sets the alignment again after
    the direction, which would undo a side corrected since."""
    from . import _vba

    wanted = [p for p in props if p.mac is None and p.com and p.name in spec]
    if not wanted or _vba.usable():
        return
    got.update(P.com_read(_vba.Remote(_full(doc), path), wanted))


#: Paragraphs read or set in one bridge request.
DIRECTION_BATCH = 400


def _own_directions(full: str) -> list[bool] | None:
    from . import _vba

    try:
        return P.own_directions(_vba.Remote(full, "Content").WordOpenXML)
    except Exception:  # noqa: BLE001 - then nothing can be told apart
        return None


def _style_followers(doc, style_name: str):
    """Before a style's direction changes: (its direction, the paragraphs in it that
    follow it: no direction of their own, as the text's XML shows), read in a few
    bridge requests; None without the bridge."""
    from . import _vba

    if _vba.usable():
        return None
    full = _full(doc)
    old = _vba.Remote(full, _style_path(style_name, "ParagraphFormat")).ReadingOrder
    count = _count(doc)
    own = _own_directions(full)
    if own is not None and len(own) != count:
        own = None  # cannot be matched: told apart by direction alone
    following = []
    for first in range(1, count + 1, DIRECTION_BATCH):
        idx = list(range(first, min(count, first + DIRECTION_BATCH - 1) + 1))
        ops = []
        for i in idx:
            ops += [("get", f"Paragraphs/Item(n{i})/Style", "NameLocal"),
                    ("get", f"Paragraphs/Item(n{i})/Format", "ReadingOrder")]
        got = _vba.batch(full, ops)
        following += [i for i, name, order in zip(idx, got[0::2], got[1::2])
                      if name == style_name and order == old and not (own and own[i - 1])]
    return old, following


def _unpin_direction(doc, style_name: str, pinned, new: int) -> int:
    """After the style's direction changed: the paragraphs that followed it and that
    Word for Mac left with the old direction are given the new one. How many."""
    from . import _vba

    old, following = pinned
    if old == new or not following:
        return 0
    full = _full(doc)
    stuck = []
    for at in range(0, len(following), DIRECTION_BATCH):
        part = following[at:at + DIRECTION_BATCH]
        got = _vba.batch(full, [("get", f"Paragraphs/Item(n{i})/Format", "ReadingOrder") for i in part])
        stuck += [i for i, order in zip(part, got) if order == old]
    for at in range(0, len(stuck), DIRECTION_BATCH):
        _vba.batch(full, [("let", f"Paragraphs/Item(n{i})/Format", "ReadingOrder", new)
                          for i in stuck[at:at + DIRECTION_BATCH]])
    return len(stuck)


def _bridged_tabs(doc, path: str, tab_stops) -> tuple[list | None, list[str]]:
    """Tab stops through the VBA bridge: the custom stops read back, or None
    and the warning when the bridge cannot be used."""
    from . import _vba

    why = _vba.usable()
    if why:
        return None, [TABS_ON_MAC.format(why=why)]
    fmt = _vba.Remote(_full(doc), path)
    _vba.apply_tab_stops(fmt, tab_stops)
    return _vba.read_tab_stops(fmt), []


def _range_path(start: int, end: int, *more) -> str:
    from ._vba import path_of

    return path_of(("Range", start, end), *more)

@mac_impl(formatting._format_text_impl)
def format_text(start, end, match, font, horizontal_in_vertical=None):
    doc = backend.word.document()
    spec = P.with_latin_extended(P.given(font, P.FONT_NAMES))
    start, end = _span(doc, start, end)
    span_start, _ = _bounds(doc, start)
    _, span_end = _bounds(doc, end)
    if match is None:
        spans = [(span_start, span_end)]
    else:
        spans = [(s, e) for s, e in _matches(doc, match, True, False)
                 if s >= span_start and e <= span_end]
        if not spans:
            raise ValueError(f"'{match}' does not occur in paragraphs {start} to {end}. "
                             "Nothing was changed.")
    warnings, readback = [], []
    named = P.font_names_in(spec)
    for s, e in spans:
        rng = doc.create_range(start=s, end_=e)
        before = P.mac_read(rng.font_object, named) if named else None
        refused = P.mac_apply(rng.font_object, P.FONT_PROPS, spec)
        across = {}
        if horizontal_in_vertical is not None:
            rng.horizontal_in_vertical.set(getattr(
                _k(), formatting.HORIZONTAL_IN_VERTICAL_MAC[horizontal_in_vertical]))
            have = _name(rng.horizontal_in_vertical.get())
            code = next((formatting.HORIZONTAL_IN_VERTICAL[n] for n, v in
                         formatting.HORIZONTAL_IN_VERTICAL_MAC.items() if v == have), have)
            across, said = formatting.across_answer(horizontal_in_vertical, code)
            warnings += said
        got = P.mac_read(rng.font_object, P.FONT_PROPS)
        _bridged(doc, _range_path(s, e, "Font"), P.FONT_PROPS, spec, refused, got)
        warnings += P.mismatches(spec, got, refused, before)
        readback.append({"text": _clean(rng.content.get())[:80],
                         **formatting.font_readback(got, spec), **across})
    _scroll(doc, *spans[0])
    out = {"success": True, "ranges": len(spans), "read_back": readback[:20]}
    if warnings:
        out["warnings"] = sorted(set(warnings))
    return out


@mac_impl(formatting._set_paragraph_format_impl)
def set_paragraph_format(start, end, paragraph):
    doc = backend.word.document()
    spec = P.given(paragraph, P.PARAGRAPH_NAMES)
    start, end = _span(doc, start, end)
    refused = {}
    align = [p for p in P.PARAGRAPH_PROPS if p.name == "alignment"]
    sides = [P.mac_read(doc.paragraphs[i].paragraph_format, align).get("alignment")
             for i in range(start, min(end, start + 49) + 1)] if "direction" in spec else []
    for i in range(start, end + 1):
        fmt = doc.paragraphs[i].paragraph_format
        refused.update(P.mac_apply(fmt, P.PARAGRAPH_PROPS, spec))
        P.mac_apply_line_spacing(fmt, spec.get("line_spacing_rule"),
                                 spec.get("line_spacing"))
        refused.update(P.mac_apply_borders(doc.paragraphs[i], spec.get("borders")))
        P.mac_apply_shading(doc.paragraphs[i], spec.get("shading"))
    span_start, span_end = _bounds(doc, start)[0], _bounds(doc, end)[1]
    # What the scripting lacks goes on the whole span at once, as on Windows.
    _bridged(doc, _range_path(span_start, span_end, "ParagraphFormat"), P.PARAGRAPH_PROPS,
             spec, refused, {})
    tab_warnings = []
    if "tab_stops" in spec:
        _, tab_warnings = _bridged_tabs(doc, _range_path(span_start, span_end, "ParagraphFormat"),
                                        spec["tab_stops"])
    if spec.get("alignment") in P.FLIPPED_SIDES:
        for i in range(start, end + 1):
            fmt = doc.paragraphs[i].paragraph_format
            instead = P.mirrored(spec, P.mac_read(fmt, align).get("alignment"))
            if instead:
                P.mac_apply(fmt, align, {"alignment": instead})
    out, warnings = [], []
    for i in range(start, min(end, start + 49) + 1):
        fmt = doc.paragraphs[i].paragraph_format
        got = {**P.mac_read(fmt, P.PARAGRAPH_PROPS), **P.mac_read_line_spacing(fmt)}
        here = _bounds(doc, i)
        _bridged_read(doc, _range_path(*here, "ParagraphFormat"), P.PARAGRAPH_PROPS, spec, got)
        if "tab_stops" in spec and not tab_warnings:
            from . import _vba

            got["tab_stops"] = _vba.read_tab_stops(
                _vba.Remote(_full(doc), _range_path(*here, "ParagraphFormat")))
        if "borders" in spec:
            got["borders"] = P.mac_read_borders(doc.paragraphs[i])
        if "shading" in spec:
            got["shading"] = P.mac_read_shading(doc.paragraphs[i])
        if not warnings:
            warnings = (P.mismatches(spec, got, refused) + P.border_mismatches(spec, got)
                        + formatting._tab_mismatch(spec, got))
        info = _info(doc, i)
        out.append({"index": i, "text": info["text"][:80], "style": info["style"],
                    **formatting.paragraph_readback(got, spec)})
    if sides:
        warnings += P.direction_flips(spec, sides, [o.get("alignment") for o in out])
    warnings = warnings + tab_warnings
    result = {"success": True, "paragraphs": out}
    if warnings:
        result["warnings"] = warnings
    _scroll(doc, _bounds(doc, start)[0], _bounds(doc, end)[1])
    return result


@mac_impl(formatting._apply_style_impl)
def apply_style(start, end, style, clear_direct_formatting):
    doc = backend.word.document()
    start, end = _span(doc, start, end)
    value = _style_value(doc, style)
    for i in range(start, end + 1):
        p = doc.paragraphs[i]
        p.style.set(value)
        if clear_direct_formatting:
            p.text_object.font_object.reset()
    infos = [_info(doc, i) for i in range(start, min(end, start + 49) + 1)]
    wanted = infos[0]["style"] if infos else style
    out = {"success": True, "style": wanted, "paragraphs": infos}
    off = [p["index"] for p in infos if p["style"] != wanted]
    if off:
        out["warnings"] = [f"Paragraphs {off} read back with another style."]
    _scroll(doc, _bounds(doc, start)[0], _bounds(doc, end)[1])
    return out


# -- undo ------------------------------------------------------------------------

@mac_impl(edit._undo_impl)
def undo(times):
    doc = backend.word.document()
    done = sum(1 for _ in range(times) if doc.undo(times=1))
    out = {"success": True, "undone": done,
           "note": ("On macOS each change a tool made is its own undo step, so one tool "
                    "call may take several.")}
    if done < times:
        out["warnings"] = [f"Only {done} of {times} steps could be undone."]
    return out


@mac_impl(edit._redo_impl)
def redo(times):
    doc = backend.word.document()
    done = sum(1 for _ in range(times) if doc.redo(times=1))
    out = {"success": True, "redone": done}
    if done < times:
        out["warnings"] = [f"Only {done} of {times} steps could be redone."]
    return out


# -- open, save as ----------------------------------------------------------------

SAVE_K = {".docx": "format_document", ".docm": "format_documentME",
          ".dotx": "format_template", ".doc": "format_document97", ".rtf": "format_rtf",
          ".txt": "format_text", ".pdf": "format_PDF", ".odt": "format_ODT",
          ".htm": "format_HTML", ".html": "format_HTML"}


#: How long word_open_document waits for a file it handed to Word to be open.
OPEN_WAIT = 60.0


def _forget_read_only(full_name) -> None:
    from ..backend.documents import full_name_key

    backend.word.kept_read_only.discard(full_name_key(full_name))


def _open_as_finder_does(word, path, before):
    """Open `path` in Word the way Finder does, and answer the document once
    Word has it open.

    Word for Mac is sandboxed: a file it is told to open over Apple Events
    that it has not been let into before stops the call on a prompt asking
    to grant access to it, for every new file (measured 2026-12-11: 10.7 s
    while the prompt waited, and 60 s and a failed call when nobody saw it).
    A file handed to Word through Launch Services, as Finder and `open` do,
    comes with that access, and no prompt, in a folder Word had never seen.
    Launch Services has no read-only switch, so open_document keeps a file
    opened with read_only from being saved over itself.
    """
    from ..backend.mac import BUNDLE_ID

    done = subprocess.run(["open", "-b", BUNDLE_ID, path], capture_output=True, text=True,
                          timeout=30)
    if done.returncode != 0:
        raise RuntimeError(f"macOS could not hand '{path}' to Word: "
                           f"{(done.stderr or done.stdout).strip() or done.returncode}")
    from ..backend.documents import full_name_key

    wanted = full_name_key(os.path.realpath(path))
    deadline = time.monotonic() + OPEN_WAIT
    while True:
        new = [d for d in word.open_documents() if d.full_name not in before]
        mine = [d for d in new if full_name_key(os.path.realpath(d.full_name)) == wanted]
        if mine:
            return mine[0]
        if time.monotonic() > deadline:
            raise RuntimeError(
                f"'{path}' was handed to Word, but it is not among the open documents after "
                f"{OPEN_WAIT:.0f} s. Word may be showing a dialog about the file (a repair, a "
                "conversion, macros): answer it in Word and call word_open_document again.")
        time.sleep(0.25)


@mac_impl(documents._open_document_impl)
def open_document(path, read_only, visible):
    from ..backend.documents import full_name_key

    if not os.path.exists(path):
        raise ValueError(f"There is no file at '{path}'.")
    word = backend.word
    app = word.get_app(allow_launch=True)
    for d in word.open_documents():
        if full_name_key(d.full_name) == full_name_key(path):
            word.target_full_name = d.full_name
            return {"success": True, **_summary(app.documents[d.index]),
                    "already_open": True}
    before = {d.full_name for d in word.open_documents()}
    # Macros are enabled for a file opened by a program (measured: the setting
    # starts at low on the Mac too). See documents.macros_off.
    was = app.automation_security.get()
    app.automation_security.set(_k().msoAutomationSecurityForceDisable)
    try:
        opened = _open_as_finder_does(word, path, before)
    finally:
        app.automation_security.set(was)
    if read_only:
        from ..backend.documents import full_name_key

        word.kept_read_only.add(full_name_key(opened.full_name))
    word.target_full_name = opened.full_name
    doc = app.documents[opened.index]
    return {"success": True, **_summary(doc), "paragraphs": _count(doc),
            "note": "This document is now the target of calls without `document`."}


def _mac_save_pdf(app, doc, path, from_page, to_page, markup):
    """Word for Mac's PDF, as it will print unless `markup`, of some pages or all.

    Its PDF of a document with comments or tracked changes shrinks each page
    beside a pane that draws them (screen.py), so without `markup` such a
    document is exported from a copy without them. Word for Mac exports every
    page, so a range is taken out of that PDF afterwards."""
    from . import screen

    k = _k()
    source, active = doc, None
    marked = int(doc.count(each=k.Word_comment)) or int(doc.count(each=k.revision))
    if marked and not markup:
        active = screen._mac_active_name(app)
        source = screen._mac_without_markup(app, doc)
    # Every page goes to a file of this call's own beside the PDF, never to
    # one that may be there already: it is deleted afterwards.
    staged = path if from_page is None else f"{path}.{uuid.uuid4().hex}.all.pdf"
    try:
        # With markup, as the user sees it: changes in balloons stay in balloons,
        # though the call shows deletions inline (Worker.deletions_inline).
        with backend.word.user_view() if markup else contextlib.nullcontext():
            source.save_as(file_name=staged, file_format=k.format_PDF)
    finally:
        if source is not doc:
            screen._mac_close_copy(app, source, active)
    if from_page is None:
        return None
    try:
        pages = documents.check_pages(from_page, to_page, pdf_page_count(staged))
        keep_pdf_pages(staged, path, pages)
    finally:
        os.remove(staged)
    return pages


def pdf_page_count(path) -> int:
    import Quartz
    from Foundation import NSURL

    document = Quartz.CGPDFDocumentCreateWithURL(NSURL.fileURLWithPath_(path))
    if document is None:
        raise RuntimeError("Word answered without error, but its PDF cannot be read.")
    return int(Quartz.CGPDFDocumentGetNumberOfPages(document))


def keep_pdf_pages(source, target, pages) -> None:
    """Copy pages first..last of one PDF into another, and count what landed."""
    import Quartz
    from Foundation import NSURL

    document = Quartz.CGPDFDocumentCreateWithURL(NSURL.fileURLWithPath_(source))
    context = Quartz.CGPDFContextCreateWithURL(NSURL.fileURLWithPath_(target), None, None)
    try:
        for number in range(pages[0], pages[1] + 1):
            page = Quartz.CGPDFDocumentGetPage(document, number)
            box = Quartz.CGPDFPageGetBoxRect(page, Quartz.kCGPDFMediaBox)
            Quartz.CGContextBeginPage(context, box)
            Quartz.CGContextDrawPDFPage(context, page)
            Quartz.CGContextEndPage(context)
    finally:
        Quartz.CGPDFContextClose(context)
    if pdf_page_count(target) != pages[1] - pages[0] + 1:
        raise RuntimeError("The pages asked for did not all reach the PDF.")


@mac_impl(documents._save_document_as_impl)
def save_document_as(path, overwrite, from_page=None, to_page=None, markup=False):
    if os.path.exists(path) and not overwrite:
        raise ValueError(f"'{path}' already exists. Pass overwrite=true to replace it.")
    folder = os.path.dirname(path)
    if folder and not os.path.isdir(folder):
        raise ValueError(f"The folder '{folder}' does not exist.")
    k = _k()
    word = backend.word
    doc = word.document()
    ext = os.path.splitext(path)[1].lower()
    own = _full(doc)
    from ..backend.documents import full_name_key

    if ext != ".pdf" and full_name_key(path) == full_name_key(own):
        _refuse_saving_over(doc, "saving it as itself")
    try:
        if ext == ".pdf":
            pages = _mac_save_pdf(word.get_app(), doc, path, from_page, to_page, markup)
        else:
            doc.save_as(file_name=path, file_format=getattr(k, SAVE_K[ext]))
    except Exception as exc:  # noqa: BLE001 - a sandbox refusal is said as one
        why = _sandbox_refusal(exc, path)
        if why is None:
            raise
        raise ValueError(why + " The document stays as it was.") from exc
    if not os.path.exists(path):
        raise RuntimeError(f"Word answered without error, but there is no file at '{path}'.")
    if ext == ".pdf":
        result = {"success": True, "path": path, "bytes": os.path.getsize(path), "document": own,
                  "markup": markup}
        if pages is not None:
            result["pages"] = list(pages)
        return result
    if ext != ".pdf":
        from ..backend.documents import full_name_key

        named = [d for d in word.open_documents()
                 if os.path.basename(d.full_name) == os.path.basename(path)]
        exact = [d for d in named if full_name_key(d.full_name) == full_name_key(path)]
        # By file name only when it cannot be another document of that name.
        chosen = exact or (named if len(named) == 1 else [])
        word.target_full_name = chosen[0].full_name if chosen else None
        # The document is the new file now, which read_only did not ask about.
        _forget_read_only(own)
        own = word.target_full_name or own
    return {"success": True, "path": path, "bytes": os.path.getsize(path), "document": own}


STYLE_TYPES = {"style_type_paragraph": "paragraph", "style_type_character": "character",
               "style_type_table": "table", "style_type_list": "list",
               "style_type_linked": "paragraph", "style_type_paragraph_only": "paragraph"}


@mac_impl(formatting._list_styles_impl)
def list_styles(in_use_only, kind_wanted="text"):
    doc = backend.word.document()
    count = int(doc.count(each=_k().Word_style))
    out = []
    for i in range(1, count + 1):
        s = doc.Word_styles[i]
        if in_use_only and not s.in_use.get():
            continue
        raw = _name(s.style_type.get())
        kind = STYLE_TYPES.get(raw, raw)
        if kind_wanted == "table":
            if kind == "table":
                out.append({"name": s.name_local.get(), "type": kind,
                            "builtin": bool(s.built_in.get())})
            continue
        if kind in ("table", "list"):
            continue
        entry = {"name": s.name_local.get(), "type": kind, "builtin": bool(s.built_in.get())}
        if raw == "style_type_linked":
            entry["linked"] = True
        if kind == "paragraph":
            font = s.font_object
            entry["fonts"] = {"latin": _font_name(font.ascii_name.get()),
                              "east_asian": _font_name(font.east_asian_name.get()),
                              "size": font.font_size.get()}
        out.append(entry)
    return {"success": True, "styles": out}


# -- reading and defining styles ---------------------------------------------------

def _style_object(doc, name: str):
    """The style called `name`: a built-in English name, or the document's own.

    Measured: `Word_styles[k.style_heading1]` finds 見出し 1 in a Japanese Word,
    and `Word_styles[name]` finds a style by its local name.
    """
    value = _style_value(doc, name)
    return doc.Word_styles[value] if not hasattr(value, "name_local") else value


def _mac_style_name(ref):
    try:
        name = ref.name_local.get()
    except Exception:  # noqa: BLE001
        return None
    return name or None  # Normal's base style answers a style named ""


def _style_path(name_local: str, *more) -> str:
    from ._vba import path_of

    return path_of("Styles", ("Item", name_local), *more)


def _mac_style_list(doc, name: str) -> dict | None:
    """A style's numbering, through the VBA bridge (formatting.style_list): Apple
    Events answer a missing value for every level's linked style (measured)."""
    from . import _vba

    key = _full(doc)
    template, level = _vba.batch(key, [("get", _style_path(name), "ListTemplate"),
                                       ("get", _style_path(name), "ListLevelNumber")])
    if template is None:
        return None
    levels = template.at("ListLevels")
    count = levels.Count
    members = ("NumberStyle", "NumberFormat", "LinkedStyle")
    values = _vba.batch(key, [("get", levels.at(("Item", i))._path, m)
                              for i in range(1, count + 1) for m in members])
    return formatting.style_list(level, [
        (i, values[3 * (i - 1)], values[3 * (i - 1) + 1], values[3 * (i - 1) + 2] or None)
        for i in range(1, count + 1)])


#: Word for Mac resets the first paragraph's own formatting (its direction, and with
#: it its alignment) when a style's borders or shading are read or set through
#: Apple Events (measured; not through VBA): they go through the bridge only.
STYLE_BORDERS_NO_BRIDGE = (
    "A style's borders and shading are read and set on the Mac through ms-word-mcp's VBA bridge "
    "only: through Word for Mac's scripting, reading or setting them resets the first paragraph's "
    "own formatting (its direction and alignment; measured). The bridge cannot be used with this "
    "Word ({why}).")


class _BridgedFormat:
    """A paragraph format reached through the bridge, with what P.com_read_borders,
    P.com_apply_borders and the shading pair ask of a COM one."""

    def __init__(self, full: str, path: str) -> None:
        self._full, self._path = full, path

    @property
    def Borders(self):  # noqa: N802 - COM's name
        from . import _vba

        full, path = self._full, self._path

        class _Items:
            def Item(self, code):  # noqa: N802 - COM's name
                return _vba.Remote(full, f"{path}/Borders/Item(n{code})")

        return _Items()

    @property
    def Shading(self):  # noqa: N802 - COM's name
        from . import _vba

        return _vba.Remote(self._full, f"{self._path}/Shading")


def _bridged_style(doc, out: dict, kind: str) -> None:
    """What Windows says of a style and Word for Mac's scripting cannot read
    (quick_style, priority, locked; the font's and paragraph's members it
    lacks; tab stops), through the VBA bridge when it can be used."""
    from . import _vba

    if _vba.usable():
        return
    name = out["name"]
    values = _vba.batch(_full(doc), [("get", _style_path(name), m)
                                     for m in ("QuickStyle", "Priority", "Locked")])
    out.update(zip(("quick_style", "priority", "locked"), values))
    if "font" in out:
        out["font"].update(P.com_read(_vba.Remote(_full(doc), _style_path(name, "Font")),
                                      [p for p in P.FONT_PROPS if p.mac is None]))
    if kind == "paragraph":
        fmt = _vba.Remote(_full(doc), _style_path(name, "ParagraphFormat"))
        out["paragraph"].update(P.com_read(fmt, [p for p in P.PARAGRAPH_PROPS if p.mac is None]))
        out["paragraph"]["tab_stops"] = _vba.read_tab_stops(fmt)
        out["numbering"] = _mac_style_list(doc, name)


def _describe_mac_style(s, doc=None) -> dict:
    raw = _name(s.style_type.get())
    kind = STYLE_TYPES.get(raw, raw)
    out = {"name": s.name_local.get(), "type": kind, "builtin": bool(s.built_in.get()),
           "in_use": bool(s.in_use.get())}
    try:
        out["description"] = s.description.get()
    except Exception:  # noqa: BLE001
        pass
    if kind == "paragraph":
        out["linked"] = raw == "style_type_linked"
        out["base_style"] = _mac_style_name(s.base_style)
        out["next_style"] = _mac_style_name(s.next_paragraph_style)
        out["automatically_update"] = bool(s.automatically_update.get())
        out["no_space_between_same_style"] = bool(s.no_space_between_same.get())
    elif kind == "character":
        out["base_style"] = _mac_style_name(s.base_style)
    if kind in ("paragraph", "character"):
        from .checks import _mac_code

        try:
            out.update(formatting.style_language(_mac_code(s.language_ID.get()),
                                                 _mac_code(s.language_ID_east_asian.get()),
                                                 s.no_proofing.get() is True))
        except Exception:  # noqa: BLE001 - described without it
            pass
        out["font"] = P.mac_read(s.font_object, P.FONT_PROPS)
    if kind == "paragraph":
        fmt = s.paragraph_format
        out["paragraph"] = {**P.mac_read(fmt, P.PARAGRAPH_PROPS),
                            **P.mac_read_line_spacing(fmt)}
        from . import _vba

        why = _vba.usable() if doc is not None else "no document to reach it in"
        if why:
            out["paragraph"]["borders_and_shading"] = STYLE_BORDERS_NO_BRIDGE.format(why=why)
        else:
            fmt_b = _BridgedFormat(_full(doc), _style_path(s.name_local.get(), "ParagraphFormat"))
            borders, shading = P.com_read_borders(fmt_b), P.com_read_shading(fmt_b)
            if borders:
                out["paragraph"]["borders"] = borders
            if shading:
                out["paragraph"]["shading"] = shading
    if doc is not None:
        _bridged_style(doc, out, kind)
    return out


@mac_impl(formatting._get_style_impl)
def get_style(style):
    doc = backend.word.document()
    return {"success": True, "style": _describe_mac_style(_style_object(doc, style), doc)}


@mac_impl(formatting._set_style_impl)
def set_style(style, create, base_style, next_style, font, paragraph, quick_style,
              priority, automatically_update, no_space_between_same_style, numbering=None,
              language=None, east_asian_language=None):
    k = _k()
    doc = backend.word.document()
    exists = True
    try:
        _style_object(doc, style).name_local.get()
    except Exception:  # noqa: BLE001
        exists = False
    if create:
        if exists:
            raise ValueError(f"A style called '{style}' already exists. Leave out "
                             "`create` to change it.")
        # Measured on Word 16.114: `make new Word style`, with or without a
        # type, answers -1708 and makes nothing, whatever the name. VBA's
        # Styles.Add works.
        from . import _vba
        from ..backend.bridge import encode

        why = _vba.usable()
        if why:
            raise ValueError(
                "Creating a style does not work through Word for Mac's scripting (Word "
                "answers -1708 and makes nothing), and ms-word-mcp's VBA bridge, which "
                f"creates one, cannot be used with this Word ({why}). Create it in Word's "
                "Styles pane, or on Windows, then change it here; or base the look on a "
                "built-in style such as \"Body Text\" and change that.")
        # A paragraph style is added as paragraph-only (wdStyleTypeParagraphOnly,
        # 5), with Normal named as its base. Measured on Word for Mac 16.114
        # (2026-12-01): added as a paragraph style (1), it is a linked style,
        # and each time its borders or shading are touched (word_get_style
        # reads them), Word gives every property it does not set itself the
        # formatting at the user's cursor (in a Title: 28 pt, the heading
        # font, spacing -0.5 pt). Added as paragraph-only it stays as its base.
        kind = 5 if create == "paragraph" else formatting._NEW_STYLE_TYPES[create]
        base_name = _mac_style_name(_style_object(doc, base_style or (
            "Normal" if create == "paragraph" else "Default Paragraph Font")))
        word = backend.word
        made = word.vba.call(word.get_app(), "AddStyle", encode(_full(doc)), encode(style),
                             str(kind), encode(base_name or ""))
        s = _style_object(doc, _vba.decode(made[0]))
    else:
        s = _style_object(doc, style)
        s.name_local.get()  # raises if it does not exist
    kind = STYLE_TYPES.get(_name(s.style_type.get()), "paragraph")
    if paragraph and kind != "paragraph":
        raise ValueError(f"'{style}' is a {kind} style, which has no paragraph formatting.")
    if numbering is not None and kind != "paragraph":
        raise ValueError(f"'{style}' is a {kind} style, which takes no numbering.")

    refused = {}
    from .checks import LANGUAGES, _mac_language_value

    # Setting `language ID` to no proofing's ID leaves it as it was (measured);
    # the style's own `no proofing` turns checking off.
    if language == "no_proofing":
        s.no_proofing.set(True)
    elif language is not None:
        s.language_ID.set(_mac_language_value(LANGUAGES[language]))
        s.no_proofing.set(False)
    if east_asian_language is not None:
        s.language_ID_east_asian.set(_mac_language_value(LANGUAGES[east_asian_language]))
    if numbering is not None:
        # `link to list template` is refused (-1708, measured); VBA's works.
        from . import _vba
        from ..backend.bridge import encode

        why = _vba.usable()
        if why:
            refused["numbering"] = (
                "Word for Mac's scripting cannot link a style to a list (-1708), and "
                f"ms-word-mcp's VBA bridge, which can, cannot be used with this Word ({why}).")
        else:
            like = "" if numbering == "none" else _mac_style_name(
                _style_object(doc, numbering["like"]))
            if like and _mac_style_list(doc, like) is None:
                raise ValueError(f"'{numbering['like']}' has no numbering to join. Number it "
                                 "first: word_apply_list with linked_style on its level.")
            word = backend.word
            word.vba.call(word.get_app(), "StyleList", encode(_full(doc)),
                          encode(s.name_local.get()), encode(like),
                          "0" if numbering == "none" else str(numbering["level"]))
    # A style just created has its base already (AddStyle), as on Windows.
    if base_style is not None and not create:
        try:
            s.base_style.set(_style_value(doc, base_style))
        except Exception as exc:  # noqa: BLE001
            refused["base_style"] = str(exc).splitlines()[0]
    if next_style is not None:
        try:
            s.next_paragraph_style.set(_style_value(doc, next_style))
        except Exception as exc:  # noqa: BLE001
            refused["next_style"] = str(exc).splitlines()[0]
    for key, prop, value in (("automatically_update", "automatically_update",
                              automatically_update),
                             ("no_space_between_same_style", "no_space_between_same",
                              no_space_between_same_style)):
        if value is not None:
            try:
                getattr(s, prop).set(value)
            except Exception as exc:  # noqa: BLE001
                refused[key] = str(exc).splitlines()[0]
    asked = {key: value for key, value in (("quick_style", quick_style), ("priority", priority))
             if value is not None}
    if asked:
        from . import _vba

        why = _vba.usable()
        for key, value in asked.items():
            member = {"quick_style": "QuickStyle", "priority": "Priority"}[key]
            if why:
                refused[key] = _vba.NEEDS_BRIDGE.format(why=why)
                continue
            try:
                setattr(_vba.Remote(_full(doc), _style_path(s.name_local.get())), member, value)
            except Exception as exc:  # noqa: BLE001 - reported to the caller
                refused[key] = str(exc).splitlines()[0]
    font_spec = P.with_latin_extended(P.given(font, P.FONT_NAMES))
    para_spec = P.given(paragraph, P.PARAGRAPH_NAMES)
    name = s.name_local.get()
    named = P.font_names_in(font_spec)
    font_before = P.mac_read(s.font_object, named) if named else None
    font_refused = P.mac_apply(s.font_object, P.FONT_PROPS, font_spec) if font_spec else {}
    if font_spec:
        _bridged(doc, _style_path(name, "Font"), P.FONT_PROPS, font_spec, font_refused, {})
    para_refused, tab_warnings = {}, []
    style_side = None
    pinned = _style_followers(doc, name) if "direction" in para_spec else None
    if para_spec:
        fmt = s.paragraph_format
        style_side = P.mac_read(fmt, [p for p in P.PARAGRAPH_PROPS if p.name == "alignment"]).get("alignment")
        para_refused = P.mac_apply(fmt, P.PARAGRAPH_PROPS, para_spec)
        P.mac_apply_line_spacing(fmt, para_spec.get("line_spacing_rule"),
                                 para_spec.get("line_spacing"))
        if para_spec.get("borders") or para_spec.get("shading") is not None:
            from . import _vba

            why = _vba.usable()
            if why:
                for key in ("borders", "shading"):
                    if para_spec.get(key) is not None:
                        para_refused[key] = STYLE_BORDERS_NO_BRIDGE.format(why=why)
            else:
                fmt_b = _BridgedFormat(_full(doc), _style_path(name, "ParagraphFormat"))
                para_refused.update(P.com_apply_borders(fmt_b, para_spec.get("borders")))
                P.com_apply_shading(fmt_b, para_spec.get("shading"))
        _bridged(doc, _style_path(name, "ParagraphFormat"), P.PARAGRAPH_PROPS, para_spec,
                 para_refused, {})
        if "tab_stops" in para_spec:
            _, tab_warnings = _bridged_tabs(doc, _style_path(name, "ParagraphFormat"),
                                            para_spec["tab_stops"])

    described = _describe_mac_style(s, doc)
    warnings = [f"{key} was refused: {why}" for key, why in refused.items()]
    for key, wanted in (("base_style", base_style), ("next_style", next_style)):
        if wanted is not None and key not in refused:
            want = _mac_style_name(_style_object(doc, wanted))
            if described.get(key) != want:
                warnings.append(f"{key} reads back as {described.get(key)!r}, not {want!r}.")
    for key, value in (("automatically_update", automatically_update),
                       ("no_space_between_same_style", no_space_between_same_style),
                       ("quick_style", quick_style), ("priority", priority)):
        read = key in described or key not in ("quick_style", "priority")
        if value is not None and key not in refused and read and described.get(key) != value:
            warnings.append(f"{key} reads back as {described.get(key)!r}, not {value!r}.")
    warnings += P.mismatches(font_spec, described.get("font", {}), font_refused, font_before)
    warnings += P.mismatches(para_spec, described.get("paragraph", {}), para_refused)
    warnings += P.direction_flips(para_spec, [style_side],
                                  [described.get("paragraph", {}).get("alignment")])
    if pinned is not None:
        warnings += P.unpinned_note(
            _unpin_direction(doc, name, pinned, P.DIRECTIONS[para_spec["direction"]]), name)
    warnings += P.border_mismatches(para_spec, described.get("paragraph", {}))
    warnings += tab_warnings
    if "numbering" not in refused and "numbering" in described:
        warnings += formatting.numbering_warnings(numbering, described["numbering"], style)
    warnings += formatting.language_warnings(language, east_asian_language, described)
    if "tab_stops" in para_spec and not tab_warnings:
        warnings += formatting._tab_mismatch(para_spec, described.get("paragraph", {}))
    out = {"success": True, "created": bool(create), "style": described}
    if warnings:
        out["warnings"] = warnings
    return out


# -- lists -------------------------------------------------------------------------

from . import lists  # noqa: E402

NUMBER_STYLES_K = {
    "bullet": "bullet", "arabic": "arabic", "upper_roman": "uppercase_roman",
    "lower_roman": "lowercase_roman", "upper_letter": "uppercase_letter",
    "lower_letter": "lowercase_letter", "ordinal": "ordinal",
    "cardinal_text": "cardinal_text", "ordinal_text": "ordinal_text",
    "arabic_full_width": "arabic_full_width", "arabic_leading_zero": "arabic_lz",
    "number_in_circle": "number_in_circle", "kanji": "kanji", "kanji_digit": "kanji_digit",
    "kanji_traditional": "kanji_traditional", "aiueo": "aiueo",
    "aiueo_half_width": "aiueo_half_width", "iroha": "iroha",
    "iroha_half_width": "iroha_half_width", "chinese_simplified": "simp_chin_num1",
    "chinese_traditional": "trad_chin_num1", "korean_ganada": "ganada",
    "korean_chosung": "chosung", "korean_hangul": "hangul", "hebrew": "hebrew1",
    "arabic_alpha": "arabic1", "hindi_letter": "hindi_letter1",
    "thai_letter": "thai_letter", "lower_russian": "lowercase_russian",
    "upper_russian": "uppercase_russian", "lower_greek": "lowercase_greek",
    "upper_greek": "uppercase_greek", "legal": "legal", "none": "none",
}
LIST_TYPES_K = {"list_no_numbering": "none", "list_listnum_only": "listnum_field",
                "list_bullet": "bullet", "list_simple_numbering": "simple_numbering",
                "list_outline_numbering": "outline_numbering",
                "list_mixed_numbering": "mixed_numbering",
                "list_picture_bullet": "picture_bullet"}


def _mac_paragraph_list(doc, index) -> dict:
    fmt = doc.paragraphs[index].text_object.list_format
    kind = LIST_TYPES_K.get(_name(fmt.list_type.get()), _name(fmt.list_type.get()))
    out = {"index": index,
           "text": _clean(doc.paragraphs[index].text_object.content.get())[:80],
           "list": kind}
    if kind != "none":
        level = fmt.list_level_number.get()
        try:
            bullet = _name(fmt.list_template.list_levels[level].number_style.get()) \
                == "list_number_style_bullet"
        except Exception:  # noqa: BLE001
            bullet = False
        out["list"] = lists.list_kind(kind, bullet)
        out["level"] = level
        out["list_string"] = fmt.list_string.get()
    return out


def _mac_describe_level(lv, index) -> dict:
    raw = _name(lv.number_style.get()).removeprefix("list_number_style_")
    style = next((k for k, v in NUMBER_STYLES_K.items() if v == raw), raw)
    out = {"level": index, "number_style": style, "number_format": lv.number_format.get()}
    if style == "bullet":
        out["bullet"] = out["number_format"]
    font = P.mac_read(lv.font_object, P.FONT_PROPS)
    out["font"] = {"name": font.get("latin_font"), "color": font.get("color"),
                   "size": font.get("size"), "bold": font.get("bold")}
    out["number_position"] = lv.number_position.get()
    out["text_position"] = lv.text_position.get()
    out["start_at"] = lv.start_at.get()
    tab = lv.tab_position.get()
    out["tab_position"] = None if tab in (999999, P.WD_UNDEFINED) else tab
    out["trailing"] = _name(lv.trailing_character.get()).removeprefix("trailing_")
    out["alignment"] = _name(lv.list_level_alignment.get()).removeprefix("list_level_align_")
    out["linked_style"] = lv.linked_style.get() or None
    return out


def _mac_set_level(doc, lv, spec, refused) -> None:
    k = _k()

    def put(key, prop, value):
        try:
            getattr(lv, prop).set(value)
        except Exception as exc:  # noqa: BLE001 - reported to the caller
            refused[f"level {spec['level']} {key}"] = str(exc).splitlines()[0]

    # Measured on Word 16.114: setting a level's number style to bullet is
    # refused (-1708) until its number format is the bullet character, and a
    # number format holding %1 is refused until the style is a numbering one.
    # So a bullet's format goes first, and a number's style.
    style = spec.get("number_style")
    steps = [("number_format", "number_format", spec.get("number_format")),
             ("number_style", "number_style",
              None if style is None
              else getattr(k, "list_number_style_" + NUMBER_STYLES_K[style]))]
    if style not in (None, "bullet"):
        steps.reverse()
    for key, prop, value in steps:
        if value is not None:
            put(key, prop, value)
    if spec.get("picture") is not None:  # on the bullet the steps made
        from .references import _mac_stage

        # Word for Mac reads files in its own container only, as for pictures.
        staged, copied = _mac_stage(spec["picture"])
        try:
            lv.apply_picture_bullet(path=staged)
        except Exception as exc:  # noqa: BLE001 - reported to the caller
            refused[f"level {spec['level']} picture"] = str(exc).splitlines()[0]
        finally:
            if copied:
                os.remove(staged)
    for key in ("number_position", "text_position", "tab_position", "start_at"):
        if spec.get(key) is not None:
            put(key, key, spec[key])
    if spec.get("trailing") is not None:
        put("trailing", "trailing_character", getattr(k, "trailing_" + spec["trailing"]))
    if spec.get("alignment") is not None:
        put("alignment", "list_level_alignment",
            getattr(k, "list_level_align_" + spec["alignment"]))
    if spec.get("linked_style") is not None:
        put("linked_style", "linked_style",
            _mac_style_name(_style_object(doc, spec["linked_style"])))
    font = spec.get("font") or {}
    font_spec = {k_: v for k_, v in {"latin_font": font.get("name"),
                                     "latin_font_extended": font.get("name"),
                                     "color": font.get("color"), "size": font.get("size"),
                                     "bold": font.get("bold")}.items() if v is not None}
    for name, why in P.mac_apply(lv.font_object, P.FONT_PROPS, font_spec).items():
        refused[f"level {spec['level']} font {name}"] = why


@mac_impl(lists._apply_list_impl)
def apply_list(start, end, levels, level, continue_previous):
    for s in levels:
        if s.get("picture") and not os.path.isfile(s["picture"]):
            raise ValueError(lists.NO_PICTURE.format(path=s["picture"]))
    k = _k()
    doc = backend.word.document()
    start, end = _span(doc, start, end)
    specs = [lists._level_spec_defaults(dict(s)) for s in levels]
    outline = len(specs) > 1 or any(s["level"] > 1 for s in specs) or level not in (None, 1)
    # Measured on Word 16.114: `make new list template at` the document works
    # (without `at` it is -1708); changing its levels leaves the galleries and
    # the document's other lists as they were.
    template = doc.make(new=k.list_template, at=doc,
                        with_properties={k.outline_numbered: outline})
    refused: dict = {}
    for spec in specs:
        _mac_set_level(doc, template.list_levels[spec["level"]], spec, refused)
    first, _ = _bounds(doc, start)
    _, last = _bounds(doc, end)
    doc.create_range(start=first, end_=last).list_format.apply_list_format_template(
        list_template=template, continue_previous_list=continue_previous,
        apply_to=k.list_apply_to_whole_list, default_list_behavior=k.word10_list_behavior)
    if level is not None:
        for i in range(start, end + 1):
            doc.paragraphs[i].text_object.list_format.list_level_number.set(level)
    out = [_mac_paragraph_list(doc, i) for i in range(start, end + 1)]
    used = doc.paragraphs[start].text_object.list_format.list_template
    described = [_mac_describe_level(used.list_levels[s["level"]], s["level"]) for s in specs]
    warnings = [f"{key} was refused: {why}" for key, why in refused.items()]
    warnings += lists.picture_warnings(specs, out)
    for spec, got in zip(specs, described):
        for key in ("bullet", "number_format", "number_position", "text_position",
                    "start_at"):
            if spec.get(key) is not None and got.get(key) != spec[key]:
                warnings.append(f"Level {spec['level']} {key} reads back as "
                                f"{got.get(key)!r}, not {spec[key]!r}.")
        wanted_color = (spec.get("font") or {}).get("color")
        if wanted_color and (got["font"].get("color") or "").upper() != \
                "#" + wanted_color.lstrip("#").upper():
            warnings.append(f"Level {spec['level']} font color reads back as "
                            f"{got['font'].get('color')!r}, not {wanted_color!r}.")
    off = [p["index"] for p in out if p["list"] == "none"]
    if off:
        warnings.append(f"Paragraphs {off} read back without a list.")
    _scroll(doc, first, last)
    result = {"success": True, "paragraphs": out, "levels": described}
    if warnings:
        result["warnings"] = warnings
    return result


@mac_impl(lists._set_list_level_impl)
def set_list_level(start, end, level):
    doc = backend.word.document()
    start, end = _span(doc, start, end)
    for i in range(start, end + 1):
        if _mac_paragraph_list(doc, i)["list"] == "none":
            raise ValueError(f"Paragraph {i} is not in a list. Make it one with "
                             "word_apply_list first.")
    for i in range(start, end + 1):
        doc.paragraphs[i].text_object.list_format.list_level_number.set(level)
    out = [_mac_paragraph_list(doc, i) for i in range(start, end + 1)]
    result = {"success": True, "paragraphs": out}
    off = [p["index"] for p in out if p.get("level") != level]
    if off:
        result["warnings"] = [f"Paragraphs {off} read back at another level."]
    return result


@mac_impl(lists._remove_list_impl)
def remove_list(start, end):
    doc = backend.word.document()
    start, end = _span(doc, start, end)
    for i in range(start, end + 1):
        doc.paragraphs[i].text_object.list_format.remove_numbers()
    out = [_mac_paragraph_list(doc, i) for i in range(start, end + 1)]
    result = {"success": True, "paragraphs": out}
    left = [p["index"] for p in out if p["list"] != "none"]
    if left:
        result["warnings"] = [f"Paragraphs {left} are still in a list."]
    return result


@mac_impl(lists._restart_numbering_impl)
def restart_numbering(index):
    # Every way of doing this through Word for Mac's scripting left numbers
    # that changed from one identical run to the next (docs/PROBES.md).
    raise ValueError("Restarting the numbering is not available on macOS: Word for Mac's "
                     "scripting renumbers the list unpredictably, sometimes the paragraphs "
                     "before this one too. Nothing was changed. Use Word for Windows for this.")


@mac_impl(lists._get_list_impl)
def get_list(index):
    doc = backend.word.document()
    _para(doc, index)
    info = _mac_paragraph_list(doc, index)
    if info["list"] == "none":
        return {"success": True, "paragraph": info}
    template = doc.paragraphs[index].text_object.list_format.list_template
    return {"success": True, "paragraph": info,
            "levels": [_mac_describe_level(template.list_levels[i], i) for i in range(1, 10)]}
