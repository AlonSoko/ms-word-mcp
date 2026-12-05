"""Styles, character formatting and paragraph formatting.

Word keeps three fonts on every run of text: one for Latin text, one for
East Asian text (Japanese, Chinese, Korean) and one for complex scripts
(Arabic, Hebrew and other right-to-left text). Setting only one leaves the
others as they were, which is why Japanese text so often stays in the wrong
font. These tools take the three separately and read all three back.

Text and styles share one table of properties (tools/_props.py), so a style
can be given everything a paragraph can, and the other way round.
"""

from __future__ import annotations

from typing import Literal

from pydantic import Field, model_validator

from .. import backend
from . import _props as P
from ._common import READ_ONLY, WRITES, Input, Trimmed, annotations, call, follow
from ._word import (
    WD_COLLAPSE_END, WD_FIND_STOP, check_span, clean_text, paragraph_info,
    paragraphs_in, resolve_style, span_range, style_name,
)
from .checks import Language


class Target(Input):
    """Which text a formatting call works on."""

    start: int = Field(..., ge=1, description="First paragraph, numbered from 1.")
    end: int | None = Field(None, ge=1, description="Last paragraph. Leave out for one.")
    match: str | None = Field(None, min_length=1, max_length=255, description=(
        "Only the occurrences of this text inside those paragraphs, rather than "
        "the paragraphs whole."))


def _target_ranges(doc, start: int, end: int | None, match: str | None):
    start, end = check_span(doc, start, end)
    whole = span_range(doc, start, end)
    if match is None:
        return [whole]
    found = []
    rng = doc.Range(whole.Start, whole.End)
    f = rng.Find
    f.ClearFormatting()
    # A caret is doubled to find itself (Word reads ^ as a special code).
    while f.Execute(FindText=match.replace("^", "^^"), MatchCase=True, Forward=True,
                    Wrap=WD_FIND_STOP,
                    Format=False):
        if rng.End > whole.End:
            break
        found.append(doc.Range(rng.Start, rng.End))
        rng.Collapse(WD_COLLAPSE_END)
    if not found:
        raise ValueError(f"'{match}' does not occur in paragraphs {start} to {end}. "
                         "Nothing was changed.")
    return found


def _needs_something(model, names, what):
    if not any(getattr(model, n, None) is not None for n in names):
        raise ValueError(f"Give at least one {what} to set.")
    return model


# Always read back, whatever was set, so the caller sees the three fonts.
_FONT_ALWAYS = ("latin_font", "east_asian_font", "complex_script_font", "size", "bold",
                "italic", "color")


def font_readback(got: dict, spec: dict) -> dict:
    return {k: v for k, v in got.items() if k in spec or k in _FONT_ALWAYS}


# -- character formatting -------------------------------------------------------

#: Range.HorizontalInVertical (WdHorizontalInVerticalType): tate-chu-yoko, a
#: few characters set across in vertical text. The Mac names are Word.sdef's.
HORIZONTAL_IN_VERTICAL = {"none": 0, "fit_in_line": 1, "resize_line": 2}
HORIZONTAL_IN_VERTICAL_MAC = {"none": "horizontal_in_vertical_none",
                              "fit_in_line": "horizontal_in_vertical_fit_in_line",
                              "resize_line": "horizontal_in_vertical_resize_line"}


def across_answer(wanted: str | None, got) -> tuple[dict, list[str]]:
    """The read-back of tate-chu-yoko, and a warning if Word did not take it."""
    if wanted is None:
        return {}, []
    name = next((k for k, v in HORIZONTAL_IN_VERTICAL.items() if v == got), got)
    if name == wanted:
        return {"horizontal_in_vertical": name}, []
    return {"horizontal_in_vertical": name}, [
        f"horizontal_in_vertical reads back as {name!r}, not {wanted!r}: Word sets a few "
        "characters across (tate-chu-yoko), such as a number in vertical text, not a "
        "longer run."]


class FormatTextInput(Target, P.FontSpec):
    horizontal_in_vertical: Literal[tuple(HORIZONTAL_IN_VERTICAL)] | None = Field(  # type: ignore[valid-type]
        None, description=(
            "Tate-chu-yoko (縦中横): set the text across, upright, inside vertical text, as "
            "a two-digit number in a vertical Japanese line. fit_in_line squeezes it into "
            "one character's width; resize_line widens the line to fit it; none sets it "
            "back. Give it with `match` for the characters to set across."))

    @model_validator(mode="after")
    def _something(self):
        return _needs_something(self, (*P.FONT_NAMES, "horizontal_in_vertical"),
                                "formatting argument")


def _format_text_impl(start, end, match, font, horizontal_in_vertical=None):
    doc = backend.word.document()
    spec = P.with_latin_extended(P.given(font, P.FONT_NAMES))
    ranges = _target_ranges(doc, start, end, match)
    warnings, readback = [], []
    named = P.font_names_in(spec)
    for rng in ranges:
        before = P.com_read(rng.Font, named) if named else None
        refused = P.com_apply(rng.Font, P.FONT_PROPS, spec)
        if horizontal_in_vertical is not None:
            rng.HorizontalInVertical = HORIZONTAL_IN_VERTICAL[horizontal_in_vertical]
        got = P.com_read(rng.Font, P.FONT_PROPS)
        warnings += P.mismatches(spec, got, refused, before)
        across, said = across_answer(horizontal_in_vertical, rng.HorizontalInVertical
                                     if horizontal_in_vertical is not None else None)
        warnings += said
        readback.append({"text": clean_text(rng.Text)[:80], **font_readback(got, spec),
                         **across})
    follow(doc, ranges[0])
    result = {"success": True, "ranges": len(ranges), "read_back": readback[:20]}
    if warnings:
        result["warnings"] = sorted(set(warnings))
    return result


# -- paragraph formatting --------------------------------------------------------

class ParagraphFormatInput(P.ParagraphSpec):
    start: int = Field(..., ge=1, description="First paragraph, numbered from 1.")
    end: int | None = Field(None, ge=1, description="Last paragraph. Leave out for one.")

    @model_validator(mode="after")
    def _something(self):
        return _needs_something(self, P.PARAGRAPH_NAMES, "paragraph setting")


def _tab_mismatch(spec: dict, got: dict) -> list[str]:
    wanted = spec.get("tab_stops")
    if wanted is None:
        return []
    have = [round(t["position"], 1) for t in got.get("tab_stops", [])]
    asked = [round(t["position"], 1) for t in wanted]
    return [] if sorted(have) == sorted(asked) else [
        f"Tab stops read back at {have} points, not {asked}."]


def paragraph_readback(got: dict, spec: dict) -> dict:
    keep = set(spec) | {"alignment", "space_before", "space_after", "line_spacing_rule",
                        "line_spacing_lines", "line_spacing_pt"}
    return {k: v for k, v in got.items() if k in keep}


def _set_paragraph_format_impl(start, end, paragraph):
    doc = backend.word.document()
    spec = P.given(paragraph, P.PARAGRAPH_NAMES)
    start, end = check_span(doc, start, end)
    rng = span_range(doc, start, end)
    fmt = rng.ParagraphFormat
    align = [p for p in P.PARAGRAPH_PROPS if p.name == "alignment"]
    sides = [P.com_read(p.Format, align).get("alignment")
             for _, p in paragraphs_in(doc, start, min(end, start + 49))] if "direction" in spec else []
    refused = P.com_apply(fmt, P.PARAGRAPH_PROPS, spec)
    P.com_apply_line_spacing(fmt, spec.get("line_spacing_rule"), spec.get("line_spacing"))
    P.com_apply_tab_stops(fmt, spec.get("tab_stops"))
    refused.update(P.com_apply_borders(fmt, spec.get("borders")))
    P.com_apply_shading(fmt, spec.get("shading"))
    if spec.get("alignment") in P.FLIPPED_SIDES:
        align = [q for q in P.PARAGRAPH_PROPS if q.name == "alignment"]
        for _, p in paragraphs_in(doc, start, end):
            instead = P.mirrored(spec, P.com_read(p.Format, align).get("alignment"))
            if instead:
                p.Format.Alignment = P.ALIGNMENTS[instead]
    out = []
    warnings = []
    for index, p in paragraphs_in(doc, start, min(end, start + 49)):
        got = {**P.com_read(p.Format, P.PARAGRAPH_PROPS),
               **P.com_read_line_spacing(p.Format)}
        if "tab_stops" in spec:
            got["tab_stops"] = P.com_read_tab_stops(p.Format)
        if "borders" in spec:
            got["borders"] = P.com_read_borders(p.Format)
        if "shading" in spec:
            got["shading"] = P.com_read_shading(p.Format)
        if not warnings:
            warnings = (P.mismatches(spec, got, refused) + _tab_mismatch(spec, got)
                        + P.border_mismatches(spec, got))
        out.append({"index": index, "text": clean_text(p.Range.Text)[:80],
                    "style": style_name(p.Style), **paragraph_readback(got, spec)})
    if sides:
        warnings += P.direction_flips(spec, sides, [o.get("alignment") for o in out])
    follow(doc, rng)
    result = {"success": True, "paragraphs": out}
    if warnings:
        result["warnings"] = warnings
    return result


# -- applying a style ------------------------------------------------------------

STYLE_NAME_HELP = (
    "A built-in English name (\"Heading 1\", \"Normal\", \"Title\") that works in "
    "every language of Word, or the document's own name for a style.")


class ApplyStyleInput(Input):
    start: int = Field(..., ge=1, description="First paragraph, numbered from 1.")
    end: int | None = Field(None, ge=1, description="Last paragraph. Leave out for one.")
    style: Trimmed = Field(..., min_length=1, description=STYLE_NAME_HELP)
    clear_direct_formatting: bool = Field(False, description=(
        "Also remove manual character formatting, so the text looks as the "
        "style says."))


def _apply_style_impl(start, end, style, clear_direct_formatting):
    doc = backend.word.document()
    start, end = check_span(doc, start, end)
    target = resolve_style(doc, style)
    rng = span_range(doc, start, end)
    rng.Style = target
    if clear_direct_formatting:
        rng.Font.Reset()
    out = [paragraph_info(i, p) for i, p in paragraphs_in(doc, start, end)]
    wanted = style_name(target)
    off = [p["index"] for p in out if p["style"] != wanted]
    follow(doc, rng)
    result = {"success": True, "style": wanted, "paragraphs": out[:50]}
    if off:
        result["warnings"] = [f"Paragraphs {off} read back with another style."]
    return result


# -- listing, reading and defining styles ------------------------------------------

class ListStylesInput(Input):
    in_use_only: bool = Field(True, description=(
        "Only the styles the document uses, or has changed. False lists every "
        "style, which is slow."))
    kind: Literal["text", "table"] = Field("text", description=(
        "text: paragraph and character styles. table: table styles (with "
        "in_use_only false, every one Word has), by the names word_insert_table "
        "and word_set_table take."))


# WdStyleType: 1 to 4 are documented for VBA; the interop reference adds 5
# (paragraph only) and 6 (linked) as reserved. Whether a style is linked is
# Style.Linked (docs/reference/word-object-model.md, discrepancy 2).
_STYLE_TYPES = {1: "paragraph", 2: "character", 3: "table", 4: "list", 5: "paragraph",
                6: "paragraph"}
_NEW_STYLE_TYPES = {"paragraph": 1, "character": 2}


def _linked(style) -> bool:
    """Style.Linked: readable on paragraph styles only (measured on Windows)."""
    try:
        return bool(style.Linked)
    except Exception:  # noqa: BLE001
        return False


def _list_styles_impl(in_use_only, kind_wanted="text"):
    doc = backend.word.document()
    styles = doc.Styles
    out = []
    for i in range(1, styles.Count + 1):
        s = styles.Item(i)
        if in_use_only and not s.InUse:
            continue
        kind = _STYLE_TYPES.get(s.Type, s.Type)
        if kind_wanted == "table":
            if kind == "table":
                out.append({"name": s.NameLocal, "type": kind, "builtin": bool(s.BuiltIn)})
            continue
        if kind in ("table", "list"):
            continue
        entry = {"name": s.NameLocal, "type": kind, "builtin": bool(s.BuiltIn)}
        if kind == "paragraph" and _linked(s):
            entry["linked"] = True
        if kind == "paragraph":
            got = P.com_read(s.Font, P.FONT_PROPS)
            entry["fonts"] = {"latin": got.get("latin_font"),
                              "east_asian": got.get("east_asian_font"),
                              "size": got.get("size")}
        out.append(entry)
    return {"success": True, "styles": out}


class GetStyleInput(Input):
    style: Trimmed = Field(..., min_length=1, description=STYLE_NAME_HELP)


def _style_or_none(value):
    """BaseStyle and NextParagraphStyle answer a Style, a name, or nothing."""
    if value in (None, ""):
        return None
    return style_name(value)


def _describe_style(s) -> dict:
    kind = _STYLE_TYPES.get(s.Type, s.Type)
    out = {"name": s.NameLocal, "type": kind, "builtin": bool(s.BuiltIn),
           "in_use": bool(s.InUse)}
    for key, member in (("description", "Description"), ("quick_style", "QuickStyle"),
                        ("priority", "Priority"), ("locked", "Locked")):
        try:
            out[key] = getattr(s, member)
        except Exception:  # noqa: BLE001 - not every style type has it
            pass
    if kind == "paragraph":
        out["linked"] = _linked(s)
        try:
            out["numbering"] = _style_list(s)
        except Exception:  # noqa: BLE001 - described without it
            pass
        for key, member in (("base_style", "BaseStyle"),
                            ("next_style", "NextParagraphStyle")):
            try:
                out[key] = _style_or_none(getattr(s, member))
            except Exception:  # noqa: BLE001
                out[key] = None
        for key, member in (("automatically_update", "AutomaticallyUpdate"),
                            ("no_space_between_same_style",
                             "NoSpaceBetweenParagraphsOfSameStyle")):
            try:
                out[key] = bool(getattr(s, member))
            except Exception:  # noqa: BLE001
                pass
    elif kind == "character":
        try:
            out["base_style"] = _style_or_none(s.BaseStyle)
        except Exception:  # noqa: BLE001
            out["base_style"] = None
    if kind in ("paragraph", "character"):
        try:
            out.update(style_language(s.LanguageID, s.LanguageIDFarEast, s.NoProofing))
        except Exception:  # noqa: BLE001 - described without it
            pass
        out["font"] = P.com_read(s.Font, P.FONT_PROPS)
    if kind == "paragraph":
        fmt = s.ParagraphFormat
        out["paragraph"] = {**P.com_read(fmt, P.PARAGRAPH_PROPS),
                            **P.com_read_line_spacing(fmt)}
        try:
            out["paragraph"]["tab_stops"] = P.com_read_tab_stops(fmt)
        except Exception:  # noqa: BLE001
            pass
        borders, shading = P.com_read_borders(fmt), P.com_read_shading(fmt)
        if borders:
            out["paragraph"]["borders"] = borders
        if shading:
            out["paragraph"]["shading"] = shading
    return out


def _get_style_impl(style):
    doc = backend.word.document()
    return {"success": True, "style": _describe_style(resolve_style(doc, style))}


class StyleNumbering(Input):
    like: Trimmed = Field(..., min_length=1, description=(
        "A numbered style whose numbering this style joins: \"Heading 1\" once the "
        "headings are numbered (word_apply_list with linked_style)."))
    level: int = Field(..., ge=1, le=9, description="The list level this style takes.")


def style_list(level: int, levels: list[tuple]) -> dict:
    """A style's numbering: its level, how that level's number is written, and
    the style each level of the list is linked to. `levels` holds (index,
    NumberStyle, NumberFormat, LinkedStyle) for the list's levels."""
    from .lists import NUMBER_STYLES

    out = {"level": level}
    for index, number_style, number_format, _ in levels:
        if index == level:
            out["number_style"] = next((k for k, v in NUMBER_STYLES.items()
                                        if v == number_style), number_style)
            out["number_format"] = number_format
    out["linked_styles"] = {str(index): linked for index, _, _, linked in levels if linked}
    return out


def _style_list(s) -> dict | None:
    """The style's numbering over COM, or None when it has none."""
    template = s.ListTemplate
    if template is None:
        return None
    levels = template.ListLevels
    return style_list(s.ListLevelNumber, [
        (i, lv.NumberStyle, lv.NumberFormat, lv.LinkedStyle or None)
        for i, lv in ((i, levels.Item(i)) for i in range(1, levels.Count + 1))])


def numbering_warnings(numbering, got: dict | None, name: str) -> list[str]:
    if numbering is None:
        return []
    if numbering == "none":
        return [] if got is None else [f"The style still has numbering: {got}."]
    if got is None or got.get("level") != numbering["level"]:
        return [f"The style reads back at list level {(got or {}).get('level')}, "
                f"not {numbering['level']}."]
    return []


def style_language(language_id, east_asian_id, no_proofing) -> dict:
    """A style's languages, in word_set_language's names."""
    from .checks import language_name

    return {"language": "no_proofing" if no_proofing else language_name(language_id),
            "east_asian_language": language_name(east_asian_id)}


def language_warnings(language, east_asian_language, described: dict) -> list[str]:
    out = []
    for key, wanted in (("language", language), ("east_asian_language", east_asian_language)):
        if wanted is not None and described.get(key) != wanted:
            out.append(f"{key} reads back as {described.get(key)!r}, not {wanted!r}.")
    return out


class SetStyleInput(Input):
    style: Trimmed = Field(..., min_length=1, description=(
        STYLE_NAME_HELP + " With `create`, the name of the new style."))
    create: Literal["paragraph", "character"] | None = Field(None, description=(
        "Create the style, of this type. Refused if a style of that name exists."))
    base_style: Trimmed | None = Field(None, min_length=1, description=(
        "The style this one is based on; it inherits whatever it does not set."))
    next_style: Trimmed | None = Field(None, min_length=1, description=(
        "Paragraph styles: the style of the paragraph that follows when the user "
        "presses Enter."))
    font: P.FontSpec | None = Field(None, description="Character formatting of the style.")
    paragraph: P.ParagraphSpec | None = Field(None, description=(
        "Paragraph formatting of the style (paragraph styles)."))
    quick_style: bool | None = Field(None, description="Show it in the Styles gallery.")
    priority: int | None = Field(None, ge=0, le=99, description=(
        "Its place in the Styles pane, lower first."))
    automatically_update: bool | None = Field(None, description=(
        "Paragraph styles: redefine the style when the user formats text in it."))
    no_space_between_same_style: bool | None = Field(None, description=(
        "Paragraph styles: drop the space before and after between paragraphs of "
        "this style (\"Don't add space between paragraphs of the same style\")."))
    language: Language | None = Field(None, description=(
        "The language the style's text is checked in, as word_set_language names it "
        "(english_us, english_uk, japanese...); no_proofing turns checking off. Every "
        "paragraph in the style follows, which fixes a whole document's language in one call."))
    east_asian_language: Language | None = Field(None, description=(
        "The language of its Japanese, Chinese or Korean text (japanese, "
        "chinese_simplified...)."))
    numbering: StyleNumbering | Literal["none"] | None = Field(None, description=(
        "Paragraph styles: join another style's numbering at a level, as a heading "
        "style of your own joins Heading 1-3 at level 4 ({\"like\": \"Heading 1\", "
        "\"level\": 4}), or \"none\" to take the style's numbering off."))

    @model_validator(mode="after")
    def _consistent(self):
        if self.create == "character" and self.paragraph is not None:
            raise ValueError("A character style has no paragraph formatting.")
        if self.create == "character" and (self.next_style or self.automatically_update
                                           or self.no_space_between_same_style
                                           or self.numbering):
            raise ValueError("next_style, automatically_update, no_space_between_same_style "
                             "and numbering apply to paragraph styles.")
        if self.east_asian_language == "no_proofing":
            raise ValueError("no_proofing goes in `language`: it turns checking off for the "
                             "whole style.")
        from .checks import COMPLEX_SCRIPT, STYLE_COMPLEX

        if self.language in COMPLEX_SCRIPT:
            raise ValueError(STYLE_COMPLEX.format(language=self.language).rstrip("."))
        if self.create is None and all(getattr(self, f) is None for f in (
                "base_style", "next_style", "font", "paragraph", "quick_style", "priority",
                "automatically_update", "no_space_between_same_style", "numbering",
                "language", "east_asian_language")):
            raise ValueError("Give something to set, or `create` to make the style.")
        return self


def _find_style(doc, name):
    try:
        return resolve_style(doc, name)
    except ValueError:
        return None


# wdStyleNormal and wdStyleDefaultParagraphFont (reference B.2).
_PLAIN_BASE = {"paragraph": -1, "character": -66}


def _start_plain(doc, s, kind, base_style) -> None:
    """Make a style just added look like its base style and nothing else.

    Measured on Word for Windows: Styles.Add takes the paragraph style and the
    manual formatting of wherever the user's cursor is (a style added with
    the cursor in a bold Title came out based on Title, 28 pt and bold), and
    Font.Reset on a style raises 0x800A174B. Copying the base style's Font
    and ParagraphFormat gives a style that differs from its base in nothing.
    """
    from ._word import BUILTIN_STYLES, resolve_style

    # The base as the measured probe set it: a WdBuiltinStyle constant where
    # there is one (BaseStyle takes "the local name …, an integer or a
    # WdBuiltinStyle constant, or an object").
    key = " ".join((base_style or "").lower().split())
    constant = BUILTIN_STYLES.get(key) if base_style else _PLAIN_BASE[kind]
    base = doc.Styles.Item(constant) if constant is not None else resolve_style(doc, base_style)
    s.BaseStyle = constant if constant is not None else base
    s.Font = base.Font.Duplicate
    if kind == "paragraph":
        s.ParagraphFormat = base.ParagraphFormat.Duplicate


def _style_followers(doc, s):
    """Before a style's direction changes: (its direction, the paragraphs in it that
    follow it: that direction and none of their own, as the text's XML shows)."""
    old = int(s.ParagraphFormat.ReadingOrder)
    name = style_name(s)
    paras = doc.Paragraphs
    count = paras.Count
    try:
        own = P.own_directions(doc.Content.WordOpenXML)
    except Exception:  # noqa: BLE001 - then told apart by direction alone
        own = None
    if own is not None and len(own) != count:
        own = None
    following = []
    for i in range(1, count + 1):
        p = paras.Item(i)
        if style_name(p.Style) == name and int(p.Format.ReadingOrder) == old and not (own and own[i - 1]):
            following.append(i)
    return old, following


def _unpin_direction(doc, pinned, new: int) -> int:
    """After the change: the paragraphs that followed the style and that Word left
    with its old direction are given the new one. How many."""
    old, following = pinned
    if old == new:
        return 0
    paras = doc.Paragraphs
    stuck = [i for i in following if int(paras.Item(i).Format.ReadingOrder) == old]
    for i in stuck:
        paras.Item(i).Format.ReadingOrder = new
    return len(stuck)


def _set_style_impl(style, create, base_style, next_style, font, paragraph, quick_style,
                    priority, automatically_update, no_space_between_same_style,
                    numbering=None, language=None, east_asian_language=None):
    doc = backend.word.document()
    existing = _find_style(doc, style)
    if create:
        if existing is not None:
            raise ValueError(f"A style called '{style}' already exists. Leave out "
                             "`create` to change it.")
        s = doc.Styles.Add(style, _NEW_STYLE_TYPES[create])
        _start_plain(doc, s, create, base_style)
    else:
        if existing is None:
            resolve_style(doc, style)  # raises with the names that exist
        s = existing
    kind = _STYLE_TYPES.get(s.Type, s.Type)
    if paragraph and kind != "paragraph":
        raise ValueError(f"'{style}' is a {kind} style, which has no paragraph formatting.")
    if numbering is not None and kind != "paragraph":
        raise ValueError(f"'{style}' is a {kind} style, which takes no numbering.")
    if numbering not in (None, "none"):
        like = resolve_style(doc, numbering["like"])
        if like.ListTemplate is None:
            raise ValueError(f"'{numbering['like']}' has no numbering to join. Number it "
                             "first: word_apply_list with linked_style on its level.")

    refused = {}
    from .checks import LANGUAGES

    if language == "no_proofing":
        s.NoProofing = True
    elif language is not None:
        s.LanguageID = LANGUAGES[language]
        s.NoProofing = False
    if east_asian_language is not None:
        s.LanguageIDFarEast = LANGUAGES[east_asian_language]
    if numbering == "none":
        s.LinkToListTemplate(None)
    elif numbering is not None:
        s.LinkToListTemplate(like.ListTemplate, numbering["level"])
    # A style just created already has its base (_start_plain); setting it
    # again is left out, since that is the one step the measured clean path
    # (scripts/probes/windows_style_steps.py) does not take.
    if base_style is not None and not create:
        try:
            s.BaseStyle = resolve_style(doc, base_style)
        except Exception as exc:  # noqa: BLE001
            refused["base_style"] = str(exc)
    if next_style is not None:
        try:
            s.NextParagraphStyle = resolve_style(doc, next_style)
        except Exception as exc:  # noqa: BLE001
            refused["next_style"] = str(exc)
    for key, member, value in (("quick_style", "QuickStyle", quick_style),
                               ("priority", "Priority", priority),
                               ("automatically_update", "AutomaticallyUpdate",
                                automatically_update),
                               ("no_space_between_same_style",
                                "NoSpaceBetweenParagraphsOfSameStyle",
                                no_space_between_same_style)):
        if value is not None:
            try:
                setattr(s, member, value)
            except Exception as exc:  # noqa: BLE001
                refused[key] = str(exc)
    font_spec = P.with_latin_extended(P.given(font, P.FONT_NAMES))
    para_spec = P.given(paragraph, P.PARAGRAPH_NAMES)
    named = P.font_names_in(font_spec)
    font_before = P.com_read(s.Font, named) if named else None
    font_refused = P.com_apply(s.Font, P.FONT_PROPS, font_spec) if font_spec else {}
    para_refused, style_side = {}, None
    pinned = _style_followers(doc, s) if "direction" in para_spec else None
    if para_spec:
        fmt = s.ParagraphFormat
        style_side = P.com_read(fmt, [p for p in P.PARAGRAPH_PROPS if p.name == "alignment"]).get("alignment")
        para_refused = P.com_apply(fmt, P.PARAGRAPH_PROPS, para_spec)
        P.com_apply_line_spacing(fmt, para_spec.get("line_spacing_rule"),
                                 para_spec.get("line_spacing"))
        P.com_apply_tab_stops(fmt, para_spec.get("tab_stops"))
        para_refused.update(P.com_apply_borders(fmt, para_spec.get("borders")))
        P.com_apply_shading(fmt, para_spec.get("shading"))

    described = _describe_style(s)
    warnings = [f"{k} was refused: {v}" for k, v in refused.items()]
    for key, wanted in (("base_style", base_style), ("next_style", next_style)):
        if wanted is not None and key not in refused:
            have = described.get(key)
            if have != style_name(resolve_style(doc, wanted)):
                warnings.append(f"{key} reads back as {have!r}, not {wanted!r}.")
    for key, value in (("quick_style", quick_style), ("priority", priority),
                       ("automatically_update", automatically_update),
                       ("no_space_between_same_style", no_space_between_same_style)):
        if value is not None and key not in refused and key in described \
                and described[key] != value:
            warnings.append(f"{key} reads back as {described[key]!r}, not {value!r}.")
    warnings += P.mismatches(font_spec, described.get("font", {}), font_refused, font_before)
    warnings += P.mismatches(para_spec, described.get("paragraph", {}), para_refused)
    warnings += P.direction_flips(para_spec, [style_side], [described.get("paragraph", {}).get("alignment")])
    if pinned is not None:
        warnings += P.unpinned_note(_unpin_direction(doc, pinned, P.DIRECTIONS[para_spec["direction"]]),
                                    style_name(s))
    warnings += _tab_mismatch(para_spec, described.get("paragraph", {}))
    warnings += P.border_mismatches(para_spec, described.get("paragraph", {}))
    warnings += numbering_warnings(numbering, described.get("numbering"), style)
    warnings += language_warnings(language, east_asian_language, described)
    result = {"success": True, "created": bool(create), "style": described}
    if warnings:
        result["warnings"] = warnings
    return result


def register(mcp) -> None:
    @mcp.tool(name="word_format_text", annotations=annotations("Format text", WRITES))
    async def word_format_text(params: FormatTextInput) -> str:
        """Set character formatting on paragraphs, or on each occurrence of
        `match` inside them: fonts, size, bold, italic, underline style and
        color, color, strikethrough, super- and subscript, caps, hidden,
        character spacing, scaling, kerning, raised or lowered position,
        Japanese emphasis dots, the character grid, and tate-chu-yoko (a few
        characters set across in vertical text).

        Latin, East Asian and complex-script (right-to-left) text each have
        their own font; set the ones you mean. What was set is read back, and
        what Word did not take comes back as a warning. Prefer word_set_style
        for formatting that recurs.
        """
        p = params
        return await call(_format_text_impl, p.start, p.end, p.match,
                          p.model_dump(include=set(P.FONT_NAMES)), p.horizontal_in_vertical,
                          undo="Format text")

    @mcp.tool(name="word_set_paragraph_format",
              annotations=annotations("Paragraph format", WRITES))
    async def word_set_paragraph_format(params: ParagraphFormatInput) -> str:
        """Set paragraph formatting and read it back: alignment, line spacing,
        spacing before and after in points or in grid lines, indents in points
        or in character widths, grid snapping, keep-with-next and page flow,
        outline level, and the East Asian options (line-breaking rules, hanging
        punctuation, space between Japanese and Latin text)."""
        p = params
        return await call(_set_paragraph_format_impl, p.start, p.end,
                          p.model_dump(include=set(P.PARAGRAPH_NAMES)),
                          undo="Paragraph format")

    @mcp.tool(name="word_apply_style", annotations=annotations("Apply a style", WRITES))
    async def word_apply_style(params: ApplyStyleInput) -> str:
        """Apply a paragraph style to paragraphs, and read the style back.
        As in Word, the paragraphs' own paragraph formatting (spacing,
        indents, line spacing set directly) gives way to the style;
        clear_direct_formatting also removes their own character formatting
        (bold, size, fonts set directly).

        Prefer styles to manual formatting: headings with heading styles make
        the outline, the navigation pane and the table of contents work.
        """
        p = params
        return await call(_apply_style_impl, p.start, p.end, p.style,
                          p.clear_direct_formatting, undo="Apply style")

    @mcp.tool(name="word_list_styles", annotations=annotations("List styles", READ_ONLY))
    async def word_list_styles(params: ListStylesInput) -> str:
        """The document's paragraph and character styles with their fonts, or
        (kind "table") its table styles."""
        return await call(_list_styles_impl, params.in_use_only, params.kind)

    @mcp.tool(name="word_get_style", annotations=annotations("Read a style", READ_ONLY))
    async def word_get_style(params: GetStyleInput) -> str:
        """Everything a style defines: its type, base and next style, gallery
        settings, every character property and every paragraph property, in
        the same names word_set_style takes."""
        return await call(_get_style_impl, params.style)

    @mcp.tool(name="word_set_style", annotations=annotations("Define a style", WRITES))
    async def word_set_style(params: SetStyleInput) -> str:
        """Create a style or change one: base and next style, gallery settings,
        and any character or paragraph property, then read the whole style back.

        Changing a style changes every paragraph in it at once, which is how a
        document stays consistent: define the look in styles, then apply them.
        """
        p = params
        return await call(
            _set_style_impl, p.style, p.create, p.base_style, p.next_style,
            p.font.model_dump() if p.font else None,
            p.paragraph.model_dump() if p.paragraph else None,
            p.quick_style, p.priority, p.automatically_update,
            p.no_space_between_same_style,
            p.numbering.model_dump() if isinstance(p.numbering, StyleNumbering) else p.numbering,
            p.language, p.east_asian_language, undo="Define style")
