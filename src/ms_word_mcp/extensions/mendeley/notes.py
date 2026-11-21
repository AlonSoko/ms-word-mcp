"""Mendeley Desktop documents in a note style: citations in footnotes.

Mendeley Cite takes no footnote styles and refuses a document with citations
in its footnotes, so a document in a note style (Chicago notes, say) keeps
its citations as Mendeley Desktop made them: each in a footnote of its own,
as a field `ADDIN CSL_CITATION {json}` whose `properties.noteIndex` is the
footnote's number, rendered with that number so that a reference cited again
is shortened. Measured with Mendeley Desktop 1.19.8 (its Word plugin's
refreshDocument, ConvertIntextToFootnote and getFootnoteNumber; the fields
its refresh writes).

The style is the document's custom property "Mendeley Citation Style_1" (a
zotero.org/styles URL). Desktop renders with its own copy of the style, which
can be years older than the CSL repository's: that copy is used when Desktop
is on this computer, else the repository's file as it was when Desktop was
last distributed.
"""

from __future__ import annotations

import json
import os
import re
import urllib.parse
import xml.etree.ElementTree as ET

from . import formats as fmt
from . import markup
from . import render as engine

STYLE_PROPERTY = "Mendeley Citation Style"
DOCUMENT_PROPERTY = "Mendeley Document"
SCHEMA = "https://github.com/citation-style-language/schema/raw/master/csl-citation.json"
URI = "http://www.mendeley.com/documents/?uuid={}"
FORMATTING = "{Formatting Citation}"
#: Mendeley Desktop was last distributed in September 2022 (Elsevier).
DESKTOP_END = "2022-09-01T00:00:00Z"
COMMITS = "https://api.github.com/repos/citation-style-language/styles/commits?{}"
AT_COMMIT = "https://raw.githubusercontent.com/citation-style-language/styles/{}/{}.csl"
_UUID = re.compile(r"^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$")
#: markup's formatting, as fields.field_set() spells it.
FLAG_LETTERS = {"italic": "i", "bold": "b", "underline": "u", "superscript": "p", "subscript": "s",
                "small_caps": "c"}


# -- the style, as Mendeley Desktop has it --------------------------------------------------------

def style_folders() -> list[str]:
    """Where Mendeley Desktop keeps its styles (measured on Windows: the styles
    it downloaded, then those it was installed with); WORD_MENDELEY_DESKTOP_STYLES first."""
    out = []
    if os.environ.get("WORD_MENDELEY_DESKTOP_STYLES"):
        out.append(os.environ["WORD_MENDELEY_DESKTOP_STYLES"])
    if os.name == "nt":
        local = os.environ.get("LOCALAPPDATA")
        if local:
            out.append(os.path.join(local, "Mendeley Ltd", "Mendeley Desktop", "citationStyles-1.0"))
        for env in ("ProgramFiles(x86)", "ProgramFiles"):
            if os.environ.get(env):
                out.append(os.path.join(os.environ[env], "Mendeley Desktop", "citationStyles-1.0"))
    return out


def _at_end_of_desktop(name: str) -> tuple[str, str]:
    """The repository's file `name` as it was when Desktop was last distributed."""
    cache = f"desktop-style-{name}.csl"
    path = os.path.join(engine.cache_dir(), cache)
    if not os.path.isfile(path):
        query = urllib.parse.urlencode({"path": f"{name}.csl", "until": DESKTOP_END, "per_page": 1})
        try:
            commits = json.loads(engine._download(COMMITS.format(query)))
        except ValueError as exc:
            raise engine.Unavailable(f"GitHub's answer about '{name}' is not JSON") from exc
        if not commits:
            raise engine.Unavailable(f"'{name}' was not a style of the CSL repository while Mendeley Desktop "
                                     "was distributed")
        engine._cached(cache, AT_COMMIT.format(commits[0]["sha"], name))
    with open(path, encoding="utf-8") as fh:
        return fh.read(), "the CSL repository as of September 2022"


def desktop_style(style_id: str) -> tuple[str, str]:
    """(the style ready to render, where it came from), as Mendeley Desktop has it."""
    name = engine.style_name(style_id)
    xml, source = None, None
    for folder in style_folders():
        path = os.path.join(folder, f"{name}.csl")
        if os.path.isfile(path):
            with open(path, encoding="utf-8") as fh:
                xml, source = fh.read(), f"Mendeley Desktop's own copy ({path})"
            break
    if xml is None:
        xml, source = _at_end_of_desktop(name)
        source += (" (Mendeley Desktop is not on this computer: its own copy, which it renders with, "
                   "may be older and differ)")
    parent = engine._parent(xml)
    if not parent:
        return xml, source
    locale = ET.fromstring(xml).get("default-locale")
    base, _ = desktop_style(parent)
    if locale and "default-locale" not in base[:500]:
        base = base.replace("<style ", f'<style default-locale="{locale}" ', 1)
    return base, source


def is_note_style(xml: str) -> bool:
    return ET.fromstring(xml).get("class") == "note"


# -- the fields ---------------------------------------------------------------------------------

def key_of(raw: dict) -> str:
    """What a reference is known by across the document's citations: its
    Desktop library UUID, else its title."""
    return fmt.desktop_id(raw) or "title:" + re.sub(r"\W+", " ", (raw.get("itemData") or {}).get("title", "")).strip().lower()


def citation_fields(listed: list[dict]) -> list[dict]:
    """The Desktop citations among the core's fields (fields.field_list()), each
    with its parsed JSON; those in notes in their notes' order, then those in the text."""
    out = []
    for f in listed:
        try:
            parsed = fmt.parse_field(f["code"])
        except ValueError as exc:
            out.append({**f, "data": None, "problem": str(exc)})
            continue
        if parsed is None or parsed["kind"] != "citation":
            continue
        out.append({**f, "data": parsed["data"], "form": parsed["form"],
                    "problem": None if parsed["data"] else "an old Desktop citation without its references' data"})
    return sorted(out, key=lambda f: (f["story"] != 2, f["note"], f["begin"]))


def bibliography_fields(listed: list[dict]) -> list[dict]:
    out = []
    for f in listed:
        try:
            parsed = fmt.parse_field(f["code"])
        except ValueError:
            continue
        if parsed and parsed["kind"] == "bibliography" and f["story"] == 1:
            out.append(f)
    return out


def raw_item(item: dict, n: int, extras: dict | None = None) -> dict:
    """A reference as Desktop writes it in a citation: id ITEM-n, itemData (its
    keys sorted, as Desktop's are), uris (the library UUID, when it has one)."""
    data = {k: v for k, v in item.items() if k not in ("id",)}
    data["id"] = f"ITEM-{n}"
    out = {"id": f"ITEM-{n}", "itemData": dict(sorted(data.items()))}
    out.update({k: v for k, v in (extras or {}).items() if v not in (None, "", False)})
    if out.get("label") == "page":  # CSL's default: Desktop leaves it out (measured)
        del out["label"]
    if _UUID.match(str(item.get("id", ""))):
        out["uris"] = [URI.format(item["id"])]
    return out


def code(items: list[dict], note: int, html: str, plain: str, previous: str) -> str:
    """The field code of a citation, its keys in Desktop's order."""
    data = {"citationItems": items,
            "mendeley": {"formattedCitation": html, "plainTextFormattedCitation": plain,
                         "previouslyFormattedCitation": previous},
            "properties": {"noteIndex": note}, "schema": SCHEMA}
    return "ADDIN CSL_CITATION " + json.dumps(data, ensure_ascii=False, separators=(",", ":"))


def spans(html: str) -> tuple[str, list[tuple[int, int, str]]]:
    """The text of citeproc's HTML and its formatting as field_set() takes it
    (positions in UTF-16 units, as Word counts)."""
    text, found = markup.runs(html)
    u16 = lambda s: len(s.encode("utf-16-le")) // 2  # noqa: E731
    return text, [(u16(text[:a]), u16(text[:b]), "".join(FLAG_LETTERS[f] for f in sorted(flags)))
                  for a, b, flags in found]


def render(cited: list[dict], xml: str, lang: str = "en-US", bibliography: bool = False) -> dict:
    """Each citation's HTML as Desktop renders it: the references known by
    key_of() across citations, each citation with its note's number."""
    clusters = []
    for n, f in enumerate(cited):
        entries = []
        for it in f["data"]["citationItems"]:
            k = key_of(it)
            entries.append({**{x: it[x] for x in it if x not in ("itemData", "uris", "id")},
                            "id": k, "itemData": {**(it.get("itemData") or {}), "id": k}})
        clusters.append({"citationID": f"NOTE-{n}", "citationItems": entries})
    return engine.render(clusters, xml, lang, bibliography=bibliography, output="html",
                         notes=[f["note"] for f in cited], abbreviate=False, engine=engine.DESKTOP_ENGINE)


def style_facts(xml: str, style_id: str) -> dict:
    """A style's title, format and locale read from its own XML (as render.style_info
    reads the repository's), for a style had from Desktop's copy."""
    root = ET.fromstring(xml)
    ns = engine.CSL_NS
    info = root.find(f"{ns}info")
    title = (info.findtext(f"{ns}title") if info is not None else None) or engine.style_name(style_id)
    return {"id": "https://www.zotero.org/styles/" + engine.style_name(style_id), "title": title,
            "format": "note" if root.get("class") == "note" else "in-text",
            "locale": root.get("default-locale") or "en-US"}
