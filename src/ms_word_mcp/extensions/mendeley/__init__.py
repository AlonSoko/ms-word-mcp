"""Mendeley Cite: its citations read, its references found, and real ones inserted.

An extension (extensions/__init__.py): loaded when WORD_EXTENSIONS names
mendeley.

Mendeley Cite, the Word add-in of Mendeley Reference Manager, keeps each
citation in a rich-text content control tagged
MENDELEY_CITATION_v3_ + base64 of compact JSON: the citation's own id, the
text Mendeley rendered (manualOverride.citeprocText) and each reference
cited, as its Mendeley library id and its data in CSL-JSON (itemData).
The bibliography is a content control tagged MENDELEY_BIBLIOGRAPHY.

Measured on Word for Mac 16.114 with Mendeley Cite 1.55 (README.md): a
control written in that format, by anyone, is a citation to the add-in. Its
refresh (the ↻ in its pane) renumbers every citation in the order the
references first appear and rebuilds the bibliography from the controls, not
from the list it keeps in its own settings. So the tools here write citations
as Mendeley does, number the new one as Mendeley will, and leave the rest of
the renumbering and the bibliography to that refresh.

A reference already cited in the document is cited again with the same id
and data, so it stays one entry of the bibliography. A new one is taken from
a BibTeX file exported from Mendeley Reference Manager, with its library id
looked up in Mendeley Reference Manager's own database on this computer.

The content controls themselves are the core's (tools/content_controls.py):
COM on Windows, ms-word-mcp's VBA bridge on the Mac.
"""

from __future__ import annotations

import glob
import json
import logging
import os
import re
import sqlite3
import uuid
import zipfile
from typing import Literal

from pydantic import Field, field_validator, model_validator

from ... import backend
from ...tools import content_controls as cc
from ...tools import fields
from ...tools._common import (DESTRUCTIVE, READ_ONLY, WRITES, Input, Trimmed, annotations, call, local_path,
                              mac_impl)
from ...tools._word import clean_text
from . import formats as fmt
from . import online as web
from . import markup
from . import notes as desktop_notes
from . import render as engine
from . import webapi

logger = logging.getLogger(__name__)

NAME = "mendeley"
ADD_IN = "Mendeley Cite (Mendeley Reference Manager's Word add-in)"
DESCRIPTION = ("Mendeley Cite's citations: list them, find references, and insert real ones "
               "that the add-in numbers and puts in its bibliography.")
AREA = "Citations and references (Mendeley Cite)"
#: Mendeley Cite's renderer, citeproc-js, runs in an embedded V8 (render.py).
REQUIRES = {"py_mini_racer": "pip install ms-word-mcp[mendeley] (installs mini-racer)"}
#: The style of a document that names none yet (Mendeley Cite has not set one).
STYLE_SETTING = "WORD_MENDELEY_STYLE"

PREFIX = fmt.V3
BIBLIOGRAPHY = fmt.BIBLIOGRAPHY
PENDING = "[?]"

#: What Mendeley Cite does with a document that has Desktop citations in footnotes (measured).
IN_NOTES = ("{n} Mendeley Desktop citation(s) are in footnotes or endnotes, a footnote style. "
            "Mendeley Cite refuses to update a document while any are there (\"Unable to update "
            "document ... citations in your footnotes\"), not only those citations. "
            "word_upgrade_citations with footnote_citations=\"to_text\" turns them into plain text, "
            "as Mendeley Cite asks.")
#: Mendeley Cite checks a document for older citations when it loads it (measured).
REOPEN = ("If Mendeley Cite was open on this document, save, close and reopen the document "
          "first: Mendeley Cite only looks for older citations when it loads a document. Then ")
REFRESH = ("Open Mendeley Cite (References > Mendeley Cite) and press its refresh (↻): it "
           "renumbers the citations and rebuilds the bibliography.")


# -- Mendeley's format ------------------------------------------------------------------

decode_tag = fmt.decode_v3
encode_tag = fmt.encode_v3


def new_citation(items: list[dict], text: str) -> dict:
    return {"citationID": "MENDELEY_CITATION_" + str(uuid.uuid4()),
            "properties": {"noteIndex": 0},
            "isEdited": False,
            "manualOverride": {"isManuallyOverridden": False, "citeprocText": text,
                               "manualOverrideText": ""},
            "citationItems": [{"id": i["id"], "itemData": i, "isTemporary": False}
                              for i in items]}


def with_text(data: dict, text: str) -> dict:
    return {**data, "manualOverride": {**data["manualOverride"], "citeprocText": text}}


#: What a cited reference may carry besides its data, in the order Mendeley Cite
#: writes it (its `Bm()`); any of these makes the citation `isEdited` (its `Pm()`).
EXTRAS = ("prefix", "suffix", "locator", "label", "suppress-author", "author-only")
#: CSL's locator labels, as Mendeley Cite offers them, and their short forms.
LABELS = {"book": "bk.", "chapter": "chap.", "column": "col.", "figure": "fig.", "folio": "f.",
          "issue": "no.", "line": "l.", "note": "n.", "opus": "op.", "page": "p.",
          "paragraph": "para.", "part": "pt.", "section": "sec.", "sub verbo": "s.v.",
          "verse": "v.", "volume": "vol."}


def ordered(entry: dict) -> dict:
    """A cited reference's keys in Mendeley Cite's order: id, itemData, the extras, the rest."""
    head = [k for k in ("id", "itemData", *EXTRAS) if k in entry]
    return {k: entry[k] for k in head + [k for k in entry if k not in head]}


def is_edited(entries: list[dict]) -> bool:
    return any(bool(e.get(k)) for e in entries for k in EXTRAS if k != "label")


def apply_details(entry: dict, d) -> None:
    """A reference's locator, label, prefix, suffix and author display, as given
    (None leaves one as it is; "" or False takes it off)."""
    for key, value in (("prefix", d.prefix), ("suffix", d.suffix), ("locator", d.locator)):
        if value is None:
            continue
        if value == "":
            entry.pop(key, None)
            if key == "locator":
                entry.pop("label", None)
        else:
            entry[key] = value
    if d.label is not None:
        entry["label"] = d.label
    elif entry.get("locator") and "label" not in entry:
        entry["label"] = "page"
    for key, value in (("suppress-author", d.suppress_author), ("author-only", d.author_only)):
        if value is True:
            entry[key] = True
        elif value is False:
            entry.pop(key, None)
    if entry.get("suppress-author") and entry.get("author-only"):
        raise ValueError(f"{label(entry['itemData'])}: suppress_author and author_only cannot both "
                         "be set. Nothing was changed.")


def find_in(entries: list[dict], spec: str) -> int:
    """Which of a citation's references `spec` names: by id, DOI, PMID or label."""
    kind, value = _kind(spec)
    for i, e in enumerate(entries):
        item = e["itemData"]
        if (e["id"] == spec.strip() or (kind == "doi" and norm_doi(item.get("DOI", "")) == value)
                or (kind == "pmid" and str(item.get("PMID", "")) == value)
                or label(item).lower() == spec.strip().lower()):
            return i
    raise ValueError(f"'{spec}' is not one of this citation's references "
                     f"({'; '.join(label(e['itemData']) for e in entries)}). Nothing was changed.")


def locate(entries: list[dict], spec: str, doc_items: dict[str, dict], bib_file: str | None) -> int:
    """find_in(), or a reference named by its BibTeX key: resolved as
    word_insert_citation resolves it, then found by its id."""
    try:
        return find_in(entries, spec)
    except ValueError:
        if not bib_file:
            raise
        found, _ = resolve([spec], doc_items, bib_file)
        return find_in(entries, found[0]["id"])


def reference_view(entry: dict) -> dict:
    out = summary(entry["itemData"])
    for key in EXTRAS:  # "label" is the reference's own (authors, year): the locator's is locator_label
        if key in entry:
            out["locator_label" if key == "label" else key.replace("-", "_")] = entry[key]
    return out


def year_of(item: dict):
    parts = (item.get("issued") or {}).get("date-parts") or [[None]]
    return parts[0][0] if parts and parts[0] else None


def label(item: dict) -> str:
    """"Damri et al., 2021": how a reference is named to the caller."""
    authors = item.get("author") or []
    first = (authors[0].get("family") or authors[0].get("literal") or "") if authors else ""
    who = (first + (" et al." if len(authors) > 2 else
                    f" & {authors[1].get('family', '')}" if len(authors) == 2 else "")).strip()
    year = year_of(item)
    return f"{who or item.get('title', '')[:40]}, {year}" if year else (who or item.get("title", ""))


def summary(item: dict) -> dict:
    out = {"id": item["id"], "label": label(item), "title": (item.get("title") or "")[:160]}
    for key, name in (("container-title", "journal"), ("DOI", "doi"), ("PMID", "pmid")):
        if item.get(key):
            out[name] = item[key]
    if year_of(item):
        out["year"] = year_of(item)
    return out


def norm_doi(value: str) -> str:
    v = value.strip().lower()
    for lead in ("https://doi.org/", "http://doi.org/", "https://dx.doi.org/", "doi:"):
        if v.startswith(lead):
            v = v[len(lead):]
    return v


def norm_title(value: str) -> str:
    """A title to compare: case and punctuation set aside, letters of every
    script kept (日本の科学 and 中国の歴史 stay two titles)."""
    return re.sub(r"[\W_]+", " ", (value or "").casefold()).strip()


def title_key(value: str) -> str | None:
    """The "title:…" key of a title, or None for one with no letters or digits,
    which matches nothing."""
    norm = norm_title(value)
    return "title:" + norm if norm else None


# -- references from a BibTeX file (Mendeley Reference Manager's export) -------------------

_LATEX = {r"\&": "&", r"\%": "%", r"\_": "_", r"\$": "$", r"\#": "#", "--": "–", "~": " "}


#: LaTeX's accent commands, as the combining mark each puts on its letter.
_ACCENTS = {'"': "\u0308", "'": "\u0301", "`": "\u0300", "^": "\u0302", "~": "\u0303",
            "=": "\u0304", ".": "\u0307", "c": "\u0327", "v": "\u030c", "u": "\u0306",
            "H": "\u030b", "k": "\u0328"}


def _accents(value: str) -> str:
    """{\\"u} and \\"u as ü, \\c{c} as ç: an author's name as it is spelled."""
    import unicodedata

    def one(m):
        return unicodedata.normalize("NFC", m.group(2) + _ACCENTS[m.group(1)])

    value = re.sub(r"\{?\\([\"'`^~=.])\s*\{?([A-Za-z])\}?\}?", one, value)
    return re.sub(r"\{?\\([cvuHk])[\s{]+([A-Za-z])\}?\}?", one, value)


def _clean_bib(value: str) -> str:
    value = _accents(value)
    for a, b in _LATEX.items():
        value = value.replace(a, b)
    value = re.sub(r"\\[a-zA-Z]+\s*", "", value)  # an accent command: its letter stays
    return re.sub(r"\s+", " ", value.replace("{", "").replace("}", "")).strip()


def parse_bibtex(text: str) -> list[dict]:
    """The entries of a BibTeX file: {"type", "key", "fields"}. Values in braces
    (nested) or quotes; a bare value is a number or a month name."""
    entries, i, n = [], 0, len(text)
    while True:
        at = text.find("@", i)
        if at < 0:
            break
        brace = text.find("{", at)
        if brace < 0:
            break
        kind = text[at + 1:brace].strip().lower()
        comma = text.find(",", brace)
        if kind in ("comment", "preamble", "string") or comma < 0:
            i = brace + 1
            continue
        key = text[brace + 1:comma].strip()
        j, fields = comma + 1, {}
        while j < n:
            while j < n and text[j] in " \t\r\n,":
                j += 1
            if j >= n or text[j] == "}":
                j += 1
                break
            eq = text.find("=", j)
            if eq < 0:  # a field with no "=": the entry is cut short, and nothing follows
                j = n
                break
            name = text[j:eq].strip().lower()
            j = eq + 1
            while j < n and text[j] in " \t\r\n":
                j += 1
            if j >= n:
                break
            if text[j] == "{":
                depth, k = 0, j
                while k < n:
                    depth += {"{": 1, "}": -1}.get(text[k], 0)
                    if depth == 0:
                        break
                    k += 1
                value, j = text[j + 1:k], k + 1
            elif text[j] == '"':
                k = text.find('"', j + 1)
                value, j = text[j + 1:k], k + 1
            else:
                k = j
                while k < n and text[k] not in ",}\n":
                    k += 1
                value, j = text[j:k].strip(), k
            fields[name] = _clean_bib(value)
        entries.append({"type": kind, "key": key, "fields": fields})
        i = j
    return entries


_TYPES = {"article": "article-journal", "book": "book", "inbook": "chapter",
          "incollection": "chapter", "inproceedings": "paper-conference",
          "conference": "paper-conference", "phdthesis": "thesis", "mastersthesis": "thesis",
          "techreport": "report", "misc": "webpage"}


def _authors(value: str) -> list[dict]:
    out = []
    for name in re.split(r"\s+and\s+", value or ""):
        name = name.strip()
        if not name:
            continue
        if "," in name:
            family, given = (p.strip() for p in name.split(",", 1))
        elif " " in name:
            given, family = name.rsplit(" ", 1)
        else:
            out.append({"literal": name})
            continue
        out.append({"family": family, "given": given, "parse-names": False,
                    "dropping-particle": "", "non-dropping-particle": ""})
    return out


def bib_to_item(entry: dict, item_id: str) -> dict:
    """A BibTeX entry as Mendeley Cite's itemData, its keys in Mendeley's order."""
    f = entry["fields"]
    item: dict = {"type": _TYPES.get(entry["type"], "article-journal"), "id": item_id,
                  "title": f.get("title", "")}
    authors = _authors(f.get("author", ""))
    if len(authors) == 1 and "literal" in authors[0] and entry["type"] == "misc":
        authors = [{"family": f.get("author", ""), "given": "", "parse-names": False,
                    "dropping-particle": "", "non-dropping-particle": ""}]
    item["author"] = authors
    for src, dst in (("journal", "container-title"), ("booktitle", "container-title"),
                     ("doi", "DOI"), ("issn", "ISSN"), ("pmid", "PMID"), ("url", "URL")):
        if f.get(src) and dst not in item:
            item[dst] = f[src]
    if f.get("year", "").isdigit():
        parts = [int(f["year"])]
        if f.get("month", "").isdigit():
            parts.append(int(f["month"]))
        item["issued"] = {"date-parts": [parts]}
    for src, dst in (("pages", "page"), ("abstract", "abstract"), ("publisher", "publisher"),
                     ("issue", "issue"), ("number", "issue"), ("volume", "volume")):
        if f.get(src) and dst not in item:
            item[dst] = f[src]
    if item.get("page"):
        item["page"] = item["page"].replace("–", "-")
    return item


# -- Mendeley Reference Manager's library ids --------------------------------------------

def library_databases() -> list[str]:
    """Mendeley Reference Manager's databases on this computer, newest first."""
    if backend.IS_MACOS:
        base = os.path.expanduser("~/Library/Application Support/Mendeley Reference Manager")
    else:
        base = os.path.join(os.environ.get("APPDATA", ""), "Mendeley Reference Manager")
    found = glob.glob(os.path.join(base, "mrm", "databases", "*.db"))
    return sorted(found, key=os.path.getmtime, reverse=True)


#: What this version reads of Mendeley Reference Manager's database (measured,
#: version 2.152): the search index's content table, its columns c0 (the
#: document's library id, a UUID), c1 (title) and c8 (DOI and PMID).
LIBRARY_TABLE = "documents_fts_content"
LIBRARY_COLUMNS = ("c0", "c1", "c8")
_UUID_RE = re.compile(r"^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$", re.I)

#: The library's state, as the last library_ids() found it: "known", "none" or "unknown".
LIBRARY: dict = {"state": "not read"}


def read_library(path: str) -> list[tuple]:
    """(id, title, identifiers) of one database, or ValueError saying what in
    its format this version does not know."""
    try:
        con = sqlite3.connect(f"file:{path}?mode=ro", uri=True)
    except sqlite3.Error as exc:
        raise ValueError(f"it cannot be opened ({exc})") from exc
    try:
        cols = [r[1] for r in con.execute(f"PRAGMA table_info({LIBRARY_TABLE})")]
        if not cols:
            raise ValueError(f"it has no {LIBRARY_TABLE} table")
        missing = [c for c in LIBRARY_COLUMNS if c not in cols]
        if missing:
            raise ValueError(f"its {LIBRARY_TABLE} table has no column {', '.join(missing)}")
        rows = con.execute(f"SELECT c0, c1, c8 FROM {LIBRARY_TABLE}").fetchall()
    except sqlite3.Error as exc:
        raise ValueError(f"it cannot be read ({exc})") from exc
    finally:
        con.close()
    odd = [r[0] for r in rows[:50] if not (isinstance(r[0], str) and _UUID_RE.match(r[0]))]
    if odd:
        raise ValueError(f"its documents' ids are not UUIDs (as {odd[0]!r})")
    return rows


def library_ids() -> dict[str, str]:
    """The library's ids by "doi:…", "pmid:…" and "title:…" (read only: the
    app may be running). LIBRARY says what was found: a database this
    version cannot read is said to be, not taken for an empty library."""
    out: dict[str, str] = {}
    paths = library_databases()
    problems = []
    for path in paths:
        try:
            rows = read_library(path)
        except ValueError as exc:
            problems.append(f"{os.path.basename(path)}: {exc}")
            continue
        for doc_id, title, identifiers in rows:
            for token in (identifiers or "").split():
                key = ("pmid:" + token) if token.isdigit() else ("doi:" + norm_doi(token))
                out.setdefault(key, doc_id)
            if title_key(title):
                out.setdefault(title_key(title), doc_id)
    if not paths:
        LIBRARY.update(state="none", documents=0, note=(
            "No Mendeley Reference Manager library is on this computer: a new reference is cited "
            "from its own data, with an id of its own."))
    elif problems and len(problems) == len(paths):
        LIBRARY.update(state="unknown", documents=0, note=(
            "Mendeley Reference Manager's library on this computer is in a format this version "
            "does not know (" + "; ".join(problems) + "), perhaps from a newer Mendeley: a new "
            "reference is cited from its own data, with an id of its own."))
    else:
        LIBRARY.update(state="known", documents=len(set(out.values())), note=None)
        if problems:
            LIBRARY["note"] = "Some library databases could not be read: " + "; ".join(problems)
    return out


def library_note() -> str | None:
    return LIBRARY.get("note")


def library_id(item: dict, ids: dict[str, str]) -> str | None:
    doi = ("doi:" + norm_doi(item["DOI"])) if item.get("DOI") else None
    pmid = ("pmid:" + str(item["PMID"])) if item.get("PMID") else None
    for key in (doi, pmid):
        if key and key in ids:
            return ids[key]
    title = title_key(item.get("title", ""))
    if not title or title not in ids:
        return None
    found = ids[title]
    if doi or pmid:  # a title is taken only when the other's DOI and PMID do not say it is another work
        theirs = {k for k, v in ids.items() if v == found and k.startswith(("doi:", "pmid:"))}
        for mine, kind in ((doi, "doi:"), (pmid, "pmid:")):
            if mine and any(k.startswith(kind) for k in theirs):
                return None
    return found


def item_keys(items: dict[str, dict], titles: bool = True) -> dict[str, str]:
    """Cited references' ids by "doi:…", "pmid:…" and "title:…" (titles: as well),
    as library_ids() gives the library's, for library_id()."""
    keys: dict[str, str] = {}
    for cid, item in items.items():
        if item.get("DOI"):
            keys.setdefault("doi:" + norm_doi(item["DOI"]), cid)
        if item.get("PMID"):
            keys.setdefault(f"pmid:{item['PMID']}", cid)
        if titles and title_key(item.get("title", "")):
            keys.setdefault(title_key(item["title"]), cid)
    return keys


# -- finding the references a call names ---------------------------------------------------

def document_items(citations: list[dict]) -> dict[str, dict]:
    items: dict[str, dict] = {}
    for c in citations:
        for it in (c["data"] or {}).get("citationItems", []):
            items.setdefault(it["id"], it["itemData"])
    return items


def _kind(spec: str) -> tuple[str, str]:
    s = spec.strip()
    low = s.lower()
    if low.startswith("pmid:"):
        return "pmid", s[5:].strip()
    if s.isdigit():
        return "pmid", s
    if low.startswith(("doi:", "https://doi.org/", "http://doi.org/")) or re.match(r"^10\.\d{4,}/", s):
        return "doi", norm_doi(s)
    return "other", s


def library_items(group: str | None) -> list[dict]:
    """The Mendeley library's references (a group's, named or by id) as itemData."""
    try:
        gid = webapi.find_group(group)["id"] if group else None
        return [webapi.to_item(d) for d in webapi.documents(gid)]
    except webapi.NotSignedIn as exc:
        raise ValueError(f"{exc} Nothing was changed.") from exc
    except webapi.ApiError as exc:
        raise ValueError(f"The Mendeley library cannot be read: {exc}. Nothing was changed.") from exc


def in_library(spec: str, items: list[dict]) -> dict | None:
    kind, value = _kind(spec)
    for item in items:
        if (item.get("id") == spec.strip() or (kind == "doi" and norm_doi(item.get("DOI", "")) == value)
                or (kind == "pmid" and str(item.get("PMID", "")) == value)
                or (kind == "other" and title_key(spec) is not None
                    and title_key(item.get("title", "")) == title_key(spec))):
            return item
    return None


def bib_path(bib_file: str) -> str:
    """A BibTeX file's path, checked: a network path is refused before anything
    asks about it (WORD_ALLOW_NETWORK_PATHS), as the core tools refuse one."""
    local_path(bib_file)
    if not os.path.isfile(bib_file):
        raise ValueError(f"There is no file at '{bib_file}'.")
    return bib_file


def read_bib(bib_file: str) -> list[dict]:
    with open(bib_path(bib_file), encoding="utf-8", errors="replace") as fh:
        return parse_bibtex(fh.read())


def resolve(specs: list[str], doc_items: dict[str, dict], bib_file: str | None,
            online: bool = False, library: bool = False, group: str | None = None) -> tuple[list[dict], list[str]]:
    """The itemData for each reference named: one cited in the document as it is
    there, else one of the BibTeX file with its library id. Notes say where a
    new one's id came from."""
    by_doi = {norm_doi(i["DOI"]): i for i in doc_items.values() if i.get("DOI")}
    by_pmid = {str(i["PMID"]): i for i in doc_items.values() if i.get("PMID")}
    doc_keys = item_keys(doc_items, titles=False)  # a title alone may be two works ("Editorial")
    bib, lib_items = None, None
    items, notes, missing, unreachable = [], [], [], []

    def cited(item: dict) -> dict | None:
        """The document's own copy of a BibTeX reference (by its DOI or PMID): one
        work stays one cited item, one bibliography entry."""
        same = library_id(item, doc_keys)
        if same is None:
            return None
        notes.append(f"{label(doc_items[same])}: cited in the document already, id {same}.")
        return doc_items[same]
    for spec in specs:
        kind, value = _kind(spec)
        found = (doc_items.get(value) or (by_doi.get(value) if kind == "doi" else None)
                 or (by_pmid.get(value) if kind == "pmid" else None))
        if found is None and bib_file:
            if bib is None:
                bib = read_bib(bib_file)
            entry = next((e for e in bib if
                          (kind == "doi" and norm_doi(e["fields"].get("doi", "")) == value)
                          or (kind == "pmid" and e["fields"].get("pmid") == value)
                          or (kind == "other" and e["key"] == value)), None)
            if entry is not None:
                item = bib_to_item(entry, "")
                found = cited(item)
            if entry is not None and found is None:
                ids = library_ids()
                lib = library_id(item, ids)
                if lib:
                    notes.append(f"{label(item)}: Mendeley library id {lib}.")
                else:
                    lib = str(uuid.uuid3(uuid.NAMESPACE_URL,
                                         "ms-word-mcp:" + (item.get("DOI") or entry["key"])))
                    notes.append(f"{label(item)} is not in a Mendeley Reference Manager library on "
                                 "this computer: Mendeley Cite cites it from the document's own "
                                 "copy of it.")
                item["id"] = lib
                found = item
                if library_note() and library_note() not in notes:
                    notes.append(library_note())
        if found is None and (library or group):
            if lib_items is None:
                lib_items = library_items(group)
            found = in_library(spec, lib_items)
            if found is not None:  # a group's reference keeps the group's id: Mendeley Cite's own
                found = dict(found)
                notes.append(f"{label(found)}: from the Mendeley {'group ' + group if group else 'library'}, "
                             f"id {found['id']}.")
        if found is None and online and kind in ("pmid", "doi"):
            try:
                item, source = web.fetch(kind, value)
            except web.Unavailable as exc:
                unreachable.append(f"{spec} ({exc})")
            else:
                lib = library_id(item, library_ids())
                item["id"] = lib or str(uuid.uuid3(uuid.NAMESPACE_URL, "ms-word-mcp:" + (
                    item.get("DOI") or f"pmid:{item.get('PMID', value)}")))
                notes.append(f"{label(item)}: from {source}" + (
                    f", Mendeley library id {lib}." if lib else
                    "; not in a Mendeley Reference Manager library on this computer, so Mendeley "
                    "Cite cites it from the document's own copy of it."))
                if not lib and library_note() and library_note() not in notes:
                    notes.append(library_note())
                found = item
        if found is None:
            missing.append(spec)
        else:
            items.append(found)
    if missing:
        where = "the document" + (" or the BibTeX file" if bib_file else "") + (
            " or the Mendeley library" if (library or group) else "") + (" or online" if online else "")
        hint = []
        if not bib_file:
            hint.append("`bib_file` (a BibTeX file exported from Mendeley Reference Manager)")
        if not online:
            hint.append("`online` (a PMID or DOI looked up on PubMed or doi.org)")
        raise ValueError(f"Not found in {where}: {', '.join(missing)}"
                         + (f" ({'; '.join(unreachable)})" if unreachable else "")
                         + (f". For a reference not yet cited, give {' or '.join(hint)}" if hint else "")
                         + ". word_find_references searches them. Nothing was changed.")
    seen, unique = set(), []
    for it in items:
        if it["id"] not in seen:
            seen.add(it["id"])
            unique.append(it)
    return unique, notes


def citation_view(c: dict, expected: str | None) -> dict:
    out = {"nth": c["number"], "index": c["index"], "text": c["text"]}
    if c.get("version") != "v3":
        out["format"] = c["format"]
    if (c["data"] or {}).get("manualOverride", {}).get("isManuallyOverridden"):
        out["own_text"] = True
    if c.get("lock_contents"):
        out["protected"] = True
    if c["data"] is None:
        out["problem"] = c.get("problem", "")
        if c.get("field", {}).get("desktop_ids"):
            out["desktop_ids"] = c["field"]["desktop_ids"]
        return out
    out["references"] = [reference_view(it) for it in c["data"]["citationItems"]]
    if expected is not None and expected != c["text"]:
        out["after_refresh"] = expected
    return out


# -- inputs -----------------------------------------------------------------------------------

class ListCitationsInput(Input):
    start: int = Field(1, ge=1, description="The citation to start from, counted from 1 in "
                                            "the order they come (`nth`).")
    limit: int = Field(50, ge=1, le=200)

    style: str | None = Field(None, min_length=1, max_length=300, description=(
        "The citation style to render with, by its CSL name (\"apa\", \"nature\") or URL, "
        "instead of the document's (Mendeley Cite's), or for a document that has none yet."))
    style_file: Trimmed | None = Field(None, description=(
        "Or a CSL style file's full path, as on a computer offline."))


class FindReferencesInput(Input):
    query: Trimmed = Field(..., min_length=1, max_length=200, description=(
        "Words of the title, an author's name, a year, a DOI or a PMID."))
    bib_file: Trimmed | None = Field(None, description=(
        "Full path of a BibTeX file exported from Mendeley Reference Manager, to search "
        "references not yet cited too."))
    limit: int = Field(20, ge=1, le=100)
    online: bool = Field(False, description=(
        "A PMID or DOI found nowhere else: look it up on PubMed or doi.org."))
    library: bool = Field(False, description=(
        "Look a reference not yet cited up in the Mendeley library online (word_mendeley_sign_in "
        "first), by its id, DOI, PMID or title."))
    group: str | None = Field(None, min_length=1, max_length=200, description=(
        "Or in a Mendeley group's library, by its name or id (word_list_mendeley_groups)."))



class InsertCitationInput(Input):
    index: int = Field(..., ge=1, description="The paragraph the citation goes in.")
    references: list[Trimmed] = Field(..., min_length=1, max_length=30, description=(
        "The references cited, each by its id (word_list_citations, "
        "word_find_references), DOI, PMID, or BibTeX key."))
    after: str | None = Field(None, min_length=1, max_length=255, description=(
        "Put the citation right after the first occurrence of this text in the paragraph, as "
        "Mendeley does: \"temperatures\" gives \"temperatures[4]\"."))
    before: str | None = Field(None, min_length=1, max_length=255, description=(
        "Or right before this text."))
    position: Literal["end", "start"] = Field("end", description=(
        "Without `after` or `before`: at the end of the paragraph's text, or its start."))
    bib_file: Trimmed | None = Field(None, description=(
        "Full path of a BibTeX file exported from Mendeley Reference Manager, for references "
        "not yet cited in the document."))
    renumber: bool = Field(False, description=(
        "Also give the citations after it the numbers Mendeley Cite's refresh will give them. "
        "Left out, they keep theirs until that refresh, which is also what rebuilds the "
        "bibliography."))
    details: list[ReferenceDetails] = Field([], max_length=30, description=(
        "For references of the new citation: locator (\"[7, p. 5]\"), label, prefix (\"see\"), "
        "suffix, and showing the authors or not."))
    online: bool = Field(False, description=(
        "Look a PMID or DOI found nowhere else up on PubMed or doi.org (only the PMID or DOI "
        "is sent)."))

    style: str | None = Field(None, min_length=1, max_length=300, description=(
        "The citation style to render with, by its CSL name (\"apa\", \"nature\") or URL, "
        "instead of the document's (Mendeley Cite's), or for a document that has none yet."))
    style_file: Trimmed | None = Field(None, description=(
        "Or a CSL style file's full path, as on a computer offline."))

    library: bool = Field(False, description=(
        "Look a reference not yet cited up in the Mendeley library online (word_mendeley_sign_in "
        "first), by its id, DOI, PMID or title."))
    group: str | None = Field(None, min_length=1, max_length=200, description=(
        "Or in a Mendeley group's library, by its name or id (word_list_mendeley_groups)."))

    @model_validator(mode="after")
    def _one_place(self):
        if self.after is not None and self.before is not None:
            raise ValueError("Give `after` or `before`, not both.")
        return self

    @field_validator("bib_file")
    @classmethod
    def _full(cls, value):
        if value is not None and not os.path.isabs(value) and value[1:3] not in (":\\", ":/"):
            raise ValueError("bib_file must be a full path.")
        return value


class ReferenceDetails(Input):
    reference: Trimmed = Field(..., min_length=1, max_length=300, description=(
        "Which reference of the citation: its id, DOI, PMID or label (\"Ebi et al., 2021\")."))
    locator: str | None = Field(None, max_length=100, description=(
        "Where in it: \"5\", \"12-14\". \"\" takes it off."))
    label: Literal[tuple(LABELS)] | None = Field(None, description=(  # type: ignore[valid-type]
        "What the locator counts (page when left out)."))
    prefix: str | None = Field(None, max_length=200, description="Text before it: \"see\". \"\" takes it off.")
    suffix: str | None = Field(None, max_length=200, description="Text after it. \"\" takes it off.")
    suppress_author: bool | None = Field(None, description=(
        "Show it without its authors (\"Smith (2021) found...\" written as \"Smith [7]\" or "
        "\"Smith (2021)\")."))
    author_only: bool | None = Field(None, description="Show only its authors.")


class SetCitationInput(Input):
    citation: int = Field(..., ge=1, description="The citation, as word_list_citations numbers it (`nth`).")
    add: list[Trimmed] = Field([], max_length=30, description=(
        "References to add to it, each by its id, DOI, PMID or BibTeX key (as word_insert_citation "
        "takes them)."))
    remove: list[Trimmed] = Field([], max_length=30, description=(
        "References to take out of it, by id, DOI, PMID or label."))
    details: list[ReferenceDetails] = Field([], max_length=30, description=(
        "For references of the citation (added ones too): locator, label, prefix, suffix, "
        "and showing the authors or not."))
    bib_file: Trimmed | None = Field(None, description=(
        "Full path of a BibTeX file exported from Mendeley Reference Manager, for an added "
        "reference not yet cited in the document."))
    renumber: bool = Field(False, description=(
        "Also give the other citations the numbers Mendeley Cite's refresh will give them."))
    online: bool = Field(False, description=(
        "Look an added PMID or DOI found nowhere else up on PubMed or doi.org."))
    own_text: str | None = Field(None, max_length=2000, description=(
        "A text of its own for the citation, which Mendeley Cite keeps instead of the style's "
        "(its 'Edit citation'); \"\" takes it off, and the style's text comes back."))

    style: str | None = Field(None, min_length=1, max_length=300, description=(
        "The citation style to render with, by its CSL name (\"apa\", \"nature\") or URL, "
        "instead of the document's (Mendeley Cite's), or for a document that has none yet."))
    style_file: Trimmed | None = Field(None, description=(
        "Or a CSL style file's full path, as on a computer offline."))

    library: bool = Field(False, description=(
        "Look a reference not yet cited up in the Mendeley library online (word_mendeley_sign_in "
        "first), by its id, DOI, PMID or title."))
    group: str | None = Field(None, min_length=1, max_length=200, description=(
        "Or in a Mendeley group's library, by its name or id (word_list_mendeley_groups)."))

    @model_validator(mode="after")
    def _something(self):
        if not (self.add or self.remove or self.details or self.own_text is not None):
            raise ValueError("Nothing to change: give `add`, `remove`, `details` or `own_text`.")
        return self

    @field_validator("bib_file")
    @classmethod
    def _full(cls, value):
        if value is not None and not os.path.isabs(value) and value[1:3] not in (":\\", ":/"):
            raise ValueError("bib_file must be a full path.")
        return value


class DeleteCitationInput(Input):
    citation: int = Field(..., ge=1, description="The citation, as word_list_citations numbers it (`nth`).")
    renumber: bool = Field(False, description=(
        "Also give the other citations the numbers Mendeley Cite's refresh will give them."))

    style: str | None = Field(None, min_length=1, max_length=300, description=(
        "The citation style to render with, by its CSL name (\"apa\", \"nature\") or URL, "
        "instead of the document's (Mendeley Cite's), or for a document that has none yet."))
    style_file: Trimmed | None = Field(None, description=(
        "Or a CSL style file's full path, as on a computer offline."))


class InsertBibliographyInput(Input):
    after: int = Field(..., ge=0, description=(
        "The paragraph it follows, as a References heading (0: the very start). It gets a "
        "paragraph of its own."))


class RefreshCitationsInput(Input):
    bibliography: bool = Field(True, description="Write the bibliography too (where the document has one).")
    style: str | None = Field(None, min_length=1, max_length=300, description=(
        "The citation style to render with, by its CSL name (\"apa\", \"nature\") or URL, "
        "instead of the document's (Mendeley Cite's), or for a document that has none yet."))
    style_file: Trimmed | None = Field(None, description=(
        "Or a CSL style file's full path, as on a computer offline."))


class ProtectCitationsInput(Input):
    protect: bool = Field(True, description=(
        "Lock every Mendeley citation's text, and the bibliography's, so typing into one is "
        "refused (it can still be deleted or moved with what is around it); false unlocks them."))


class SetCitationStyleInput(Input):
    style: str = Field(..., min_length=1, max_length=300, description=(
        "The style, by its name in the CSL repository (\"apa\", \"nature\", "
        "\"vancouver\") or its URL: what Mendeley Cite's Change citation style offers."))
    locale: str | None = Field(None, pattern=r"^[a-z]{2,3}(-[A-Z]{2})?$", description=(
        "Its language (\"en-US\", \"de-DE\"); left out, the style's own."))
    save: bool = Field(False, description=(
        "Save the document's unsaved changes first; without it, a document with unsaved "
        "changes is refused."))


class UpgradeCitationsInput(Input):
    cite_tags: bool = Field(True, description=(
        "Rewrite Mendeley Cite's older citations (v1, v2) in its current format (v3), "
        "as Mendeley Cite does when it opens such a document."))
    desktop: bool = Field(True, description=(
        "Turn Mendeley Desktop's citations (Word fields, and the bookmarks its "
        "'Export as bookmarks' left) and its bibliography into Mendeley Cite's, keeping "
        "their text and its formatting."))

    footnote_citations: Literal["leave", "to_text"] = Field("leave", description=(
        "Mendeley Desktop citations in footnotes or endnotes (a footnote style): Mendeley "
        "Cite refuses to update a document while any are there. 'to_text' turns them into "
        "plain text, as Mendeley Cite asks; 'leave' leaves them and says so."))

    @model_validator(mode="after")
    def _something(self):
        if not (self.cite_tags or self.desktop or self.footnote_citations == "to_text"):
            raise ValueError("Nothing to upgrade: cite_tags and desktop are both false.")
        return self


# -- the answers -------------------------------------------------------------------------

def formats_seen(cites: list[dict], found: dict) -> dict[str, int]:
    seen: dict[str, int] = {}
    for c in cites:
        seen[c["format"]] = seen.get(c["format"], 0) + 1
    if found.get("bibliographies"):
        seen["Mendeley Desktop bibliography"] = len(found["bibliographies"])
    return seen


def listing(cites: list[dict], start: int, limit: int, bibliography: bool,
            found: dict | None = None, eng: dict | None = None, why: str | None = None) -> dict:
    found = found or {}
    style = found.get("style") or dict(fmt.NUMERIC)
    try:  # reading needs no rendering: when it fails, after_refresh is not predicted
        texts = rendered(cites, eng) if eng else {}
    except ValueError as exc:
        texts, eng, why = {}, None, f"after_refresh is not predicted: {exc}"
    expected = [None if own(c) or i not in texts else texts[i][0] for i, c in enumerate(cites)]
    shown = [citation_view(c, e) for c, e in zip(cites, expected)
             if start <= c["number"] < start + limit]
    out = {"success": True, "count": len(cites), "references": len(document_items(cites)),
           "bibliography": bibliography or bool(found.get("bibliographies")), "style": style,
           "citations": shown}
    if found.get("settings", {}) and found["settings"].get("note"):
        out["style_note"] = found["settings"]["note"]
    if eng:
        out["rendered_with"] = eng["name"].rsplit("/", 1)[-1]
    elif why:
        out["after_refresh_note"] = why
    seen = formats_seen(cites, found)
    if set(seen) - {"Mendeley Cite v3"}:
        out["formats"] = seen
        older = sum(n for f, n in seen.items() if f != "Mendeley Cite v3")
        out["upgrade"] = (f"{older} citation(s) or bibliographies are in older Mendeley formats. "
                          "word_upgrade_citations turns them into Mendeley Cite's own (v3), as "
                          "Mendeley Cite itself would.")
    if found.get("in_notes"):
        out["in_notes"] = IN_NOTES.format(n=found["in_notes"]) + " They are not listed."
    stale = sum(1 for c, e in zip(cites, expected) if e is not None and e != c["text"])
    if stale:
        out["note"] = (f"{stale} citation(s) show other texts than Mendeley Cite's refresh will "
                       "give them (`after_refresh`). " + REFRESH)
    if start + limit <= len(cites):
        out["more"] = f"Citations {start + limit} to {len(cites)} follow; pass start={start + limit}."
    return out


def find_answer(cites: list[dict], query: str, bib_file: str | None, limit: int) -> dict:
    q = query.strip().lower()
    doc_items = document_items(cites)
    counts: dict[str, int] = {}
    for c in cites:
        for it in (c["data"] or {}).get("citationItems", []):
            counts[it["id"]] = counts.get(it["id"], 0) + 1

    def hit(item: dict) -> bool:
        hay = " ".join([item.get("title", ""), item.get("container-title", ""),
                        str(item.get("DOI", "")), str(item.get("PMID", "")), str(year_of(item) or ""),
                        " ".join(a.get("family", "") + " " + a.get("given", "") + a.get("literal", "")
                                 for a in item.get("author", []))]).lower()
        return all(word in hay for word in q.split())

    found = [{**summary(i), "cited": counts.get(i["id"], 0), "source": "document"}
             for i in doc_items.values() if hit(i)]
    known_doi = {norm_doi(i["DOI"]) for i in doc_items.values() if i.get("DOI")}
    if bib_file:
        with open(bib_path(bib_file), encoding="utf-8", errors="replace") as fh:
            entries = parse_bibtex(fh.read())
        ids = library_ids()
        for e in entries:
            item = bib_to_item(e, "")
            if item.get("DOI") and norm_doi(item["DOI"]) in known_doi:
                continue
            if hit(item):
                item["id"] = library_id(item, ids) or ""
                found.append({**summary(item), "key": e["key"], "cited": 0, "source": "bib_file"})
    out = {"success": True, "count": len(found), "references": found[:limit],
           **({"more": f"{len(found) - limit} more; narrow the query."} if len(found) > limit else {})}
    if bib_file and library_note():
        out["library"] = library_note()
    return out


def insert_answer(index, cite, items, notes, renumbered, stale, bibliography, older=0) -> dict:
    out = {"success": True, "index": index, "text": cite["text"], "nth": cite["number"],
           "references": [summary(i) for i in items]}
    if notes:
        out["notes"] = notes
    if renumbered:
        out["renumbered"] = renumbered
    warnings = []
    if not bibliography:
        warnings.append("The document has no Mendeley bibliography yet: insert one with Mendeley "
                        "Cite (Insert Bibliography) where it belongs.")
    if stale:
        warnings.append(f"{stale} other citation(s) show numbers Mendeley Cite will change "
                        "(word_list_citations gives them as `after_refresh`). " + REFRESH)
    elif not renumbered:
        warnings.append("When the bibliography should list a new reference: " + REFRESH)
    if older:
        warnings.append(f"{older} citation(s) are in older Mendeley formats; numbers count them "
                        "where their references can be read. word_upgrade_citations turns them "
                        "into Mendeley Cite's own.")
    if warnings:
        out["warnings"] = warnings
    return out


def upgrade_answer(done: dict, skipped: list[dict], found: dict) -> dict:
    out = {"success": True, **{k: v for k, v in done.items() if v}}
    if not any(done.values()) and not skipped and not found.get("in_notes"):
        out["note"] = "Every Mendeley citation is already in Mendeley Cite's own format (v3)."
        return out
    sources = found["ids"].sources
    if sources:
        counts: dict[str, int] = {}
        for source in sources.values():
            counts[source] = counts.get(source, 0) + 1
        out["reference_ids"] = counts
        notes = []
        if counts.get("library"):
            notes.append("`library`: the reference's id in the Mendeley library on this computer.")
        if counts.get("converted"):
            notes.append("`converted`: not found in the library, so the id Mendeley Cite itself "
                         "gives a Mendeley Desktop reference it cannot map; it is cited from the "
                         "document's own copy of its data.")
        if library_note():
            notes.append(library_note())
        if notes:
            out["ids_note"] = " ".join(notes)
    if skipped:
        out["skipped"] = skipped
    if found.get("in_notes") and not done.get("footnote_citations"):
        out["in_notes"] = IN_NOTES.format(n=found["in_notes"])
    style = fmt.style(found["settings"]) if found.get("settings") else None
    if style and style["source"] == "Mendeley Desktop":
        out["style"] = (f"Mendeley Desktop's style for this document was {style['id']}: choose it "
                        "in Mendeley Cite (Citation Style) before its refresh.")
    if done["converted"] or done["bookmarks"] or done["bibliographies"] or done["footnote_citations"]:
        out["next"] = ("The citations keep the text Mendeley Desktop gave them until Mendeley Cite "
                       "renders them. " + REOPEN + REFRESH[0].lower() + REFRESH[1:])
    return out


# -- the document a call works on (both platforms) ----------------------------------------------

def _document_file() -> tuple[str | None, bool]:
    """The document's file, if it has one, and whether it has no unsaved changes."""
    doc = backend.word.document()
    if backend.IS_MACOS:
        from ...tools import mac as m

        full, saved = m._full(doc), bool(doc.saved.get())
    else:
        full, saved = doc.FullName, bool(doc.Saved)
    return (full if full and os.path.isfile(full) else None), saved


def _settings() -> tuple[dict | None, str | None]:
    """What the saved file keeps (Mendeley Cite's settings, the custom
    properties), or why it cannot be read."""
    path, saved = _document_file()
    if path is None:
        return None, "the document has not been saved, and what Mendeley keeps there is read from its file"
    try:
        settings = fmt.saved_settings(path)
    except (OSError, KeyError, ValueError, zipfile.BadZipFile) as exc:  # not a .docx (.doc, .rtf), or a damaged one
        return None, f"its file could not be read as a .docx ({exc})"
    if not saved:
        settings["note"] = ("Read from the file as last saved: the document has unsaved changes.")
    return settings, None


def _fields() -> list[dict]:
    """Fields that may be Mendeley Desktop's, in the main text (story 1), the
    footnotes (2) and the endnotes (3): the core's fields.field_list()."""
    seen, out = set(), []
    for has in ("Mendeley", "CSL_"):
        for f in fields.field_list(has):
            if (f["story"], f["begin"]) not in seen:
                seen.add((f["story"], f["begin"]))
                out.append({**f, "text": f["result"]})
    return out


_unlink = fields.unlink


def _bookmarks() -> list[dict]:
    """The bookmarks Mendeley Desktop's "Export as bookmarks" left."""
    doc = backend.word.document()
    out = []
    if backend.IS_MACOS:
        from appscript import k

        from ...tools import mac as m

        for i in range(1, int(doc.count(each=k.bookmark)) + 1):  # as the core counts them
            b = doc.bookmarks[i]
            name = b.name.get()
            if not name.startswith(fmt.BOOKMARK):
                continue
            start, end = b.start_of_bookmark.get(), b.end_of_bookmark.get()
            out.append({"start": start, "end": end,
                        "index": int(doc.create_range(start=0, end_=start + 1).count(each=k.paragraph)),
                        "text": clean_text(m._clean(b.text_object.content.get() or "")), "name": name})
        return out
    marks = doc.Bookmarks
    for i in range(1, marks.Count + 1):
        b = marks.Item(i)
        if b.Name.startswith(fmt.BOOKMARK):
            r = b.Range
            out.append({"start": r.Start, "end": r.End,
                        "index": doc.Range(0, r.Start).Paragraphs.Count,
                        "text": clean_text(r.Text or ""), "name": b.Name})
    return out


def _delete_bookmark(name: str) -> None:
    doc = backend.word.document()
    if backend.IS_MACOS:
        doc.bookmarks[name].delete()
    else:
        doc.Bookmarks.Item(name).Delete()


# -- every citation of the document, whatever its format --------------------------------------

FORMATS = {"v3": "Mendeley Cite v3", "v2": "Mendeley Cite v2", "v1": "Mendeley Cite v1",
           "placeholder": "Mendeley Cite placeholder"}


class Ids:
    """The id a Mendeley Desktop reference gets in Mendeley Cite's format:
    the one the document already cites it by, else its id in the Mendeley
    library on this computer, else the one Mendeley Cite itself gives a
    reference its library does not map (UUID v5 of the Desktop id)."""

    def __init__(self, cited: list[dict]):
        self.by_legacy: dict[str, str] = {}
        self.cited: dict[str, dict] = {}
        for c in cited:
            for it in c["data"]["citationItems"]:
                if it.get("legacyDesktopId"):
                    self.by_legacy.setdefault(it["legacyDesktopId"], it["id"])
                self.cited.setdefault(it["id"], it["itemData"])
        self._library = None
        self.sources: dict[str, str] = {}

    def __call__(self, legacy: str, item: dict) -> str:
        if legacy in self.by_legacy:
            self.sources[legacy] = self.sources.get(legacy, "document")
            return self.by_legacy[legacy]
        same = library_id(item, {k: v for k, v in self._cited_keys().items()})
        if same:
            source, found = "document", same
        else:
            if self._library is None:
                self._library = library_ids()
            found = library_id(item, self._library)
            source = "library" if found else "converted"
            found = found or fmt.converted_id(legacy)
        self.by_legacy[legacy] = found
        self.sources[legacy] = source
        return found

    def _cited_keys(self) -> dict[str, str]:
        return item_keys(self.cited)


def scan() -> dict:
    """Every Mendeley citation of the main text in reading order (`citations`,
    each with `data` in Mendeley Cite's v3 form, or None and a `problem`), the
    Desktop bibliographies, what was left in notes, and the saved file's settings."""
    controls = cc.controls(fmt.CITE)
    fields = _fields()
    marks = _bookmarks()
    # The style (a new document's too: word_set_citation_style may have named one
    # before anything is cited), v1's data, the bookmarks' codes.
    settings, why = _settings()
    saved = fmt.saved_citations(settings) if settings else None

    out, bibliographies, notes = [], [], []
    for c in controls:
        version = fmt.tag_version(c["tag"])
        if version in (None, "bibliography"):
            continue
        entry = {**c, "source": "control", "version": version, "format": FORMATS[version],
                 "data": None}
        try:
            entry["data"] = fmt.decode(c["tag"], saved)
        except fmt.NoData as exc:
            entry["problem"] = f"{exc}" + (f": {why}" if version == "v1" and why else "")
        except (ValueError, json.JSONDecodeError):
            entry["problem"] = "its tag cannot be read"
        out.append(entry)

    desktop = []
    for f in fields:
        try:
            parsed = fmt.parse_field(f["code"])
        except ValueError as exc:
            parsed = {"kind": "citation", "form": "unreadable", "problem": str(exc)}
        if parsed is None:
            continue
        if parsed["kind"] == "bibliography":
            if f["story"] == 1:
                bibliographies.append(f)
            continue
        if f["story"] != 1:
            notes.append(f)
            continue
        desktop.append({**f, "source": "field", "field": parsed})
    for b in marks:
        code = fmt.joined(settings["custom"], b["name"]) if settings else None
        parsed = None
        if code:
            try:
                parsed = fmt.parse_field(code)
            except ValueError as exc:
                parsed = {"kind": "citation", "form": "unreadable", "problem": str(exc)}
        if parsed is None or parsed["kind"] != "citation":
            parsed = {"kind": "citation", "form": "unreadable",
                      "problem": "its field code, kept in the document property of its name, "
                                 "could not be read" + (f": {why}" if why else "")}
        desktop.append({**b, "source": "bookmark", "field": parsed})

    known = {}
    for d in desktop:
        for it in (d["field"].get("data") or {}).get("citationItems", []):
            if fmt.desktop_id(it):
                known.setdefault(fmt.desktop_id(it), it.get("itemData") or {})
    ids = Ids([c for c in out if c["data"]])
    for d in desktop:
        f = d["field"]
        d["format"] = ("Mendeley Desktop field" if d["source"] == "field"
                       else "Mendeley Desktop bookmark (exported)") + f" ({f['form']})"
        d["data"] = None
        if f["form"] == "unreadable":
            d["problem"] = f["problem"]
            continue
        try:
            d["data"] = fmt.to_v3(f, d["text"], ids, known, fmt.CITE + str(uuid.uuid4()))
        except fmt.NoData as exc:
            d["problem"] = str(exc)
        out.append(d)
    for d in desktop:
        if d["field"]["form"] == "unreadable":
            out.append(d)
    out.sort(key=lambda c: c["start"])
    for n, c in enumerate(out, 1):
        c["number"] = n
    style = fmt.document_style(settings, [c["text"] for c in out
                                          if c.get("source") == "control" and c["data"]])
    return {"citations": out, "bibliographies": bibliographies, "in_notes": len(notes), "notes": notes,
            "style": style,
            "settings": settings, "why": why, "ids": ids}


def citations() -> list[dict]:
    return scan()["citations"]


def has_bibliography() -> bool:
    return bool(cc.controls(BIBLIOGRAPHY))


def note_citations(found: dict) -> list[dict]:
    """The Mendeley Desktop citations in footnotes, by note: their text and references."""
    out = []
    for f in desktop_notes.citation_fields(found["notes"]):
        entry = {"note": f["note"], "text": f["text"]}
        if f["data"]:
            entry["references"] = [label(it.get("itemData") or {}) for it in f["data"]["citationItems"]]
        else:
            entry["problem"] = f["problem"]
        out.append(entry)
    return out


def _list_citations_impl(start, limit, style=None, style_file=None):
    found = scan()
    mode = None
    try:
        mode = desktop_note_style(found, style, style_file)
    except ValueError as exc:
        mode_why = str(exc)
    else:
        mode_why = None
    if mode is not None or (found["notes"] and not found["citations"]):
        out = {"success": True, "note_citations": note_citations(found), "count": len(found["notes"]),
               "desktop": DESKTOP_NOTE}
        if mode is not None:
            out["style"] = {"id": mode[2], "from": mode[1], "format": "note"}
        if mode_why:
            out["style_note"] = mode_why
        return out
    try:  # reading the citations needs no rendering: what cannot be predicted is said to be
        eng, why = engine_style(found["style"], style, style_file), None
    except ValueError as exc:
        eng, why = None, f"after_refresh is not predicted: {exc}"
    out = listing(found["citations"], start, limit, has_bibliography(), found, eng, why)
    if found["notes"]:
        out["note_citations"] = note_citations(found)
    return out


def _find_references_impl(query, bib_file, limit, online=False, library=False, group=None):
    out = find_answer(citations(), query, bib_file, limit)
    if library or group:
        words = query.strip().lower().split()
        kind, value = _kind(query)
        known = {r["id"] for r in out["references"] if r.get("id")}
        for item in library_items(group):
            hay = " ".join([item.get("title", ""), item.get("container-title", ""), str(item.get("DOI", "")),
                            str(item.get("PMID", "")), str(year_of(item) or ""),
                            " ".join(a.get("family", "") + " " + a.get("given", "") for a in item.get("author", []))]).lower()
            hit = (in_library(query, [item]) is not None) or all(w in hay for w in words)
            if hit and item["id"] not in known:
                out["references"].append({**summary(item), "cited": 0, "source": "group " + group if group else "library"})
                known.add(item["id"])
        out["count"] = len(out["references"])
        out["references"] = out["references"][:limit]
    kind, value = _kind(query)
    if online and not out["count"] and kind in ("pmid", "doi"):
        try:
            item, source = web.fetch(kind, value)
        except web.Unavailable as exc:
            out["online"] = f"Not found online either: {exc}."
            return out
        item["id"] = library_id(item, library_ids()) or ""
        out["references"] = [{**summary(item), "cited": 0, "source": source}]
        out["count"] = 1
        out["note"] = (f"From {source}: word_insert_citation takes it by its "
                       f"{kind.upper()} with `online`.")
    return out


NO_STYLE = ("No citation style to render with: {why}. Give `style` (a CSL style's name, as "
            "\"apa\", or its URL) or `style_file` (a .csl file), or set WORD_MENDELEY_STYLE.")


def engine_style(style: dict, chosen: str | None, style_file: str | None) -> dict:
    """What to render with: the style given, else the document's, else
    WORD_MENDELEY_STYLE; its CSL and locale fetched now, so a call that cannot
    render fails before it changes anything."""
    name = style_file or chosen or style.get("id") or os.environ.get(STYLE_SETTING)
    if not name:
        why = style.get("why") or "the document names none yet (Mendeley Cite has not set one)"
        raise ValueError(NO_STYLE.format(why=why))
    if not style_file and "/" not in name:
        name = "https://www.zotero.org/styles/" + name
    try:
        xml = engine.style_xml(None if style_file else name, style_file)
    except engine.Unavailable as exc:
        raise ValueError(f"Mendeley Cite's text cannot be rendered here: {exc}. Give `style_file` "
                         "(a .csl file) on a computer offline. Nothing was changed.") from exc
    return {"xml": xml, "lang": style.get("locale") or "en-US", "name": name}


def _plain(html_text: str) -> tuple[str, bool]:
    """citeproc-js's HTML as the text a citation shows, and whether the style formats it."""
    text, spans = markup.runs(html_text)
    return text, bool(spans)


# -- formatting what is written (both platforms) -------------------------------------------------

def _u16(text: str) -> int:
    return len(text.encode("utf-16-le")) // 2


_COM_FONT = {"italic": "Italic", "bold": "Bold", "superscript": "Superscript", "subscript": "Subscript",
             "small_caps": "SmallCaps", "underline": "Underline"}


def _font(start: int, end: int, values: dict) -> None:
    """Set the font properties named (markup.FLAGS) of the text from start to end."""
    if start >= end or not values:
        return
    doc = backend.word.document()
    if backend.IS_MACOS:
        from appscript import k

        font = doc.create_range(start=start, end_=end).font_object
        for flag, on in values.items():
            if flag == "underline":
                font.underline.set(k.underline_single if on else k.underline_none)
            else:
                getattr(font, flag).set(bool(on))
        return
    font = doc.Range(start, end).Font
    for flag, on in values.items():
        setattr(font, _COM_FONT[flag], (1 if on else 0) if flag == "underline" else bool(on))


def _format_runs(start: int, text: str, spans: list) -> None:
    """The text written at `start` in the formatting of its spans, the rest without it."""
    _font(start, start + _u16(text), dict.fromkeys(markup.FLAGS, False))
    for a, b, flags in spans:
        _font(start + _u16(text[:a]), start + _u16(text[:b]), dict.fromkeys(flags, True))


class _Unlocked:
    """A control's contents unlocked for formatting, locked again after: Word
    ignores formatting inside locked contents without a word (measured)."""

    def __init__(self, start: int, locked: bool):
        self.start, self.locked = start, locked

    def __enter__(self):
        if self.locked:
            self.start = cc.update(self.start, lock_contents=False)[0]
        return self

    def __exit__(self, *exc):
        if self.locked:
            cc.update(self.start, lock_contents=True)


def _indent(start: int, end: int, left: float, first: float) -> None:
    """The paragraphs from start to end indented `left` points, their first line by `first`."""
    doc = backend.word.document()
    if backend.IS_MACOS:
        fmt_ = doc.create_range(start=start, end_=end).paragraph_format
        fmt_.paragraph_format_left_indent.set(left)
        fmt_.first_line_indent.set(first)
        return
    pf = doc.Range(start, end).ParagraphFormat
    pf.LeftIndent = left
    pf.FirstLineIndent = first


def _single_spacing(start: int, end: int) -> None:
    """The paragraphs from start to end in single line spacing."""
    doc = backend.word.document()
    if backend.IS_MACOS:
        from appscript import k

        doc.create_range(start=start, end_=end).paragraph_format.line_spacing_rule.set(k.line_space_single)
        return
    doc.Range(start, end).ParagraphFormat.LineSpacingRule = 0  # wdLineSpaceSingle


def rendered(found: list[dict], eng: dict, changed: str | None = None) -> dict[int, tuple[str, bool]]:
    """Each Mendeley Cite citation's text as the add-in will render it, by its
    place in `found` (older formats without data and placeholders aside).
    `changed`: what the call has done already, said if rendering fails."""
    targets = [(i, c) for i, c in enumerate(found) if c.get("source") == "control" and c["data"]]
    if not targets:
        return {}
    try:
        out = engine.render([c["data"] for _, c in targets], eng["xml"], eng["lang"], output="html")
    except engine.Unavailable as exc:
        raise ValueError(f"Mendeley Cite's text cannot be rendered here: {exc}. "
                         + (changed or "Nothing was changed.")) from exc
    return {i: markup.runs(t) for (i, _), t in zip(targets, out["texts"])}


def preflight(found: list[dict], eng: dict, replace: dict | None = None, add: dict | None = None,
              drop: dict | None = None) -> None:
    """Render the citations as a change will leave them, before the document is
    changed: a call that cannot render (no engine, a locale not to be had, a
    reference citeproc-js refuses) fails with nothing changed. `replace`: a
    citation of `found` → its new data; `add`: a new citation's data; `drop`:
    a citation of `found` deleted."""
    datas = []
    for c in found:
        if c is drop or c.get("source") != "control" or not c["data"]:
            continue
        datas.append(replace[1] if replace and c is replace[0] else c["data"])
    if add is not None:
        datas.append(add)
    if not datas:
        return
    try:
        engine.render(datas, eng["xml"], eng["lang"], output="html")
    except engine.Unavailable as exc:
        raise ValueError(f"Mendeley Cite's text cannot be rendered here: {exc}. Nothing was "
                         "changed.") from exc


def _mine(found: list[dict], cid: str | None, occurrence: int) -> int | None:
    """Where in `found` the citation a call changed is: the occurrence-th of its
    id (a tracked move leaves two controls of one id)."""
    seen = 0
    for i, c in enumerate(found):
        if c["data"] and c["data"]["citationID"] == cid:
            if seen == occurrence:
                return i
            seen += 1
    return None


def occurrence_of(found: list[dict], c: dict) -> int:
    """How many citations of c's id come before it in `found`."""
    return sum(1 for x in found[:found.index(c)]
               if x["data"] and c["data"] and x["data"]["citationID"] == c["data"]["citationID"])


def own(c: dict) -> bool:
    return bool(c["data"]) and bool((c["data"].get("manualOverride") or {}).get("isManuallyOverridden"))


def settle(mine_id: str | None, eng: dict, renumber: bool, occurrence: int = 0, full: bool = False,
           changed: str | None = None) -> tuple[dict, int, int, list[dict], bool]:
    """After a citation changed: its text as Mendeley Cite renders it, and the
    others' when `renumber`. (the citation, how many re-rendered, how many
    left stale, all, whether the style formats the citation's text). The
    citation is the `occurrence`-th of its id. `full` (a refresh, a new
    style): a citation whose text stays but whose formatting goes (a
    superscript "1" now plain) has its formatting taken off too. `changed`:
    what the call did already, said if rendering fails."""
    found = citations()
    texts = rendered(found, eng, changed)
    at = _mine(found, mine_id, occurrence) if mine_id is not None else None
    stale, todo, formatted = 0, [], False
    for i, c in enumerate(found):
        is_mine = i == at
        if i not in texts or own(c):
            continue
        text, spans = texts[i]
        if is_mine:
            formatted = bool(spans)
        if text == c["text"] and not (is_mine or (renumber and spans)):
            if full and c.get("version") == "v3":
                todo.append((i, c, text, False))  # its text stays: its formatting is set afresh
            continue
        if not is_mine and (not renumber or c.get("version") != "v3"):
            stale += 1
            continue
        todo.append((i, c, text, True))  # its own: written and formatted, even if its text is unchanged
    # From the end back: a text that grows or shrinks moves nothing before it.
    for i, c, text, write in reversed(todo):
        if write:
            c["start"], c["end"] = cc.update(c["start"], tag=encode_tag(with_text(c["data"], text)),
                                             text=text)
            c["text"] = text
        with _Unlocked(c["start"], c.get("lock_contents", False)):
            _format_runs(c["start"], text, texts[i][1])
    if any(write for *_, write in todo):
        found = citations()  # the same controls in the same order: only texts changed
    mine = found[at] if at is not None else None
    renumbered = sum(1 for i, _, _, write in todo if write and i != at)
    return mine, renumbered, stale, found, formatted


#: Measured in Mendeley Cite's code and stored data: it renders from a cache of its own.
ADD_IN_CACHE = (
    "Mendeley Cite renders from a cache of its own: a reference it first met in another document keeps "
    "that document's data there (the document's newer data is not taken), until the reference is edited "
    "in Mendeley. Its refresh may therefore print less than the library holds (a missing volume, say); "
    "editing the reference in Mendeley Reference Manager brings its cache up to date.")


def _notes_for(out: dict, style: dict, eng: dict, formatted: bool) -> dict:
    warnings = out.setdefault("warnings", [])
    if style.get("format") == "note":
        warnings.insert(0, "Mendeley Cite does not take footnote styles: it will refuse to update "
                           "this document.")
    if not warnings:
        out.pop("warnings")
    out["rendered_with"] = eng["name"].rsplit("/", 1)[-1]
    return out


def _insert_citation_impl(index, references, after, before, position, bib_file, renumber,
                          details, online=False, style=None, style_file=None, library=False, group=None):
    scanned = scan()
    mode = desktop_note_style(scanned, style, style_file)
    if mode is not None:
        return _insert_desktop_note(mode, index, references, after, before, position, bib_file, details,
                                    online, library, group)
    doc_style, found = scanned["style"], scanned["citations"]
    eng = engine_style(doc_style, style, style_file)
    items, notes = resolve(references, document_items(found), bib_file, online, library, group)
    data = new_citation(items, PENDING)
    entries = data["citationItems"]
    for d in details:
        apply_details(entries[locate(entries, d.reference, document_items(found), bib_file)], d)
    data["citationItems"] = entries = [ordered(e) for e in entries]
    data["isEdited"] = is_edited(entries)
    preflight(found, eng, add=data)
    at = cc.place(index, after, before, position)
    start, _ = cc.add(at, "rich_text", encode_tag(data), "", PENDING)  # its text: rendered just below
    try:
        mine, renumbered, stale, found, formatted = settle(data["citationID"], eng, renumber)
    except ValueError:
        cc.remove(start, True)  # nothing left behind for a retry to add to
        raise
    cc.show(mine["start"], mine["end"])
    older = sum(1 for c in found if c.get("version") != "v3")
    out = insert_answer(index, mine, items, notes, renumbered, stale, has_bibliography(), older)
    out["references"] = [reference_view(e) for e in entries]
    if library or group:
        out["add_in_cache"] = ADD_IN_CACHE
    return _notes_for(out, doc_style, eng, formatted)


def _set_citation_impl(citation, add, remove, details, bib_file, renumber, own_text, online=False,
                       style=None, style_file=None, library=False, group=None):
    import copy

    scanned = scan()
    doc_style, found = scanned["style"], scanned["citations"]
    eng = engine_style(doc_style, style, style_file)
    c = next((x for x in found if x["number"] == citation), None)
    if c is None:
        raise ValueError(f"There is no citation {citation}: the document has {len(found)}. "
                         "word_list_citations lists them.")
    if c.get("version") != "v3" or c["data"] is None:
        raise ValueError(f"Citation {citation} is a {c['format']}: word_upgrade_citations turns it "
                         "into Mendeley Cite's own first. Nothing was changed.")
    data = copy.deepcopy(c["data"])
    entries = data["citationItems"]
    removed, added, notes = [], [], []
    for spec in remove:
        removed.append(label(entries.pop(find_in(entries, spec))["itemData"]))
    if add:
        new, notes = resolve(add, document_items(found), bib_file, online, library, group)
        for item in new:
            if any(e["id"] == item["id"] for e in entries):
                notes.append(f"{label(item)} is already in this citation.")
                continue
            entries.append({"id": item["id"], "itemData": item, "isTemporary": False})
            added.append(label(item))
    for d in details:
        apply_details(entries[locate(entries, d.reference, document_items(found), bib_file)], d)
    if not entries:
        raise ValueError(f"That leaves citation {citation} with no reference: delete it instead "
                         "(word_delete_content_control with its tag). Nothing was changed.")
    data["citationItems"] = entries = [ordered(e) for e in entries]
    data["isEdited"] = is_edited(entries)
    override = data["manualOverride"]
    if own_text is not None:
        override.update(isManuallyOverridden=bool(own_text), manualOverrideText=own_text)
    preflight(found, eng, replace=(c, data))
    nth = occurrence_of(found, c)
    if override.get("isManuallyOverridden"):
        # Its own text stays; what the style gives stays in citeprocText.
        cc.update(c["start"], tag=encode_tag(data), text=override["manualOverrideText"])
    else:
        cc.update(c["start"], tag=encode_tag(data))  # its text: rendered just below
    try:
        mine, renumbered, stale, found, formatted = settle(data["citationID"], eng, renumber, nth)
    except ValueError:
        cc.update(c["start"], tag=c["tag"],
                  text=c["text"] if override.get("isManuallyOverridden") else None)
        raise
    cc.show(mine["start"], mine["end"])
    out = {"success": True, "nth": mine["number"], "index": mine["index"], "text": mine["text"],
           "references": [reference_view(e) for e in entries]}
    if override.get("isManuallyOverridden"):
        out["own_text"] = True
        out["style_text"] = override.get("citeprocText", "")
    for key, value in (("added", added), ("removed", removed), ("notes", notes)):
        if value:
            out[key] = value
    if renumbered:
        out["renumbered"] = renumbered
    warnings = []
    if stale:
        warnings.append(f"{stale} other citation(s) show texts Mendeley Cite will change "
                        "(word_list_citations gives them as `after_refresh`). " + REFRESH)
    elif added or removed:
        warnings.append("When the bibliography should change with it: " + REFRESH)
    if warnings:
        out["warnings"] = warnings
    if library or group:
        out["add_in_cache"] = ADD_IN_CACHE
    return _notes_for(out, doc_style, eng, formatted)


def _delete_citation_impl(citation, renumber, style=None, style_file=None):
    scanned = scan()
    doc_style, found = scanned["style"], scanned["citations"]
    eng = engine_style(doc_style, style, style_file) if renumber else None
    c = next((x for x in found if x["number"] == citation), None)
    if c is None:
        raise ValueError(f"There is no citation {citation}: the document has {len(found)}. "
                         "word_list_citations lists them.")
    if c["source"] != "control":
        raise ValueError(f"Citation {citation} is a {c['format']}: word_upgrade_citations turns it "
                         "into Mendeley Cite's own first. Nothing was changed.")
    before = document_items(found)
    cited = [label(e["itemData"]) for e in (c["data"] or {}).get("citationItems", [])]
    if eng:
        preflight(found, eng, drop=c)
    cc.remove(c["start"], True)
    if eng:
        _, renumbered, stale, after, _ = settle(
            None, eng, renumber, changed=f"Citation {citation} was deleted; the others were not renumbered.")
    else:
        renumbered, stale, after = 0, 0, citations()
    still = document_items(after)
    out = {"success": True, "deleted": c["text"], "index": c["index"], "left": len(after)}
    if cited:
        out["references"] = cited
    gone = [label(item) for rid, item in before.items() if rid not in still]
    if gone:
        out["leaves_bibliography"] = gone
    if renumbered:
        out["renumbered"] = renumbered
    warnings = []
    if stale:
        warnings.append(f"{stale} other citation(s) show numbers Mendeley Cite will change "
                        "(word_list_citations gives them as `after_refresh`). " + REFRESH)
    elif gone:
        warnings.append("The bibliography lists what is no longer cited until: " + REFRESH)
    if warnings:
        out["warnings"] = warnings
    return out


#: What a new bibliography holds until Mendeley Cite fills it.
BIBLIOGRAPHY_TEXT = "Bibliography: Mendeley Cite's refresh (↻) fills it."


def _core(impl):
    """A core tool's body for the platform this runs on."""
    from ...tools import _common

    return _common.MAC_IMPLS.get(impl.__name__, impl) if backend.IS_MACOS else impl


def _insert_bibliography_impl(after):
    from ...tools import text as core_text

    mode = desktop_note_style(scan())
    if mode is not None:
        return _insert_desktop_bibliography(mode, after)
    there = cc.controls(BIBLIOGRAPHY)
    if there:
        raise ValueError(f"The document has a Mendeley bibliography already, in paragraph "
                         f"{there[0]['index']}: Mendeley Cite keeps one. Nothing was inserted.")
    _core(core_text._insert_paragraphs_impl)([{"text": "", "style": "Normal"}], after, None)
    index = after + 1
    start, end = cc.add(cc.place(index, None, None, "end"), "rich_text", BIBLIOGRAPHY, "",
                        BIBLIOGRAPHY_TEXT)
    cc.show(start, end)
    return {"success": True, "index": index, "text": BIBLIOGRAPHY_TEXT,
            "next": "It lists every reference cited once Mendeley Cite renders it. " + REFRESH}


#: The bibliography's indents, as Mendeley Cite writes them (measured, in points):
#: a style with a hanging indent, and one that sets each number in the margin.
HANGING, MARGIN_NUMBER = 24.0, 32.0


def write_bibliography(eng: dict, found: list[dict]) -> dict | None:
    """The bibliography's entries, rendered and formatted, in its box (the
    first, as Mendeley Cite keeps one). None when the document has none."""
    boxes = cc.controls(BIBLIOGRAPHY)
    if not boxes:
        return None
    cited = [c for c in found if c.get("source") == "control" and c["data"]]
    try:
        out = engine.render([c["data"] for c in cited], eng["xml"], eng["lang"], bibliography=True,
                            output="html")
    except engine.Unavailable as exc:
        raise ValueError(f"The bibliography cannot be rendered here: {exc}.") from exc
    entries = [markup.entry(e) for e in (out["bibliography"] or [])]
    meta = out.get("bibliography_meta") or {}
    text = "\r".join(t for t, _ in entries) or " "
    start, end = cc.update(boxes[0]["start"], text=text)
    with _Unlocked(start, boxes[0]["lock_contents"]):
        _layout_bibliography(start, end, entries, meta)
    out = {"entries": len(entries), "index": boxes[0]["index"], "first": entries[0][0][:120] if entries else ""}
    if engine.RENDER_NOTES.get("abbreviations"):
        out["abbreviations"] = engine.RENDER_NOTES["abbreviations"]
    return out


def _layout_bibliography(start: int, end: int, entries: list, meta: dict) -> None:
    if meta.get("secondFieldAlign"):
        _indent(start, end, MARGIN_NUMBER, -MARGIN_NUMBER)
    elif meta.get("hangingindent"):
        _indent(start, end, HANGING, -HANGING)
    else:
        _indent(start, end, 0.0, 0.0)
    _font(start, end, dict.fromkeys(markup.FLAGS, False))  # once for all: then only the spans
    at = start
    for entry_text, spans in entries:
        for a, b, flags in spans:
            _font(at + _u16(entry_text[:a]), at + _u16(entry_text[:b]), dict.fromkeys(flags, True))
        at += _u16(entry_text) + 1


# -- Mendeley Desktop documents in a note style -------------------------------------------------

def desktop_note_style(scanned: dict, style: str | None = None, style_file: str | None = None):
    """(style XML, where it came from, its id, its language) when the document's
    citations are Mendeley Desktop's in a note style (Mendeley Cite takes none:
    measured); None for any other document."""
    if any(c.get("source") == "control" for c in scanned["citations"]):
        return None
    if style_file:
        try:
            xml = engine.style_xml(style_file=style_file)
        except engine.Unavailable as exc:
            raise ValueError(f"{exc}. Nothing was changed.") from exc
        if not desktop_notes.is_note_style(xml):
            return None
        return xml, f"the file {style_file}", None, _style_lang(xml)
    sid = None
    if style:
        sid = style if "/" in style else "http://www.zotero.org/styles/" + style
    else:  # scan() reads the file only for a document with citations: a new one is read here
        settings = scanned.get("settings") or _settings()[0]
        if settings:
            sid = fmt.joined(settings["custom"], desktop_notes.STYLE_PROPERTY)
    if not sid:
        if scanned.get("notes"):
            raise ValueError(
                f"{len(scanned['notes'])} Mendeley Desktop citation(s) are in footnotes, but the document "
                f"names no style (its custom property \"{desktop_notes.STYLE_PROPERTY}_1\""
                + ("" if scanned.get("settings") else ", read from the saved file: save it first")
                + "): give `style`. Nothing was changed.")
        return None
    try:  # the repository says cheaply whether it is a note style; Desktop's copy is had only then
        if engine.style_info(sid)["format"] != "note":
            return None
    except engine.Unavailable:
        pass  # offline: Desktop's copy (on this computer, or cached) says it below
    try:
        xml, source = desktop_notes.desktop_style(sid)
    except engine.Unavailable as exc:
        raise ValueError(f"The style '{sid}' cannot be had: {exc}. Nothing was changed.") from exc
    if not desktop_notes.is_note_style(xml):
        return None
    return xml, source, sid, _style_lang(xml)


def _style_lang(xml: str) -> str:
    import xml.etree.ElementTree as ET

    return ET.fromstring(xml).get("default-locale") or "en-US"


def settle_desktop(mode) -> dict:
    """Every Desktop citation in a footnote rendered with its note's number, those
    whose text or data changed written again (from the end back, as each write
    moves what follows), and the Desktop bibliography, if any."""
    xml, source, sid, lang = mode
    listed = fields.field_list("CSL_")
    cited = desktop_notes.citation_fields(listed)
    in_notes = [f for f in cited if f["story"] == 2 and f["data"]]
    in_text = [f for f in cited if f["story"] != 2]
    unreadable = [f for f in cited if f["story"] == 2 and not f["data"]]
    bibs = desktop_notes.bibliography_fields(listed)
    try:
        out = desktop_notes.render(in_notes, xml, lang, bibliography=bool(bibs)) if in_notes else \
            {"texts": [], "bibliography": None}
    except engine.Unavailable as exc:
        raise ValueError(f"The citations cannot be rendered: {exc}") from exc
    writes, shown = [], []
    for f, html in zip(in_notes, out["texts"]):
        text, spans = desktop_notes.spans(html)
        data = f["data"]
        old = data.get("mendeley") or {}
        shown.append({"note": f["note"], "text": text})
        if (f["result"] == clean_text(text) and old.get("formattedCitation") == html
                and (data.get("properties") or {}).get("noteIndex") == f["note"]):
            continue
        # previouslyFormattedCitation: the text the field showed before this write, as
        # Desktop's refresh sets it ("" for one being made: its addCitation, measured)
        shown_before = "" if f["result"] == desktop_notes.FORMATTING else f["result"]
        new = desktop_notes.code(data["citationItems"], f["note"], html, text, shown_before)
        writes.append((f, new, text, spans))
    for f, new, text, spans in sorted(writes, key=lambda w: -w[0]["begin"]):
        fields.field_set(2, f["begin"], new, text, spans)
    answer = {"citations": shown, "rewritten": len(writes), "style_from": source}
    if bibs and out.get("bibliography") is not None:
        entries = [markup.entry(b) for b in out["bibliography"]]
        text, spans, at = "", [], 0
        for t, sp in entries:
            u = lambda x, base=t: _u16(base[:x])  # noqa: E731
            spans += [(at + u(a), at + u(b), "".join(desktop_notes.FLAG_LETTERS[f] for f in sorted(fl)))
                      for a, b, fl in sp]
            text += t + "\r"
            at += _u16(t) + 1
        meta = out.get("bibliography_meta") or {}
        for b in sorted(bibs, key=lambda b: -b["begin"]):  # its code as Desktop has it (see DESKTOP_BIBLIOGRAPHY)
            done = fields.field_set(1, b["begin"], None if b["code"].startswith("ADDIN") else b["code"].strip(),
                                    text, spans)
            # as Desktop lays it out (measured, Chicago: left 480 twips, hanging 480; single spacing)
            if meta.get("hangingindent"):
                _indent(done["start"], done["end"], HANGING, -HANGING)
            _single_spacing(done["start"], done["end"])
        answer["bibliography"] = {"entries": len(entries)}
    if in_text:
        answer["in_text"] = (f"{len(in_text)} Desktop citation(s) are in the text, not in footnotes: Mendeley "
                             "Desktop's refresh moves each into a footnote of its own (measured); these tools "
                             "leave them where they are.")
    if unreadable:
        answer["unreadable"] = [f["note"] for f in unreadable]
    return answer


def desktop_doc_items(listed: list[dict]) -> dict[str, dict]:
    """The references the Desktop citations hold, by their library UUID (else key)."""
    out: dict[str, dict] = {}
    for f in desktop_notes.citation_fields(listed):
        for it in (f["data"] or {}).get("citationItems", []):
            k = fmt.desktop_id(it) or desktop_notes.key_of(it)
            out.setdefault(k, {**(it.get("itemData") or {}), "id": k})
    return out


DESKTOP_NOTE = ("A Mendeley Desktop document in a note style: its citations are fields in footnotes, "
                "as Mendeley Desktop makes them (Mendeley Cite takes no footnote styles). Desktop's "
                "own refresh (References > Refresh) gives the same.")


#: Desktop's bibliography field, its code as Desktop leaves it (measured).
DESKTOP_BIBLIOGRAPHY = "ADDIN Mendeley Bibliography CSL_BIBLIOGRAPHY "


def _insert_desktop_bibliography(mode, after) -> dict:
    """A Desktop bibliography: a field made as Desktop makes it, a QUOTE field
    whose code is then replaced (its plugin refuses a field whose code does not
    begin with ADDIN: "Citation/Bibliography is wrongly placed in index area",
    measured), then filled."""
    from ...tools import text as core_text

    there = desktop_notes.bibliography_fields(fields.field_list("CSL_"))
    if there:
        raise ValueError(f"The document has a Mendeley Desktop bibliography already, in paragraph "
                         f"{there[0]['index']}. Nothing was inserted.")
    _core(core_text._insert_paragraphs_impl)([{"text": "", "style": "Normal"}], after, None)
    index = after + 1
    _core(fields._insert_field_impl)(index, 'QUOTE "{Bibliography}"', "end", None)
    made = next((f for f in fields.field_list("{Bibliography}") if f["story"] == 1 and f["index"] == index), None)
    if made is None:
        raise ValueError(f"The bibliography's field could not be found again in paragraph {index}.")
    fields.field_set(1, made["begin"], DESKTOP_BIBLIOGRAPHY, "{Bibliography}")
    settled = settle_desktop(mode)
    return {"success": True, "index": index, "entries": (settled.get("bibliography") or {}).get("entries", 0),
            "style_from": settled["style_from"], "desktop": DESKTOP_NOTE}


def _insert_desktop_note(mode, index, references, after, before, position, bib_file, details, online,
                         library, group) -> dict:
    listed = fields.field_list("CSL_")
    doc_items = desktop_doc_items(listed)
    items, notes_ = resolve(references, doc_items, bib_file, online, library, group)
    notes_ = [n.replace("Mendeley Cite cites it", "Mendeley Desktop cites it") for n in notes_]
    entries = [{"id": it["id"], "itemData": it} for it in items]
    for d in details:
        apply_details(entries[locate(entries, d.reference, doc_items, bib_file)], d)
    raws = [desktop_notes.raw_item(e["itemData"], n, {k: e.get(k) for k in fmt._EXTRAS})
            for n, e in enumerate(entries, 1)]
    at = cc.place(index, after, before, position)
    made = fields.note_field_add(at, desktop_notes.code(raws, 0, "", desktop_notes.FORMATTING, ""),
                                 desktop_notes.FORMATTING)
    settled = settle_desktop(mode)
    mine = next((c for c in settled["citations"] if c["note"] == made["note"]), None)
    out = {"success": True, "index": index, "note": made["note"], "text": mine["text"] if mine else None,
           "references": [label(e["itemData"]) for e in entries], "notes": notes_,
           "renumbered": max(0, settled["rewritten"] - 1), "style_from": settled["style_from"],
           "desktop": DESKTOP_NOTE}
    for k in ("bibliography", "in_text", "unreadable"):
        if k in settled:
            out[k] = settled[k]
    unlinked = [label(e["itemData"]) for e, r in zip(entries, raws) if not fmt.desktop_id(r)]
    if unlinked:  # measured: Desktop's refresh then stops to ask, and formats nothing if cancelled
        out["library_note"] = (
            f"Not in the Mendeley library (no library id): {'; '.join(unlinked)}. Mendeley Desktop's own "
            "refresh asks to import such a reference into the library first (\"Import References?\"), and "
            "formats nothing if that is cancelled. Cite it from the library (`library: true`) to avoid that.")
    return out


def _refresh_citations_impl(bibliography, style=None, style_file=None):
    scanned = scan()
    mode = desktop_note_style(scanned, style, style_file)
    if mode is not None:
        settled = settle_desktop(mode)
        out = {"success": True, "citations": len(settled["citations"]), "rewritten": settled["rewritten"],
               "style_from": settled["style_from"], "desktop": DESKTOP_NOTE}
        for k in ("bibliography", "in_text", "unreadable"):
            if k in settled:
                out[k] = settled[k]
        return out
    eng = engine_style(scanned["style"], style, style_file)
    _, rewritten, _, found, _ = settle(None, eng, True, full=True)
    out = {"success": True, "citations": len([c for c in found if c.get("source") == "control" and c["data"]]),
           "rewritten": rewritten, "rendered_with": eng["name"].rsplit("/", 1)[-1]}
    kept = [c["number"] for c in found if own(c)]
    if kept:
        out["own_text_kept"] = kept
    if bibliography:
        bib = write_bibliography(eng, found)
        if bib is None:
            out["bibliography"] = "The document has no Mendeley bibliography: word_insert_bibliography adds one."
        else:
            out["bibliography"] = bib
    older = [c["number"] for c in found if c.get("source") != "control" or not c["data"]]
    if older:
        out["not_rendered"] = (f"Citations {older} are in older formats or have no data: "
                               "word_upgrade_citations first.")
    out["next"] = ("Mendeley Cite's own refresh gives the same; its settings in the file (the "
                   "bibliography's state) are its own to update.")
    return out


def _protect_citations_impl(protect):
    boxes = [c for c in cc.controls(fmt.CITE) if fmt.tag_version(c["tag"]) not in (None, "bibliography")]
    changed = 0
    for c in sorted(boxes, key=lambda c: c["start"], reverse=True):
        if c["lock_contents"] != protect:
            cc.update(c["start"], lock_contents=protect)
            changed += 1
    out = {"success": True, "protected" if protect else "unprotected": changed,
           "already": len(boxes) - changed}
    # A locked bibliography stops Mendeley Cite's refresh ("failed to sync", measured): never locked here.
    freed = 0
    for b in cc.controls(BIBLIOGRAPHY):
        if b["lock_contents"]:
            cc.update(b["start"], lock_contents=False)
            freed += 1
    if freed:
        out["bibliography_unlocked"] = ("The bibliography was locked, which makes Mendeley Cite's "
                                        "refresh fail: it is unlocked.")
    if protect:
        out["note"] = ("Typing into a citation is refused now. These tools still update them; "
                       "Mendeley Cite's refresh updates them too, and unlocks those it updates "
                       "(measured), so protect again after it.")
    return out


def _set_citation_style_impl(style, locale, save):
    from ...tools import documents as core_docs

    path, saved = _document_file()
    if path is None:
        raise ValueError("The document has never been saved: Mendeley Cite keeps its style in the "
                         "file. Save it first (word_save_document with save_as). Nothing was changed.")
    if not path.lower().endswith((".docx", ".docm")):
        raise ValueError(f"'{path}' is not a .docx: Mendeley Cite keeps its style in a .docx's "
                         "settings. Nothing was changed.")
    if not saved and not save:
        raise ValueError("The document has unsaved changes: the style is written into its file, "
                         "which means saving it, closing it and opening it again. Pass save=true. "
                         "Nothing was changed.")
    style_id = style if "/" in style else "https://www.zotero.org/styles/" + style
    try:
        info = engine.style_info(style_id)
    except engine.Unavailable as exc:
        try:  # offline: a style Mendeley Desktop has (on this computer, or cached) is known by its copy
            xml, _ = desktop_notes.desktop_style(style_id)
            info = desktop_notes.style_facts(xml, style_id)
        except engine.Unavailable:
            raise ValueError(f"The style '{style}' cannot be had: {exc}. Nothing was changed.") from exc
    if info["format"] == "note":
        return _set_desktop_note_style(path, style_id, info)
    lang = locale or info["locale"]
    scanned = scan()
    try:
        desktop_mode = desktop_note_style(scanned)
    except ValueError:  # Desktop citations in notes, no style named: a Desktop note document all the same
        desktop_mode = (None, "", None, None)
    desktop_cited = [c for c in scanned["citations"] if c.get("source") != "control"] or scanned.get("notes")
    if desktop_mode is not None and desktop_cited:
        was = desktop_mode[2] or "a footnote style"
        raise ValueError(
            f"This document's citations are Mendeley Desktop's, in {was.rsplit('/', 1)[-1]}'s footnotes: "
            f"{info['title']} puts citations in the text, which Mendeley Desktop's footnote citations "
            "cannot become here. word_upgrade_citations with footnote_citations='to_text' turns those "
            "in notes into plain text (as Mendeley Cite asks) and the rest into Mendeley Cite's; then "
            "change the style. Nothing was changed.")
    eng = engine_style({"locale": lang}, info["id"], None)
    _, rewritten, _, found, _ = settle(None, eng, True, full=True)
    bib = write_bibliography(eng, found)
    # Mendeley Cite's settings live in the file, out of Word's scripting: saved,
    # closed, written, opened again.
    _core(core_docs._save_document_impl)()
    _core(core_docs._close_document_impl)(False)
    try:
        done = fmt.set_add_in_settings(path, fmt.style_settings(info["id"], info["title"], info["format"], lang))
        if desktop_mode is not None:  # a footnote style named, with nothing cited yet: it goes
            fmt.set_custom_property(path, desktop_notes.STYLE_PROPERTY, "")
    finally:
        _core(core_docs._open_document_impl)(path, False, True)
    out = {"success": True, "style": info["title"], "id": info["id"], "format": info["format"],
           "locale": lang, "rewritten": rewritten,
           "settings": ("Mendeley Cite's settings in the file now name it" if done == "changed" else
                        "Mendeley Cite's settings were added to the file, naming it"),
           "reopened": path}
    if bib:
        out["bibliography"] = bib
    if scanned["style"].get("title") and scanned["style"]["title"] != info["title"]:
        out["was"] = scanned["style"]["title"]
    if desktop_mode is not None:
        out["desktop_style_removed"] = ("The Mendeley Desktop footnote style the document named (its "
                                        f"\"{desktop_notes.STYLE_PROPERTY}\" property) was taken out.")
    out["note"] = ("The document was saved, closed and opened again to write Mendeley Cite's "
                   "settings, so Undo starts afresh.")
    return out


def _set_desktop_note_style(path: str, style_id: str, info: dict) -> dict:
    """A note style: Mendeley Cite takes none, so the document becomes a Mendeley
    Desktop one, its style in Desktop's custom property, as Desktop writes it."""
    from ...tools import documents as core_docs

    scanned = scan()
    if any(c.get("source") == "control" for c in scanned["citations"]):
        raise ValueError(f"{info['title']} is a footnote style, which Mendeley Cite does not take, and this "
                         "document's citations are Mendeley Cite's. Nothing was changed.")
    desktop_id = "http://www.zotero.org/styles/" + engine.style_name(style_id)  # as Desktop names styles
    _core(core_docs._save_document_impl)()
    _core(core_docs._close_document_impl)(False)
    try:
        fmt.set_custom_property(path, desktop_notes.STYLE_PROPERTY, desktop_id)
        # Desktop's plugin works only on a document whose "Mendeley Document" is
        # "True" (its isMendeleyDocument): else it does not reach Desktop at all, and
        # says "Please make sure you are properly signed in to Mendeley Desktop" (measured)
        fmt.set_custom_property(path, desktop_notes.DOCUMENT_PROPERTY, "True")
    finally:
        _core(core_docs._open_document_impl)(path, False, True)
    out = {"success": True, "style": info["title"], "id": desktop_id, "format": "note", "reopened": path,
           "desktop": DESKTOP_NOTE,
           "note": ("The document was saved, closed and opened again to write the style into its file, "
                    "so Undo starts afresh.")}
    mode = desktop_note_style(scan())
    if mode is not None:
        settled = settle_desktop(mode)
        out.update(rewritten=settled["rewritten"], style_from=settled["style_from"])
        for k in ("bibliography", "in_text"):
            if k in settled:
                out[k] = settled[k]
    return out


async def off_word(impl) -> str:
    """A tool that does not touch Word (the browser sign-in, Mendeley's web API),
    run on a thread of its own, outside Word's queue: its waits are not Word's,
    so no Word timeout cuts them short or takes Word for stuck."""
    from ...utils.offload import run_offloaded

    def go() -> str:
        try:
            return json.dumps(impl(), ensure_ascii=False)
        except Exception as exc:  # answered, never swallowed
            logger.debug("%s failed", impl.__name__, exc_info=True)
            return json.dumps({"error": str(exc) or exc.__class__.__name__}, ensure_ascii=False)

    return await run_offloaded(go)


def _mendeley_sign_in_impl():
    try:
        webapi.sign_in()
        me, _ = webapi.get("/profiles/me", accept="application/vnd.mendeley-profiles.1+json")
    except (webapi.NotSignedIn, webapi.ApiError) as exc:
        raise ValueError(str(exc)) from exc
    return {"success": True, "signed_in_as": me.get("display_name"),
            "note": "The tools read the Mendeley library with `library: true` (a group's with `group`)."}


def _list_mendeley_groups_impl():
    try:
        found = webapi.groups()
    except (webapi.NotSignedIn, webapi.ApiError) as exc:
        raise ValueError(str(exc)) from exc
    out = {"success": True, "groups": [{"name": g.get("name"), "id": g.get("id"), "role": g.get("role"),
                                         "access": g.get("access_level")} for g in found]}
    if not found:
        out["note"] = "The signed-in account belongs to no Mendeley group."
    return out


def _upgrade_citations_impl(cite_tags, desktop, footnote_citations):
    found = scan()
    done = {"upgraded": 0, "converted": 0, "bookmarks": 0, "bibliographies": 0,
            "footnote_citations": 0}
    if footnote_citations == "to_text":
        # Their own stories: nothing in the main text moves. From the end back.
        for f in sorted(found["notes"], key=lambda f: (f["story"], f["begin"]), reverse=True):
            _unlink(f["story"], f["begin"])
            done["footnote_citations"] += 1
    skipped, first = [], None
    work = list(found["citations"])
    if desktop:
        work += [{**b, "source": "bibliography"} for b in found["bibliographies"]]
    # From the end back: what changes moves nothing before it.
    for c in sorted(work, key=lambda c: c["start"], reverse=True):
        if c["source"] == "bibliography":
            s, e = _unlink(1, c["begin"])
            cc.add(s, "rich_text", BIBLIOGRAPHY, "", end=e)
            done["bibliographies"] += 1
            continue
        if c["source"] == "control" and c["version"] == "v3":
            continue
        if not (cite_tags if c["source"] == "control" else desktop):
            continue
        if c["data"] is None:
            skipped.append({"nth": c["number"], "index": c["index"], "format": c["format"],
                            "text": c["text"], "why": c.get("problem", "")})
            continue
        tag = encode_tag(c["data"])
        if c["source"] == "control":
            s, e = cc.update(c["start"], tag=tag)
            done["upgraded"] += 1
        elif c["source"] == "field":
            s, e = _unlink(1, c["begin"])
            s, e = cc.add(s, "rich_text", tag, "", end=e)
            done["converted"] += 1
        else:
            _delete_bookmark(c["name"])
            s, e = cc.add(c["start"], "rich_text", tag, "", end=c["end"])
            done["bookmarks"] += 1
        first = (s, e)
    if first:
        cc.show(*first)
    skipped.sort(key=lambda k: k["nth"])
    return upgrade_answer(done, skipped, found)


for _impl in (_list_citations_impl, _find_references_impl, _insert_citation_impl,
              _set_citation_impl, _delete_citation_impl, _insert_bibliography_impl,
              _refresh_citations_impl, _protect_citations_impl, _set_citation_style_impl,
              _mendeley_sign_in_impl, _list_mendeley_groups_impl, _upgrade_citations_impl):
    mac_impl(_impl)(_impl)  # one body: the core's helpers choose COM or the bridge
del _impl


# -- the tools --------------------------------------------------------------------------------

def register(mcp) -> None:
    @mcp.tool(name="word_list_citations", annotations=annotations("List citations", READ_ONLY))
    async def word_list_citations(params: ListCitationsInput) -> str:
        """The document's Mendeley Cite citations, in order: each one's place
        (`nth`), paragraph (`index`), the text it shows ("[7,8]"), and the
        references it cites (id, first author and year, title, journal, DOI,
        PMID). Says whether the document has a Mendeley bibliography, and
        which citations Mendeley Cite's refresh would number otherwise
        (`after_refresh`), such as a box someone typed into. On the Mac this
        goes through ms-word-mcp's VBA bridge."""
        p = params
        return await call(_list_citations_impl, p.start, p.limit, p.style, p.style_file)

    @mcp.tool(name="word_find_references", annotations=annotations("Find references", READ_ONLY))
    async def word_find_references(params: FindReferencesInput) -> str:
        """Search the references cited in the document, and those of a BibTeX
        file exported from Mendeley Reference Manager, by title words, author,
        year, DOI or PMID. Each one found has the id (or BibTeX key) that
        word_insert_citation takes, and how often the document cites it."""
        p = params
        return await call(_find_references_impl, p.query, p.bib_file, p.limit, p.online, p.library, p.group)

    @mcp.tool(name="word_upgrade_citations",
              annotations=annotations("Upgrade older citations", WRITES))
    async def word_upgrade_citations(params: UpgradeCitationsInput) -> str:
        """Turn citations in Mendeley's older formats into Mendeley Cite's own
        (v3), as Mendeley Cite would: its earlier v1 and v2 citations, and
        Mendeley Desktop's (Word fields of every version, Desktop's exported
        bookmarks, its bibliography). A Desktop reference gets the id the
        document already cites it by, else its id in the Mendeley library on
        this computer, else the id Mendeley Cite gives it. The text and its
        formatting stay until Mendeley Cite's refresh. A citation whose
        references' data is nowhere in the document is skipped and named.
        Mendeley Cite refuses a document with Desktop citations in its
        footnotes: `footnote_citations="to_text"` makes them plain text.
        On the Mac this goes through ms-word-mcp's VBA bridge."""
        p = params
        return await call(_upgrade_citations_impl, p.cite_tags, p.desktop, p.footnote_citations,
                          undo="Upgrade citations")

    @mcp.tool(name="word_delete_citation", annotations=annotations("Delete a citation", DESTRUCTIVE))
    async def word_delete_citation(params: DeleteCitationInput) -> str:
        """Delete a Mendeley Cite citation, its text with it. Says which
        references are no longer cited anywhere, which leave the bibliography
        at Mendeley Cite's next refresh; with `renumber`, the other citations
        take their new numbers. On the Mac this goes through ms-word-mcp's
        VBA bridge."""
        p = params
        return await call(_delete_citation_impl, p.citation, p.renumber, p.style, p.style_file,
                          undo="Delete citation")

    @mcp.tool(name="word_refresh_citations", annotations=annotations("Refresh citations", WRITES))
    async def word_refresh_citations(params: RefreshCitationsInput) -> str:
        """Do what Mendeley Cite's refresh (↻) does, without it: render every
        citation in the document's style (renumbered, formatted: italics,
        superscript...) and write the bibliography's entries, formatted and
        indented as the add-in writes them. A citation with a text of its own
        keeps it. On the Mac this goes through ms-word-mcp's VBA bridge."""
        p = params
        return await call(_refresh_citations_impl, p.bibliography, p.style, p.style_file,
                          undo="Refresh citations")

    @mcp.tool(name="word_set_citation_style", annotations=annotations("Change the citation style", WRITES))
    async def word_set_citation_style(params: SetCitationStyleInput) -> str:
        """Change the document's citation style (and its language), as Mendeley
        Cite's Change citation style does: every citation and the bibliography
        rendered in it, and the style written where Mendeley Cite keeps it, its
        settings in the file. That means saving the document, closing it and
        opening it again (`save` for one with unsaved changes). On the Mac this
        goes through ms-word-mcp's VBA bridge."""
        p = params
        return await call(_set_citation_style_impl, p.style, p.locale, p.save, undo="Change citation style")

    @mcp.tool(name="word_mendeley_sign_in", annotations=annotations("Sign in to Mendeley", WRITES))
    async def word_mendeley_sign_in(params: Input) -> str:
        """Sign in to Mendeley, so that the tools read the library online
        (`library`, `group`): the browser opens Mendeley's page, the user
        approves, and the token is kept on this computer, readable by the
        user only. Opt-in: it needs a Mendeley app of the user's own (its id in
        WORD_MENDELEY_CLIENT_ID or ~/.config/ms-word-mcp/mendeley-app.json;
        without one it says how to register it). With the id alone it lasts an
        hour; with the app's secret too, it is renewed as it expires. The
        library on this computer, BibTeX files and DOI/PubMed lookups need no app.
        It waits for the browser up to five minutes, outside Word's queue."""
        return await off_word(_mendeley_sign_in_impl)

    @mcp.tool(name="word_list_mendeley_groups", annotations=annotations("List Mendeley groups", READ_ONLY))
    async def word_list_mendeley_groups(params: Input) -> str:
        """The Mendeley groups the signed-in user belongs to: their names and ids,
        for `group` in word_find_references, word_insert_citation and word_set_citation."""
        return await off_word(_list_mendeley_groups_impl)

    @mcp.tool(name="word_protect_citations", annotations=annotations("Protect citations", WRITES))
    async def word_protect_citations(params: ProtectCitationsInput) -> str:
        """Lock the text of every Mendeley Cite citation, so that typing into one
        (a reviewer's note inside "[136]") is refused while the document around
        them stays editable; or unlock them. These tools still update them.
        Mendeley Cite's refresh updates them too and unlocks those it updates,
        so protect again after it. The bibliography is never locked: a locked
        one makes Mendeley Cite's refresh fail. On the Mac this goes through
        ms-word-mcp's VBA bridge."""
        return await call(_protect_citations_impl, params.protect, undo="Protect citations")

    @mcp.tool(name="word_insert_bibliography",
              annotations=annotations("Insert the bibliography", WRITES))
    async def word_insert_bibliography(params: InsertBibliographyInput) -> str:
        """Insert Mendeley Cite's bibliography in a paragraph of its own after
        a given one (a References heading): the box the add-in fills, at its
        refresh, with every reference cited. A document keeps one. On the
        Mac this goes through ms-word-mcp's VBA bridge."""
        p = params
        return await call(_insert_bibliography_impl, p.after, undo="Insert bibliography")

    @mcp.tool(name="word_insert_citation", annotations=annotations("Insert a citation", WRITES))
    async def word_insert_citation(params: InsertCitationInput) -> str:
        """Insert a Mendeley Cite citation of one or more references, in
        Mendeley's own format, so the add-in takes it as its own: a reference
        already cited keeps its id and data (one bibliography entry), a new one
        comes from `bib_file` with its Mendeley library id. The citation shows
        the number Mendeley Cite will give it; its refresh (↻) renumbers the
        rest and rebuilds the bibliography. On the Mac this goes through
        ms-word-mcp's VBA bridge."""
        p = params
        return await call(_insert_citation_impl, p.index, p.references, p.after, p.before,
                          p.position, p.bib_file, p.renumber, p.details, p.online, p.style,
                          p.style_file, p.library, p.group, undo="Insert citation")

    @mcp.tool(name="word_set_citation", annotations=annotations("Change a citation", WRITES))
    async def word_set_citation(params: SetCitationInput) -> str:
        """Change a Mendeley Cite citation in place: add references to it, take
        some out, and give a reference a locator ("[7, p. 5]"), a prefix
        ("see"), a suffix, or show it without its authors or with only them;
        or give it a text of its own (`own_text`), which Mendeley Cite keeps
        instead of the style's. The citation keeps its place and id; its
        numbers follow, and with `renumber` the other citations' too. On the Mac this goes through
        ms-word-mcp's VBA bridge."""
        p = params
        return await call(_set_citation_impl, p.citation, p.add, p.remove, p.details, p.bib_file,
                          p.renumber, p.own_text, p.online, p.style, p.style_file, p.library,
                          p.group, undo="Change citation")
