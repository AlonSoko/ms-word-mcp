"""Citations and the bibliography as Mendeley Cite renders them.

Mendeley Cite renders with citeproc-js 1.4.61 (its own bundle says so). The
same release runs here, in an embedded V8 (mini-racer, no Node.js), and
renders a document's citations and bibliography as the add-in does: measured
on a thesis of 108 citations and 143 references and on APA citations with
page, chapter, prefix and suppressed authors, letter for letter.

citeproc-js is dual-licensed CPAL / AGPL, so it is not shipped: it is
fetched from its release tag on first use, checked against a pinned SHA-256,
and cached. A document's style (a CSL file) and its locale are fetched by
their names from the CSL project's repositories and cached too; a style a
document names that is a dependent style brings its parent. `style_file`
takes a CSL file of one's own, for a computer offline.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import urllib.error
import urllib.request
from xml.etree import ElementTree as ET

CITEPROC_VERSION = "1.4.61"
CITEPROC_URL = f"https://raw.githubusercontent.com/Juris-M/citeproc-js/{CITEPROC_VERSION}/citeproc_commonjs.js"
CITEPROC_SHA256 = "8e5ac08c1cef1fcb5f2188a66f2076bd6d83ab8f7d7a18c1c6d4a0fb5ede0dca"
#: The citeproc-js releases the tools render with: Mendeley Cite's (bundled in its
#: add-in), and Mendeley Desktop 1.19.8's (its citeproc-js/src/mendeley-combined.js
#: begins with this release's citeproc.js byte for byte: measured).
ENGINES = {
    CITEPROC_VERSION: (CITEPROC_URL, CITEPROC_SHA256, True),
    "1.1.210": ("https://raw.githubusercontent.com/Juris-M/citeproc-js/1.1.210/citeproc.js",
                "cd792492b24d4fb1c18c1b36404183e9d4728b821e62d888a3497698b2571902", False),
}
#: What each environment adds to its citeproc-js. Desktop gives it its own string
#: comparison (citeprocSys.stringCompare, defined twice in mendeley-combined.js: the
#: later, s1.localeCompare(s2), wins), which, unlike citeproc's default, does not
#: ignore punctuation: its sort keys join words with "|", so "Signalling:" sorts
#: before "signalling|" (measured: Burnstock 2017 before 2006 in its bibliography).
ENGINE_SETUP = {"1.1.210": "CSL.stringCompare = function (a, b) { return a.localeCompare(b); };"}
DESKTOP_ENGINE = "1.1.210"
STYLES = "https://raw.githubusercontent.com/citation-style-language/styles/master/{}.csl"
LOCALES = "https://raw.githubusercontent.com/citation-style-language/locales/master/locales-{}.xml"
AGENT = "ms-word-mcp (Mendeley extension)"
CSL_NS = "{http://purl.org/net/xbiblio/csl}"
#: The keys of a cited reference citeproc-js takes.
CITE_KEYS = ("id", "locator", "label", "prefix", "suffix", "suppress-author", "author-only")


class Unavailable(RuntimeError):
    """The engine, a style or a locale could not be had: what was tried, and why."""


def cache_dir() -> str:
    """Where what is fetched is kept: WORD_MENDELEY_CACHE, else the user's cache folder."""
    base = os.environ.get("WORD_MENDELEY_CACHE")
    if not base:
        if os.name == "nt":
            base = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "ms-word-mcp",
                                "cache", "mendeley")
        else:
            base = os.path.join(os.environ.get("XDG_CACHE_HOME", os.path.expanduser("~/.cache")),
                                "ms-word-mcp", "mendeley")
    os.makedirs(base, exist_ok=True)
    return base


def _download(url: str) -> bytes:
    from .online import tls_context

    req = urllib.request.Request(url, headers={"User-Agent": AGENT})
    try:
        with urllib.request.urlopen(req, timeout=30, context=tls_context()) as r:  # noqa: S310 - fixed https hosts
            return r.read()
    except urllib.error.HTTPError as exc:
        raise Unavailable(f"{url} answered {exc.code}") from exc
    except (urllib.error.URLError, TimeoutError, OSError) as exc:
        raise Unavailable(f"{url} could not be reached ({exc})") from exc


def _cached(name: str, url: str, check=None) -> str:
    path = os.path.join(cache_dir(), name)
    if not os.path.isfile(path):
        data = _download(url)
        if check:
            check(data)
        tmp = path + ".part"
        with open(tmp, "wb") as fh:
            fh.write(data)
        os.replace(tmp, path)
    with open(path, encoding="utf-8") as fh:
        return fh.read()


def citeproc_source(version: str = CITEPROC_VERSION) -> str:
    """A citeproc-js release, fetched once, checked against its SHA-256 and cached."""
    import hashlib

    url, sha, _ = ENGINES[version]

    def check(data: bytes) -> None:
        got = hashlib.sha256(data).hexdigest()
        if got != sha:
            raise Unavailable(f"citeproc-js {version} from {url} is not the release expected "
                              f"(SHA-256 {got}, not {sha}); nothing was cached")

    return _cached(f"citeproc-{version}.js", url, check)


def style_name(style_id: str) -> str:
    """"https://www.zotero.org/styles/apa" → "apa"."""
    name = style_id.rstrip("/").rsplit("/", 1)[-1]
    if not re.fullmatch(r"[a-z0-9][a-z0-9-]*", name):
        raise Unavailable(f"'{style_id}' is not a style of the CSL repository")
    return name


def _repository_style(name: str) -> str:
    """A style's CSL from the repository, independent or dependent, or Unavailable naming it."""
    try:
        return _cached(f"style-{name}.csl", STYLES.format(name))
    except Unavailable as first:
        try:
            return _cached(f"style-{name}.csl", STYLES.format("dependent/" + name))
        except Unavailable as second:
            try:  # a style renamed since (Mendeley Desktop's names are old); offline, the list as cached
                new = renamed().get(name)
            except Unavailable:
                new = None
            if new and new != name:
                return _repository_style(new)
            if "answered 404" in str(first) and "answered 404" in str(second):
                raise Unavailable(f"'{name}' is not a style of the CSL repository (the name in "
                                  "zotero.org/styles, as \"apa\" or \"nlm-citation-sequence\")") from second
            raise


RENAMED = "https://raw.githubusercontent.com/citation-style-language/styles/master/renamed-styles.json"


def renamed() -> dict:
    """The repository's renamed styles, old name → new ("chicago-note-bibliography" →
    "chicago-shortened-notes-bibliography"), fetched once and cached."""
    if "renamed" not in _ABBR:
        _ABBR["renamed"] = json.loads(_cached("renamed-styles.json", RENAMED))
    return _ABBR["renamed"]


def _parent(xml: str) -> str | None:
    root = ET.fromstring(xml)
    for link in root.iter(f"{CSL_NS}link"):
        if link.get("rel") == "independent-parent":
            return link.get("href")
    return None


def style_xml(style_id: str | None = None, style_file: str | None = None) -> str:
    """A style ready to render: a dependent style's parent, with the dependent's
    default locale if it has one."""
    if style_file:
        from ...tools._common import local_path

        try:  # a network path is refused before anything asks about it (WORD_ALLOW_NETWORK_PATHS)
            local_path(style_file)
        except ValueError as exc:
            raise Unavailable(str(exc).rstrip(".")) from exc
        if not os.path.isfile(style_file):
            raise Unavailable(f"There is no style file at '{style_file}'")
        with open(style_file, encoding="utf-8") as fh:
            xml = fh.read()
    elif style_id:
        xml = _repository_style(style_name(style_id))
    else:
        raise Unavailable("the document names no citation style")
    parent = _parent(xml)
    if not parent:
        return xml
    locale = ET.fromstring(xml).get("default-locale")
    base = style_xml(parent)
    if locale and "default-locale" not in base[:500]:
        base = base.replace("<style ", f'<style default-locale="{locale}" ', 1)
    return base


def locale_xml(lang: str) -> str | None:
    """A locale's terms ("en-US", "de-DE"; "de" is taken as itself); None when
    the repository has none of that name."""
    lang = lang.replace("_", "-")
    try:
        return _cached(f"locale-{lang}.xml", LOCALES.format(lang))
    except Unavailable:
        return None


_ENGINE: dict = {}
#: What the last render could not do as Mendeley Cite does, for the tools' answers.
RENDER_NOTES: dict = {}


def _context(version: str = CITEPROC_VERSION):
    """One V8 with that citeproc-js loaded, for the life of the server."""
    if version not in _ENGINE:
        try:
            from py_mini_racer import MiniRacer
        except ImportError as exc:
            raise Unavailable("mini-racer is not installed (pip install mini-racer, or "
                              "ms-word-mcp[mendeley])") from exc
        commonjs = ENGINES[version][2]
        ctx = MiniRacer()
        if commonjs:
            ctx.eval("var module = {exports: {}}; var exports = module.exports;")
        ctx.eval(citeproc_source(version))
        if commonjs:
            ctx.eval("var CSL = module.exports;")
        if version in ENGINE_SETUP:
            ctx.eval(ENGINE_SETUP[version])
        ctx.eval(_RUN)
        _ENGINE[version] = ctx
    return _ENGINE[version]


_RUN = """
function mcpRender(job) {
  job = JSON.parse(job);
  var sys = {
    retrieveLocale: function (lang) { return job.locales[lang] || job.locales["en-US"]; },
    retrieveItem: function (id) { return job.items[id]; }
  };
  var e = new CSL.Engine(sys, job.style, job.lang);
  e.setOutputFormat(job.format);
  var texts = [], pre = [];
  for (var i = 0; i < job.citations.length; i++) {
    var r = e.processCitationCluster(job.citations[i], pre, []);
    pre.push([job.citations[i].citationID, job.citations[i].properties.noteIndex]);
    for (var j = 0; j < r[1].length; j++) texts[r[1][j][0]] = r[1][j][1];
  }
  var b = job.bibliography ? e.makeBibliography() : null;
  var meta = null;
  if (b) meta = {hangingindent: !!b[0].hangingindent, secondFieldAlign: b[0]["second-field-align"] || false,
                 maxoffset: b[0].maxoffset || 0, linespacing: b[0].linespacing || 1, entryspacing: b[0].entryspacing || 1};
  return JSON.stringify({texts: texts, bibliography: b ? b[1].map(function (s) { return s.trim(); }) : null,
                         bibliography_meta: meta});
}
"""


def render(citations: list[dict], style: str, lang: str = "en-US", bibliography: bool = False,
           output: str = "text", notes: list[int] | None = None, abbreviate: bool = True,
           engine: str = CITEPROC_VERSION) -> dict:
    """Each citation's text, in document order, as Mendeley Cite renders it
    (and the bibliography's entries, asked for). `citations` are Mendeley
    citation data (citationID, citationItems with itemData). `notes`: each
    citation's footnote number, in a note style (Mendeley Desktop passes it, so
    that a repeated reference is shortened); `abbreviate`: journals from
    Mendeley Cite's list, as Mendeley Cite does (Mendeley Desktop does not);
    `engine`: the citeproc-js release (ENGINES), Mendeley Cite's unless said."""
    try:
        table = abbreviations() if abbreviate else None
    except Unavailable as exc:
        table = None
        RENDER_NOTES["abbreviations"] = (
            f"Mendeley Cite's list of journal abbreviations could not be had ({exc}): journals are "
            "written with their full names where a style abbreviates them, until Mendeley Cite's "
            "refresh.")
    else:
        RENDER_NOTES.pop("abbreviations", None)
    if notes is not None and len(notes) != len(citations):
        raise ValueError("render: one note number for each citation")
    items, clusters, seen = {}, [], set()
    for n, data in enumerate(citations):
        cid = data.get("citationID") or f"CITATION-{n}"
        if cid in seen:  # a tracked move leaves two of one id; citeproc-js takes each once
            cid = f"{cid}#{n}"
        seen.add(cid)
        cites = []
        for it in data.get("citationItems", []):
            item = {**it.get("itemData", {}), "id": it["id"]}
            items[it["id"]] = abbreviated(item, table) if table is not None else item
            cites.append({k: it[k] for k in CITE_KEYS if k in it})
        clusters.append({"citationID": cid, "properties": {"noteIndex": notes[n] if notes else 0},
                         "citationItems": cites})
    locales = {}
    for code in dict.fromkeys([lang, "en-US"]):
        xml = locale_xml(code)
        if xml:
            locales[code] = xml
    if "en-US" not in locales:
        raise Unavailable("the en-US locale could not be had")
    job = {"style": style, "lang": lang, "items": items, "citations": clusters, "locales": locales,
           "bibliography": bibliography, "format": output}
    try:
        out = json.loads(_context(engine).call("mcpRender", json.dumps(job, ensure_ascii=False)))
    except Unavailable:
        raise
    except Exception as exc:  # noqa: BLE001 - a JavaScript error inside citeproc-js
        raise Unavailable(f"citeproc-js could not render the citations ({exc})") from exc
    return out


def style_info(style_id: str) -> dict:
    """A repository style's own title, citation format and default locale (a
    dependent style's, not its parent's), and the id Mendeley Cite gives it."""
    name = style_name(style_id)
    xml = _repository_style(name)
    root = ET.fromstring(xml)
    info = root.find(f"{CSL_NS}info")
    title = (info.findtext(f"{CSL_NS}title") or name) if info is not None else name
    cat = next((c.get("citation-format") for c in (info.iter(f"{CSL_NS}category") if info is not None else [])
                if c.get("citation-format")), None)
    if cat is None:
        parent = _parent(xml)
        cat = style_info(parent)["format"] if parent else "numeric"
    return {"id": f"https://www.zotero.org/styles/{name}", "title": title, "format": cat,
            "locale": root.get("default-locale") or "en-US"}


# -- journal abbreviations, as Mendeley Cite gives them -----------------------------------------

#: Mendeley Cite's own list of journal abbreviations (its code loads this file and
#: fills container-title-short from it at its refresh: measured).
ABBREVIATIONS = ("https://static.mendeley.com/mendeley-cite-weblet/assets/abbreviations/"
                 "sanitised-abbreviated-journals.json")
_ABBR: dict = {}


def journal_key(title: str) -> str:
    """A journal's name as Mendeley Cite looks it up: lower case, without accents,
    & as "and", @ as "at", other signs gone, whitespace one space (its `wi()`)."""
    import unicodedata

    t = unicodedata.normalize("NFKD", (title or "").lower())
    t = "".join(ch for ch in t if not unicodedata.combining(ch))
    t = t.replace("&", "and").replace("@", "at")
    t = re.sub(r"(?!\s)\W", "", t, flags=re.ASCII)
    return re.sub(r"\s+", " ", t)


def abbreviations() -> dict:
    """The list, fetched once and cached, or Unavailable."""
    if "list" not in _ABBR:
        _ABBR["list"] = json.loads(_cached("abbreviated-journals.json", ABBREVIATIONS))
    return _ABBR["list"]


def abbreviated(item: dict, table: dict) -> dict:
    """The item as Mendeley Cite renders it: its container-title-short is the
    list's abbreviation of its journal, or empty (the add-in sets it either way)."""
    return {**item, "container-title-short": table.get(journal_key(item.get("container-title", "")), "")}
