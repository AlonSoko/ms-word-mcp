"""Mendeley's citation formats, every version (FORMATS.md, beside this module).

Mendeley Cite keeps a citation in a content control, and its tag says the
version: v3 (base64 of JSON), v2 (the JSON itself), v1 (an id; the data is in
the add-in's list, saved in the file), a placeholder. Mendeley Desktop kept it
in a Word field: four forms, the oldest with no JSON, only library UUIDs. Its
"Export as bookmarks" left bookmarks, each field code in a document property.

Pure: no Word. The extension (__init__.py) reads the document and calls these.
"""

from __future__ import annotations

import base64
import json
import re
import uuid
import zipfile
from xml.etree import ElementTree as ET

CITE = "MENDELEY_CITATION_"
V3 = CITE + "v3_"
TEMP = CITE + "TEMP"
BIBLIOGRAPHY = "MENDELEY_BIBLIOGRAPHY"

#: Mendeley Cite's tests, as its own code makes them (`mr()`), in its order.
_V3 = re.compile(V3 + r"(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=|[A-Za-z0-9+/]{4})")
_V2 = re.compile(CITE + r"\{.*\}", re.S)
_UUID = r"[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}"
_V1 = re.compile(CITE + _UUID)

#: The add-in's id in Office's store, in the file's webextension part.
ADD_IN_ID = "wa104382081"

#: What Mendeley Desktop's fields say their JSON is (CitationCluster::cslCitationSchemaUri).
SCHEMA = "https://github.com/citation-style-language/schema/raw/master/csl-citation.json"
#: Mendeley Cite gives a Desktop reference that its library does not map this id:
#: the UUID v5 of the Desktop UUID in this namespace (its `Bm()`).
NAMESPACE = uuid.UUID("937ff03c-b144-4ba6-aaf8-08bb63167c24")
#: A bookmark of "Export as bookmarks"; its field code is the custom property of its name.
BOOKMARK = "Mendeley_Bookmark_"
#: Desktop's style, a custom property split in 255-character parts (_1, _2...).
DESKTOP_STYLE = "Mendeley Citation Style"


class NoData(LookupError):
    """A citation whose references' data is not in the document."""


# -- Mendeley Cite's tags ---------------------------------------------------------------------

def tag_version(tag: str) -> str | None:
    """'v3', 'v2', 'v1', 'placeholder', 'bibliography', or None: not Mendeley's."""
    if _V3.match(tag):
        return "v3"
    if _V2.match(tag):
        return "v2"
    if _V1.match(tag):
        return "v1"
    if tag.startswith(TEMP):
        return "placeholder"
    if tag.startswith(BIBLIOGRAPHY):
        return "bibliography"
    return None


def decode_v3(tag: str) -> dict:
    body = tag[len(V3):]
    return json.loads(base64.b64decode(body + "=" * (-len(body) % 4)))


def encode_v3(data: dict) -> str:
    """As Mendeley Cite writes it: compact JSON, its characters as they are,
    standard base64 (measured: it gives back every tag of a thesis exactly)."""
    raw = json.dumps(data, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    return V3 + base64.b64encode(raw).decode("ascii")


def decode(tag: str, saved: list[dict] | None) -> dict:
    """A citation's data, whatever its version; `saved` is the add-in's list
    from the file, which only a v1 tag needs. NoData when it is not there."""
    version = tag_version(tag)
    if version == "v3":
        data = decode_v3(tag)
    elif version == "v2":
        data = json.loads(tag[len(CITE):])
    elif version == "v1":
        if saved is None:
            raise NoData("its data is in Mendeley Cite's list in the saved file, which could not be read")
        data = next((c for c in saved if c.get("citationID") == tag), None)
        if data is None:
            raise NoData("Mendeley Cite's list in the saved file has no citation of this id")
    elif version == "placeholder":
        raise NoData("a placeholder: Mendeley Cite had not finished making this citation")
    else:
        raise NoData("not a Mendeley citation")
    return {k: v for k, v in data.items() if k != "citationTag"}


# -- Mendeley Desktop's fields ----------------------------------------------------------------

_LEAD = re.compile(r"^[\s\x15]*(?:(?:ADDIN|PRINTDATE|Ref)\s+)*")
_PREV = re.compile(r"\s*Prev\{(.*)\}", re.S)
_IDS = re.compile(r"\{?(" + _UUID + r")\}?")


def desktop_id(item: dict) -> str:
    """The Desktop library UUID of a cited item, from its `uris`."""
    for u in item.get("uris") or []:
        if "uuid=" in u:
            return u.split("uuid=", 1)[1]
    return ""


def parse_field(code: str) -> dict | None:
    """What a Mendeley Desktop field holds, or None: not one of its fields.

    {"kind": "bibliography"} or {"kind": "citation", "form", "edited",
    "desktop_ids", "previous", "data"}: `form` is "json" (ADDIN CSL_CITATION
    {...}), "ids+json" (Mendeley Citation{...} CSL_CITATION {...}) or "ids"
    (Mendeley Citation{...} Prev{...}, no JSON: no data of its references).
    """
    if "Mendeley Bibliography" in code or ("CSL_BIBLIOGRAPHY" in code and "CSL_CITATION" not in code):
        return {"kind": "bibliography"}
    body = _LEAD.sub("", code, count=1)
    at = body.find("CSL_CITATION")
    head = (body if at < 0 else body[:at]).strip()
    edited = head.startswith("Mendeley Edited Citation")
    if edited:
        head = head[len("Mendeley Edited Citation"):]
    elif head.startswith("Mendeley Citation"):
        head = head[len("Mendeley Citation"):]
    elif at != 0 or not head == "":
        return None
    previous = None
    prev = _PREV.search(head)
    if prev:
        previous, head = prev.group(1), head[:prev.start()]
    ids = _IDS.findall(head)
    data = None
    if at >= 0:
        try:
            data, _ = json.JSONDecoder().raw_decode(body[at + len("CSL_CITATION"):].lstrip())
        except json.JSONDecodeError as exc:
            raise ValueError(f"A Mendeley Desktop field's JSON cannot be read: {exc}") from exc
        if not isinstance(data, dict) or not isinstance(data.get("citationItems"), list):
            raise ValueError("A Mendeley Desktop field's JSON has no citationItems.")
        if not ids:
            ids = [desktop_id(i) for i in data["citationItems"]]
    elif not ids:
        return None
    form = "json" if data is not None and at == 0 else "ids+json" if data is not None else "ids"
    return {"kind": "citation", "form": form, "edited": edited, "desktop_ids": ids,
            "previous": previous, "data": data}


def converted_id(desktop: str) -> str:
    """The id Mendeley Cite gives a Desktop reference its library does not map."""
    return str(uuid.uuid5(NAMESPACE, desktop))


_EXTRAS = ("prefix", "suffix", "locator", "label", "suppress-author", "author-only")


def to_v3(field: dict, shown: str, id_for, known: dict[str, dict], citation_id: str) -> dict:
    """The Mendeley Cite citation for a Desktop field, as the add-in converts
    one (`Wm()`/`Bm()`): `id_for(desktop_id, item_data)` gives each reference's
    id. A field with no JSON takes its references' data from `known` (Desktop
    UUID: CSL item, from the document's other fields), or raises NoData."""
    data = field["data"]
    if data is None:
        missing = [d for d in field["desktop_ids"] if d not in known]
        if missing:
            raise NoData("an old Mendeley Desktop citation that keeps only library ids, and no "
                         "other citation in the document has their data: " + ", ".join(missing))
        raw = [{"itemData": known[d], "uris": [f"http://www.mendeley.com/documents/?uuid={d}"]}
               for d in field["desktop_ids"]]
        mendeley = {"plainTextFormattedCitation": field["previous"] or shown}
        if field["edited"]:
            mendeley["manualFormatting"] = shown
        properties = {"noteIndex": 0}
    else:
        raw = data["citationItems"]
        mendeley = data.get("mendeley") or {"plainTextFormattedCitation": ""}
        properties = data.get("properties")
    items = []
    for it in raw:
        legacy = desktop_id(it)
        new_id = id_for(legacy, it.get("itemData") or {})
        entry = {"id": new_id, "itemData": {**(it.get("itemData") or {}), "id": new_id}}
        entry.update({k: it[k] for k in _EXTRAS if k in it})
        if "uris" in it:
            entry["uris"] = it["uris"]
        entry.update(isTemporary=False, legacyDesktopId=legacy)
        items.append(entry)
    out = {"citationID": citation_id, "citationItems": items}
    if properties is not None:
        out["properties"] = properties
    manual = mendeley.get("manualFormatting")
    override = {"isManuallyOverridden": bool(manual), "manualOverrideText": manual or ""}
    if "plainTextFormattedCitation" in mendeley:
        override = {"citeprocText": mendeley["plainTextFormattedCitation"], **override}
    out["isEdited"] = any(bool(it.get(k)) for it in raw for k in _EXTRAS)
    out["manualOverride"] = override
    return out


# -- what the saved file keeps ----------------------------------------------------------------

_WE = "{http://schemas.microsoft.com/office/webextensions/webextension/2010/11}"
_CP = "{http://schemas.openxmlformats.org/officeDocument/2006/custom-properties}"


def saved_settings(path: str) -> dict:
    """{"add_in": Mendeley Cite's settings by name, "custom": the custom
    document properties}, from a saved .docx. Word's scripting reaches
    neither the add-in's settings nor, on the Mac, the custom properties."""
    add_in: dict[str, str] = {}
    custom: dict[str, str] = {}
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if name.startswith("word/webextensions/webextension") and name.endswith(".xml"):
                root = ET.fromstring(z.read(name))
                ref = root.find(f"{_WE}reference")
                if ref is None or ref.get("id", "").lower() != ADD_IN_ID:
                    continue
                for p in root.iter(f"{_WE}property"):
                    add_in[p.get("name", "")] = p.get("value", "")
            elif name == "docProps/custom.xml":
                for p in ET.fromstring(z.read(name)).iter(f"{_CP}property"):
                    value = next(iter(p), None)
                    custom[p.get("name", "")] = (value.text or "") if value is not None else ""
    return {"add_in": add_in, "custom": custom}


def joined(custom: dict[str, str], name: str) -> str | None:
    """A property Mendeley Desktop split in parts name_1, name_2...; None if there is none."""
    parts, n = [], 1
    while f"{name}_{n}" in custom:
        parts.append(custom[f"{name}_{n}"])
        n += 1
    return "".join(parts) if parts else None


def saved_citations(settings: dict) -> list[dict] | None:
    """Mendeley Cite's list of the document's citations (v1 tags need it)."""
    raw = settings["add_in"].get("MENDELEY_CITATIONS")
    if not raw:
        return None
    value = json.loads(raw)
    return json.loads(value) if isinstance(value, str) else value


def style(settings: dict) -> dict | None:
    """The document's citation style: Mendeley Cite's, else Mendeley Desktop's."""
    raw = settings["add_in"].get("MENDELEY_CITATIONS_STYLE")
    if raw:
        value = json.loads(raw)
        value = json.loads(value) if isinstance(value, str) else value
        out = {"source": "Mendeley Cite", **value}
        code = settings["add_in"].get("MENDELEY_CITATIONS_LOCALE_CODE")
        if code:
            code = json.loads(code)
            out["locale"] = json.loads(code) if isinstance(code, str) and code.startswith('"') else code
        return out
    desktop = joined(settings["custom"], DESKTOP_STYLE)
    if desktop:
        return {"source": "Mendeley Desktop", "id": desktop}
    return None


# -- the document's citation style ------------------------------------------------------------

#: How numbers read when nothing says otherwise (Mendeley Cite's numeric styles mostly).
NUMERIC = {"format": "numeric", "open": "[", "close": "]", "separator": ","}

_NUMBERS = re.compile(r"^\s*([\[(]?)\s*(\d+(?:\s*[,;–-]\s*\d+)*)\s*([\])]?)\s*$")
_AUTHOR_YEAR = re.compile(r"\([^()]*\D(1[5-9]|20)\d{2}[a-z]?\b[^()]*\)")


def infer_style(texts: list[str]) -> dict | None:
    """The style the citations' own text shows, by most of them: numeric
    with its brackets and separator ([7,8], (7, 8), 7,8), or author-date
    ((Smith, 2021)). None when they show neither."""
    numeric: dict[tuple, int] = {}
    author_date = 0
    for t in texts:
        m = _NUMBERS.match(t or "")
        if m and (m.group(1) or m.group(3) or m.group(2)):
            sep = re.search(r"\d(\s*[,;]\s*)\d", m.group(2))
            form = (m.group(1), m.group(3), sep.group(1) if sep else None)
            numeric[form] = numeric.get(form, 0) + 1
        elif _AUTHOR_YEAR.search(t or ""):
            author_date += 1
    total = sum(numeric.values())
    if not total and not author_date:
        return None
    if author_date > total:
        return {"format": "author-date"}
    seps = {}
    for (o, c, sep), n in numeric.items():
        if sep is not None:
            seps[sep] = seps.get(sep, 0) + n
    brackets: dict[tuple, int] = {}
    for (o, c, _), n in numeric.items():
        brackets[(o, c)] = brackets.get((o, c), 0) + n
    o, c = max(brackets, key=brackets.get)
    return {"format": "numeric", "open": o, "close": c,
            "separator": max(seps, key=seps.get) if seps else ","}


def document_style(settings: dict | None, texts: list[str]) -> dict:
    """The document's citation style: what the saved file names (Mendeley
    Cite's style, else Mendeley Desktop's), with the form its numbers take
    read from the citations' text; or, without a file, what the text shows.
    A file older than the document (`settings["note"]`: unsaved changes) that
    the text contradicts gives way to the text: the style was changed since."""
    named = style(settings) if settings else None
    seen = infer_style(texts)
    out: dict = {}
    if named and seen and settings.get("note") and named.get("format") and seen["format"] != named["format"]:
        out = {"format": seen["format"], "format_from": "the citations' text",
               "source": "the citations' text",
               "saved_style": named.get("title") or named.get("id"),
               "why": (f"The saved file names {named.get('title') or named.get('id')} "
                       f"({named['format']}), but the document has unsaved changes and its "
                       f"citations read as {seen['format']}: the style was changed since. Save "
                       "the document to read its new style's name.")}
        if seen["format"] == "numeric":
            out.update({k: seen[k] for k in ("open", "close", "separator")})
        return out
    if named:
        out["source"] = named["source"]
        out.update({k: named[k] for k in ("title", "id", "locale") if named.get(k)})
        if named.get("format"):
            out["format"] = named["format"]
    if "format" not in out:
        out["format"] = seen["format"] if seen else "numeric"
        out["format_from"] = "the citations' text" if seen else "nothing: numeric assumed"
    if out["format"] == "numeric":
        form = seen if seen and seen["format"] == "numeric" else NUMERIC
        out.update({k: form[k] for k in ("open", "close", "separator")})
    if seen and seen["format"] != out["format"]:
        out["mismatch"] = (f"The citations read as {seen['format']}, but the style is "
                           f"{out['format']}: Mendeley Cite's refresh will rewrite them.")
    if not named:
        out["source"] = "the citations' text" if seen else "none found"
    return out

