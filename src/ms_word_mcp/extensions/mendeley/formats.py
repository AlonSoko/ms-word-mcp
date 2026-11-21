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



# -- writing Mendeley Cite's settings into a saved file -----------------------------------------

_WE_NS = "http://schemas.microsoft.com/office/webextensions/webextension/2010/11"
_TP_NS = "http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11"
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_TASKPANES_REL = "http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes"
_WEBEXT_REL = "http://schemas.microsoft.com/office/2011/relationships/webextension"


def _attr(value: str) -> str:
    from xml.sax.saxutils import quoteattr

    return quoteattr(value)


def _webextension_xml(props: dict[str, str]) -> str:
    import uuid as _uuid

    body = "".join(f"<we:property name={_attr(k)} value={_attr(v)}/>" for k, v in props.items())
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<we:webextension xmlns:we="{_WE_NS}" id="{{{str(_uuid.uuid4()).upper()}}}">'
            f'<we:reference id="{ADD_IN_ID}" version="1.55.1.0" store="en-US" storeType="OMEX"/>'
            f'<we:alternateReferences><we:reference id="{ADD_IN_ID.upper()}" version="1.55.1.0" store="" '
            'storeType="OMEX"/></we:alternateReferences>'
            f"<we:properties>{body}</we:properties><we:bindings/>"
            f'<we:snapshot xmlns:r="{_R_NS}"/></we:webextension>')


def _set_props(xml: str, props: dict[str, str]) -> str:
    """Mendeley Cite's webextension part with these properties set, the rest as it was."""
    for name, value in props.items():
        new = f"<we:property name={_attr(name)} value={_attr(value)}/>"
        pattern = re.compile(r'<we:property name="' + re.escape(name) + r'" value="[^"]*"\s*/>')
        if pattern.search(xml):
            xml = pattern.sub(lambda m: new, xml, count=1)
        elif "</we:properties>" in xml:
            xml = xml.replace("</we:properties>", new + "</we:properties>", 1)
        elif "<we:properties/>" in xml:
            xml = xml.replace("<we:properties/>", f"<we:properties>{new}</we:properties>", 1)
        else:
            raise ValueError("Mendeley Cite's part in this file has no properties element")
    return xml


def set_add_in_settings(path: str, props: dict[str, str]) -> str:
    """Write Mendeley Cite's settings (its document settings, as the add-in keeps
    them) into a saved .docx, adding the add-in's part when the file has none.
    The file is rewritten through a temporary copy. Says what was done."""
    import os
    import shutil
    import tempfile

    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        parts = {n: z.read(n) for n in names}
    mine = None
    for n in names:
        if n.startswith("word/webextensions/webextension") and n.endswith(".xml"):
            ref = ET.fromstring(parts[n]).find(f"{_WE}reference")
            if ref is not None and ref.get("id", "").lower() == ADD_IN_ID:
                mine = n
    if mine:
        parts[mine] = _set_props(parts[mine].decode("utf-8"), props).encode("utf-8")
        done = "changed"
    else:
        n = 1
        while f"word/webextensions/webextension{n}.xml" in parts:
            n += 1
        mine = f"word/webextensions/webextension{n}.xml"
        parts[mine] = _webextension_xml(props).encode("utf-8")
        types = parts["[Content_Types].xml"].decode("utf-8")
        overrides = [(f"/{mine}", "application/vnd.ms-office.webextension+xml")]
        tp, tp_rels = "word/webextensions/taskpanes.xml", "word/webextensions/_rels/taskpanes.xml.rels"
        if tp not in parts:
            parts[tp] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                         f'<wetp:taskpanes xmlns:wetp="{_TP_NS}"></wetp:taskpanes>').encode("utf-8")
            overrides.append((f"/{tp}", "application/vnd.ms-office.webextensiontaskpanes+xml"))
            root = parts["_rels/.rels"].decode("utf-8")
            rid = _free_rid(root)
            parts["_rels/.rels"] = root.replace(
                "</Relationships>", f'<Relationship Id="{rid}" Type="{_TASKPANES_REL}" Target="{tp}"/></Relationships>', 1
            ).encode("utf-8")
        rels = parts.get(tp_rels, f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{_REL_NS}"></Relationships>'.encode("utf-8")).decode("utf-8")
        rid = _free_rid(rels)
        rels = rels.replace("</Relationships>", f'<Relationship Id="{rid}" Type="{_WEBEXT_REL}" Target="{mine.rsplit("/", 1)[1]}"/></Relationships>', 1)
        if "</Relationships>" not in rels:
            rels = rels.replace("<Relationships xmlns=\"" + _REL_NS + "\"/>", f'<Relationships xmlns="{_REL_NS}"><Relationship Id="{rid}" Type="{_WEBEXT_REL}" Target="{mine.rsplit("/", 1)[1]}"/></Relationships>')
        parts[tp_rels] = rels.encode("utf-8")
        panes = parts[tp].decode("utf-8")
        pane = (f'<wetp:taskpane dockstate="right" visibility="0" width="438" row="1">'
                f'<wetp:webextensionref xmlns:r="{_R_NS}" r:id="{rid}"/></wetp:taskpane>')
        panes = panes.replace("</wetp:taskpanes>", pane + "</wetp:taskpanes>", 1) if "</wetp:taskpanes>" in panes \
            else re.sub(r"<wetp:taskpanes([^>]*)/>", lambda m: f"<wetp:taskpanes{m.group(1)}>{pane}</wetp:taskpanes>", panes)
        parts[tp] = panes.encode("utf-8")
        for part, ctype in overrides:
            if f'PartName="{part}"' not in types:
                types = types.replace("</Types>", f'<Override PartName="{part}" ContentType="{ctype}"/></Types>', 1)
        parts["[Content_Types].xml"] = types.encode("utf-8")
        done = "added"
    fd, tmp = tempfile.mkstemp(suffix=".docx", dir=os.path.dirname(path))
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            for n in names + [n for n in parts if n not in names]:
                z.writestr(n, parts[n])
        shutil.copystat(path, tmp)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
    return done


def _free_rid(rels_xml: str) -> str:
    used = set(re.findall(r'Id="(rId\d+)"', rels_xml))
    n = 1
    while f"rId{n}" in used:
        n += 1
    return f"rId{n}"


def style_settings(style_id: str, title: str, fmt_: str, locale: str) -> dict[str, str]:
    """Mendeley Cite's style and language settings, as it writes them (measured)."""
    value = json.dumps({"id": style_id, "title": title, "format": fmt_, "defaultLocale": locale,
                        "isLocaleCodeValid": True}, ensure_ascii=False, separators=(",", ":"))
    return {"MENDELEY_CITATIONS_STYLE": value, "MENDELEY_CITATIONS_LOCALE_CODE": json.dumps(locale)}


# -- custom document properties, as Mendeley Desktop writes them ---------------------------------

_VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
_CUSTOM_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"
_CUSTOM_TYPE = "application/vnd.openxmlformats-officedocument.custom-properties+xml"
_FMTID = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
#: Desktop's MAX_PROPERTY_LENGTH: a longer value is split in parts name_1, name_2...
PROPERTY_PART = 255


def set_custom_property(path: str, name: str, value: str) -> None:
    """Write a property as Mendeley Desktop's subSetProperty() does (name_1,
    name_2... of 255 characters each, the parts after them removed) into a
    saved .docx, adding the custom properties' part when the file has none."""
    import os
    import shutil
    import tempfile
    from xml.sax.saxutils import escape, quoteattr

    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        parts = {n: z.read(n) for n in names}
    wanted = {f"{name}_{i + 1}": value[i * PROPERTY_PART:(i + 1) * PROPERTY_PART]
              for i in range(-(-len(value) // PROPERTY_PART))}
    part = "docProps/custom.xml"
    kept = []
    if part in parts:
        root = ET.fromstring(parts[part])
        for p in root.findall(f"{_CP}property"):
            n = p.get("name", "")
            if re.fullmatch(re.escape(name) + r"_\d+", n):
                continue  # replaced below, or a part past the new value's end
            kept.append(ET.tostring(p, encoding="unicode").replace(f"ns0:", "").replace(
                f'xmlns:ns0="{_CP[1:-1]}" ', "").replace("ns1:", "vt:").replace(f'xmlns:ns1="{_VT_NS}" ', ""))
        pids = [int(p.get("pid", "1")) for p in root.findall(f"{_CP}property")]
    else:
        pids = []
    pid = max(pids + [1]) + 1
    new = []
    for n, v in wanted.items():
        new.append(f'<property fmtid="{_FMTID}" pid="{pid}" name={quoteattr(n)}><vt:lpwstr>{escape(v)}</vt:lpwstr></property>')
        pid += 1
    parts[part] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   f'<Properties xmlns="{_CP[1:-1]}" xmlns:vt="{_VT_NS}">'
                   + "".join(kept + new) + "</Properties>").encode("utf-8")
    if part not in names:
        rels = parts["_rels/.rels"].decode("utf-8")
        parts["_rels/.rels"] = rels.replace(
            "</Relationships>", f'<Relationship Id="{_free_rid(rels)}" Type="{_CUSTOM_REL}" Target="{part}"/></Relationships>',
            1).encode("utf-8")
        types = parts["[Content_Types].xml"].decode("utf-8")
        if f'PartName="/{part}"' not in types:
            types = types.replace("</Types>", f'<Override PartName="/{part}" ContentType="{_CUSTOM_TYPE}"/></Types>', 1)
        parts["[Content_Types].xml"] = types.encode("utf-8")
    fd, tmp = tempfile.mkstemp(suffix=".docx", dir=os.path.dirname(path))
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            for n in names + [n for n in parts if n not in names]:
                z.writestr(n, parts[n])
        shutil.copystat(path, tmp)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
