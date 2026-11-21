"""A .docx with Mendeley's citations in every format, as its programs left them.

Written as XML, the way Mendeley Desktop and Mendeley Cite leave a file
(../FORMATS.md), for the unit tests and the live check. The
references are those of data/sample.bib.
"""

from __future__ import annotations

import json
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr

from ms_word_mcp.extensions import mendeley as M
from ms_word_mcp.extensions.mendeley import formats as fmt

DATA = Path(__file__).parent / "data"
BIB = DATA / "sample.bib"
D_WMO, D_EBI, D_BURN, D_SMITH, D_GONE = (
    "1a2b3c4d-0000-4000-8000-00000000000" + c for c in "12345")
V1_ID = "MENDELEY_CITATION_7c9e6679-7425-40de-944b-e07fc1f90ae7"
BOOKMARK = "Mendeley_Bookmark_AbCdE12345"
STYLE = "http://www.zotero.org/styles/apa"

#: What each paragraph holds, and what word_upgrade_citations does with it.
EXPECTED = [
    ("Mendeley Cite v3", "kept"), ("Mendeley Cite v2", "upgraded"), ("Mendeley Cite v1", "upgraded"),
    ("Mendeley Cite placeholder", "skipped"), ("Mendeley Desktop field (json)", "converted"),
    ("Mendeley Desktop field (ids+json)", "converted"), ("Mendeley Desktop field (ids)", "converted"),
    ("Mendeley Desktop field (ids)", "skipped"), ("Mendeley Desktop field (ids+json)", "converted"),
    ("Mendeley Desktop bookmark (exported) (json)", "converted"),
]


def items() -> dict[str, dict]:
    entries = {e["key"]: e for e in M.parse_bibtex(BIB.read_text(encoding="utf-8"))}
    return {k: M.bib_to_item(e, "ITEM-1") for k, e in entries.items()}


def desktop_json(item: dict, desktop: str, shown: str, **extra) -> str:
    it = {"id": "ITEM-1", "itemData": item,
          "uris": [f"http://www.mendeley.com/documents/?uuid={desktop}"], **extra}
    return json.dumps({"citationItems": [it],
                       "mendeley": {"formattedCitation": f"<sup>{shown}</sup>",
                                    "plainTextFormattedCitation": shown,
                                    "previouslyFormattedCitation": f"<sup>{shown}</sup>"},
                       "properties": {"noteIndex": 0}, "schema": fmt.SCHEMA}, ensure_ascii=False)


def _run(text: str, sup: bool = False) -> str:
    props = '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>' if sup else ""
    return f'<w:r>{props}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def _field(code: str, shown: str, sup: bool = True) -> str:
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r><w:instrText xml:space="preserve">{escape(code)}</w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            + _run(shown, sup) + '<w:r><w:fldChar w:fldCharType="end"/></w:r>')


_ids = iter(range(100, 200))


def _control(tag: str, shown: str) -> str:
    return (f'<w:sdt><w:sdtPr><w:tag w:val={quoteattr(tag)}/><w:id w:val="{next(_ids)}"/>'
            f'</w:sdtPr><w:sdtContent>{_run(shown)}</w:sdtContent></w:sdt>')


def _p(*parts: str) -> str:
    return "<w:p>" + "".join(parts) + "</w:p>"


def build(path: str | Path) -> Path:
    it = items()
    ebi_v3 = M.new_citation([{**it["Ebi2021"], "id": "lib-ebi"}], "[1]")
    mucke = {**M.new_citation([{**it["Mucke2020"], "id": "lib-mucke"}], "[2]")}
    burn = M.new_citation([{**it["Burnstock2006"], "id": "lib-burn"}], "[3]")
    burn["citationID"] = V1_ID
    smith = dict(it["Ebi2021"], title="Smith's exported reference", DOI="10.1000/smith")
    gone_code = f"Mendeley Edited Citation{{{D_GONE}}} Prev{{9}}"
    body = [
        _p(_run("Cite v3"), _control(fmt.encode_v3(ebi_v3), "[1]")),
        _p(_run("Cite v2"), _control(fmt.CITE + json.dumps(mucke, ensure_ascii=False), "[2]")),
        _p(_run("Cite v1"), _control(V1_ID, "[3]")),
        _p(_run("Being made"), _control(fmt.TEMP, "{Formatting Citation}")),
        _p(_run("Desktop json"), _field("ADDIN CSL_CITATION " + desktop_json(it["WMO2026"], D_WMO, "4"), "4")),
        _p(_run("Desktop ids and json"),
           _field(f"ADDIN Mendeley Citation{{{D_EBI}}} CSL_CITATION "
                  + desktop_json(it["Ebi2021"], D_EBI, "1"), "1")),
        _p(_run("Desktop ids only"), _field(f"ADDIN Mendeley Citation{{{D_WMO}}} Prev{{4}}", "4")),
        _p(_run("Desktop ids nowhere"), _field(gone_code, "9, edited")),
        _p(_run("Word 2011"), _field(f" PRINTDATE Mendeley Citation{{{D_BURN}}} CSL_CITATION "
                                     + desktop_json(it["Burnstock2006"], D_BURN, "3, p. 5",
                                                    locator="5", label="page"), "3, p. 5")),
        _p(_run("Exported "), f'<w:bookmarkStart w:id="0" w:name="{BOOKMARK}"/>',
           _run("(Smith, 2021)"), '<w:bookmarkEnd w:id="0"/>'),
        _p(_run("Footnoted"), '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>'
                              '<w:footnoteReference w:id="1"/></w:r>'),
        _p(_field("ADDIN Mendeley Bibliography CSL_BIBLIOGRAPHY ",
                  "1. Ebi KL, et al. Hot weather and heat extremes. Lancet. 2021.", sup=False)),
    ]
    w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    document = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {w}><w:body>'
                + "".join(body) + "<w:sectPr/></w:body></w:document>")
    footnotes = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes {w}>'
                 '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
                 '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
                 '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>'
                 + _field("ADDIN CSL_CITATION " + desktop_json(it["Mucke2020"], D_EBI, "2"), "2", sup=False)
                 + "</w:p></w:footnote></w:footnotes>")
    code = "ADDIN CSL_CITATION " + desktop_json(smith, D_SMITH, "(Smith, 2021)")
    props = [(f"{fmt.DESKTOP_STYLE}_1", STYLE), ("Mendeley Document_1", "True")]
    props += [(f"{BOOKMARK}_{n + 1}", code[i:i + 255]) for n, i in enumerate(range(0, len(code), 255))]
    custom = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties '
              'xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
              'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
              + "".join(f'<property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="{n + 2}" '
                        f'name={quoteattr(k)}><vt:lpwstr>{escape(v)}</vt:lpwstr></property>'
                        for n, (k, v) in enumerate(props)) + "</Properties>")
    saved = json.dumps([{**burn, "citationTag": V1_ID}], ensure_ascii=False)
    we = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><we:webextension '
          'xmlns:we="http://schemas.microsoft.com/office/webextensions/webextension/2010/11" '
          'id="{B58379FF-682A-4B40-BD23-5B7D078C6EF9}"><we:reference id="wa104382081" '
          'version="1.55.1.0" store="en-US" storeType="OMEX"/><we:alternateReferences/><we:properties>'
          f'<we:property name="MENDELEY_CITATIONS" value={quoteattr(saved)}/>'
          '</we:properties><we:bindings/><we:snapshot xmlns:r="http://schemas.openxmlformats.org/'
          'officeDocument/2006/relationships"/></we:webextension>')
    taskpanes = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><wetp:taskpanes '
                 'xmlns:wetp="http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11">'
                 '<wetp:taskpane dockstate="right" visibility="0" width="438" row="1">'
                 '<wetp:webextensionref xmlns:r="http://schemas.openxmlformats.org/officeDocument/'
                 '2006/relationships" r:id="rId1"/></wetp:taskpane></wetp:taskpanes>')
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rels = lambda *r: ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships '  # noqa: E731
                       'xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                       + "".join(f'<Relationship Id="rId{n + 1}" Type="{t}" Target="{g}"/>'
                                 for n, (t, g) in enumerate(r)) + "</Relationships>")
    o = "application/vnd.openxmlformats-officedocument"
    types = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types '
             'xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
             '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
             '<Default Extension="xml" ContentType="application/xml"/>'
             f'<Override PartName="/word/document.xml" ContentType="{o}.wordprocessingml.document.main+xml"/>'
             f'<Override PartName="/word/footnotes.xml" ContentType="{o}.wordprocessingml.footnotes+xml"/>'
             f'<Override PartName="/docProps/custom.xml" ContentType="{o}.custom-properties+xml"/>'
             '<Override PartName="/word/webextensions/taskpanes.xml" ContentType="application/vnd.ms-office.webextensiontaskpanes+xml"/>'
             '<Override PartName="/word/webextensions/webextension1.xml" ContentType="application/vnd.ms-office.webextension+xml"/>'
             "</Types>")
    path = Path(path)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", types)
        z.writestr("_rels/.rels", rels((f"{rel}/officeDocument", "word/document.xml"),
                                       (f"{rel}/custom-properties", "docProps/custom.xml"),
                                       ("http://schemas.microsoft.com/office/2011/relationships/"
                                        "webextensiontaskpanes", "word/webextensions/taskpanes.xml")))
        z.writestr("word/document.xml", document)
        z.writestr("word/_rels/document.xml.rels", rels((f"{rel}/footnotes", "footnotes.xml")))
        z.writestr("word/footnotes.xml", footnotes)
        z.writestr("docProps/custom.xml", custom)
        z.writestr("word/webextensions/taskpanes.xml", taskpanes)
        z.writestr("word/webextensions/_rels/taskpanes.xml.rels",
                   rels(("http://schemas.microsoft.com/office/2011/relationships/webextension",
                         "webextension1.xml")))
        z.writestr("word/webextensions/webextension1.xml", we)
    return path
