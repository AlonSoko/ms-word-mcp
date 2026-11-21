# Mendeley's citation formats in Word documents

What the `mendeley` extension has to read. Found 2026-11-21 in:

- Mendeley Cite (the current Word add-in): its JavaScript, as Word for Mac
  caches it (`mr()`: how a content control's tag is parsed; `LE`: the upgrade
  of old tags; `Wm()`/`Bm()`: the conversion of Mendeley Desktop's fields).
- Mendeley Desktop 1.19.8, the last release (desktop-download.mendeley.com):
  the VBA of its Word plugins (`Mendeley-1.19.8.dotm` for Windows,
  `Mendeley-word2016-1.19.8.dotm` and `Mendeley-word2011-1.19.8.dot` for the
  Mac), and the native app's field parser, `CitationCluster::CitationCluster`
  and `CitationCluster::initFromJson` (src/citationFormat/CitationCluster.cpp),
  decompiled. The macros only place and find fields; the field code itself,
  JSON included, comes from the app.
- Mendeley Reference Manager 2.152 (Electron) has no document code at all.

## Mendeley Cite: content controls

A citation is a rich-text content control; its tag says the version.

| Tag | Version | The citation's data |
|---|---|---|
| `MENDELEY_CITATION_v3_` + base64 | v3 (current) | base64 of UTF-8 JSON, in the tag |
| `MENDELEY_CITATION_{...}` | v2 | the JSON itself, in the tag |
| `MENDELEY_CITATION_` + UUID (8-4-4-4-12 hex) | v1 | not in the tag: the entry with that `citationID` in the add-in's list (`MENDELEY_CITATIONS`, its settings in the file) |
| `MENDELEY_CITATION_TEMP` | placeholder | none: a citation being made |
| `MENDELEY_BIBLIOGRAPHY` | the bibliography | none |

The JSON is the same in all three: `citationID` (`MENDELEY_CITATION_` + UUID),
`properties.noteIndex`, `isEdited`, `manualOverride` {`isManuallyOverridden`,
`citeprocText`, `manualOverrideText`}, `citationItems` [{`id`, `itemData`
(CSL-JSON), `isTemporary`, and optionally `locator`, `label`, `prefix`,
`suffix`, `suppress-author`, `author-only`}].

The add-in rewrites v1 and v2 tags, and tags missing, as v3 (`LE`). Its
settings in the file, besides the list: `MENDELEY_CITATIONS_STYLE` (the CSL
style), `MENDELEY_CITATIONS_LOCALE_CODE`, `MENDELEY_BIBLIOGRAPHY_IS_DIRTY`,
`MENDELEY_BIBLIOGRAPHY_LAST_MODIFIED`. It refuses footnote styles ("Mendeley
Cite does not currently support the use of footnote citation styles").

## Mendeley Desktop: Word fields

A citation is a field whose code, after an optional leading `ADDIN `,
`PRINTDATE ` (Word 2011 for Mac, which had no ADDIN fields) or `Ref `, is one
of these, oldest first:

| Field code | Era |
|---|---|
| `Mendeley Citation{uuid1};{uuid2} Prev{text}` | the first: library document UUIDs only, `Prev{}` the text last shown |
| `Mendeley Edited Citation{uuid...} Prev{text}` | the same, its text edited by hand (kept as manual formatting) |
| `ADDIN Mendeley Citation{uuid...} CSL_CITATION {json}` | a first-era citation once refreshed: the UUID list kept, JSON added |
| `ADDIN CSL_CITATION {json}` | the last (1.x until 2022) |

`{uuid}` is a Mendeley Desktop library document UUID, in braces, separated by
`;`. A UUID not in the library becomes a placeholder document.

The JSON (CSL citation schema): `schema` =
`https://github.com/citation-style-language/schema/raw/master/csl-citation.json`
(another value: "The version of the CSL citation schema in this document is
not supported"), `properties.noteIndex`, `citationItems` [{`id` (`ITEM-1`...),
`uris` [`http://www.mendeley.com/documents/?uuid=<uuid>`], `itemData`,
`locator`, `label`, `prefix`, `suffix`, `suppress-author`}], and
`mendeley` {`formattedCitation`, `plainTextFormattedCitation`,
`previouslyFormattedCitation`, and `manualFormatting` when edited by hand}.
Some documents also carry `citationID`.

The bibliography is a field `ADDIN Mendeley Bibliography CSL_BIBLIOGRAPHY`
(on Word 2011 for Mac, ` PRINTDATE Mendeley Bibliography ... CSL_BIBLIOGRAPHY`).
In a footnote style, the citation fields are inside footnotes: Desktop's
refresh moves each citation of the text into a footnote of its own
(`ConvertIntextToFootnote`), and passes each its footnote's number
(`getFootnoteNumber`: the note's index plus the notes' starting number, less
one), which the JSON keeps as `properties.noteIndex`. The plugin works only on a
document whose custom property `Mendeley Document_1` is `True`, and refuses
(as "wrongly placed in index area") any field whose code does not begin with
`ADDIN` at its first character. It renders with its own copy of the style
(`citationStyles-1.0`), stamped `<updated>` with the date of the CSL
repository commit it came from.

Custom document properties, each value split into 255-character parts named
`<name>_1`, `<name>_2`, ...: `Mendeley Citation Style` (the CSL style URL),
`Mendeley Recent Style Id` / `Name` (the style menu), `Mendeley Document`,
`Mendeley User Name`, `Mendeley Unique User Id`.

"Export as bookmarks" (for LibreOffice) left a Word copy whose citations are
bookmarks `Mendeley_Bookmark_<10 characters>`, each field code kept in the
custom property of that name (split as above).

Mendeley Cite converts these fields: each reference's new id is the library's
id for that Desktop UUID (`client_data.desktop_id`), or else the UUID v5 of the
Desktop UUID in the namespace `937ff03c-b144-4ba6-aaf8-08bb63167c24`; the
document's style is read from `Mendeley Citation Style_1`.
