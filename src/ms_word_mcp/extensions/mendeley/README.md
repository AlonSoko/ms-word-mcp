# The `mendeley` extension: Mendeley Cite

Turned on with `WORD_EXTENSIONS=mendeley` ([docs/EXTENSIONS.md](../../../../docs/EXTENSIONS.md)).


For [Mendeley Cite](https://www.mendeley.com/reference-management/mendeley-cite),
the Word add-in of Mendeley Reference Manager.

| Tool | What it does |
|---|---|
| `word_list_citations` | The document's Mendeley citations in order: each one's paragraph, the text it shows (`[7,8]`), and the references it cites (id, first author and year, title, journal, DOI, PMID). Says whether there is a Mendeley bibliography, and gives `after_refresh` for a citation the add-in would number otherwise, such as a box someone typed into. |
| `word_find_references` | Searches the references cited in the document, and those of a BibTeX file exported from Mendeley Reference Manager (`bib_file`), by title words, author, year, DOI or PMID. |
| `word_insert_citation` | Inserts a citation of one or more references, by id, DOI, PMID or BibTeX key, right after or before a text of a paragraph or at its start or end; with `details`, a reference's locator, prefix, suffix, and author display. |
| `word_set_citation` | Changes a citation in place: adds references, takes some out, and sets a reference's locator (`[7, p. 5]`), its label (page, chapter, figure...), a prefix (`see`), a suffix, or shows it without its authors or with only them; or gives it a text of its own (`own_text`, Mendeley Cite's manual override; `""` takes it off). |
| `word_delete_citation` | Deletes a citation, its text with it; says which references are no longer cited (they leave the bibliography at the next refresh), and renumbers the rest with `renumber`. |
| `word_insert_bibliography` | Inserts Mendeley Cite's bibliography in a paragraph of its own after a given one (a References heading), for the add-in to fill at its refresh. A document keeps one. |
| `word_refresh_citations` | Does what Mendeley Cite's refresh (↻) does, without it: renders every citation in the document's style, renumbered and formatted, and writes the bibliography's entries, formatted and indented as the add-in writes them. A text of its own is kept. |
| `word_set_citation_style` | Changes the document's citation style (and its language) as Mendeley Cite's Change citation style does: everything rendered in it, and the style written into Mendeley Cite's settings in the file (the document is saved, closed and opened again for that). |
| `word_protect_citations` | Locks every citation's text, so typing into one is refused, or unlocks them. The bibliography is never locked. |
| `word_upgrade_citations` | Turns citations in Mendeley's older formats into Mendeley Cite's own (v3), as Mendeley Cite would: its v1 and v2 citations, and Mendeley Desktop's fields (every version), exported bookmarks and bibliography. |

How a citation is made:

- **In Mendeley's own format.** Mendeley Cite keeps each citation in a content
  control tagged `MENDELEY_CITATION_v3_` and the base64 of a compact JSON: the
  citation's id, the text it rendered, and each reference as its library id
  and CSL-JSON data. The extension writes exactly that, so the add-in takes
  the citation as one of its own.
- **A reference already cited** is cited again with the same id and data, so
  it stays one entry of the bibliography.
- **A new reference** comes from `bib_file`, a BibTeX export of the Mendeley
  library. Its library id is looked up, by DOI, PMID or title, in Mendeley
  Reference Manager's own database on this computer
  (`~/Library/Application Support/Mendeley Reference Manager/mrm/databases/`
  on the Mac, `%APPDATA%\Mendeley Reference Manager\mrm\databases\` on
  Windows), read only. Not found there, it is cited from the document's own
  copy of its data, as Mendeley Cite cites a reference that is not in the
  signed-in library.
- **Numbers.** The new citation shows the number Mendeley Cite will give it:
  references are numbered where they are first cited, three or more in a row
  as a range (`[21–25]`). The others keep theirs until the add-in's refresh
  (↻ in its pane), which renumbers them all and rebuilds the bibliography;
  `renumber: true` gives them their new numbers at once.

Two things to know about a document others have edited:

- Mendeley's refresh rewrites the text of every citation box. Words someone
  typed inside a box (`[136 a note]`) are lost then; `word_list_citations`
  shows such boxes by their `after_refresh`, so the words can be moved out
  first.
- A sentence moved with tracked changes on leaves its citation twice, as a
  deleted and an inserted copy of the same citation; accepting or rejecting
  the change leaves one.

## A citation changed in place

`word_set_citation` keeps the citation's place and id. Its references carry
`locator`, `label`, `prefix`, `suffix`, `suppress-author` and `author-only`
as Mendeley Cite writes them, in its order, and `isEdited` is set as it sets
it (when any of them is there). In a numeric style the citation shows its
numbers, and the add-in's refresh adds the locator and the rest in the
style's form: since that text cannot be predicted, such a citation gets no
`after_refresh`. A change that would leave a citation with no reference is
refused (delete the citation instead), as is a citation in an older format
(upgrade it first). With `renumber`, the other citations take their new
numbers too, from the end of the document back.

## Rendering, formatting and the bibliography

Citations and the bibliography are rendered by citeproc-js 1.4.61, the
release Mendeley Cite bundles, in an embedded V8 (mini-racer; the package's
`mendeley` extra). citeproc-js is fetched from its release tag on first use,
checked against a pinned SHA-256 and cached (it is CPAL/AGPL, so it is not
shipped); so are the style a document names (a dependent style brings its
parent) and its locale. `style` names another style, `style_file` takes a
CSL file for a computer offline, and WORD_MENDELEY_STYLE is the style of a
document that names none yet. A call that cannot render says why and changes
nothing.

What the style formats (italics, bold, superscript, small caps) is written
formatted, in citations and in the bibliography. The bibliography's entries
are paragraphs in its box, with the add-in's indents: 24 pt hanging, or a
number set in a 32 pt margin with a tab after it. On a thesis of 143
references, and on an APA bibliography, the tool's refresh writes what the
add-in's wrote, text, italics and tabs, entry for entry.

Journal abbreviations are Mendeley Cite's own: at its refresh it sets each
reference's `container-title-short` from its list of 37,841 journals
(static.mendeley.com/mendeley-cite-weblet/assets/abbreviations/sanitised-abbreviated-journals.json),
looking a journal up by its name in lower case, without accents or signs
("british journal of pharmacology" → "Br. J. Pharmacol."), and empty when it
is not there (measured, in its code and in its output). The tool fetches the
same list on first use, caches it, and renders with it the same way; without
it (offline, nothing cached), it says so.

## A citation's own text

`own_text` is Mendeley Cite's manual override: the citation shows that text,
and keeps what the style gives in `citeprocText`. A citation with its own
text is never renumbered (`own_text: true` in the listing); taking it off
(`own_text: ""`) brings the style's text back, renumbered.

## Protecting citations, and changing the style

`word_protect_citations` locks each citation's text (Word's LockContents):
typing into one is refused ("the selection is locked"), as a reviewer's note
inside a citation would be. These tools unlock a citation around what they
change in it, formatting included (Word ignores formatting inside locked
text without a word). Mendeley Cite's refresh updates protected citations,
and unlocks those it updates, so protection is for a document being edited,
and is applied again after a refresh. The bibliography is never locked:
locked, it makes Mendeley Cite's refresh fail ("failed to sync"); the tool
unlocks one it finds locked.

`word_set_citation_style` writes the style where Mendeley Cite keeps it, its
settings in the file (`MENDELEY_CITATIONS_STYLE`, `MENDELEY_CITATIONS_LOCALE_CODE`),
adding the add-in's part to a file that has none; Word's scripting does not
reach them, so the document is saved, closed, written and opened again. A
style is named as the CSL repository names it ("nlm-citation-sequence" for
Mendeley Cite's "NLM/Vancouver: Citing Medicine 2nd edition
(citation-sequence)").

## The library on this computer

A new reference's id comes from Mendeley Reference Manager's database on this
computer, read only, in the format this version knows (its search index,
`documents_fts_content`, columns `c0` id, `c1` title, `c8` DOI and PMID; ids
are UUIDs). A database in another format, as a newer Mendeley may write, is
said to be, with what differs, and the reference is cited from its own data;
so is a computer without the library.

## The document's citation style

`word_list_citations` gives the document's style (`style`): the one Mendeley
Cite keeps in the saved file (its title, id and format: numeric,
author-date, note), else Mendeley Desktop's (`Mendeley Citation Style`, a
style URL), else what the citations' own text shows. A numeric style's
numbers are read from the text too: their brackets and separator (`[7,8]`,
`(7, 8)`, `7,8`), and new and renumbered citations are written that way.

In any other style, Mendeley Cite writes each citation's text itself, so
nothing is predicted: no `after_refresh`, no renumbering, and a new citation
shows its authors and years (`(Ebi et al., 2021)`) until Mendeley Cite's
refresh writes it in the style. A file read while the document has unsaved
changes is said to be (`style_note`); a style the text does not match is
too (`mismatch`).

## Older formats

`word_list_citations` reads every format Mendeley has written (FORMATS.md):
Mendeley Cite's v3, v2 and v1 tags and its placeholders, and Mendeley
Desktop's Word fields, from its first form (library UUIDs only) to its
last (`ADDIN CSL_CITATION {...}`), Word 2011's `PRINTDATE` fields, and the
bookmarks its "Export as bookmarks" left. Each older citation says its
`format`; one whose references cannot be read says why (`problem`).

`word_upgrade_citations` rewrites them in v3, as Mendeley Cite does:

- v1 and v2 tags are rewritten in place. A v1 tag's data comes from
  Mendeley Cite's list in the saved file.
- A Desktop field becomes a content control around its text, which keeps
  its formatting (a superscript number stays one) until Mendeley Cite's
  refresh renders it. Its references get the id the document already
  cites them by, else their id in the Mendeley library on this computer,
  else the id Mendeley Cite itself gives (UUID v5 of the Desktop id).
- Desktop's oldest citations keep only library UUIDs; their data is taken
  from another citation of the same reference in the document. Where
  there is none, the citation is left and named.
- Citations in footnotes (a footnote style) are left, and said to be there:
  Mendeley Cite refuses to update a document while any are there, not
  only those citations (measured: "Unable to update document ... citations
  in your footnotes"). `footnote_citations: "to_text"` turns them into
  plain text, as Mendeley Cite asks.
- Mendeley Cite looks for older citations when it loads a document: after
  an upgrade, reopen the document before its refresh.
- Desktop's style for the document (`Mendeley Citation Style`) is
  reported, to be chosen in Mendeley Cite.

## Layout

| Path | What |
|---|---|
| `__init__.py` | the extension: its tools, on both platforms |
| `formats.py` | Mendeley's formats, read and written; no Word |
| `FORMATS.md` | every format, and where it was found |
| `tests/` | its unit tests, the fixture document of every format, a sample BibTeX file |
| `tests/live.py` | its live steps, run by `scripts/live_check.py` |

## Measured

Measured 2026-11-21 on Word for Mac 16.114 with Mendeley Cite 1.55, on a thesis
of 108 citations; `tests/live.py` repeats the extension's part on both platforms.

| What | Answer |
|---|---|
| A citation | A rich-text content control tagged `MENDELEY_CITATION_v3_` + standard base64 of compact JSON (`citationID`, `properties`, `isEdited`, `manualOverride.citeprocText`, `citationItems[id, itemData, isTemporary]`); re-encoding a decoded tag gives it back exactly |
| The bibliography | A content control tagged `MENDELEY_BIBLIOGRAPHY`, nothing in its tag |
| The add-in's own list | In its settings in the file (`MENDELEY_CITATIONS`, the style, the bibliography's state); Word's scripting cannot reach it on either platform |
| A control written in that format by another program, then the add-in's refresh | Taken as a citation: every citation renumbered by first appearance and the bibliography rebuilt from the controls (144 entries, the new reference formatted in the document's style) |
| A citation's reference id | Its library document id: the same references imported into another library have other ids |
| Numbers | First appearance; `[7,8]`, three or more in a row as `[21–25]` |
| A note typed inside a citation box, then the refresh | The box's text is rewritten: the note is gone |
| A document word_upgrade_citations converted (Mendeley Cite v1/v2, Desktop fields of every form, an exported bookmark, a bibliography), then the refresh | Taken as its own: every citation renumbered, a reference cited both ways one entry, the bibliography rebuilt; a leftover placeholder removed; an unconverted Desktop field left alone |
| Citations changed by word_set_citation (a reference added and one taken out, a page and a prefix, a chapter, authors suppressed), then the refresh, in Biomedicine & Pharmacotherapy | Taken as its own, every field kept; shown `[1]`, `[see 2]`, `[3]`, `[4]`: that style's in-text form is the number alone (its CSL parent, elsevier-with-titles, has no locator in it), while a prefix is always printed |
| The same, after switching the style to APA 7th edition | `(Burnstock, 2006)`, `(see Mücke & Litvinovitch, 2020, p. 5)`, `(Ebi et al., 2021, Chapter 3)`, `(2026)` |
| A citation deleted by word_delete_citation, another given its own text, a bibliography inserted by word_insert_bibliography, then the refresh | The text of its own kept (`[Mücke, own text]`); the others renumbered; the bibliography filled in the style, without the deleted citation's reference, still numbering the one with its own text by where it is first cited |
| Word for Windows with Mendeley Cite 1.55.1.0: citations inserted, changed (a reference added, a page and a prefix, a text of its own), one deleted, a PubMed reference in no library, a bibliography inserted, all through COM, then the refresh (in APA, the account's style) | Taken as its own: `(Burnstock, 2006; Mücke & Litvinovitch, 2020)`, `(see Burnstock, 2006, p. 12)`, the own text kept, `(Bachellier et al., 2025)`; the bibliography of those four, without the deleted citation's reference; the tool's rendering on Windows predicts every text |
| Mendeley Reference Manager's database on Windows | The same format as on the Mac, and the same library ids for the same account |
| A PubMed lookup on Windows without the root certificate of api.ncbi.nlm.nih.gov's chain in the machine's stores (GoDaddy TLS Root CA - R1, taken out for the test) | Python's own check fails ("unable to get issuer certificate"); through truststore, which has Windows verify the chain, the lookup works |
| The same root, a Windows request having been made to that host since | Not put back in the store by that request: only truststore's way works until it is |
| Citations and a bibliography written by the tool in Nature's style (superscript citations, italic journals, bold volumes), then the add-in's refresh in Nature | Citations and formatting unchanged; the journal names abbreviated where the tool's data had none, the add-in having filled `container-title-short` (from the library, and for a PubMed reference in no library too: "Psychiatry Res."); rendered again from that data, the tool predicts no change |
| A document whose style word_set_citation_style set (NLM/Vancouver), its citations protected | The add-in's Citation Settings name that style; typing into a protected citation is refused; its refresh renumbers them and unlocks those it updates |
| The same with the bibliography locked | The refresh fails ("failed to sync"), the bibliography left as it was |
| A style changed in the pane, the document not saved since | The file still names the old style; the citations' text shows the new one |
| A Desktop citation left in a footnote | The whole document refused ("citations in your footnotes"), until the document is reopened without it |
| Two references cited from the online library (full data: volume, PMID), one of them cited before in another document whose data lacked its volume, then the add-in's refresh | Citations kept (same ids); the bibliography printed from the add-in's own cache (`citeprocReferences`, in its IndexedDB): the earlier document's data, without the volume. Its code takes a citation's data into that cache only for a reference not yet there, and replaces an entry from the library only when the reference has changed since its last sync (`modified_since`); its copy of the library itself had the volume |

## The online library and groups

`word_mendeley_sign_in` signs in to Mendeley (OAuth 2, in the browser), so that
`word_find_references`, `word_insert_citation` and `word_set_citation` look
references up in the library online with `library: true`, or in a group's
library with `group` (its name or id, from `word_list_mendeley_groups`), by id,
DOI, PMID or title.

It is opt-in: it needs a Mendeley app of your own, since ms-word-mcp has none
built in. Register one at https://dev.mendeley.com/myapps.html with the
redirect URL `http://localhost:8642/mendeley/callback`, and give its id
(`WORD_MENDELEY_CLIENT_ID`, or `client_id` in
`~/.config/ms-word-mcp/mendeley-app.json`). Without one, the sign-in says so and
how; everything else here (the library on this computer, BibTeX files, DOI and
PubMed lookups, the document's own citations) needs no app. With an id alone, the sign-in is OAuth 2's implicit flow: no secret, a token
for an hour, then `word_mendeley_sign_in` again (measured: Mendeley issues it,
and it reads the library and groups). With the app's secret too
(`WORD_MENDELEY_CLIENT_SECRET`, or `client_secret` in that file), it is the
authorization code flow, whose refresh token keeps it signed in. The token is
kept in `~/.config/ms-word-mcp/mendeley-token.json`, readable by the user only.

Mendeley's Web Importer (its browser extension) signs in otherwise: to
Elsevier's own server for it (brxt.mendeley.com), which keeps the app's secret
and calls the API itself; that service is the extension's own, not one to use.

A document becomes a citation's itemData exactly as Mendeley Cite makes it
(its mapping, read in its code): the same CSL types, name particles split off
("van" before a family name, "de" after a given one), page or number of pages
by type, the journal's abbreviation from its list, empty fields left out. The
ids are the library's, so the add-in's refresh finds the same references.

Measured: Mendeley's API sits behind Cloudflare, which refuses Python's default
client name (error 1010); the tool names itself.

A group's references are copies with ids of their own (not the library's ids
of the same works) and their group's id (`groupId`). Measured with a private
group: Mendeley Cite's refresh keeps both and renders as the tool predicts;
Mendeley Desktop's refresh of footnote citations made from the group keeps
their ids, asks to import nothing, and leaves notes and bibliography unchanged.

## Note styles: Mendeley Desktop's footnote citations

Mendeley Cite takes no footnote styles and refuses a document with citations
in its footnotes. A document in a note style (Chicago notes, say) keeps its
citations as Mendeley Desktop made them, and the tools write them so:

- `word_set_citation_style` with a note style, on a document without Mendeley
  Cite citations, makes it a Desktop document: its custom properties
  `Mendeley Citation Style_1` (the style) and `Mendeley Document_1` = `True`,
  as Desktop writes them. Desktop's plugin works only on a document with the
  latter; without it, it says "Please make sure you are properly signed in to
  Mendeley Desktop" (measured).
- `word_insert_citation` puts each citation in a footnote of its own, as a field
  `ADDIN CSL_CITATION {json}` (made as Desktop makes it: a QUOTE field whose code
  is then replaced), and renders every note with its number, so that a
  reference cited again is shortened; notes after it are renumbered.
- `word_insert_bibliography` adds Desktop's bibliography field (`ADDIN Mendeley
  Bibliography CSL_BIBLIOGRAPHY `); `word_refresh_citations` renders all again;
  `word_list_citations` lists them by note.
- The style is Desktop's own copy when Desktop is on this computer (on Windows:
  `%LOCALAPPDATA%\Mendeley Ltd\Mendeley Desktop\citationStyles-1.0`, then
  `Program Files (x86)\Mendeley Desktop\citationStyles-1.0`; or
  `WORD_MENDELEY_DESKTOP_STYLES`): Desktop renders with it, and it can be years
  older than the CSL repository's (its Chicago notes are of 2018). Without it,
  the repository's file as of September 2022 (when Desktop was last
  distributed), and the answer says that Desktop's copy may differ.

Measured with Mendeley Desktop 1.19.8 and its Word plugin on Windows: the
tool's notes, bibliography, italics and field JSON are what Desktop's own
refresh leaves (Chicago full notes, four notes of two references, a repeat
with a page, a bibliography); Desktop leaves out the label "page" (CSL's
default), and lays the bibliography out with a 24 pt hanging indent in single
spacing. Desktop renders with citeproc-js 1.1.210 (its
`citeproc-js/src/mendeley-combined.js` begins with that release's `citeproc.js`
byte for byte) and its own string comparison, which, unlike citeproc's
default, does not ignore punctuation: two works of one author can sort the
other way round (Burnstock 2017, "Purinergic Signalling: Therapeutic
Developments", before 2006, "Purinergic signalling"). The tools render Desktop
documents with the same release and comparison.

Changing or deleting a footnote citation: delete its note (`word_delete_note`),
refresh, and insert the new one in its place; the notes after it are
renumbered and shortened again as they now stand (measured against Desktop's
own refresh: identical). A reference not in the Mendeley library (no library
id) makes Desktop's refresh ask to import it ("Import References?") and format
nothing if that is cancelled: the answer names such references.
