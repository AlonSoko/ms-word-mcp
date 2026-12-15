# Measured behaviour

What Word was seen to do, on which version, before code relied on it. A line
here is a measurement, not a reading of the documentation; the documentation
is collected in [reference/word-object-model.md](reference/word-object-model.md).

## Word for Mac 16.114.4 (macOS, Apple Events through appscript)

Measured 2026-11-08 with `appscript.app(id="com.microsoft.Word", terms="sdef")`.

| What | Seen |
|---|---|
| Dictionary | `Word.sdef` in the app bundle is complete and follows the VBA object model closely: `text range`, `paragraph`, `paragraph format`, `font`, `Word style`, `list format`, `list level`, `list template`, `create range`, `undo`, `redo` and the math classes are all there. |
| No document open | `documents.get()` answers missing value, not an empty list. |
| A document past the last one | `documents[i].name.get()` answers missing value, not an error. A walk that waits for an error never ends; stop at the first missing name. |
| Counting paragraphs | `document.paragraphs.get()` and `count(each=k.paragraph)` both fail to decode the answer (`unpack requires a buffer of 4 bytes`). Asking for `paragraphs[i]` past the last one is error -1728. Count another way. |
| Making a range | `document.create_range(start=0, end_=0)`: appscript renames `end` to `end_`. |
| Writing text | Setting `content` of a range made with `create_range` inserts the text; `\r` starts a new paragraph. |
| Reading text | `paragraphs[i].text_object.content.get()` answers the paragraph's text with its mark (`'Appended\r'`). |
| Latin font | `font_object.ascii_name` and `other_name` set and read back. |
| East Asian font | `east_asian_name` set to "Hiragino Sans" took. Set to "Arial" (no East Asian glyphs) it is refused with -1708 and keeps the old value. |
| Complex-script font | `complex_script_name` reads back as a theme reference, `+本文のフォント - コンプレックス スクリプト ()`, until a font is set. |
| Line spacing | A new paragraph reads `line_spacing_rule` = `line_space_single`, `line_spacing` = 12.0. Setting the multiple rule with 18 pt reads back as `line_space1_pt5`, 18.0: Word turns 1.5 lines into its own rule. |
| Integers | `count(each=k.paragraph)` and `compute statistics` answer an integer typed as 32-bit but 8 bytes long, which appscript fails to decode. Decoding 8 bytes as 64-bit fixes both (backend/mac.py). `paragraphs.get()` still fails, in another decoder. |
| Counting paragraphs, again | Probing `paragraphs[i]` (doubling, then bisecting) counts them in a few calls. |
| Ranges are re-resolved | A range reached through a reference (`paragraphs[3].text_object`) is asked for again each time: after `execute find` it still reads as the whole paragraph, so a found range cannot be read through it. Search the text in Python and make ranges with `create range`. |
| Selection | `execute find` on a range left the selection at (0, 0). |
| Style | Setting `style` to `k.style_heading1` applies 見出し 1; `outline_level` reads `outline_level1`, and `outline_level_body_text` for body text. `Word_styles["見出し 2"]` finds a style by its local name. |
| Zoom | `active_window.view.zoom.percentage` reads 100. |
| Font color | Word for Mac takes 16-bit channels: setting `[192, 0, 0]` reads back black, `[49344, 0, 0]` reads back as #C00000. |
| Spacing in lines | Setting `line_unit_before` to 0.5 made `space_before` read 9.0: the measure in lines wins while it is set (the same for indents in characters). |
| Creating a style | `make new Word style` answers -1708 and makes nothing, with or without a type, whatever the name. Changing an existing style (base style, next style, font, paragraph format) works. A built-in style is reached with `Word_styles[k.style_heading1]`; `Word_styles["Heading 1"]` fails in a Japanese Word. |
| Normal's base style | Answers a style named `""`. |
| Text before an equation | Setting `content` of an empty range at the start of a paragraph that holds an equation is refused (-1708). Text set at the end of the paragraph before, as "\r" + text, works. |
| List templates | `make new list template at` the document works (without `at`, -1708). Changing its levels leaves the bullet gallery and the document's other lists as they were. `apply list format template` on a range's `list format` applies it. |
| A level's number style and format | Setting `number style` to bullet is refused until `number format` is already the bullet character; a `number format` holding `%1` is refused until the style is a numbering one. |
| Decoding, again | Patching appscript's decoder class is not enough: each codecs object keeps its own table, made when it is created, so `get list gallery` still failed until the tables of the existing objects were patched too. |
| Style | `paragraphs[1].style.get()` answers a `Word_styles['標準']` reference; `style.name_local.get()` answers `標準` in a Japanese Word. |
| End of the text | `text_object.end_of_content` answered 28 for 27 characters of text (the last paragraph mark counts). |
| Closing | `close(saving=k.no)` closes without asking. |
| New document name | `create_new_document()` names it `文書 1`, `文書 3`: the number is not reused. |

## Word for Windows (Microsoft 365, 16.0.20527 x64, Japanese UI)

Measured 2026-11-08 with `scripts/live_check.py` (17 of 20 steps passed on
the first run; the three failures are below and were fixed).

| What | Seen |
|---|---|
| Style names | Built-in styles read back in the UI language: 標準, 見出し 1, 表題. Applying them by WdBuiltinStyle constant works. |
| Theme fonts | A style's fonts read back as theme references: `+見出しのフォント`, `+本文のフォント - 日本語`, `+本文のフォント - コンプレックス スクリプト`. |
| East Asian font | Setting `NameFarEast` to Segoe UI (no East Asian glyphs) raises `0x800A16D4` and keeps the old font. |
| Line spacing | `LineSpacingRule` = multiple with `LineSpacing` = 18 reads back as `wdLineSpace1pt5`, 18.0. |
| Replace all | `Find.Execute(..., ReplaceWith="dog", Replace=wdReplaceAll)` on `Document.Content` answered without error and replaced nothing; the match was still there. Cause not known. Replacing each match through its own range works. |
| Undo record | One `UndoRecord` custom record per call: a single `Document.Undo(1)` took back a whole rewrite. |
| Font.Bold | Reads back -1 for bold. |
| Page | A new document from Normal: A4 (595.3 × 841.9 pt), margins 99.25 / 85.05 / 85.05 / 85.05 pt. |

What the documentation leaves unstated, measured with `scripts/probes/windows_checks.py`:

| What | Seen |
|---|---|
| `DisableLineHeightGrid` | True writes `<w:snapToGrid w:val="0"/>`: the paragraph does **not** snap to the grid. The property's name is right and the documentation's sentence is inverted. Reads back -1 / 0. |
| `Window.ScrollIntoView` | Leaves the selection where it was (0, 0 before and after). |
| `Range.Paragraphs` | Counts a paragraph the range covers in part: `Range(5, 6)` counts 1; `Range(0, start of paragraph 3)` counts 2, and one character further counts 3. |
| `Chr(11)` | A line break inside the paragraph: the paragraph count stays the same. |
| The last paragraph mark | Deleting it changes nothing (67 characters before and after). |
| `Font.Name` | Times New Roman set NameAscii, NameOther and NameBi and left NameFarEast; 游ゴシック set NameAscii and NameFarEast and left the other two. Which slots it writes depends on the font, so the tools set each slot by name. |
| Mixed ranges | SpaceBefore, Alignment, SizeBi and Color all read 9999999 (wdUndefined) over two paragraphs that differ. |
| `Font.Bold` | Reads as the Python int 0 or -1. |
| `Document.Path` | An unsaved document's is `''`. |
| `Styles.Add` | Takes the paragraph style and the manual formatting of wherever the user's cursor is: a style added with the cursor in a bold Title paragraph came out based on Title, 28 pt, bold, condensed 0.5 pt, kerning from 14 pt. A character style took the bold too. `Font.Reset` on the new style raised 0x800A174B. Setting its base style and assigning the base style's `Font.Duplicate` and `ParagraphFormat.Duplicate` gives a style that differs from its base in nothing (`scripts/probes/windows_style_steps.py`: setting BaseStyle alone leaves the font as it was; the Font copy is what cleans it). word_set_style first set the base again after the copy, and the new style still came out with the Title's font, spacing and kerning; setting the base once, before the copy, fixed it (live check, 34 of 34). |
| `Style.Linked` | Readable on paragraph styles only (40 of 93 linked); character, table and list styles raise "this property cannot be used for this object". |
| `Font.Name` again | Set to 游ゴシック, `NameOther` read back as Times New Roman in one run and as 游ゴシック in the next, with the same code. Not reliable: set each slot by name. |
| `Document.Undo(50)` | With one edit to undo, answers False rather than raising. |
| UndoRecord, target active | Three edits inside one record were undone by one `Undo(1)`. `IsRecordingCustomRecord` was True while editing. |
| UndoRecord, target **not** active | `IsRecordingCustomRecord` was False right after the edits: writing to a document that is not the active one ends the record. One `Undo(1)` took back only the last edit, a second the one before. The server does not switch the user's window to keep it; a call on such a document says in its result (`undo`) that it is not one undo step. |

## Earlier measurements by AlonSoko

AlonSoko measured Word 16 on both platforms while writing an earlier version of
this server. What bears on this one, in short:

- **Reading one paragraph at a time is slow.** 1,000 paragraphs with their
  outline level took 20 s through COM and 15 s through Apple Events. The whole
  text comes in one call (13 ms), the headings in one call
  (`GetCrossReferenceItems`), and styles with the document's XML
  (`Content.WordOpenXML`, 84 ms). word_get_paragraphs here still walks
  paragraph by paragraph; see ROADMAP.
- **Starting Word for Mac:** with `open -g -j` (hidden) Word loses track of
  its documents once the front one closes; `open -g` does not.
- **Commands that make their document the active one on the Mac:**
  `make new table` (fails once, then works) and `create new field`. The
  user's active document has to be put back afterwards.
- **The Mac sandbox:** saving outside Word's container raises an access
  prompt; inside it, none. Files are written in the container and moved.
- **Undo on the Mac** is one step per Apple Event. VBA's `UndoRecord` groups
  edits inside one macro run only.
- **Word for Mac's PDF export** always draws comments and tracked changes in a
  margin.
- **Language:** text marked with the custom locale `0x0C00` is never
  spell-checked.
- **Tables of contents:** a `TOC` field made with `create new field` gives the
  same table as Word's own command, on both platforms.

## Reading a long document (Word 16, both platforms)

Measured with `scripts/probes/mac_bulk_reads.py` and
`scripts/probes/outline_speed.py` on 2026-11-08 (1,000 paragraphs).

| What | Windows | Mac |
|---|---|---|
| One paragraph's outline level | | 17 ms a paragraph (200 in 3.4 s) |
| A property of every paragraph in one Apple Event (`outline level of every paragraph`, `content`, `style`) | | 22-25 s each: slower than one at a time. Paragraph formatting, fonts, a slice of paragraphs, or their starts: no answer within 60 s (-1712). |
| The whole text | | One call, 0.00-0.02 s |
| The whole text split at `\r` | | 31 pieces for 19 paragraphs with two equations (each equation's text holds marks of its own) and a table of contents: the split cannot number paragraphs by itself |
| Word's heading list (`get cross reference items` with `reference type heading`) | | One call, 9 ms. Paragraphs in a heading style only: a Normal paragraph given outline level 2 directly is not in it. Each item is the heading's text indented two spaces a level; a tab or line break becomes a space, the heading's own leading spaces are dropped, and a long heading is cut at about 100 characters. |
| `go to next` a heading item from the start | | Stopped moving after three headings: not used |
| word_get_outline, 1,000 paragraphs, 40 headings, 10 numbered equations | Every paragraph: 28.2 s and 37.0 s in two runs. Heading list, each heading read back: 2.5 s and 6.7 s, the same 40 headings | Every paragraph: 19.9 s. Heading list, each heading read back: 3.4 s, the same 40 headings |
| word_get_paragraphs, 200 of 1,000 paragraphs (`scripts/probes/paragraph_read_speed.py`) | 8.7 s and 12.9 s; with `detail` 19.8 s and 22.0 s | 11.9 s and 11.3 s; with `detail` 55.1 s and 55.3 s, close to the 69 s a call may run, so a read stops itself after 40 s |
| word_insert_paragraphs, 1,000 paragraphs | 48.6 s, a style set and read back a paragraph at a time; 4.5 s by runs of a style, read back in one call | 57 s the same way; 6.5 s with a style set on each run of paragraphs that share it and the text read back in one call |

## Paragraph borders and background color (Word for Mac 16)

| What | Measured |
|---|---|
| `get border` of a paragraph or a style | Works: line style, line width and color can be read and set |
| `get border` of a paragraph format | Answers a reference, and every read or write of it fails with -1728 |
| Color | 16-bit channels, as for fonts: `[200, 220, 255]` is black, `[51400, 56540, 65535]` is #C8DCFF |
| `shading` of a paragraph, its format, its text, or a style | All work and agree |
| A background taken off | `background pattern color index` set to `no highlight`; the color then reads `[0, 0, 0]`, so the index is what tells |

## Restarting a list's numbering (Word for Mac 16)

A list numbered 1 to 5 alone in a document restarts at the third paragraph
when `apply list template` with `list apply to this point forward` is given a
range collapsed at that paragraph's start (1, 2, 1, 2, 3). Given the whole
paragraph, it restarts the next one: the point is the range's end.

In a document that also has numbered headings, the same steps gave different
numbers from one identical run to the next, and they stayed that way when read
again later. A list of four, restarting at the third:

| Method | Results |
|---|---|
| Collapsed range, this point forward | 1, 2, 1, 2 in 3 of 8 runs; 3, 4, 1, 2 in 5 of 8 |
| The rest of the list, `selection` | 1, 2, 1, 2 in 2 of 5 runs; unchanged in 3 of 5 |
| A new list over the rest (`word_apply_list`) | 1, 2, 1, 2 once; 3, 4, 1, 2 once; 1, 2, 3, 1 three times out of 5 |

So word_restart_numbering refuses on macOS. The last row also means
`word_apply_list` over part of an existing list is unreliable on the Mac.

## Numbered headings (Word 16, both platforms)

`scripts/probes/numbered_headings.py`: `word_apply_list` on the first heading
alone, with level 1 linked to Heading 1 and level 2 to Heading 2, numbers every
heading in the document (1, 1.1, 1.2, 2, 2.1). Body text stays unnumbered, and a
Heading 2 added afterwards reads 2.2. Word for Mac and Word for Windows gave the
same numbers, on a Japanese Word, from the English style names.

## Replacing many matches (Word 16, both platforms)

`scripts/probes/find_replace_speed.py`: 1,000 paragraphs holding 3,000 matches.
One call stops itself after 20 s of searching and 45 s in all, inside the 60 s
(Windows) and 84 s (Mac) a call may run, and answers `complete: false` with how
far it got. Calling again does the rest.

| | Count the matches | Replace, one call |
|---|---|---|
| Windows (`Find.Execute`, match by match) | 827 in 20.1 s, then out of time | 740 in 31.7 s, 20 s of it searching |
| Mac (the whole text, in Python) | all 3,000 in 3.6 s | 1,249 in 45.2 s |

One paragraph holding 520 matches is slower on Windows: 433 replaced in a call.

## Pictures, captions, references, the page, ruby (Word 16, both platforms)

Measured with `scripts/probes/windows_layout.py` and `scripts/probes/mac_layout.py`
on 2026-11-08, then through the live check.

| What | Windows | Mac |
|---|---|---|
| A picture from a file | `InlineShapes.AddPicture(path, False, True, range)`, no prompt; in a document that is not active | `make new inline picture` in a document that is not active. **A file outside Word's container makes Word ask the user, and the call times out (-1712) while it waits**, per file, even in a folder where Word has saved documents. From a copy inside the container: no prompt. |
| Its natural size, 40 x 20 pixels | 30 x 15 pt | 40 x 20 pt |
| Setting one side | Width alone leaves the height; with `LockAspectRatio` on the height follows | The width alone leaves the height, so both are set |
| A caption | Paragraph in Caption, `SEQ Figure \* ARABIC` over a placeholder: "Figure 1: A red box". `GetCrossReferenceItems("Figure")` lists it. | The same. `get cross reference items` takes only the enumerated types (-1708 for a label). |
| A cross-reference | Hidden bookmark `_Ref100000001` over "Figure 1" (start of the paragraph to the field's result end + 1) and `REF _Ref100000001 \h`: "Figure 1". Not in `Bookmarks` unless `ShowHidden` | The same, `make new bookmark` `at` the document. A bookmark round a numbered equation's SEQ field works. |
| Which calls change the active document | `Range.PhoneticGuide` | `create new field`, `merge cell`, `phonetic guide`: the target is made active and the user's document given back |
| Headers and footers | `Sections(n).Headers(i).Range.Text`; `doc.Fields.Add(range.Characters(n), -1, "PAGE", False)` | `get header`/`get footer` of a section; `create new field` over `characters n` of its `text object`; `create range` is the main text's |
| Page numbers | `PageNumbers.NumberStyle`, `RestartNumberingAtSection`, `StartingNumber` | `page number options` of the footer: the same |
| Vertical text | `Section.Range.Orientation = 1` (wdTextOrientationVerticalFarEast): the page turns (595 x 842 becomes 842 x 595) | `orientation` of the section's `text object`, `text orientation vertical east asian`: the same |
| Tables when the direction changes | Not measured apart from the live check, which passes | They float (`wrap around text` true) and go left; in vertical text `wrap around text` cannot be turned off. Back in horizontal text, wrap off first: setting it resets a table's alignment. |
| Ruby | `Range.PhoneticGuide(text)` makes an EQ field (`\o\ad(\s\up 10(かんじ),漢字)`), and the text it covers reads as one `\x15` | `phonetic guide` with every parameter (`raise` 0 places it): the same field, `\x15` too |
| A position counted from a paragraph's text | Runs behind Word's once a field is in the paragraph: the text shows a field's result and hides its code | The same. A second cross-reference placed that way went inside the first's code (-1708, and the first was damaged; seen in a Sonnet trial), so places are read back from Word. |
| Changing text that has a field or ruby | A range that stops inside a field | The same: `content` of a range stopping inside one is refused (-1708). To the paragraph's real end it is taken. |
| Changing ruby | `Field.Delete`, then the words inserted at the field's place | `delete` of the field, the same |
| Document grid | `LinesPage = 30` or `CharsLine = 40` refused in vertical text ("the value is out of range") | Taken |

## Tables (Word 16, both platforms)

Measured with `scripts/probes/windows_tables.py` (Microsoft 365 16.0.20527,
Japanese UI) and `scripts/probes/mac_tables.py` (Word 16.114.4) on
2026-11-08, in scratch documents closed unsaved.

| What | Windows | Mac |
|---|---|---|
| Making a table | `Tables.Add(range, rows, columns)` at a collapsed range at the start of an empty paragraph; works in a document that is not the active one | `make new table at (create range start s end s) with properties {number of rows, number of columns}`; **-1708 unless the document is the active one**. `activate object` on the document makes it active, and on the other document gives the user's back (both measured). |
| Style of a new table | Normal Table (標準の表), `Borders.Enable` 0, `DefaultTableStyle` "" | Normal Table (標準の表), `enable borders` false, `default table style` empty |
| The paragraph it was made in | Left after the table, empty; `Range.Delete` on it removes it (answers 1). At the end of the document it stays. | The same; `delete` on its range removes it |
| An English style name | `Table.Style = "Table Grid"` and `Styles("Table Grid")`: "the requested member does not exist" on a Japanese Word | `set style to "Table Grid"`: no error, and the style stays Normal Table |
| A WdBuiltinStyle constant | `Table.Style = -161` (Light Grid) gives 表 (モノトーン) 3 | `style table light grid` gives 表 (モノトーン) 3; `style table medium shading1 accent1` gives 表 (青) 4. A style object (`Word styles "表 (格子)"`) works too. |
| Heading rows after a style | Not measured (the tools set them again either way) | **Cleared**: `heading format` of row 1 reads false after `style` is set |
| Adding rows | `Rows.Add()` at the end, `Rows.Add(Rows(1))` before the first | `make new row at end of rows`: -1708. `at after row n` and `at before row 1` work. `insert rows` works on the selection only. |
| Adding columns | `Columns.Add()`, `Columns.Add(Columns(1))` | `make new column` (after or before a column): -1708. `insert columns` works on the selection only. |
| Deleting rows and columns | `Rows(i).Delete`, `Columns(i).Delete` | `delete row i`, `delete column i` |
| Merging | `Cell(1,1).Merge(Cell(1,2))`: the cell holds both texts, a paragraph each; `Uniform` False; `Columns(1)` can no longer be reached ("cell widths differ") | `merge cell ... with` the same; `columns` can no longer be reached (-1728) |
| `Uniform` | Read False in the live check for a table none of whose cells had been merged (rows added at the bottom, fitted to the window, cells shaded); why is not measured, so the tools do not ask it before reaching a column | True until cells are merged |
| With another document active | Not measured beyond `Tables.Add` | Writing cells, `make new row`, `delete row`/`column`, style, heading format, borders, autofit, widths, row alignment, shading and fonts all work. **`merge cell` makes the table's document the active one.** (`scripts/probes/mac_tables_inactive.py`) |
| A cell merged down a column | Not measured with the probe; the live check reads and restyles such a table | `rows` can no longer be reached (-1728) and `make new row` is refused (-1708); `get cell from table` for the cell under the merged one answers -1708; the table's text keeps an empty place for it (`r1c1\rr2c1\r\x07r1c2...\r\x07\r\x07` then an empty cell in row 2) |
| A cell never shaded | | `background pattern color` reads [0, 0, 0] with `background pattern color index` `no highlight`; setting that index takes shading off |
| Cells of a row with merged cells | `Rows(1).Cells.Count` 3 of 4 | `count rows 1 each cell` 2 of 3; `get cell from table row 1 column 2` is the cell after the merged one |
| A table's text | Each cell ends in `\r\x07`, each row too after its cells | The same |
| Shading | `Cell.Shading.BackgroundPatternColor` (BGR) | `background pattern color` of the cell's `shading`, 16-bit channels |
| In a table? | `Range.Information(12)` (wdWithInTable) | `get range information ... information type with in table` answers the **text** "true" or "false" |
| Deleting a table | `Table.Delete`: the paragraphs around it stay | `delete table`: the same |

## Equations (Word 16, both platforms)

Measured with `scripts/probes/windows_equations.py` and `scripts/probes/mac_equations.py`;
what Microsoft documents is in [reference/equations.md](reference/equations.md).

| What | Windows | Mac |
|---|---|---|
| Making an equation | `OMaths.Add(range)` then `OMath.BuildUp()` | `create new equation from range r in document d`: both arguments are needed (`from range` alone, `in range`, `in selection` and `make new math object` answer -1708). Then `build up` of the document's `math object`. |
| UnicodeMath | `a/b`, `E=mc^2+√(x^2+1)`, `∫_0^∞ e^(-x^2) dx=√π/2` build up as they should | The same |
| TeX control words | `\alpha`, `\frac{a}{b}`, `\sqrt{x}` stay as text (Math AutoCorrect does not act on text put in by code) | The same |
| `#(1)` | Builds up into an equation array holding `#(1)` (its text has no visible number; to be checked on the page) | Builds up into an equation array, and **on the page** the equation is centred at display size with (1) at the right margin: the text read back does not show it, a PDF of the page does. |
| A SEQ field as the number | To be measured | `create new field` over the `1` of `#(1)` after building up, with `field sequence` "Equation", numbers three equations (1), (2), (3), right-aligned, display size ([picture](images/equation-numbers-mac.png)). |
| Reading back | `Range.Text` of a built-up equation is its pieces split by `\r`; after `Linearize`, `Range.Text` is UnicodeMath (`∫_0^∞▒〖𝑒^(−𝑥^2 ) 𝑑𝑥〗=√𝜋/2`), letters in math italic | The same, through the paragraph's content |
| Display or inline | `Type` 0 (display) for an equation alone in its paragraph | `display type` = `equation display professional` |
| Numbering | A three-cell table, equation in the middle cell, `(` SEQ Equation `)` in the right cell: (1), then (2) | `create new field` with `field type field sequence` gives (1) |
| MathML through `InsertXML` | With `MML2OMML.XSL` (in `C:\Program Files\Microsoft Office\Root\Office16`) as the transform: "XML markup cannot be inserted at this location" (25625). Plain MathML: no error, no equation. | No `InsertXML` in the dictionary |
| Math AutoCorrect list | `Application.OMathAutoCorrect.Entries` | Each entry's `value` answers missing value |

## Footnotes and endnotes (Word 16)

Measured on the Mac with `scripts/probes/mac_notes_links.py`; on Windows through
`scripts/live_check.py`.

| What | Windows | Mac |
|---|---|---|
| Making a note | `Footnotes.Add(range)`, `Endnotes.Add(range)`, then `Range.Text` | `make new footnote at document with properties {text object: range}`. Made `at` a range or the end of a paragraph, the note went to the start of the document. |
| A new note's text | Empty | The literal text "No Reference" until it is written |
| The mark in the paragraph | `\x02`, one position | The same |
| With another document active | Not measured | Works, and the active document stays the same |
| A note emptied | | `content` answers missing value |
| Styles | | The note takes Footnote Text, its mark Footnote Reference |

## Hyperlinks and bookmarks (Word 16)

Measured on the Mac with `scripts/probes/mac_notes_links.py`; on Windows through
`scripts/live_check.py` and `scripts/probes/hyperlink_removal.py`.

| What | Windows | Mac |
|---|---|---|
| Making a link | `Hyperlinks.Add(anchor, address, sub_address)`, `""` for the one not used | `make new hyperlink object at document with properties {text object, hyperlink address or sub address}` |
| The Hyperlink style | | The visible text takes it |
| Order of the links | | By place in the text |
| Counting links in a range | | `count range each hyperlink object` answers 0 whatever is in the range |
| Emptying the address | `Address = ""` leaves it as it was | Setting `""` leaves it as it was. So a link to an address that is to go to a bookmark is taken off and made again. |
| Removing a link | `Hyperlink.Delete`: the text stays, and goes from Hyperlink back to Default Paragraph Font, with no underline and the automatic color | `delete`: the text stays, and goes from Hyperlink back to Normal |
| A bookmark's name again | `Bookmarks.Add` moves it | `make new bookmark` moves it |
| A name with a space | | -1708 (refused by the tool before it reaches Word) |
| Hidden bookmarks (`_...`) | Not in `Bookmarks` unless `ShowHidden`, so the tools leave them out by name | Not counted |
| Order of the bookmarks | By name unless asked; the tool sorts by place | The tool sorts by place |

## Floating shapes (Word 16, both platforms)

`scripts/probes/shapes_windows.py`, `scripts/probes/mac_shapes.py`,
`scripts/probes/mac_floating_pictures.py`, `scripts/probes/shape_kinds.py`,
`scripts/probes/shape_look.py` (a picture of the page to look at).

| What | Windows | Mac |
|---|---|---|
| The collection | Runs in z-order; `ZOrder` and leaving in-line change it. | The same. |
| Two shapes with one name | Allowed; `Shapes.Item(name)` answers the first. | The same. |
| Making one | `AddShape(type, left, top, w, h, Anchor)`, `AddTextbox`, `AddLine`, the same `Anchor` at the end, which the page omits | `make new shape at document with properties {..., anchor: range}`, likewise `text box` and `line shape`. Made `at` a range or paragraph: -1708. The answer can point at another shape (`text_boxes[4]`, `shapes[1]`): found by the name that was not there. |
| The numbers given when making | Taken as measured from the page, turned into offsets from column and paragraph | Shape and line keep the numbers as given, a text box is converted. So: make, then set what it is measured from, then the position. |
| Default place, wrap | Relative to column and paragraph, `wrap` 3 (in front) | The same |
| Changing what it is measured from | The shape stays where it is on the page, its numbers change | The same |
| An anchor | **Takes one position in the text that `Range.Text` does not show** (a paragraph of 22 characters spans 23 positions; by offset, one off). At the start of the paragraph for a paragraph's range; where given for a collapsed one. | The same. |
| Rewriting a paragraph | Not measured apart from the live check, which passes from past the anchor | The whole range takes the anchor and its shape with it, silently; from past the anchor, it stays. |
| Deleting its paragraph | The shape goes | The same |
| Wrap in line, a drawn shape | `WrapFormat.Type = 7` holds; stays in `Shapes` | The same. `ConvertToInlineShape` answers an object and leaves it in `Shapes`. |
| A line drawn backwards | `AddLine(300, 400, 50, 350)`: box at 50, 350 with both flips | Box at 300, 400 with both flips, wrong; setting left and top puts it right, the arrow still pointing the right way |
| Colors | BGR integer | 16-bit lists; 8-bit values read back as near black |
| Dash | `Line.DashStyle` | `dash style`, in appscript `dash_style_` |
| Rotation | `Rotation` | In appscript `rotation_` |
| Alternative text | Yes | `alternative text` is not a property of `shape`; read answers missing value, set -1708 |
| Vertical anchor, auto size, word wrap of a text frame | Yes | Unknown property or missing value |
| Vertical text | `TextFrame.Orientation = 4` | `vertical east asian`, code 4; upright kana, Latin on its side ([shape-look](probes/shape_look.py)) |
| Whether the text fits | `TextFrame.Overflowing` answered True for an empty shape and for two lines of 9 pt in a 60 pt high shape, so it is not used | `overflowing` agrees with the page but for one thing: it counts the blank space after the last paragraph. A 150 x 60 pt rounded rectangle with a 2.5 pt outline and two 9 pt lines, all visible, answered true, and false with that space at 0; boxes 40 and 30 pt high, whose second line was cut off, answered true either way (16.114, 2026-11-20). So a true is asked again with that space at 0, and the space is put back. `has text` is true for an empty shape, so the text is read instead |
| A line's text frame | Touching `TextRange` is refused, even to read | Read answers nothing |
| Undo | One undo takes a new shape back (live check) | Two undos did not take a new shape back |
| Document not active | Works, active document unchanged | Works, active document unchanged |
| A table cell, a later page | Works; `LayoutInCell` -1 | Works |
| Kinds | 177 of 181 read back as themselves. `line callout two` reads as `one`; `line callout one no border` and `two no border` read as `one accent bar`; `callout one border and accent bar` reads as `line callout one`. `balloon` reads back as `rounded rectangular callout`, so it is taken as that name. | The same 177 of 181, the same four. |

### Pictures that float, and cropping (`scripts/probes/picture_crop.py`)

| What | Windows | Mac |
|---|---|---|
| Made floating directly | `Shapes.AddPicture` with the `Anchor` argument: anchored at 0, not where it was given | `make new picture`: likewise anchored at 0 |
| So | Inline first, at the paragraph's start, then `ConvertToShape`: anchored there | The same; `convert to shape` answers a reference to another shape, so found by the new name |
| Position after converting | Named: left and top (-999998, -999999) | -999998 and 0.75 |
| Alt text | Kept both ways | Set while in line; kept through the round trip, and cannot be read while it floats |
| `wrap` 7 on a floating picture | Becomes an InlineShape | The same; `convert to inline shape` too |
| A crop | Counts the picture's own size: 5 on a picture shown at twice its size takes 10 points off the frame, in line and floating (90 to 80) | The same (120 to 110) |
| A crop taken off | Width comes back 0.05 short | The same |
| Changing the wrap | Moves the shape about 0.1 pt (100 to 99.9) | Did not move it here |
| Brightness and contrast | `PictureFormat.Brightness`, `.Contrast`; live check | `brightness`, `contrast`, 0.5 by default; set in line, kept when it floats |

## Fields inside fields, and macros (Word 16, both platforms)

`scripts/probes/nested_fields.py`, and the safety steps of the live check.

| What | Windows | Mac |
|---|---|---|
| A field inside another's code | The outer code reads `QUOTE "base" \\x13 QUOTE "inner" \\x15`; `Fields` lists both | The same |
| Updating the outer one | Evaluates the inner one (`baseinner`) | The same |
| A field's name built by another field | The code starts with `\\x13` | Not tried |
| `\\x13 ... \\x15` written as text | Plain characters: no field | The same |
| `Fields.Update` over a locked field | Passes over it and answers 0 | Fields are updated one at a time |
| `AutomationSecurity` | Default low, by the page | Measured low; `automation security` reads and writes |
| Updating an INCLUDETEXT field | Not seen to ask | Word can stop on a dialog of its own ("contains fields that can share data with external files or websites"), Yes or No, and the call waits. Seen in one run of two, so the live check no longer makes such a field. |
| Whether a real macro stays off | Not measured: making a macro-enabled test document needs access to the VBA project | Not measured |


## Tracked changes and comments (Word 16, both platforms)

`scripts/probes/windows_comments_revisions.py` and
`scripts/probes/mac_comments_revisions.py`, measured 2026-11-09. Each runs only
while no other document is open.

| What | Windows | Mac |
|---|---|---|
| A paragraph with a tracked deletion, markup shown | `Range.Text` holds the deleted text | The same |
| The same with the markup hidden | The text Word shows; `Range.End` does not move | The same |
| Taking the deletions' spans out of the range | Equals the text with the markup hidden | The same |
| A replacement through a range | The new text goes in front of the text marked deleted | The same |
| A whole paragraph deleted | It stays, and `Paragraphs.Count` does not change | The same |
| A ruby word marked deleted | Its field stays in `Range.Fields` and its `\x15` in `Range.Text`; the code lies inside the deletion | The same, through `field code` |
| Reading the changes of a part of a document | `Range.Revisions` | The range's own numbers (`revisions[i]` of the range) until Word answers -1728: tens of milliseconds each wherever the range is, each change whole even when it runs on past the range. The range's whole list at once: 5.9 s for 30 changes, past the 60 s timeout for 81 (Word busy for minutes after). `count each revision` of a range answers 0 |
| Going through the document's changes one by one | Not measured | Slower the further along: 0.03 s at the 1st, 0.46 s at the 181st; 75 s for 200 changes |
| Asking a property of every change at once | Not measured | `revisions`' `revision type` ran past the 60 s timeout on 200 changes and left Word busy for minutes |
| All of one change's properties | Not measured | `properties` in one question: 2.8 s at the 180th, against 1.4 s for one property |
| Accepting or rejecting one change | The ones after it renumber | The same |
| `For Each` over changes that include a format change | Two format changes both answered `Index` 1 | Not seen |
| `Range.Revisions.AcceptAll` | Works | Refused (-1708), so a change is accepted by number |
| Making a comment | `Comments.Add`, with `Replies.Add`, `Done`, `DeleteRecursively` | `make new Word comment` ended the Word process, both `at` a range and `at` the document with `scope` as a property. Given `comment text` as well, `at` the document, it makes the comment (16.114, 2026-11-20: 0.08 s, author read back); without it, Word ended again (-609) |
| The page picture of a document with comments or tracked changes | `Page.EnhMetaFileBits` draws the page without comments, the changes as accepted, at its full size | The PDF keeps the page size, shrinks the page to about two thirds and draws the comments and changes in a grey pane beside it, whatever the view or print options say (16.114, 2026-11-20). A new document given the original's `formatted text` (0.16 s), its last section's page setup, columns, text direction and headers carried over, its changes accepted and comments deleted, draws the same as Windows: the same pixels as the page without markup, but for the changed line. Setting the lines or characters a page turns on the document grid, so `layout mode` is set after them. A reference to the original by place (`documents[1]`) points at the copy once it is made |
| Opening a file Word did not make | Opens | Word asks for access in a dialog of its own, and the Apple event times out (-1712) until someone answers |
| Opening a file without that dialog (16.114, 2026-12-11) | Not needed | A file handed to Word through Launch Services (`open -b com.microsoft.Word`, as Finder does) comes with access: in a folder Word had never seen, it opened in 0.6 s with no dialog, and was read, changed and saved over Apple Events and the bridge, where the `open` event waited 10.7 s on the dialog. It has no read-only switch, so the server refuses to save over a file opened with `read_only`. The file goes into Word's recent files |

With 180 changes in a document of 200 paragraphs on the Mac, reading one paragraph
took 0.69 s through the tools once only its own changes are asked for (it had to
walk them all before, about 75 s), and listing changes 81 on took 42.8 s: a
listing stops after 40 s and says where to go on.

Because a search matches text marked deleted, a replacement run a second time
would replace it again. The search leaves those matches out.

## The view on Word for Mac (Word 16.114)

Measured 2026-11-20; `run_view_steps` in `scripts/live_check.py` repeats it on
both platforms.

| What | Answer |
|---|---|
| `view type` set to `web view` | Web layout on screen (text the window's width), and read back as `online view`: Word.sdef gives both the code 0x025a0006 |
| `normal view` and `draft view`; `page view` and `print view` | One code each pair (0x025a0001; 0x025a0003); Word answers either name |
| `view type` set to `reading view` | Refused, error -1708; Word for Mac's Focus mode is not in its dictionary |
| Fits in print view | `whole_page`, `page_width`, `text_width` each read back as set |
| `whole_page` or `text_width` in draft view | Not taken: the fit reads back as it was |
| A new document | Print view, at the zoom Word last used |

## Tate-chu-yoko (Word 16, both platforms)

Measured 2026-11-21; `run_tate_chu_yoko_steps` in `scripts/live_check.py`
repeats it.

| What | Windows | Mac |
|---|---|---|
| Where it is set | `Range.HorizontalInVertical` (WdHorizontalInVerticalType 0, 1, 2), not the Font | `text range`'s `horizontal in vertical` (`horizontal in vertical none`, `fit in line`, `resize line`) |
| "12", "20", "15" in a vertical line, set across | Read back as set | Read back as set; on the page each sits upright and across in one character's place, while an unset "7" lies on its side |
| With a font change in the same call | Both kept | Both kept |
| Set back to none | Reads none; the text is unchanged | The same |

## Picture bullets (Word 16, both platforms)

Measured 2026-11-21; `run_picture_bullet_steps` in `scripts/live_check.py`
repeats it.

| What | Windows | Mac |
|---|---|---|
| How | `ListLevel.ApplyPictureBullet(path)` | `apply picture bullet` on the `list level`, with the picture copied into Word's container |
| On a new list template's level, as it comes (numbered) | | Answered without error; the list stayed numbered (`simple_numbering`) |
| On a level made a bullet first (number format "•", style bullet) | | Taken: the paragraphs read as `picture_bullet` |
| On the list's level after the template is on the paragraphs | | The same: taken only when that level is a bullet |
| On the page | | The picture at the text's size before each item |

## The VBA bridge (Word 16, both platforms)

Measured 2026-11-20 on Word for Mac 16.114 and Word for Windows (Microsoft 365,
x64), with `ms-word-mcp-bridge.dotm` built by Word for Windows from
`backend/vba/WordMcpBridge.bas` (`scripts/build_vba_bridge.py`; Word's
AccessVBOM is turned on for the build only and was unset before and after).
`run_bridge_steps` in `scripts/live_check.py` repeats the comparisons.

| What | Windows | Mac |
|---|---|---|
| Loading the template into a running Word | `AddIns.Add(path, Install=True)`, no prompt, also with macros set to "disable all without notification" (VBAWarnings 4) and "with notification" (2) | The scripting has no command that adds an add-in, and the Startup folder is read only as Word starts. `open` of the template makes a new document attached to it, whose macros run (automation security low); `AddIns.Add` in that macro makes the template global, and the document is closed. The app in front stays in front |
| After Word restarts | Not loaded | Listed in the add-ins, not installed, macros not there (-1708); `delete` of the add-in takes it out of the list |
| One request | `Application.Run("WordMcpRun", what, request)`, the answer as its value | `run VB macro` passes and answers nothing: a request file, the macro, an answer file, 8-35 ms |
| A missing macro | A COM error | -1708 |
| 200 paragraphs, `word_get_paragraphs` | 0.28 s against 8.1 s; with `detail` 0.30 s against 11.7 s. The answers are the same, field for field | 0.45 s against 6.9 s; with `detail` 0.53 s against 26.9 s. Text, style, level, tables and deletions the same |
| `detail` on the Mac, the bridge against Apple Events | | A paragraph half bold: `bold` mixed (null), where Apple Events said false. A Heading 1 in its theme color: no color, as on Windows, where Apple Events said `#FFBF00`. Automatic color: no color, where Apple Events said `#000000`. `size_complex_script` given |
| Comments | | `Replies.Add`, `Done` and `Ancestor` work; Apple Events then list a reply as a comment of its own. Marking a comment done marks its replies done. `delete` of a comment that has replies leaves it where it is (deleted 0); `DeleteRecursively` through the bridge takes it and its replies |
| `word_find_replace`, 1,000 paragraphs holding 3,000 matches after an equation (`run_find_bridge_steps`) | Counted in 1.36 s, against 2,321 in 20 s that ran out of time; all 3,000 replaced in one call, 2.4 s; one Undo takes them back; the same paragraphs listed | Counted in 4.8 s, against 1,181 in 21.8 s that ran out of time (each match read back after the equation); all 3,000 replaced in one call, 7.4 s, and one Undo takes them back (`UndoRecord` inside the macro); a wildcard search works |
| What Word for Mac's scripting lacks (`run_mac_gap_steps`) | Over COM, as before | Through the bridge's `Member` request: a complex-script size, an underline color, right to left, tab stops, a new paragraph or character style with `quick_style` and `priority`, table columns, a shape's alt text and vertical anchor, each read back as on Windows (17 of 17 steps, the same answers as Windows') |
| `CallByName` in Word for Mac's VBA | | Works without arguments; with any, it fails (`Range(0, 5)`: error 1004; `Paragraphs.Item(1)`: overflow) and does not pass a value to set. The members the server calls with arguments (`Range`, `Item`, `Add`) and the properties it sets are named in the macro instead |
| A table after a column is added through VBA | | `uniform` reads false (the new column has another width), and Apple Events then cannot reach the columns one by one; VBA's `Columns(i).Delete` can, as on Windows |

## Table borders, sorting and splitting cells (Word 16, both platforms)

Measured 2026-11-20 on Word for Mac 16.114 and Word for Windows (Microsoft 365);
`run_table_more_steps` in `scripts/live_check.py` repeats them, in a document
that is not the active one.

| What | Windows | Mac |
|---|---|---|
| A cell's border on one side | `Cell.Borders(wdBorderBottom)` | `get border` of a cell, as of a paragraph |
| Sorting | `Table.Sort` with up to three fields, `ExcludeHeader` | `table sort`, the same fields (`field number two`...) |
| Splitting a cell | `Cell.Split(NumRows, NumColumns)` | `split cell`; the row then holds more cells and `uniform` reads false |
| Sorting or splitting a document that is not the active one | It stays in the background | The same: the active document stays active |
| A cell asked for at a row past the last | `Table.Cell(9, 1)` of a 5-row table answers a cell of row 5, which was split | The same, through `get cell from table`. The row and the cell's place in it are checked first, on both platforms |
| A cell past the last of a shorter row (after a merge) | `Table.Cell` raises | `get cell from table` is refused (-1708); formatting a block skips that position, as on Windows |

## A style's numbering (Word 16, both platforms)

Measured 2026-11-20; `run_style_numbering_steps` in `scripts/live_check.py`
repeats it. Heading 1 and 2 numbered with `word_apply_list` (level 1 linked to
Heading 1, level 2 to Heading 2), then Heading 3 linked at level 3 and taken off.

| What | Windows | Mac |
|---|---|---|
| A style's list | `Style.ListTemplate` (Nothing when it has none) and `Style.ListLevelNumber` | `list template` (missing value when none) and `list level number` |
| The style each level is linked to | `ListLevel.LinkedStyle` | Apple Events answer a missing value for every level, Heading 1's too; the bridge reads `LinkedStyle` |
| Joining a list at a level | `Style.LinkToListTemplate(template, 3)`: Heading 3's paragraph reads 1.1.1, and the list's level 3 names Heading 3 | `link to list template` is refused (-1708); through the bridge, as on Windows |
| Taking a style's numbering off | `LinkToListTemplate(None)`: the paragraph has no list, the headings around it keep theirs (the next Heading 1 reads 2.) | Through the bridge (`LinkToListTemplate Nothing`), the same |

## A style's language (Word 16, both platforms)

Measured 2026-11-20; `run_style_language_steps` in `scripts/live_check.py`
repeats it.

| What | Windows | Mac |
|---|---|---|
| Reading and setting it | `Style.LanguageID`, `LanguageIDFarEast`, `NoProofing` | `language ID`, `language ID east asian`, `no proofing`, through Apple Events; the paragraphs in the style follow |
| Turning checking off | `NoProofing` | Setting `language ID` to no proofing's ID (1024) leaves it as it was; `no proofing` works, so both platforms use it |
| A new document's Quote style, on a Mac set to English (Israel) | | `language ID` 0x0C00, the custom locale Word has no dictionary for (Checks): setting the style's language puts every paragraph in it back under checking |

## Lists of figures (Word 16, both platforms)

Measured 2026-11-20; `run_list_of_figures_steps` in `scripts/live_check.py`
repeats it. A list of figures is a TOC field with `\c "Figure"`, the name the
captions' SEQ fields have.

| What | Windows | Mac |
|---|---|---|
| Where it is kept | `TablesOfFigures`, not `TablesOfContents` | `tables of figures` |
| No caption of the label | Word fills the list with its own sentence, "No table of figures entries found." | The same |
| A caption added, then `update field` on the list's field | (`TableOfFigures.Update`) | Left as it was: the new caption is not listed. The `table of figures`' `update` rebuilds it |

## Changing an equation in place (Word 16, both platforms)

Measured 2026-11-20; `run_equation_edit_steps` in `scripts/live_check.py`
repeats it.

| What | Windows | Mac |
|---|---|---|
| A numbered equation, linearized | `█(E=mc^2#(1) )`: an array holding the equation and its number, the 1 a SEQ field | The same |
| The new text put between the array's opening and "#(" | Built up centred with its number at the right margin; the numbers after it stay | The same (the page picture shows it) |
| The text from the zone's start instead | The array's opening goes, its closing " )" stays: malformed | The same |
| The SEQ Field read before the edit, after building up | "Object has been deleted": building up makes the field anew | Read before the edit too |
| A hyphen in the new text | Built up as a minus sign (x−y) | The same |

## References to equations, and text after a last equation (Word 16, both platforms)

Measured 2026-11-20; `run_equation_reference_steps` in `scripts/live_check.py`
repeats it.

| What | Windows | Mac |
|---|---|---|
| `REF` to the bookmarked SEQ field in an equation's number | The result, "2", comes into the text as math: word_list_equations lists the referring paragraph as an equation | The same |
| The same with `\* CHARFORMAT`, `\# 0` or `\* Arabic` | Text, not math | The same; `\* MERGEFORMAT` is still math |
| A new equation above, then all fields updated | The references follow: 2 becomes 3 | The same |
| The equation referred to changed (word_set_equation) | The reference still finds it | The same |
| Paragraphs inserted at the end when the last paragraph is an equation | Their text went into the equation: "Then text." became an equation of its own | The same |
| `Paragraph.Range.InsertParagraphAfter` on that last paragraph | A paragraph outside the equation; text put in it stays text | `insert paragraph` at the story's end: -1708; VBA's `InsertParagraphAfter` (the bridge) works |

## Grouping shapes (Word 16, both platforms)

Measured 2026-11-20; `run_group_steps` in `scripts/live_check.py` repeats it.

| What | Windows | Mac |
|---|---|---|
| Grouping | `Shapes.Range([...]).Group()` | Apple Events have no grouping and no group items; VBA's `Shapes.Range(...).Group` (the bridge) |
| `Shapes.Range` in VBA | An array of Variants | An array of Strings: "Invalid procedure call or argument"; an array of Variants works. The bridge's request on the Mac ends with an empty line, which is no shape name |
| The ShapeRange `Ungroup` answers | The shapes are ungrouped, but reading its items' names is refused ("Exception occurred", every time) | The same in VBA ("The specified value is out of range") |
| The shapes' names after ungrouping | The names they had in the group: read from `GroupItems` before | The same |
| A group moved by `dleft` | Its shapes move together | The same |

## Inline equations (Word 16, both platforms)

Measured 2026-11-20; `run_inline_equation_steps` in `scripts/live_check.py`
repeats it.

| What | Answer |
|---|---|
| UnicodeMath written among a paragraph's words, made a math zone (`OMaths.Add`; on the Mac `create new equation`) and built up | An inline equation: `Type` 1 (`display type` inline), set in the line's text |
| A paragraph's equations | `Range.OMaths` (on the Mac the math objects starting in it) in order: the n-th is the n-th from the start |
| Linearized, an inline equation's own range | Its UnicodeMath alone; the paragraph's text holds the words around it too |
| An inline equation's range rewritten while linear, then built up | The words around it stay; the other equations in the paragraph are as they were |
| Read back | In Word's math letters (𝐸=𝑚𝑐^2), as display equations |
| `word_get_paragraphs` on a paragraph with a built-up equation | Its structure shows as paragraph marks inside the text (𝑚\r1\r), as for display equations |

## Shapes in headers and footers (Word 16, both platforms)

Measured 2026-11-20; `run_header_shape_steps` in `scripts/live_check.py`
repeats it.

| What | Windows | Mac |
|---|---|---|
| Making a shape | `HeaderFooter.Shapes.AddShape(..., anchor)` with a header paragraph's range as the anchor | `make new shape` with a header paragraph's text as its `anchor`; where it is made (`at`) does not matter, the anchor puts it in the header |
| The document's shapes | Leave out those in headers and footers | The same: `count shapes` of the document was 0 with two in the header |
| A header's or footer's shapes | Every header's and footer's, whichever is asked | The same, through `header footer`'s `shape` elements |
| Where a shape is | `Anchor.StoryType` (7 primary header, 9 primary footer...) and `Anchor.Sections(1)` | `anchor`'s `story type` (`primary header story`...) |
| A floating picture | Made in line at the header paragraph, then `ConvertToShape` | Apple Events make a picture in line first, and `header footer` has no inline shapes: VBA's `HeaderFooter.Shapes.AddPicture` with the paragraph as its anchor (the bridge), at the picture's own size, then sized as asked |
| The VBA bridge reaching a header's shape (alt text) | - | Through its header, `Sections(n).Headers(i).Shapes(name)`: the document's `Shapes` has no item by that name ("The item with the specified name wasn't found") |

## Numbers with the chapter (Word 16, both platforms)

Measured 2026-11-21; `run_chapter_number_steps` in `scripts/live_check.py`
repeats it.

| What | Answer |
|---|---|
| A caption's number as `STYLEREF 1 \s`, a separator, `SEQ Figure \* ARABIC \s 1` (as Word's own Insert Caption with the chapter number) | Figure 1.1 under the numbered heading 1; 2.1 and 2.2 under heading 2, the count starting again |
| The same in a numbered equation's `#(1.1)`, its last 1 the SEQ field and the one before it the STYLEREF | (2.1) at the right margin; a thin space after the period on Windows, a wider one on the Mac, as Word sets a period in math |
| The separator quoted as ordinary text in the equation, `#(1"."1)` | The equation stayed in its linear form on the page (Mac): not done |
| Cross-references bookmarking from the STYLEREF to the SEQ | "Figure 2.2", "2.2" and "(2.1)" |
| A STYLEREF result on Word for Mac | "\u200e2": a left-to-right mark before the number, with every switch (\s, \n, \r, \w, \t) and by style name; the numbers the tools answer leave it out |
| A caption before any heading of the level | Word searches on and takes the next heading's number (1.1) |
| A heading level the document does not have | "Error! No text of specified style in document.": the call warns |

## Moving a shape's anchor to another paragraph (Word 16, both platforms)

Measured 2026-11-21; `run_move_anchor_steps` in `scripts/live_check.py`
repeats it.

| What | Answer |
|---|---|
| A shape's anchor | One position of its own at the start of the paragraph, which the text does not show ("One." with a shape reads 0 to 6); two shapes in a paragraph have one each |
| Its formatted text (`Range(a, a + 1).FormattedText`; on the Mac `formatted text`) put at another paragraph's start | A copy of the shape anchored there: the same name, place (from the new paragraph when measured from the paragraph), size, fill, wrap and text; the paragraphs' text unchanged |
| The shape at the old anchor deleted after | Moved: it goes with its new paragraph when text is inserted above, and the other shape of the old paragraph stays |
| There is no setter for a shape's anchor in either object model | |

## Content controls (Word 16, both platforms)

Measured 2026-11-21; `run_content_control_steps` in `scripts/live_check.py`
repeats it.

| What | Windows | Mac |
|---|---|---|
| Reaching them | `Document.ContentControls`, `ContentControls.Add(type, range)` over COM | Word for Mac's dictionary has no content control class or command; VBA's `ContentControls` (the bridge) works |
| A tag of 19,517 characters (an add-in's base64 data) | Set and read back whole | The same through VBA; it travels in the bridge's request as it is (plain ASCII) |
| A Hebrew tag, title and text | Read back as set | The same, encoded in the request |
| A control added at a collapsed range right after a word | Its text sits against the word ("is21 November"), no space added | The same |
| A new text for a control whose contents are locked | Refused until `LockContents` is false; set false, the text, true again | The same |
| `Delete(False)` / `Delete(True)` | The control goes, its text stays / goes too | The same |
| `ContentControls.Add(type, range)` around text already there, its text not set | The text stays as it was, its formatting (bold) too | The same, through the bridge |
| `Field.Unlink` | The field becomes its result's text, formatted as it was; the text starts where the field began | The same, through the bridge (AppleScript has no unlink, and no fields in notes) |
| `StoryRanges(2)` / `(3)` in a document without footnotes / endnotes | An error, caught: no such story | The same |


## Found while merging #16 to #46 (2026-12-01)

Measured on Word for Mac 16.114 and Word for Windows 16.0.20625 (Microsoft 365,
x64), each repeated in `scripts/live_check.py`.

| What | Windows | Mac |
|---|---|---|
| A paragraph style made through VBA's `Styles.Add(name, 1)` (the bridge's `AddStyle`), with the cursor in a Title | Takes the cursor's formatting at once (formatting._start_plain undoes it) | A linked style: each time its borders or shading are touched (Apple Events or VBA, as word_get_style reads them), every property it does not set itself takes the cursor's formatting (28 pt, the heading font, spacing -0.5 pt). A value set unlike its base's stays; one equal to it does not. Made as `wdStyleTypeParagraphOnly` (5), with Normal named as its base: stays as its base however often it is read |
| A table of contents with nothing to list | Word's sentence ("目次項目が見つかりません。") in Normal; a real entry in a TOC style | The same |
| Each section's header, `text object` of its primary header | | Counts its places from 0, each section's from 0 again; a header's `shapes` lists every header's shapes. The paragraph a shape is anchored to tells whose header it is in |
| Two shapes at 0 and 150 pt grouped | The group's `Left` reads -999998 (wdShapeLeft): the group sits 0.09 pt left of the margin. At 30 and 180 pt it reads 29.85 | Read as `left`, as on Windows |
| `ReadingOrder` right to left on a right-aligned paragraph | Alignment stays right (`w:jc` right, `w:bidi` added) | The same |
| word_get_paragraphs with `detail`, 200 paragraphs, without the bridge | | Stopped at its 40 s limit after 135 to 150 paragraphs; with the bridge 0.9 s |


## Tracked deletions shown in balloons (2026-12-02)

Measured on Word for Mac 16.114 and Word for Windows 16.0 (Microsoft 365,
x64), each repeated in `scripts/live_check.py` (`run_balloon_steps`). Word's
setting is the window's `View.MarkupMode`: 0 balloons, 1 inline, 2 deletions
inline with comments and formatting in balloons. Word for Mac's scripting has no
such property; VBA's (the bridge's) reads and sets it. Word for Mac's new
windows here were 0, Word for Windows' 2.

| What | Balloons (0) | Inline (1) or mixed (2) |
|---|---|---|
| A range holding a tracked deletion, `Range.Text` | The deleted words left out; a range of their positions alone reads empty | The deleted words in it |
| The deletion's own range, `Revisions(1).Range.Text` | The deleted words | The same |
| A paragraph deleted whole with tracking on, `Paragraphs.Count` and the paragraphs | Not counted: it reads as the start of the next ("Third", 2 paragraphs instead of 3) | Counted, at its place, its text all marked deleted |
| Switching `MarkupMode` for a call and back | The document is not changed (no undo step); the window shows deletions inline while the call runs | |
| The check before each call (Mac, through the bridge) | About 85 ms a call (read, switch, switch back) | About 20 ms a call (read) |

So a call works with deletions inline: `Worker.deletions_inline` switches a
window in balloons to 2 for the call and back after it, on both platforms.

## Styling inserted paragraphs (Word for Mac 16.114, 2026-12-11)

`word_insert_paragraphs` with 93 paragraphs in 55 runs of one style (headings,
body text and bullets, as agents write them) on a new document:

| What | Time | Apple Events |
|---|---|---|
| Each run's start and end asked for, its style found and set, its font reset | 3.9 to 4.9 s | 461 to 492 |
| The places from the text inserted, each style found once, the runs through the VBA bridge in one request | 0.53 s (1.05 s with the bridge loading) | 47 to 62 |
| The same without the bridge, 3 events a run | 1.9 s | 204 to 225 |
| `style of paragraphs 3 thru 5`, `start of content of text object of paragraphs 1 thru 10` | Refused (-1728) | |
| `Range.Style` set through the bridge's `let` (CallByName), by a built-in number or a name | Set | |

The places are the first paragraph's start plus each text's length in UTF-16
units and its paragraph mark; Word is asked for the last paragraph's end, and
when it disagrees (Word changed the text) each run's places are asked for.

## Finding shapes (Word for Mac 16.114, 2026-12-11)

Nine labelled shapes and eight arrows anchored at paragraph 116 of a 700-paragraph
document, as an agent drew a diagram:

| What | Before | After |
|---|---|---|
| `name of every shape` | Asked one shape at a time (12 shapes: 0.11 s) | One event (0.014 s), in the same order |
| `start of content of anchor of every shape` | | `missing value` for each: asked one at a time still |
| The headers' and footers' shapes, while a shape is made in the body | Read 4 times a shape (checking the name, before and after making it, its number) | Read once |
| A shape with text | 1.6 to 2.2 s, 170 to 242 events, about 9 more with each shape there | 1.2 s, 123 to 135 |
| An arrow | 2.0 to 2.5 s, 213 to 276 events | 1.0 s, 98 to 105 |

## Reading a style back (Word for Mac 16.114, 2026-12-11)

| What | Measured |
|---|---|
| `properties` of a style, its `font object` and its `paragraph format` | One event each, 8 to 70 ms, every property the server reads in it |
| The same values asked one by one, for the 373 styles of a new document (93 paragraph, 29 character, 247 table, 4 list) | 9,599 values, each the same as in `properties`; 79.7 s against 7.1 s |
| `word_get_style`, the 122 paragraph and character styles | The same answers; 0.43 s a style instead of 0.87 s |
| `word_set_style` on Normal (font) | 1.13 s and 104 events before; 0.7 s and 44 after |
| `count` of `Word styles` | -1708; `name local of every Word style` answers the names |

## Searching text after a table (Word for Mac 16.114, 2026-12-11)

A 200-paragraph document with a 6 x 2 table after paragraph 3 and an equation
after paragraph 160, searched by `word_format_text` with `match`:

| What | Measured |
|---|---|
| A cell's end in `content` | Two characters, `\r\x07`; one position in Word. A match after 4, 7, 10 and 18 cell marks sat that many places further on in the text than in Word; counting them off put each on its text |
| The equation (`E = mc^2`) | 12 UTF-16 units of text, 12 positions in Word: no shift |
| One paragraph after the table, before | "does not occur" in 3.6 s: the whole document searched, each match read back only further on |
| The same, after | Found in 0.42 s: the paragraph's own text searched, no reading back |
| `+10%` in the cells, before and after | Not found; 5 of 5 |
| `steady growth` in paragraphs 1 to 30, before and after | 3 of 17; 17 of 17 |

## Filling a new table (Word for Mac 16.114, 2026-12-11)

| What | Measured |
|---|---|
| Writing a cell's text, by Apple Events or through the bridge | 11 to 13 ms a cell, wherever the cell is; finding it by Apple Events 5 ms more |
| Reading a cell's text through the bridge | About 1.5 ms a cell |
| 20 writes in one bridge request with `Application.ScreenUpdating` off first | 61 ms, against 268 ms with it on |
| `ScreenUpdating` after the request that set it off | On again: Word restores it when the request ends, a failed one too |
| `ScreenUpdating` off for Apple Event writes (set in a request before them) | No gain (it is on again by then) |
| `Cell(r, c)` through the bridge | Not passed: two arguments through CallByName. `Range.Cells.Item((r - 1) * columns + c)` reaches the same cell in a new table |
| `word_insert_table`, before and after | 6 x 4: 1.28 s, 0.99 s. 20 x 5: 2.66 s, 1.06 s. 6 x 4 with column alignments: 1.72 s, 0.98 s |

## Checking that Word runs (macOS, 2026-12-11)

| What | Measured |
|---|---|
| `pgrep -x "Microsoft Word"` from Python | About 19 ms a call |
| Calls in one `word_set_style` | 20 (one before each Apple Event batch and bridge request): 0.38 s of 0.63 s |
| `os.kill(pid, 0)` on Word's process | Microseconds; ProcessLookupError once Word has quit |
| Word quit by hand between two calls | The next call answers "Word is not running" and does not start it, as before |
| Word started again by hand | A new process: the server connects to it |

## Reading formatting back in one event (Word for Mac 16.114, 2026-12-11)

| What | Measured |
|---|---|
| `properties` of a range's `font object`: 150 ranges (whole paragraphs, parts, single characters, mixed bold, colour, size and fonts) | 3,600 values, each the same as asked one by one (mixed ones `missing value` both ways); 1.6 s against 29.7 s |
| `properties` of a paragraph's `paragraph format`: 60 paragraphs of six styles with alignment, indents, spacing, line spacing and direction set | 1,740 values, each the same; 0.8 s against 14.4 s |
| `word_set_paragraph_format`, 1, 20 and 50 paragraphs | 0.49, 6.54, 15.63 s before; 0.27, 1.84, 3.98 s after; the same answers |
| `word_format_text`, 1 and 20 matches, 3 whole paragraphs | 0.39, 5.41, 0.57 s before; 0.21, 1.15, 0.27 s after; the same answers |

## Reading a font's colour (Word 16.114 on the Mac, 2026-12-11)

| Text | `color` | `color index` | `color theme index` | VBA's `Font.Color` |
|---|---|---|---|---|
| Automatic (Normal) | {0, 0, 0} | `no highlight` | `no theme color` | 0xFF000000 (wdColorAutomatic) |
| Black set by hand | {0, 0, 0} | `black` | `no theme color` | 0x00000000 |
| Heading 1 (Accent 1, darker) | {65535, 49087, 0}: #FFBF00 | `blue` | `first accent theme color` | 0xD400BFFF |
| Hyperlink style | {65535, 65535, 0}: #FFFF00 | | `hyperlink theme color` | 0xDA00FFFF |
| Red and automatic in one range | {32639, 38550, 39064}: #7F9698 | missing value | `no theme color` | 0x0098967F (wdUndefined) |
| #1F6FD0 set by hand | {7967, 28527, 53456} | `blue` (the nearest) | `no theme color` | 0x00D06F1F |
| #7F9698 set by hand | {0, 0, 0} | `no highlight` | `no theme color` | 0xFF000000: Word made it automatic |

So a theme colour, automatic and a colour differing across the range have no RGB of
their own; the server answers None for them, as `hex_of` does on Windows.

## Column widths of a table without merged cells (Word for Mac 16.115, 2026-12-15)

`scripts/probes/mac_table_widths_mixed.py`, and the calls of a table built with
`word_insert_table` (`column_widths` 150, 230, 88) and then formatted with
`word_format_table_cells`:

| Table | `uniform` | Reaching `columns[i]` | Setting the widths |
|---|---|---|---|
| New, then columns of other widths set | true | Each column | Set |
| Made with `column_widths`, before formatting | true | Each column | Set |
| Its cells' borders set (`word_format_table_cells` with `borders`) | false | Each column; every cell 150, 230, 88 | Set (138, 255, 75), where the server had refused it as merged |
| Cells merged across a row | false | -1728 | Refused |
| Cells merged down a column | false | Each column | Set |

Through the server (the probe's second part), with the bridge on and off:

| Step | Before | After |
|---|---|---|
| `word_delete_table_columns` on the bordered table, bridge off | Refused as merged | Deleted |
| `word_set_table` with `style` and `column_widths` after a merge across a row | Refused, the style already set ("Table Grid") | Refused before anything changes ("Table Normal" kept) |

So `uniform` does not say whether cells are merged, as on Windows: the server
reaches every column first, before changing anything, and refuses only when
Word cannot (-1728); any other failure is answered as it is.
