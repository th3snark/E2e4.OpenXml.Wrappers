# Ranges

Editing, formatting and finding text through `RangeWrapper`, Word's `Range`, whether it covers whole elements or a span of characters.

Back to the [guide](README.md).

## Editing a range

A `RangeWrapper` can be edited much as a Word `Range` can:

```csharp
RangeWrapper range = document.Bookmarks["Summary"].Range;

range.InsertBefore("Note: ");
range.InsertAfter(" (draft)");

range.Font.Bold = true;
range.Font.Size = 11;               // points
range.Font.Color = "C00000";        // red, green, blue as hex; or ColorHelper.RGB(192, 0, 0), or NamedColor.Red
range.ParagraphFormat.Alignment = ParagraphAlignment.Justify;
range.ParagraphFormat.SpaceAfter = 6;   // points
range.Style = "Heading 2";

// Find and replace, in a range, a table or the whole document.
document.Content.Find.Execute("colour", matchCase: true, replaceWith: "color", replace: ReplaceMode.All);

document.Paragraphs[3].Range.Delete();
```

| Member | Notes |
| --- | --- |
| `InsertBefore`, `InsertAfter` | Inside the markers of a bookmark or comment range. `InsertBefore` on a paragraph, table cell or the document puts the text in the first paragraph; `InsertAfter` on a table cell or the document puts it before the mark of the last paragraph, and on a paragraph it puts it at the start of the next paragraph, as in Word (the last paragraph of a body, header, footer or cell has none, so there it goes before the mark). Not supported for tables and rows. |
| `Delete` | `Delete(unit, count)` deletes units after a collapsed range (before it for a negative count) and returns how many it deleted. `Delete()` removes paragraphs, rows and tables; empties table cells and the document (a cell and the body must keep a paragraph); removes the runs of a bookmark or comment range. Bookmarks and comments anchored in deleted content are removed with it. |
| `Find` | `Execute` returns whether the text was found and narrows the range to the match. A replacement keeps the formatting of the first character it replaces. Matches can span runs and paragraphs. `Forward = false` searches backwards, `Wrap = FindWrap.Continue` carries on through the rest of the story, and `MatchWildcards` takes Word's patterns (`?`, `*`, `[a-z]`, `[!x]`, `<`, `>`, `@`, `{n,m}` and groups used as `\1` in the replacement); `^&` in the replacement is the found text, and `^w`, `^#`, `^$` and `^?` find white space, a digit, a letter or any character. `Execute` takes Word's parameters in Word's order, and one that is left out leaves the property as it is. Matching the sound or forms of a word is not supported. `Font`, `ParagraphFormat`, `Style` and `Highlight` of `Find` search for formatting (with no `Text` the stretches of text that have it), and those of `Replacement` format what is replaced (with no replacement text the found text stays and is formatted, as in Word); `Format` is true unless it is set to false, and `ClearFormatting()` takes the formatting away. See [Character ranges](#character-ranges). |
| `Font` | `Bold`, `Italic`, `Underline` (an `UnderlineStyle`) and `UnderlineColor`, `StrikeThrough`, `DoubleStrikeThrough`, `Superscript`, `Subscript`, `AllCaps`, `SmallCaps`, `Hidden`, `Emboss`, `Engrave`, `Outline`, `Shadow`, `Spacing`, `Scaling`, `Position`, `Kerning`, `Size`, `Name` and `Color`, and `Reset()`. Applies to the characters of the range, splitting runs where it starts and ends in the middle of one. |
| `ParagraphFormat` | `Alignment`, indents, `SpaceBefore`, `SpaceAfter`, `LineSpacing`, `LineSpacingRule`, `KeepWithNext`, `KeepTogether`, `PageBreakBefore`, `WidowControl`, `OutlineLevel`, `NoLineNumber`, `MirrorIndents`, `Hyphenation`, `SpaceBeforeAuto`, `SpaceAfterAuto`, `TabStops` (`Add(position, alignment, leader)`, `ClearAll()`, and `Position`, `Alignment`, `Leader` and `Clear()` on each) and `Reset()`, in points. The paragraph carries the same properties itself (`Paragraph.Alignment`, `Paragraph.Style` and so on), and `Paragraphs.Format` and `Paragraphs.Style` apply to all of them. |
| `InsertBreak` | `range.InsertBreak(BreakType.PageBreak)` and the column, line and section break types: a page, column or line break replaces a span (collapse it to keep the text), and a section break goes immediately before the range. |
| `Style`, `StyleObject` | A paragraph or character style by name, or as a `Style` object. `Table.Style` and `Table.StyleObject` set a table style. |
| `InsertParagraphAfter`, `InsertParagraphBefore` | Add an empty paragraph next to a paragraph, table, bookmark, comment, table cell, the document or a header/footer, and return it. |

`Font` and `ParagraphFormat` properties are `null` when the range has mixed values, and setting one to `null` removes the direct formatting. Reads give what Word reports: the document defaults, the table style, the paragraph style, the character style and the direct formatting, each over the one before (toggle properties such as bold switch on and off between those styles, as in Word). `Font.Direct` and `ParagraphFormat.Direct` read only the direct formatting. The conditional formatting of table styles, the indents of numbering levels and tints and shades of theme colours are not taken into account.

Markup is written as Word writes it: a value the text has anyway from its styles is not written, runs of the same formatting are merged, and a new paragraph takes its formatting by Word's rules.

## Character ranges

A range is either made of whole elements (a paragraph, table, bookmark and so on) or, as in Word, a span of characters. `range.Start` and `range.End` are integer positions counted from the start of the text, which is the main text of the document or one header, footer or comment (a range in a header counts from the start of that header). A position counts each character, each tab and line break, each end of paragraph (which is also the end of a table cell for the last paragraph of a cell) and each end of table row. Fields, pictures and references count too (see [Positions count what Word counts](#positions-count-what-word-counts)).

```csharp
RangeWrapper range = document.Range(6, 11);       // 'world' in 'Hello world'
range.Font.Bold = true;                            // splits the run; nothing else is touched
range.Text = "there";                              // replaces the text, keeping the formatting
range.Collapse(CollapseDirection.End);             // an insertion point
range.InsertAfter(", friend");

RangeWrapper paragraph = document.Paragraphs[2].Range;
paragraph.Words[3].Font.Italic = true;             // Characters, Words and Sentences are ranges
paragraph.MoveEnd(TextUnit.Word, 2);               // MoveStart, MoveEnd, Move, Expand and SetRange
```

### Moving and measuring

`document.Content` is the whole document and `document.Range(start, end)` a span of it. `SetRange`, `Collapse`, `MoveStart`, `MoveEnd`, `Move` and `Expand` turn a range of elements into a span in place, as in Word, and `Duplicate()` copies one. Indexes of the `Characters`, `Words` and `Sentences` collections are 0-based. A word includes the spaces after it, a sentence the spaces after its full stop and the paragraph marks that follow it, and a word or sentence only partly inside the range is included whole. `StartOf`/`EndOf` (with `Movement.Move` or `Extend`), `Next`/`Previous`, `MoveUntil`/`MoveWhile` (and their `Start` and `End` forms), `IsEqual`, `InRange`, `InStory`, `WholeStory` and `ComputeStatistics` work as in Word, including the numbers they return.

### More font and paragraph members

`Font` also has the complex script and East Asian members (`BoldBi`, `SizeBi`, `NameFarEast`, `NameBi` and so on), `EmphasisMark`, `Grow`, `Shrink` and `Duplicate`. `Paragraph` and `ParagraphFormat` have `OpenUp`/`CloseUp`, `Space1`/`Space15`/`Space2`, `Indent`/`Outdent`, `TabIndent`, `TabHangingIndent`, `ReadingOrder` and the East Asian switches. `Paragraph.Borders`, `Paragraph.Shading`, `Font.Borders` and `Font.Shading` set borders and shading as in Word. `Paragraphs` forwards the paragraph format to every paragraph, and `OutlineDemote`/`OutlinePromote` move headings.

The table members that work on a range (`Range.ConvertToTable`, and `Cells`, `Rows` and `Columns` as formatting collections) are described under [Tables](tables.md#cells-rows-and-columns-together).

### Copying content and other members

`FormattedText` (`target.FormattedText = source.FormattedText` copies content, also to another document), `WordOpenXML`, `InsertXML`, `InsertFile`, `ImportFragment` and `ExportFragment` copy content between ranges, files and XML. `Case`, `InsertSymbol`, `InsertAlignmentTab`, `InsertDateTime`, `Information` (the types that do not depend on the layout of pages), `BookmarkID`, `PreviousBookmarkID` and `Sections` are there too. `TextRetrievalMode` makes `Text` show field codes or leave out hidden text, and `Document` and `Parent` give the document the range is in.

### Editing a span

- A span is made of whole runs when it is used: reading or changing the formatting of part of a run, or deleting part of one, first splits the run in two. That does not change how the document looks, and it means `Font`, `Style` and `Find` work on exactly the characters of the range.
- **Find** narrows the range to the match when it finds the text, so a loop works as in VBA: `while (range.Find.Execute("text")) { range.Font.Bold = true; }` carries on from the end of each match up to the end of the range it started in (a collapsed range is searched to the end of the text). A match can span paragraphs and the text can use `^p` (paragraph mark), `^t` (tab), `^l` (line break), `^m` (page break) and `^^` (a caret). After a replace all the range keeps its start and covers the same region with the replacements in it.
- `InsertBefore` and `InsertAfter` on a span insert at its start or end and grow the range to include the text, and a carriage return in the text starts a new paragraph. `Delete` removes the characters: a range that takes in paragraph marks joins the paragraphs, whole paragraphs, rows and tables go, the end of a table cell stays, and a field that is only partly in the range is removed whole. `Bookmarks.Add`, `Comments.Add`, `Fields.Add`, `Style`, `ParagraphFormat` (which applies to every paragraph the range touches) and `InsertParagraphAfter` all work on a span, including a collapsed one.
- `Text` of a table row or table cannot be set.

### A range follows its text

The ends of a span are tied to the text itself, not to numbers, so when text is inserted or removed before, inside or after a range the range stays on the same text, however the change was made: through another range, through the other wrappers or directly with the Open XML SDK. Text inserted inside a range is part of it. If the text a range covered is removed through the library the range collapses to where it was. If it is removed behind the library's back (by deleting a paragraph element with the SDK, say) the range falls back on the pieces of text it remembers around its ends, the nearest eight on each side (and some farther ones for ranges made with `SetRange` or `Document.Range`), and collapses to the nearest that is still there: exactly where the text was when up to about eight pieces went (a few words, or a paragraph), and roughly when more did. Only if all of those are gone as well does it keep the position it last had. Ranges can be made and used from several threads (like the Open XML SDK, the document itself must not be changed from several at once).

### Cost

Reading `Start` and `End` counts through the story up to the range (nothing is built, so it is quick, but it takes as long as the distance from the start of the story); reading the positions of thousands of ranges of a big document one by one is slow (a bulk reader exists internally and is not part of the public API yet). Everything else looks only at the part of the document involved: formatting, replacing, inserting, deleting, `Words` and `Sentences`, `Collapse`, `Expand`, bookmarks and comments work on the paragraph, table cell or table the range is in, or for a range from one paragraph to another on the blocks between them; moving by units (`MoveStart`, `MoveEnd`, `Move`) walks the paragraphs it crosses; text with carriage returns makes paragraphs one at a time; and `Find` carries on from where it stopped, one paragraph at a time (a text with `^p` in it is searched a few paragraphs at a time). Looping over the matches of a document of thousands of paragraphs takes about a second. Only a range of a whole document does work on all of it, which it cannot avoid.

### Positions count what Word counts

Besides the text, each tab and break, each end of paragraph and of table row, a position is taken by the begin, separator and end of a field and by each character of its code, and by each picture, drawing, embedded object, symbol and footnote, endnote or comment reference. These show no text, so `Text` leaves them out and `Words` and `Sentences` pass over them, but they count for `Start`, `End`, `Characters` and `SetRange`. A field written as a single element (`w:fldSimple`) is counted the same way (the code comes from its attribute); its begin, code and separator cannot be split, so deleting part of them deletes the whole field, as in Word. A hyperlink is counted as the field Word makes of it (its address or place, frame and tip go into a code of the form `HYPERLINK ... \h`), a content control takes a position at each end, text deleted while changes were tracked takes positions but shows no text, and a comment reference takes one position. These counts were checked against Word on the sample documents. Known differences: Word updates fields marked dirty when it opens a document, which changes lengths; a `REF` field with `\h` takes one more position in Word; text in math zones, VML text boxes and block-level content controls are not counted as Word counts them; and the range of a comment body is relative to the comment, not numbered across all comments as in Word. Editing across the edge of a table follows Word too: a range that takes in part of a table and runs outside it cannot be deleted or have its text replaced (`InvalidOperationException`).

### The edges of tables and paragraphs follow Word

Checked against Word. Text put at the end of a table row, where none can go, goes at the start of the paragraph after the table. Deleting the end of a paragraph joins it to the next: the joined paragraph keeps the formatting of the first, unless the first is deleted whole, when the second's remains. A delete that crosses the edge of table cells throws `InvalidOperationException` (Word: "Cannot edit Range.") unless the range is whole cells, which are cleared and kept; a table that is the whole range is cleared too, and one with text around it in the range is removed. Setting `Text` on a range that crosses a cell edge replaces only what is in the first cell.
