# Differences from the Word object model

What to expect when you come from Word VBA, and what the library does not do.

Back to the [guide](README.md).

## Differences

The API follows the shape of the Word object model, but it is C# over Open XML rather than Word itself, so some things differ:

- **Indexes are 0-based.** `Paragraphs[0]` is the first paragraph, where Word's `Paragraphs(1)` is. This applies to every collection, to `Index`, `RowIndex` and `ColumnIndex`, and to `Table.Cell(row, column)`. There is no `Item()` method; use the indexer. An index out of range throws `ArgumentOutOfRangeException`. `Bookmarks["name"]` returns `null` when the bookmark does not exist.
- **Collections are `IEnumerable<T>`**, so `foreach` and LINQ work without casts. Enumeration works on a snapshot taken when it starts, so it is safe to delete items while enumerating. `Count` and the indexers are live: they look at the document each time.
- **A range is made of elements or of a span of characters.** `Range.Start` and `Range.End` are character positions as in Word (see [Character ranges](ranges.md#character-ranges)); the Open XML elements that bound a range of elements are `StartElement` and `EndElement`. `document.Content` is the whole document, because `document.Range(start, end)` is a span of it.
- **Wrappers compare by the item they wrap.** Two wrappers of the same paragraph, table, bookmark and so on are `==` and have the same hash code, even though each property access creates a new wrapper.
- **Units are points**, as in Word, for every width, height, indent and spacing: `ParagraphWrapper.SpaceBefore`/`SpaceAfter`, `Cell.Width`, `Column.Width`, `Table.Width`, `Table.PreferredWidth`, `Row.Height`, `Font.Size`, `ParagraphFormat` and `PageSetup`. The internal helpers that work on Open XML elements keep Open XML's own units (twips, called dxa there).
- **`Range.Text` uses Word's markers**: `\r` ends a paragraph, `\a` ends a table cell, `\r\a` ends a table row, `\v` is a line break and `\f` a page break. Reading text is supported for every kind of range. Setting it is supported for table cells, paragraphs, bookmarks, headers and footers, the whole document and spans of characters; rows and tables throw `InvalidOperationException`.
- **Colours are `WordColor` values.** Word's colour properties hold a number made by `RGB(r, g, b)`; here `Font.Color`, `Border.Color` and the `Shading` colours take a `WordColor`, which converts implicitly from a six digit hex string (`"C00000"`, or `"auto"`), from `ColorHelper.RGB(192, 0, 0)` (the same number as the VBA function) and from a `NamedColor` (the values of `WdColor`), and which has `Hex`, `Red`, `Green`, `Blue` and `Value`. `Font.ColorIndex`, `Border.ColorIndex` and `Shading.BackgroundPatternColorIndex`/`ForegroundPatternColorIndex` use the sixteen colours of `ColorIndex` (`WdColorIndex`).
- **The width of a table follows its columns**, as in Word: `Column.Width` and adding or deleting a column update each cell and the fixed or percentage width of the table, and an automatic width becomes fixed once the columns no longer fit. A column added to a table that fills the page therefore makes it wider than the page, so give the columns widths that fit. Widths go up to 1584 points, as in Word. `Cell.Width` only sets the width that cell asks for; Word also changes the grid and the width of the table.
- **Applying a paragraph style removes direct formatting**, as in Word: the paragraph's direct paragraph formatting, what the style gives the text anyway, and the commonest other value of each kind of character formatting if it covers about half of the paragraph or more. Set direct formatting after the style.
- **Line widths** are points (0.25 to 12, rounded to eighths) or a `BorderLineWidth` such as `Pt150` (the values of `WdLineWidth`), both converted to a `LineWidth`. A border that is not set reads as `LineWidth.None`.
- **Styles are names, and objects.** `Range.Style`, `Paragraph.Style` and `Table.Style` get and set the name of the style as a string (names are matched without regard to case); `StyleObject` on the same types gets and sets the `Style` object that Word's `Style` property gives (`range.StyleObject = document.Styles[BuiltInStyle.Heading1]`). `Style.BaseStyleObject` and `NextParagraphStyleObject` do the same for the styles a style refers to.
- **A `null` formatting value means "mixed" or "not set".** `Font`, `ParagraphFormat` and the formatting properties of a paragraph (`Alignment`, `LeftIndent`, `SpaceBefore`, `KeepWithNext` and so on) are nullable. A read gives `null` where the range has different values, and setting `null` removes the direct formatting.
- **`Fields.Add` adds after a range that is not collapsed**, by the rules of `InsertAfter`, where Word replaces the range with the field. Collapse the range first to get the same result in both. Matching Word would change what existing callers get, so it waits for the next major version (#106).
- **Not everything is implemented.** Features that are not supported throw `NotSupportedException`, `NotImplementedException` or `InvalidOperationException` rather than doing nothing, for example adding a comment to a range other than a bookmark, paragraph, table cell, row, table, document or span.

## Not supported

**Needs a layout engine.** Nothing here measures or paginates text, so `Pages` and `Lines` statistics (`ComputeStatistics`), the page and line items of `Range.Information`, movement of the selection by lines or screens, printing and spelling are not available. Fields that depend on layout (`PAGE`, `NUMPAGES`, `PAGEREF`, `TOC`) are left for Word to update; `Fields.Update` does not compute them and `Field.Update` returns `false`.

**Objects that do not exist yet.** Content controls of kinds other than rich text, text, lists, dates and check boxes, shapes added in later versions of Office (the heptagon, the decagon, the pie, the math signs), groups of pictures and groups in groups, and revisions (`Revisions`).

**Known limits of objects that do exist.**

- `Find` cannot match sounds-like or word forms (it throws `NotSupportedException`).
- **Tracked changes are not supported.** Edits made through the library are never recorded as revisions. `Document.TrackRevisions` can be read, and switched off, but setting it to true when it is off throws `NotSupportedException`, so that a document is never marked as tracking changes while being edited without tracking. A document that already tracks changes keeps the setting, and text that others have tracked is counted in positions as Word counts it. Recording revisions (and a `Revisions` object) is planned and will not need any change to code that works today.
- Legacy horizontal merges (`hMerge`) are converted to `gridSpan` when a table is changed; `Cell.Delete` shifts cells left or up.
- `Field.Code` and `Field.Result` have `Text`, `Range` (a span of their characters; the range of a simple field's code is empty) and `Font`. A range of a code does not show the code in its `Text`, as in Word.
- `PageNumber.Alignment` can only be read, and `Document.PageSetup` forwards only the common members (columns, line numbering and page borders are set per section).
- `Document.Saved`, `Final`, `Compatibility` and `RemoveDocumentInformation` are not implemented.
