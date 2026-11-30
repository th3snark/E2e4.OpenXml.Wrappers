# Sections, headers and footers, styles and properties

The parts of a document around its text: sections and page setup, headers and footers, styles, and document properties.

Back to the [guide](README.md).

## Sections and page setup

`document.Sections` lists the sections in order (a document always has at least one). `Section.PageSetup` has `PageWidth`, `PageHeight`, `Orientation` (changing it swaps the size, as Word does), `TopMargin`, `BottomMargin`, `LeftMargin`, `RightMargin`, `Gutter`, `HeaderDistance`, `FooterDistance`, `SectionStart` and `DifferentFirstPageHeaderFooter`, all in points, and also `PaperSize`, `VerticalAlignment`, `SuppressEndnotes`, `MirrorMargins`, `GutterPos`, `LineNumbering`, `TextColumns` and `Borders` (page borders). A section without a setting reads Word's defaults (Letter, 72 point margins) and writes the setting when you set it. `Section.Range` is the text of the section, `Sections.Add(range, start)` ends a section with a break and returns the new one, and `Sections.First`/`Last` are there. A header or footer has `Exists` (settable), `LinkToPrevious`, `Range` and `PageNumbers` (`Add`, `RestartNumberingAtSection`, `StartingNumber`, `NumberStyle`).

`Document.PageSetup` reads the first section and sets every section.

## Headers and footers

`section.Headers[HeaderFooterIndex.Primary]` (also `FirstPage` and `EvenPages`) and `section.Footers[...]` give a `HeaderFooter` with `Range`, `Exists`, `LinkToPrevious`, `IsHeader`, `Index` and `Parent`. They are indexed by `HeaderFooterIndex` as in Word, not by position, and the collections always hold the three kinds.

```csharp
document.Sections[0].Headers[HeaderFooterIndex.Primary].Range.Text = "Quarterly report";
FieldWrapperCollection fields = document.Sections[0].Footers[HeaderFooterIndex.Primary].Range.Fields;
```

`Range` of a header or footer that the section and the sections before it do not have gives an empty one to read and write, as in Word; it is not `Exists`, and is left out of the saved file unless something was written to it (take the range again after a save); a section without its own shows (and edits) that of the nearest earlier section, as `LinkToPrevious` says. `LinkToPrevious = false` gives the section a copy of what it was showing; `true` removes its own. `Exists` is true only for a header or footer the section has of its own. A header range supports `Text`, `InsertBefore`/`InsertAfter`, `Find`, `Font`, `Fields` and the other paragraph-level features; setting `Text` replaces the content with one plain paragraph per line.

Creating a first-page header does not switch on `DifferentFirstPageHeaderFooter`, and even-page headers only show when the document's odd/even setting is on: `section.PageSetup.OddAndEvenPagesHeaderFooter = true` (a setting of the whole document).

## Styles

`document.Styles` lists the styles (`Name`, `StyleId`, `Type`, `BuiltIn`, `BaseStyle`, `NextParagraphStyle`), looks them up by name or id, and has `Add(name, type)`; `Style.Delete()` deletes one. As in Word, the built-in styles always exist: `Styles["Heading 1"]`, `Styles[BuiltInStyle.Heading1]` and `Range.Style = "Heading 1"` work on a new document, and the definition (with the styles it is based on) is added to the document when it is asked for or applied. `Name` is the name Word shows ("Heading 1"), whatever the document stores ("heading 1"), and a built-in style is also found by the stored name. Built-in and default styles cannot be deleted; deleting a style removes the references to it. `Style.Font` and `Style.ParagraphFormat` work like the range versions, reading what the style gets from the styles it is based on and the document defaults (`.Direct` reads only the style itself); setting a value to null removes it.

Applying styles to text is described under [Ranges](ranges.md#editing-a-range), and the name and object forms of `Style` under [Differences from the Word object model](differences-from-word.md#differences).

## Document properties

`document.BuiltInDocumentProperties` has `Title`, `Subject`, `Author`, `Keywords`, `Comments`, `Category`, `LastAuthor`, `CreationDate`, `LastSaveTime`, `Company`, `Manager`, `Template`, `Revision`, `Language`, `ContentStatus`, `LastPrintDate`, `TotalEditingTime`, `HyperlinkBase`, `ApplicationName` and the stored counts `Pages`, `Words`, `Characters`, `Lines` and `Paragraphs`; a property can also be found by the name Word gives it (`BuiltInDocumentProperties["Last Author"]`). `document.CustomDocumentProperties` holds the custom properties: `Add(name, type, value)` (types `Boolean`, `Date` in UTC, `FloatingPoint`, `Number`, `Text`), lookup by name (ignoring case) or position, `Exists`, and `Value`, `Type`, `Name` and `Delete()` on each. Looking never creates the part, and the link-to-content option of Word is not supported.
