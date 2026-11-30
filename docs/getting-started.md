# Getting started

How to add the library to a project, open or create a document, and find your way around its objects.

Back to the [guide](README.md).

## Requirements

- Any platform that DocumentFormat.OpenXml supports and that .NET Standard 2.0 covers: .NET 11, .NET 10, .NET 8 and later, .NET Core, and .NET Framework 4.6.1 and later (the package has builds for `net10.0`, `net11.0`, `net8.0` and `netstandard2.0`).
- `DocumentFormat.OpenXml` 3.x (restored automatically)

Building this repository needs the .NET 11 SDK, and running all its tests needs the .NET 10 and .NET 8 runtimes and, on Windows, .NET Framework 4.8 (see [CONTRIBUTING.md](../CONTRIBUTING.md)).

## Install

```bash
dotnet add package E2e4.OpenXml.Wrappers
```

## Open, create and save documents

```csharp
using OpenXml.Wrappers.Word;

using (WordprocessingDocumentWrapper document = WordprocessingDocumentWrapper.Open("report.docx", isEditable: true))
{
    foreach (ParagraphWrapper paragraph in document.Paragraphs)
    {
        Console.WriteLine(paragraph.Text.TrimEnd('\r'));
    }

    document.Bookmarks["Title"].Range.Text = "Quarterly report";
    document.Save();
}
```

`Create` makes a new document (at a path or in a stream), which is what Word 365 writes for a new blank document: its styles, the current Office theme (Aptos), settings and document properties, with the paper size, header distance, language and separators taken from `CultureInfo.CurrentCulture` as Word takes them from Windows. `SaveAs` then writes a copy to a new file. Editable documents are saved when disposed or closed, unless you close with `Close(SaveOptions.DoNotSaveChanges)`. `SaveAs(path, SaveFormat)` also writes the macro-enabled and template formats.

A document has `Name`, `FullName`, `Path` and `ReadOnly`, `Characters`, `Words` and `Sentences`, `ComputeStatistics` (words, characters, paragraphs; lines and pages depend on the layout and throw `NotSupportedException`), `TrackRevisions` (it can be read and switched off, not on; see [Not supported](differences-from-word.md#not-supported)), `CompatibilityMode`, `Protect`/`Unprotect`/`ProtectionType` (with a password), `Variables` (shown by a `DOCVARIABLE` field) and `PageSetup`, which reads the first section and sets every section. New documents are marked as Word 2013+ (`compatibilityMode` 15), so Word does not open them in Compatibility Mode.

## Starting from an application

Code ported from Word can start from an application, which keeps the open documents together (there is no program behind it):

```csharp
using Document = OpenXml.Wrappers.Word.WordprocessingDocumentWrapper;
using Range = OpenXml.Wrappers.Word.RangeWrapper;

using (ApplicationWrapper app = new ApplicationWrapper { UserName = "A. Writer", UserInitials = "AW" })
{
    Document document = app.Documents.Add();          // Document1, not saved anywhere yet
    app.Selection.TypeText("Hello");                  // the selection of app.ActiveDocument
    document.Comments.Add(document.Range(0, 5), "Check");   // by A. Writer
    document.SaveAs("hello.docx");
}
```

`Documents` has `Add`, `Open`, `Count`, `Save`, `Close` and an indexer by 0-based index or by name. Documents made by `Open` or `Create` have an application of their own (`Document.Application`).

## Navigation

`Paragraph.Next()` / `Previous()` walk the paragraphs of the document in order, through table cells, and return `null` at either end. `Row.Next()` / `Previous()` / `IsFirst` / `IsLast` and `Cell.Next()` / `Previous()` work within a table (a cell's neighbour wraps to the adjacent row). `Range.Duplicate()` returns a new range over the same text; `Collapse`, `SetRange`, `MoveStart`, `MoveEnd`, `Move` and `Expand` move through characters, words, sentences and paragraphs (see [Character ranges](ranges.md#character-ranges)).

## Parent

Every wrapper and collection has a `Parent` that answers "what contains me": a cell's is its row, a row's and a column's its table, a table's the table it is nested in (or null), and the table collections' the table. A paragraph's, bookmark's and comment's `Parent` is a `RangeWrapper` over the element that contains it (the table cell or body, or the paragraph), and the paragraph, bookmark and comment collections return the `RangeWrapper` they were taken from.

## Next

- [Differences from the Word object model](differences-from-word.md): read this before porting VBA.
- [Examples](examples.md): 21 runnable samples, from one object to a whole report.
