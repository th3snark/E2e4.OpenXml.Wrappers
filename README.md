# E2e4.OpenXml.Wrappers

[![NuGet](https://img.shields.io/nuget/v/E2e4.OpenXml.Wrappers.svg)](https://www.nuget.org/packages/E2e4.OpenXml.Wrappers) [![CI](https://github.com/th3snark/E2e4.OpenXml.Wrappers/actions/workflows/ci.yml/badge.svg)](https://github.com/th3snark/E2e4.OpenXml.Wrappers/actions/workflows/ci.yml) [![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

<img src="assets/icon.png" alt="E2e4.OpenXml.Wrappers icon" width="96" align="right" />

A .NET library that wraps the [Open XML SDK](https://github.com/dotnet/Open-XML-SDK) WordprocessingML types in a Word-object-model-like API: `Range`, `Paragraphs`, `Tables`, `Bookmarks`, `Comments` and friends.

## What it is for

The Open XML SDK gives complete, exact access to a `.docx` file, but it works at the level of the file format: a visible paragraph is a `w:p` holding `w:r` runs holding `w:t` text, a merged cell is a `gridSpan` plus a `vMerge`, and the element order is fixed by the schema. That is the right level for a general tool, and a poor one for the common job of "open this document, change these things, save it".

People who have written Word macros already know a better vocabulary: `ActiveDocument.Tables(1).Cell(2, 3).Range.Text`, `Range.Find.Execute`, `Bookmarks("Total").Range`, `Range.Font.Bold`. This library offers that vocabulary over Open XML, so code (and the people writing it) can work with the document as Word presents it, **without Word installed**, on a server, in a container or in a build pipeline.

- **Familiar names**: `Range`, `Paragraphs`, `Tables`, `Rows`, `Cells`, `Columns`, `Bookmarks`, `Comments`, `Fields`, `Sections`, `PageSetup`, `Styles`, `Headers`/`Footers`, `BuiltInDocumentProperties`.
- **Safe by construction**: output follows the schema order, so documents open in Word without repair. The sample documents are validated with the SDK's `OpenXmlValidator` in the test suite and have been opened in Word itself.
- **Markup follows Word**: what the library writes is compared with what Word itself writes for the same operation, so documents look as if Word made them.
- **Not a replacement for the SDK**: every wrapper exposes the element it wraps, so you can drop down to the SDK for anything the library does not cover and carry on.
- **Honest about the gaps**: where Word's behaviour is not implemented the library throws rather than quietly doing something else (see [Differences from the Word object model](docs/differences-from-word.md)).

Typical uses: filling templates and mail merges, generating reports, invoices and agreements from data, find and replace across documents, reviewing documents by adding comments, and porting existing Word VBA to a service.

## Install

```bash
dotnet add package E2e4.OpenXml.Wrappers
```

Runs on .NET 8, 10 and 11, and anywhere .NET Standard 2.0 does, including .NET Framework 4.6.1 and later. Its only dependency is `DocumentFormat.OpenXml` 3.x.

## Quick start

Open a document, read it, change it and save it:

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

Edit and format a range much as a Word macro would:

```csharp
RangeWrapper range = document.Bookmarks["Summary"].Range;

range.InsertBefore("Note: ");
range.Font.Bold = true;
range.Font.Size = 11;               // points
range.Font.Color = "C00000";        // or ColorHelper.RGB(192, 0, 0), or NamedColor.Red
range.ParagraphFormat.SpaceAfter = 6;
range.Style = "Heading 2";

document.Content.Find.Execute("colour", matchCase: true, replaceWith: "color", replace: ReplaceMode.All);
```

Code ported from Word can start from an application, which keeps the open documents together (there is no program behind it):

```csharp
using Document = OpenXml.Wrappers.Word.WordprocessingDocumentWrapper;

using (ApplicationWrapper app = new ApplicationWrapper { UserName = "A. Writer", UserInitials = "AW" })
{
    Document document = app.Documents.Add();          // Document1, not saved anywhere yet
    app.Selection.TypeText("Hello");                  // the selection of app.ActiveDocument
    document.Comments.Add(document.Range(0, 5), "Check");   // by A. Writer
    document.SaveAs("hello.docx");
}
```

`WordprocessingDocumentWrapper.Create` makes a new document as Word 365 writes a new blank one (its styles, theme and settings).

## What it covers

- **Documents**: open, create (at a path or in a stream), save and save as (including macro-enabled and template formats), protection, variables, statistics, and an `Application`/`Documents` facade. [Getting started](docs/getting-started.md)
- **Ranges**: Word's `Range` over elements or over a span of characters, with `Start`/`End` positions counted as Word counts them; insert, delete, move and expand; `Characters`, `Words` and `Sentences`; copying formatted content between ranges and documents. [Ranges](docs/ranges.md)
- **Find and replace**: across runs and paragraphs, backwards or wrapping, Word's wildcards and special characters, and finding or replacing formatting. [Ranges](docs/ranges.md#editing-a-range)
- **Formatting**: `Font`, `ParagraphFormat`, tab stops, borders and shading, reading effective formatting from styles as Word does. [Ranges](docs/ranges.md#editing-a-range)
- **Tables**: add, merge, split, sort, convert to and from text, rows, columns, widths, shading, borders and formulas. [Tables](docs/tables.md)
- **Sections, headers and footers, styles and properties**: page setup, page numbers, built-in and custom styles, built-in and custom document properties. [Document structure](docs/document-structure.md)
- **Bookmarks, comments, fields and indexes**: bookmarks with Word's naming and sorting, threaded and resolved comments, fields that update without Word where they can, and indexes built from `XE` entries. [Bookmarks, comments, fields and indexes](docs/bookmarks-comments-fields.md)

## Things to know

- **Indexes are 0-based**: `Paragraphs[0]` is Word's `Paragraphs(1)`.
- **Sizes are in points**, as in Word.
- **A `null` formatting value means "mixed" or "not set"**, and setting `null` removes direct formatting.
- **There is no layout engine**, so pages and lines are not available and layout fields (`PAGE`, `TOC`) are left for Word to update ([E2e4.Office.Reflow](https://github.com/th3snark/E2e4.Office.Reflow) can fill them in without Word, through Microsoft Graph). Edits are never recorded as tracked changes.
- **Unsupported features throw** rather than doing nothing.

All the details are in [Differences from the Word object model](docs/differences-from-word.md).

## Documentation

| Page | What it covers |
| --- | --- |
| [Getting started](docs/getting-started.md) | Requirements, opening, creating and saving documents, navigation |
| [Differences from the Word object model](docs/differences-from-word.md) | What differs from Word VBA, and what is not supported |
| [Ranges](docs/ranges.md) | Editing, formatting, find and replace, character spans |
| [Tables](docs/tables.md) | Structure, merging and splitting, formatting and borders |
| [Sections, headers and footers, styles and properties](docs/document-structure.md) | Page setup, headers and footers, styles, document properties |
| [Bookmarks, comments, fields and indexes](docs/bookmarks-comments-fields.md) | Bookmarks, comments, fields, indexes |
| [Examples](docs/examples.md) | 21 runnable samples, from one object to a whole report |
| [Changelog](CHANGELOG.md) | Release history |

## Related projects

- [E2e4.Office.Reflow](https://github.com/th3snark/E2e4.Office.Reflow) ([NuGet](https://www.nuget.org/packages/E2e4.Office.Reflow)) works out what needs the pages laid out, through Microsoft Graph: TOC and `PAGEREF` page numbers, `PAGE` and `SECTIONPAGES`, index page numbers (through `IndexWrapper.Update(Func<RangeWrapper, string>)`), PDF output and Excel recalculation. It uses this library to edit the documents.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) for building, testing and the conventions, and [SECURITY.md](SECURITY.md) to report a vulnerability.

## Support

The library is free to use. If it is useful to you, you can [sponsor its development on GitHub](https://github.com/sponsors/th3snark) or [buy me a coffee](https://buymeacoffee.com/th3snark); it is a voluntary tip and nothing is given in return.

## License

[MIT](LICENSE). Copyright © 2026 GitHub: th3snark (E2e4).
