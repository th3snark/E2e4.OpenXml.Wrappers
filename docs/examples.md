# Examples

Runnable examples, written to be read as a tutorial.

Back to the [guide](README.md).

The [`samples`](../samples/OpenXml.Wrappers.Samples) project holds 21 runnable examples. Each one builds a complete `.docx` that opens in Word, and each is checked by the test suite (it is created and validated against the Open XML schema). Run them all with:

```bash
dotnet run --project samples/OpenXml.Wrappers.Samples [output folder]
```

The documents are written to `output` (or the folder you give). The code in each file is commented to be read as a tutorial; [`SampleSupport.cs`](../samples/OpenXml.Wrappers.Samples/SampleSupport.cs) holds the small helpers they share (styles for a new document, a table builder).

## Basic: one object each

| Example | Shows |
| --- | --- |
| [Range](../samples/OpenXml.Wrappers.Samples/Basic/RangeExample.cs) | Insert, find and replace, format and delete |
| [Paragraph](../samples/OpenXml.Wrappers.Samples/Basic/ParagraphExample.cs) | Adding, formatting and moving between paragraphs |
| [Table](../samples/OpenXml.Wrappers.Samples/Basic/TableExample.cs) | Adding, filling, sizing, aligning and bordering a table and its columns |
| [Row](../samples/OpenXml.Wrappers.Samples/Basic/RowExample.cs) | Height, repeating header rows, inserting rows, row borders |
| [Cell](../samples/OpenXml.Wrappers.Samples/Basic/CellExample.cs) | Merge, split, shading, alignment, borders |
| [Bookmark](../samples/OpenXml.Wrappers.Samples/Basic/BookmarkExample.cs) | Naming a place and reading or replacing it later |
| [Comment](../samples/OpenXml.Wrappers.Samples/Basic/CommentExample.cs) | Adding, changing and deleting comments |
| [Section](../samples/OpenXml.Wrappers.Samples/Basic/SectionExample.cs) | Page size, orientation and margins; a landscape section |
| [Style](../samples/OpenXml.Wrappers.Samples/Basic/StyleExample.cs) | Listing, adding, formatting and applying styles |
| [Field](../samples/OpenXml.Wrappers.Samples/Basic/FieldExample.cs) | Adding fields and reading their code and result |
| [Header and footer](../samples/OpenXml.Wrappers.Samples/Basic/HeaderFooterExample.cs) | Text, page numbers, a different first page |
| [Properties](../samples/OpenXml.Wrappers.Samples/Basic/PropertiesExample.cs) | Built-in and custom document properties |
| [Character ranges](../samples/OpenXml.Wrappers.Samples/Basic/CharactersExample.cs) | Format part of a sentence, words and sentences, find and narrow, bookmark and comment on a few characters |

## Intermediate: several objects together

| Example | Shows |
| --- | --- |
| [Letter](../samples/OpenXml.Wrappers.Samples/Intermediate/LetterExample.cs) | A mail merge from a template: placeholders, bookmarks, find and replace, properties |
| [Invoice](../samples/OpenXml.Wrappers.Samples/Intermediate/InvoiceExample.cs) | Address and line-item tables, totals worked out from data, merged cells, shading |
| [Minutes](../samples/OpenXml.Wrappers.Samples/Intermediate/MinutesExample.cs) | Headings, an action table, a bookmarked decision with a cross reference, comments, page-number footer |
| [Report](../samples/OpenXml.Wrappers.Samples/Intermediate/ReportExample.cs) | Cover page, table of contents, "Page x of y", a landscape appendix |
| [Editing](../samples/OpenXml.Wrappers.Samples/Intermediate/EditingExample.cs) | Open an existing document, replace text, fix a table, add comments, remove stale content |

## Advanced: medium-sized documents

| Example | Shows |
| --- | --- |
| [Quarterly report](../samples/OpenXml.Wrappers.Samples/Advanced/QuarterlyReportExample.cs) | Title page, contents, headings, data tables, comments, fields, headers and footers, a landscape section, properties |
| [Catalogue](../samples/OpenXml.Wrappers.Samples/Advanced/CatalogueExample.cs) | Generated from a list of products: a section per category with its own header, nested tables, a bookmark per product, an index table |
| [Agreement](../samples/OpenXml.Wrappers.Samples/Advanced/AgreementExample.cs) | A template with placeholders, numbered clauses (`SEQ`) and cross references (`REF`), merged-cell schedule, signature block, reviewer comments |
