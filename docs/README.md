# E2e4.OpenXml.Wrappers documentation

The user guide for [E2e4.OpenXml.Wrappers](../README.md), a Word-object-model-like API over the Open XML SDK. Indexes are 0-based and sizes are in points throughout.

## Guide

| Page | What it covers |
| --- | --- |
| [Getting started](getting-started.md) | Requirements, installing, opening, creating and saving documents, the `Application`/`Documents` facade, navigation and `Parent` |
| [Differences from the Word object model](differences-from-word.md) | What differs from Word VBA, and what is not supported |
| [Ranges](ranges.md) | Inserting, deleting, `Font`, `ParagraphFormat`, `Find` and replace, character spans, words and sentences, copying content |
| [Tables](tables.md) | Adding tables, rows and columns, merging and splitting cells, widths, shading and borders |
| [Sections, headers and footers, styles and properties](document-structure.md) | Sections and page setup, headers and footers, styles, built-in and custom document properties |
| [Bookmarks, comments, fields and indexes](bookmarks-comments-fields.md) | Bookmarks, comments and replies, fields and updating them, indexes |
| [Examples](examples.md) | 21 runnable samples, from one object to a whole report |

Release history is in [CHANGELOG.md](../CHANGELOG.md), and building and contributing in [CONTRIBUTING.md](../CONTRIBUTING.md).

## Design notes

Working documents for the maintainers, not descriptions of the current library:

- [Word object model gap review](word-om-gap-review.md): the member-by-member checklist behind releases 1.1 to 1.5.
- [Excel counterpart: assessment](excel-assessment.md): whether an Excel wrapper could live in this repository.
