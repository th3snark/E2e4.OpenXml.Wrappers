# Bookmarks, comments, fields and indexes

Marking places in a document, reviewing it with comments, and working with fields and indexes.

Back to the [guide](README.md).

## Bookmarks

`Bookmarks.Add(name, range)` bookmarks a paragraph, table, table cell, bookmark or comment range (an existing bookmark of the same name is moved), and `Bookmarks.Exists(name)` and `Bookmarks["name"]` ignore case. Names follow Word's rules: a letter or underscore first, then letters, digits and underscores, at most 40 characters. As in Word the bookmarks are in alphabetical order (`Bookmarks.DefaultSorting = BookmarkSorting.Location` for document order) and the hidden ones (names starting with an underscore) are left out unless `ShowHidden` is true; both settings belong to the document. A bookmark has `Start`, `End`, `Empty` and `Copy(name)`.

## Comments

`Comment.Text` can be set (it replaces the body of the comment), `Comment.Date` is local time, as Word stores it, `Comment.Index` is the 0-based position of the comment, `Comment.Done` marks it resolved, `Comment.Replies.Add(text)` and `Comment.Ancestor` make threads (stored in `commentsExtended.xml`), and `Comment.Delete()` removes the comment (and its replies) together with its range markers and reference. A comment can be added to a span or to the range of a paragraph, cell, row, table, bookmark or the whole document; `Comments.DeleteAll()` removes them all.

## Fields

`document.Fields` and `range.Fields` list the fields in document order: complex fields (begin, separate and end characters around a code) and simple fields, including fields nested in the result of another. A field has `Code` and `Result`, each with `Text` (the code without its surrounding spaces; the stored result), a `Range` of its characters and a `Font`, so that `field.Result.Font.Bold = true` and `field.Code.Text = "PAGE"` work; `Type` (a `FieldType`, `Other` for kinds not in the enum), `Range`, `Parent` and `Delete()`. `Fields.Add(range, FieldType.Page)` or `Fields.Add(range, "MERGEFIELD Name")` adds a complex field at the end of the range, by the rules of `InsertAfter`, with the dirty flag so Word updates it when the document opens, and updates it at once when it can be worked out (`* MERGEFORMAT` is added unless `preserveFormatting` is false).

`Field.Update()` and `Fields.Update()` (which returns how many fields could not be updated) work out the fields that do not depend on the layout of the pages: DATE and TIME (with a `@` picture), CREATEDATE, SAVEDATE, AUTHOR, TITLE, SUBJECT, KEYWORDS, COMMENTS, LASTSAVEDBY, USERNAME, DOCPROPERTY (built-in and custom), DOCVARIABLE, FILENAME (`p` for the path), NUMWORDS, NUMCHARS, SEQ (`\c`, `\r`, `\h`, `\* roman` and so on), REF (a bookmark's text), IF and QUOTE, with the `* Upper`, `Lower`, `FirstCap` and `Caps` switches. PAGE, NUMPAGES, PAGEREF, TOC, MERGEFIELD and the rest are left for Word, and `Update()` returns false for them and for a locked field. Setting `Result.Text` takes the formatting of the first run it replaces; a paragraph mark (`\r`) in the text makes a result of several paragraphs, in the formatting of the field's own paragraph (a final one puts the field's end in a paragraph of its own), and text without one joins such a result into one paragraph again, as in Word.

See also [Differences from the Word object model](differences-from-word.md) for how `Fields.Add` treats a range that is not collapsed.

## Indexes

`document.Indexes` (and `range.Indexes`) are the document's indexes, as Word's `Indexes`: `Add(range, HeadingSeparator, rightAlignPageNumbers, IndexType, numberOfColumns, accentedLetters)` writes an `INDEX` field and its entries, `MarkEntry` writes an `XE` field, and an index has Word's `HeadingSeparator`, `RightAlignPageNumbers`, `Type`, `NumberOfColumns`, `AccentedLetters`, `IndexLanguage`, `TabLeader`, `Delete()` and `Update()`. The entries come from the `XE` fields of the main text, its text boxes and its notes (not headers), with their switches (`\b`, `\i`, `\t`, `\r`, `\f`, `Main:Sub`, `\:`), and follow every `INDEX` switch (`\e`, `\l`, `\g`, `\k`, `\h`, `\r`, `\p`, `\f`, `\b`, `\s` and `\d`, `\c`, `\a`): sorted, grouped and written as Word writes them, in the built-in "index 1" to "index 9" and "index heading" styles, with `\c` as a section of columns. Page numbers need the pages laid out: `Update()` estimates them from page breaks, section breaks and the page breaks Word last saved (`w:lastRenderedPageBreak`), in each section's numbering, and marks the field for Word to update when the document is opened; `Update(Func<RangeWrapper, string> pageNumber)` takes them from a caller that has laid the pages out, asked for the place of each `XE` field and each end of an `XE \r` bookmark. `Field.Update()` and `Fields.Add` build an `INDEX` field as `Update()` does.
