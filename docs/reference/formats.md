# File formats

| Format | Open | Save |
|---|---|---|
| Word document (.docx) | yes | yes |
| Word template (.dotx, .dotm) | yes: a new document from it, or the template itself (File > Open) | .dotx (Save As) |
| Word 97-2003 document (.doc) | yes, converted to .docx | as .docx |
| Rich Text Format (.rtf) | yes, converted to .docx | as .docx |
| OpenDocument text (.odt) | yes, converted to .docx | as .docx |
| Web page (.html) | | a copy (Save a Copy As) |
| Markdown (.md) | | a copy |
| Plain text (.txt) | | a copy |
| PDF | | Export to PDF |

## .docx: kept as it is

dAHKxodus edits the .docx itself, through Docxodus's engine: what you change is changed in the document, and what you don't change, including what dAHKxodus doesn't show or understand, goes back into the file as it came. A document can go back and forth with Microsoft Word without losing its formatting.

## .doc, RTF and OpenDocument

Word 97-2003 documents, RTF files and OpenDocument text (.odt, as LibreOffice and Word save it) are converted to .docx inside dAHKxodus, with no Word or LibreOffice needed: .doc through [DocSharp](https://github.com/manfromarce/DocSharp), RTF through AhkWord's own converter (styles, comments, footnotes, tracked changes, shapes and text boxes come across), .odt through [Reglet](https://github.com/m-rehder/Reglet) (styles, lists with their numbering, tables, pictures, footnotes, headers and footers). A .doc or RTF file the first converter can't read is tried once more with Reglet, which keeps its text and most of its formatting. The file stays as it was, and **Save** writes a .docx beside it.

Saving to .doc, RTF or .odt waits for a converter good enough; none has passed so far.

## Copies in other formats

**File > Save a Copy As** writes a web page (pictures included), Markdown or plain text, made by Docxodus's own converters. Tracked changes are accepted in the copy and comments left out; Markdown has no pictures yet. The window goes on with the .docx. See [Printing, PDF and other formats](../guide/printing.md).
