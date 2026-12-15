# Printing, PDF and other formats

## Print and Export to PDF

**File > Print** (Ctrl+P) shows the print dialog, with its preview and printer. **File > Export to PDF** saves the document's pages as a PDF.

Both print the page view as it shows (dAHKxodus switches to it at 100% for them, and back after), on paper the size of the document's first page, without the ribbon or the comment cards. Fields are updated first.

## PDFs showing comments and changes

When the document has comments or tracked changes, Export to PDF asks what the PDF should show, as Word's Save as PDF > Options does:

- **Document:** the page view's pages, as above.
- **Document showing markup:** the tracked changes marked as Word prints them, and the comments either
    - **in balloons beside each page** (Word's All Markup print: the page made smaller beside a markup area; a comment too long for its balloon is printed in full on pages after the last), or
    - **listed after the text**.

The markup PDF is laid out again from the document as Save would write it, in a browser view of its own, so the window's view doesn't change. In Spanish, it is worded as Spanish Word prints it. dAHKxodus remembers the choice (`[General] PdfMarkup` in settings.ini).

Scripts: `Doc.ExportPdf(path)` for the pages; `Doc.ExportPdf(path, "balloons")` or `Doc.ExportPdf(path, "endnotes")` for the document showing markup.

## A PDF on each save

The **PDF on save** macro (Macros tab) makes a PDF beside the document every time it is saved. Run it once to switch it on: it sets itself as the Saved [event hook](../automation/index.md#event-hooks). Run it again to switch it off.

## Save a Copy As

**File > Save a Copy As** writes a copy as:

- a **web page** (.html, pictures included);
- **Markdown** (.md);
- **plain text** (.txt, UTF-8);
- **Rich Text Format** (.rtf), for programs that open RTF but not .docx: styles, lists with their numbering, tables, pictures, headers and footers, footnotes, fields, comments and tracked changes;
- **OpenDocument text** (.odt), for LibreOffice and other programs that use OpenDocument, made from the same reading of the document as the RTF copy.

The window goes on with the .docx, which stays as it was: a copy never takes its place. In a web page, Markdown or plain text copy, tracked changes are accepted and comments left out; Markdown has no pictures yet. An RTF or OpenDocument copy keeps comments and tracked changes, as Word's Save As RTF does.

Scripts: `Doc.SaveCopy(path)`, the format by the extension.
