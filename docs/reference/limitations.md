# Known limitations

dAHKxodus is a preview: most of what a word processor needs is there, and some is still to come. The [roadmap](https://github.com/burque505/dAHKxodus/blob/main/ROADMAP.md) has the plan.

## Files

- Nothing saves to .doc, RTF or OpenDocument (.odt): they open, and save as .docx.
- Save a Copy As: Markdown has no pictures yet; tracked changes are accepted and comments left out in a web page, Markdown or plain text copy. An RTF copy keeps them, but a tracked formatting change comes out as the new formatting, unmarked.
- Snippets, like a paste, bring text, paragraphs, lists, tables, links and pictures, not fields, footnotes, comments or tracked changes.

## Long documents

- A long document shows its first pages early; until the rest is laid out, those pages are read-only.
- In page view, an edit that overfills a page lays out the pages from there on again once you pause, or, when that isn't possible, the whole document: on a long document, that is a pause.
- In page view, a paragraph with a picture, a text box or borders, one beside a floating picture, or one in a table or in columns isn't divided between two pages: it moves whole to the next page, and one longer than a page is cut off there. Print and PDF divide paragraphs as Word does.

## Editing

- While a header or footer is open for editing, a table in it is shown as its paragraphs, one below the other, which can cover text of the page; the table itself is kept.
- In page view, after a pause while typing in a header or footer, the other pages can go on showing the old text once it is closed. The page you typed on and the saved document are right.
- Pasting a word into a line of a header or footer puts it in a paragraph of its own, which splits the line; Ctrl+Z undoes it.
- With Track changes on, a selection whose first paragraph is the last one before a section break can't be deleted.

## Interface

- Windows' own message boxes and Open and Save dialogs follow Windows, not dAHKxodus's theme. In a darker theme, the dialogs' scroll bars and check boxes go dark from the next start.
- The Recent box beside Open on the ribbon doesn't start reading a document early, as the File menu's Recent list does when the pointer rests on an entry.

## Installers

- The installers aren't signed yet, so Windows warns about them (see [Troubleshooting](troubleshooting.md)).
