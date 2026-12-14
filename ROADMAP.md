# Roadmap

Version numbers have four parts, as the Microsoft Store expects, and the fourth is always 0 (the Store reserves it):
0.0.N.0 when milestone N is finished. 0.0.2.0 will be the first installer preview, and 1.0.0.0 comes when dAHKxodus
can replace AhkWord for daily work. Milestone 0 was released as 0.0.1, before this scheme.

Most of what is planned changes Docxodus's editor or engine. That work goes into the fork,
[burque505/Docxodus](https://github.com/burque505/Docxodus), in small branches that can be offered upstream.
dAHKxodus itself adds what only a Windows program can: files, printing, AutoHotkey.

## Milestones

- [x] **0. The repository** (0.0.1): the trial's host and page, the build script and lock, headless engine checks
- [x] **1. Edits you can trust** (0.0.1.0): Undo and Redo by keyboard as by the buttons; Undo in steps like Word's; your own
  name and initials on changes and comments; comments with their date; pictures stored where Word stores them
- [x] **2. A desktop program** (0.0.2.0): Open, Save, Save As, recent files, ask to save on close, autosave and
  recovery, settings, print and PDF; the first installer preview, in a full and a light edition
- [x] **3. AutoHotkey** (0.0.3.0): a `Doc` object for scripts, with events; the command palette; macro recording and hotkeys;
  event hooks; your own buttons on the ribbon
- [x] **4. Other formats** (0.0.4.0): File > Save a Copy As: a web page (.html), Markdown (.md) or plain text (.txt), made by
  Docxodus's own converters; the window goes on with the .docx. `Doc.SaveCopy` for scripts
- [x] **5. Paste and paragraphs** (0.0.5.0): several windows, as in Word (done), with an Arrange windows macro; pasting from Word or a browser keeps paragraphs, lists and tables; the Paragraph
  dialog (exact indents, tab stops, keep with next...); multilevel lists as in AhkWord (define, change and keep each
  level's number format, text such as 1.1.1., indent and start; all nine levels); Format Painter; Change Case; more
  find options (done: whole words, wildcards, regular expressions, ^p across paragraphs)
- [x] **6. Pages** (0.0.6.0): the ruler (done: View > Ruler, indents, tab stops, Tabs dialog, margins, table columns); section breaks (done: Layout > Breaks, Section start, Ctrl+Enter page break); columns (done: Layout > Columns, presets and dialog); line numbers (done: Layout > Line Numbers, options dialog, page view); section breaks removable (Breaks menu, Backspace/Delete, page-view marks with ¶); table properties (done: Table tab Cell Size and Alignment, Table Properties dialog);  picture properties (done: Picture Format tab, size, wrap, position, alt text, drag in page view); Tab types a tab
- [x] **7. References and styles** (0.0.7.0): bookmarks (done: Insert > Bookmark, Ctrl+Shift+F5, View > Bookmarks, links to a
  bookmark); the Navigation Pane (done: View > Navigation Pane, go to, drag to move with text, Word's right-click
  menu; the Styles box shows the caret's style); cross-references (done: Insert > Cross-reference to a heading, bookmark
  or numbered item; the Bookmark and Cross-reference dialogs stay open beside the text; Ctrl+Home/End, Ctrl+PgUp/PgDn); updating the table of contents and fields (done: References > Update Table,
  F9, right-click Update Field, Insert TOC fills at once, fields updated before printing); new and
  changed styles (done: Modify Style, New Style and Update to Match from the Styles box, the Font dialog and Ctrl+D,
  character styles, the computer's fonts and recently used ones), Copy Styles from Document (done: from a
  document or template, as Word's Organizer copies them in); Outline View (done: View >
  Outline and the Outlining tab: collapse and expand, Show Level, promote, demote and move with Word's Alt+Shift keys;
  Left and Right now cross paragraphs everywhere)
- [x] **8. Formats and parts** (0.0.8.0): left over from 7: a Styles pane (done: every style, with Modify, New and Update to
  Match), Insert Caption and a table of figures (done: captions numbered by fields that Update Table renumbers); opening
  Word 97-2003 (.doc) and RTF files, converted to .docx inside dAHKxodus, with no Word or LibreOffice needed (done:
  .doc through DocSharp; RTF through AhkWord's own converter, with styles, comments, footnotes, tracked changes, shapes
  and text boxes; the file stays as it was, and Save writes a .docx beside it); templates (done); snippets (done: Insert > Snippets, kept as HTML or text, with hotkeys); mail merge
  (done: a template's or document's fields filled from the Mail Merge dialog, saved records or a script; data
  sources from CSV, Excel, JSON, Access or a pasted list, a row at a time in the dialog, merged as one document, all
  rows in one, or a Word file or PDF per row); the Mailings tab (done: a Merge Fields pane to insert, format and edit
  merge fields; recipients chosen, edited or cleared; Address Block, Greeting Line and Rules; envelopes printed on
  their own paper size; labels in Avery and custom sizes; Preview Results a record at a time); table selection
  (done: cells, rows, columns and whole tables, the ⊞ handle and Table Layout > Select); Export to PDF showing markup
  (done: tracked changes and comments, in balloons as Word prints them or listed after the text)
- [x] **9. Spanish** (0.0.9.0): the whole program, the ribbon included (done: menus, dialogs, ribbon, status bar, loading screen, hotkey names, and PDFs showing markup worded as Spanish Word prints them; the installer too)
- [x] **10. Text boxes** (0.0.10.0): editing in them, then inserting and moving them (done: typing, Enter and Backspace inside a box; Insert > Text Box; Esc selects a box, Delete removes it; its border drags it in page view, handles size it; the Shape Format tab: fill, outline, weight, wrap, inner margins, text alignment, size, resize to fit text; scripts through Doc.TextBox and Doc.TextBoxFormat)
- [x] **11. Compare and find commands** (0.0.11.0): Review > Compare two versions of a document, the differences shown as
  tracked changes (Docxodus's own comparison); Alt+Q and a search box on the title bar that open the command palette,
  as Word's search box does (done: the Compare dialog, with this document's unsaved edits, recent files or any file, and
  Word's comparison settings; the result in a new window with All markup, its counts in the status bar; Doc.Compare for
  scripts; documents with tracked changes open in All markup; Word's horizontal lines drawn and deleted; the Search
  (Alt+Q) box)
- [x] **12. Faster opening** (0.0.12.0): long documents show their first pages early and lay out the rest while you
  read (done: the first pages read-only while the rest is laid out; later windows rendered ahead on helper sessions;
  no second layout for the zoom or Show/Hide ¶; the engine starts on a file selected in File > Open before Open is
  pressed; the engine's rendering about a fifth faster; on a 2012 i5, a 440-page novel went from 15.6 s with nothing
  shown to 8.5 s with its first pages after 1.6 s); File > Close Document (Ctrl+W); View > Theme (AhkWord's eight
  themes, the page kept white with black text)

Not scheduled: saving to .doc or .odt, when a converter good enough turns up (none passed so far; Reglet's ODT writer
needs fixes first). Opening OpenDocument text (.odt) is done, through Reglet (also the fallback for .doc and RTF files the
main converters can't read), and Save a Copy As writes RTF through Reglet.

Alongside every milestone: faster opening of long documents, and the fork kept level with Docxodus itself; in page
view, laying out only the pages from an edit on (today an edit that overfills a page lays out the whole document
again, a pause on long documents).

## Smaller downloads

The light installer leaves out .NET and AutoHotkey, but the editor itself is still about 36 MB before compression,
32 MB of it the WebAssembly build of Docxodus's engine. dAHKxodus edits through the native engine, so the page uses the
WebAssembly only for a few rarely used functions, yet loads it at every start. In the fork: make the WebAssembly
optional, loaded only when one of those functions is used (or not shipped at all once the native engine covers them).
That would shrink both installers and speed up the start.
