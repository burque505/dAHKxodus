# Documents and files

## The File menu

The **File** menu (the File tab, or Alt+F) has New, Open, Save, Save As, the recent documents, Settings, **Close Document** and Close. New, Open and Save are also in the title bar.

| | |
|---|---|
| **New** | Ctrl+N: a new blank document, or one from the template chosen in Settings (see [Templates](templates.md)) |
| **New from Template…** | a new document from one of your templates |
| **Open…** | Ctrl+O: a Word document (.docx), template (.dotx, .dotm), Word 97-2003 document (.doc), RTF file or OpenDocument text (.odt) |
| **Save** | Ctrl+S; a document that has no file yet asks where |
| **Save As…** | F12 or Ctrl+Shift+S: a .docx, or a Word template (.dotx) |
| **Save a Copy As…** | a web page, Markdown, plain text, RTF or OpenDocument (.odt) (see [Printing, PDF and other formats](printing.md)) |
| **Print…**, **Export to PDF…** | see [Printing, PDF and other formats](printing.md) |
| **Settings** | Ctrl+, (also a button beside Save); see [Settings and folders](../reference/settings.md) |
| **Close Document** | Ctrl+W: the document closes, the window stays with a new blank one |
| **Close** | closes the window |

The title shows `*` while the document has changes not saved, and dAHKxodus asks before closing or replacing it.

**A save writes a new file beside the old one and then puts it in its place**, so a failed save leaves the old file as it was.

## Recent documents

The **Recent** list beside Open, and the recent documents in the File menu, have the documents opened or saved lately. **Settings > Recent documents listed** says how many (0: no list). Resting the pointer on a File-menu Recent entry starts reading that document, so it opens sooner when you click.

**Settings > Open the last document when dAHKxodus starts without one** does what it says.

## Opening

A Word document dropped on the window opens in it. A document that is open already comes to the front instead of opening twice, and each document has [a window of its own](windows.md).

- **Templates:** File > Open on a `.dotx` or `.dotm` opens the template itself, to be edited. A template double-clicked in Explorer, dropped on the window or chosen in **New from Template** starts a new document from it instead, as in Word.
- **Word 97-2003 (.doc) and RTF:** converted to .docx inside dAHKxodus, with no Word or LibreOffice needed. The file stays as it was; **Save** writes a .docx beside it. See [File formats](../reference/formats.md).

Long documents show their first pages early, and lay out the rest while you read. Until the whole document is laid out, the first pages are read-only.

## Autosave and recovery

While the document has changes not saved, dAHKxodus keeps a recovery copy of it: every 10 minutes (**Settings > Save a recovery copy every … minutes**; 0 turns it off) and whenever you switch to another window. The copy is removed when you save the document, open or start another, or close it (saved, or with Don't Save). The document's own file is never written by autosave.

If dAHKxodus ends without closing (a crash, a power cut, Windows restarting), the next start without a document offers the copy:

- **Yes** recovers it as changes not saved to the document it was (Save replaces that file; Save As keeps both);
- **No** discards it;
- **Cancel** decides next time.

Started with a document, dAHKxodus says on the status bar that a copy is waiting. Each dAHKxodus window keeps copies of its own, so two windows never take each other's for left behind. The copies are in `%LOCALAPPDATA%\dAHKxodus\Recovery` (portable mode: `data\Recovery`).

## Your name on what you add

Comments and tracked changes carry your name and initials, and comments their date. See [Your name on comments and changes](../reference/settings.md#your-name-on-comments-and-changes).
