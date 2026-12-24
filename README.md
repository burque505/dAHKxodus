# dAHKxodus

A word processor for Windows that opens and saves Word documents (.docx) as they are, and that AutoHotkey scripts can drive while you type.

dAHKxodus is the successor of [AhkWord](https://github.com/burque505/AhkWord). It shows [Docxodus](https://github.com/JSv4/Docxodus)'s Word editor in a WebView2 window, and runs Docxodus's editing engine natively in .NET, so a long document opens in a few seconds. AutoHotkey v2 starts it and answers the editor's calls through a bridge. [Csharp-in-AHK](https://github.com/burque505/Csharp-in-AHK) compiles the C# host when it starts.

**Status: 0.0.12.21, dAHKxodus.ahk runs under Keysharp again when a newer .NET is installed beside the one Keysharp runs on (0.0.12.20: Update Fields also updates a table of authorities made in Word, a cross-reference to something deleted says so as in Word, and the References tab's groups sit in two rows).** It opens, edits and saves .docx files, and opens Word 97-2003 (.doc), RTF and OpenDocument text (.odt) files, with recent files, autosave and recovery, settings, English or Spanish throughout (ribbon included), print and PDF, copies as a web page, Markdown or plain text, several windows, pasting from Word or a browser (tab stops and fonts kept), the Paragraph dialog, multilevel lists, Format Painter, Change Case, Word's find options, section breaks, columns, line numbers, table and picture properties, the ruler, bookmarks, cross-references, updating the table of contents and fields, new and changed styles, Copy Styles, the Navigation Pane, Outline View, the Styles pane, captions and a table of figures, templates, snippets, mail merge with the Mailings tab (file names for each record picked from the data), table selection, PDFs showing comments and tracked changes as Word prints them, text boxes (typed in, inserted, moved, sized and formatted from the Shape Format tab), and Review > Compare, the differences as tracked changes; long documents open faster (a 440-page novel shows its first pages in under 2 seconds on a 2012 i5), File > Close Document (Ctrl+W) closes a document without closing the window, and View > Theme colors the window in one of eight themes; AutoHotkey scripts drive it through a `Doc` object, and it has a command palette (Search, Alt+Q), macro recording, macro hotkeys, event hooks and your own ribbon buttons. Most of what a word processor needs is still to come. See [ROADMAP.md](ROADMAP.md).

**Documentation:** [burque505.github.io/dAHKxodus](https://burque505.github.io/dAHKxodus/): getting started, the user guide, scripts and macros, and the API reference (the pages are in [`docs`](docs); `python make_docs.py serve` previews them).

## Installing it

Download from the [0.0.12.21 installer preview](https://github.com/burque505/dAHKxodus/releases/tag/installer-0.0.12.21):

- **Light** (`dAHKxodus-0.0.12.21-light-setup.exe`, 28 MB): uses the AutoHotkey v2 and the .NET 10 Desktop Runtime already on your computer; Setup offers to get them if it doesn't find them.
- **Full** (`dAHKxodus-0.0.12.21-setup.exe`, 61 MB): everything inside, nothing else to install.
- **Portable** (`...-portable.zip`, either edition): unzip and run `dAHKxodus.exe`; nothing is installed.

Both install for your Windows user only, without administrator rights. They aren't signed yet, so Windows warns about them; the release notes say what to do.

## Running it from the source

You need Windows 10 or 11 (with the WebView2 runtime, which Windows 11 has), [AutoHotkey v2](https://www.autohotkey.com/) 64-bit, the .NET 10 SDK with the `wasm-tools` workload, Node.js, and Git for Windows.

1. Clone this repository and, beside it, the Docxodus fork:
   `git clone https://github.com/burque505/Docxodus docxodus-src`
2. In the fork's clone, check out the commit named in [`docxodus.lock`](docxodus.lock).
3. In this repository, build the engine and the editor package (the WebAssembly build takes several minutes):
   `.\build-engine.ps1`
4. Start it: `AutoHotkey64.exe dAHKxodus.ahk [file.docx]`

### As dAHKxodus.exe

`vs\dAHKxodus.csproj` builds the same sources into `dAHKxodus.exe`, which starts without Csharp-in-AHK's compile. `.\build-exe.ps1` publishes it, precompiled, to `vs\publish`. You can also open `vs\dAHKxodus.slnx` in Visual Studio, where errors and the debugger point at the real files. Start it with `vs\publish\dAHKxodus.exe [file.docx]`. The exe finds `web\` and `dAHKxodus.ahk` in the folder above it, and starts `dAHKxodus.ahk /companion` beside it for the AutoHotkey bridge (AutoHotkey v2 from `DAHKXODUS_AUTOHOTKEY`, beside the exe, or where its installer put it). Running `dAHKxodus.ahk` directly stays the quick way to try a change to the sources.

## Checks

- `tests\engine`: headless checks of the editing engine (`dotnet run -c Release` in that folder).
- `AutoHotkey64.exe dAHKxodus.ahk file.docx /measure out.docx`: opens the file, makes one edit through the AutoHotkey bridge, checks Undo and Redo by keyboard, adds a comment and a picture, checks that the document reads as changed, saves it the way the program does before closing (to `out.host.docx`, never over the file opened) and checks that it then reads as unchanged, saves the copy and closes; timings and results go to `logs\dahkxodus.log`. `tests\run-measure.ps1` runs it on a desktop of its own; with `-Exe`, it runs `dAHKxodus.exe` instead.
  The measure run also writes a recovery copy (kept as `out.autosave.docx`) and checks that the save removes it. `-Recovery` starts it as after a crash (a recovery copy left behind, started without a document, the copy recovered); `-RecoveryLater` leaves a copy and starts with the file (the copy must wait); `-Language es` runs it in Spanish.
- `tests\check-lang.ps1`: checks that each `lang\*.json` has every text of `lang\en.json`, with the same placeholders. `node tests\check-ribbon-lang.mjs` checks the ribbon's tables (`lang\*.ribbon.json`).
- `tests\check-saved.ps1 out.docx`: checks that copy: the comment's author, initials and date, and the picture stored in `word/media`.
- `tests\pdf-markup-check.ps1`: Export to PDF on `samples\markup-test.docx`, as the pages, showing markup in balloons, and with the comments listed after the text; the balloon PDF must gain the pages for its long comment. `samples\make_markup_docx.ps1` makes the sample with Word.

## Files

The **File** menu (the File tab, or Alt+F) has New, Open, Save, Save As, the recent documents, Settings, Close Document (Ctrl+W: the document closes, the window stays with a new blank one) and Close (Settings is also a button beside Save). New, Open and Save are also in the title bar, with Ctrl+N, Ctrl+O and Ctrl+S; Save As is F12 or Ctrl+Shift+S. The Recent list beside Open has the documents opened or saved lately, and a Word document dropped on the window opens in it. The title shows `*` while the document has changes not saved, and dAHKxodus asks before closing or replacing it. A save writes a new file beside the old one and then puts it in its place, so a failed save leaves the old file as it was.

### Print, PDF and other formats

**File > Print** (Ctrl+P) shows the print dialog, with its preview and printer; **File > Export to PDF** saves the document's pages as a PDF. Both print the page view as it shows (dAHKxodus switches to it at 100% for them, and back after), on paper the size of the document's first page, without the ribbon or the comment cards.

When the document has comments or tracked changes, Export to PDF asks what the PDF should show, as Word's Save as PDF > Options does. **Document** is the page view's pages, as above. **Document showing markup** marks the tracked changes as Word prints them, and puts the comments either **in balloons beside each page** (Word's All Markup print: the page made smaller beside a markup area; a comment too long for its balloon is printed in full on pages after the last) or **listed after the text**. The markup PDF is laid out again from the document as Save would write it, in a browser view of its own, so the window's view doesn't change. dAHKxodus remembers the choice (`[General] PdfMarkup` in settings.ini). Scripts: `Doc.ExportPdf(path)` for the pages, `Doc.ExportPdf(path, "balloons")` or `Doc.ExportPdf(path, "endnotes")` for the document showing markup.

**File > Save a Copy As** writes a copy as a web page (.html, pictures included), Markdown (.md), plain text (.txt, UTF-8), Rich Text Format (.rtf) or OpenDocument text (.odt, for LibreOffice), both through Reglet. The window goes on with the .docx, which stays as it was: a copy never takes its place. In a web page, Markdown or plain text copy, tracked changes are accepted and comments left out; Markdown has no pictures yet. An RTF or OpenDocument copy keeps comments and tracked changes. Scripts: `Doc.SaveCopy(path)`, the format by the extension.

### Mail merge

A new document from a template with fields to fill (**File > New from Template**, or New with a template set in Settings) opens with its fields, as the template has them. **File > Mail Merge…** fills them when you are ready: its dialog has a box for each field, and a check box for a yes/no field that an IF tests. **Merge** makes a new document with the values (the open one stays as it is). Until the new document is saved, the merge uses the template's data source, field matches and file-name pattern; when it is first saved, it keeps them. The fields filled are Word's MERGEFIELD (with its `\* \b \f \# \@` switches), IF (its text may run over several paragraphs), `=` formulas, FILLIN, ASK and the REF fields showing its answer, content controls named by tag, title or the custom XML they are bound to, and typed placeholders `{{Name}}`, `{{Name|default}}` and `<<Name>>` (the markers: `[Merge] Markers` in settings.ini). Text that only looks like a merge field (`«Name»` typed or pasted as text) stays as it is, as in Word; a template an extension says is written in its own template language is left for that extension. Word's data-source setting is removed from the new document, so Word doesn't ask for a data source.

**Data source** (at the top of the dialog): **Open…** a list of rows: CSV or tab-separated text, an Excel workbook (a sheet), JSON (an array of objects; nested keys as `a.b`) or an Access database (a table or a saved select query; needs the Access Database Engine, which comes with Office). **Paste…** takes a list copied from Excel. A column fills the field of the same name (case, spaces and `_` don't count); **Match Fields…** picks a column for the others, and a field with no column keeps what you type (the same in every row). The arrows show a row at a time in the boxes; **Recipients…** lists the rows with a check box each and a Find box, for the ones to merge. **Merge** then makes the row shown as a new document, all checked rows in one new document (each from a new page), a Word file for each row, or a PDF for each row, in a folder you choose, named by a pattern such as `{BoShort} Note` (`{#}`: the row's number). The dialog remembers each template's data source, its field matches and its file-name pattern.

**Records** keep a set of values under a name (the Record box, Save): pick one to fill the boxes again. They are JSON files in `%APPDATA%\dAHKxodus\Records` (portable mode: `data\Records`); a script can write them too. Scripts: `Doc.MergeFields()` lists the fields, `Doc.Merge(values)` merges this window's document (values: a Map of field name to text, or a record's name; left out: the dialog asks), `Doc.New(template, values)` starts a merged document from a template without the dialog. Checks: `dotnet run -c Release` in `tests\merge`.

### Snippets

**Insert > Snippets** keeps pieces of documents to insert again: a letterhead, a clause, a signature block. Select it and choose **Save Selection as Snippet…**; the list then inserts it at the caret with its own formatting (as Keep Source Formatting pastes it). A snippet is an `.html` file in `%APPDATA%\dAHKxodus\Snippets` (portable mode: `data\Snippets`), a page of its own that opens in a browser too; an `.html` or `.txt` file you put there yourself is listed as well (a `.txt` one goes in as plain text, taking the formatting where it lands). Like a paste, a snippet brings text, paragraphs, lists, tables, links and pictures, not fields, footnotes, comments or tracked changes. **Manage Snippets…** inserts, renames (F2) and deletes them (to the Recycle Bin). A snippet can have a hotkey: the Macros tab's **Hotkeys…** lists the snippets after the macros. The command palette lists them as "Snippet: name". Scripts: `Doc.Snippets` lists them, `Doc.InsertSnippet(name)` inserts one, `Doc.SaveSnippet(name)` keeps the selection; `Doc.SelectedHtml` is the selection's HTML.

### Table selection

Select cells as in Word: drag across cells, Shift+click, or a selection that runs from a paragraph into a table. The **⊞** handle at a table's top-left corner (shown while the mouse is over the table or the caret is in it; a nested table has its own) selects the whole table, and **Table Layout > Select ▾** selects the cell, column, row or table at the caret. Selected cells are shaded; Copy brings a table of just those cells (tab-separated as plain text); Delete and typing clear them, Backspace and Cut remove whole rows or the whole table when all of it is selected, each one undo step.

### Autosave and recovery

While the document has changes not saved, dAHKxodus keeps a recovery copy of it: every 10 minutes (Settings changes this; 0 turns it off) and whenever you switch to another window. The copy is removed when you save the document, open or start another, or close it (saved, or with Don't Save). The document's own file is never written by autosave.

If dAHKxodus ends without closing (a crash, a power cut, Windows restarting), the next start without a document offers the copy: **Yes** recovers it as changes not saved to the document it was (Save replaces that file; Save As keeps both), **No** discards it, **Cancel** decides next time. Started with a document, dAHKxodus says on the status bar that a copy is waiting. Each dAHKxodus window keeps copies of its own, so two windows never take each other's for left behind. The copies are in `%LOCALAPPDATA%\dAHKxodus\Recovery` (portable mode: `data\Recovery`).

## Several windows

Each document has a window of its own, as in Word. **New** (Ctrl+N) and **Open** (Ctrl+O, Recent, a file dropped on the window) open a new window, unless the window holds only a new document nobody has typed in yet: then it takes the document. A document that is open already comes to the front instead of opening twice. A .docx double-clicked while dAHKxodus is running opens in a new window of the same dAHKxodus. All windows share one program: closing one closes only it, and dAHKxodus ends with the last.

The **Arrange windows** macro (Macros tab) puts the open windows side by side on the screen of the active one (up to three in columns, more in a grid), each in page view with its page fitted to the width. Give it a hotkey or a ribbon button to have it at hand. Scripts: `Doc.NewWindow(path)` opens a window and answers with it (set `Doc.Window` to it to send `Doc` calls there); `Doc.SetView(true, "width")` and `Doc.View` set and read the view.

## Themes

**View > Theme** colors the window: **Light** (the default), **Dark**, **Teal**, **Navy**, **Forest**, **Plum**, **Burgundy** or **Bronze**, AhkWord's themes and colors.

- The ribbon, the panes, the menus, the comment cards, the title bar and the desk around the page change at once, in every open window.
- dAHKxodus's own dialogs (Settings, Compare, Mail Merge, the Macros tab's dialogs, templates, snippets) take the theme as each one opens. Their scroll bars and check boxes go dark from the next start in a darker theme, and stay dark until a restart after switching back to Light.
- The page stays white with black text in every theme, as it prints. So do the ruler's strip, the header and footer areas, the previews in the dialogs, and the tracked-change balloons of page view. Windows' own message boxes and Open and Save dialogs follow Windows, not the theme.

The theme is kept in settings.ini (`[View] Theme`). The command palette (Alt+Q) lists the themes as "Theme: Navy" and so on. Scripts: `Doc.Theme` is the theme's name, `Doc.SetTheme("Navy")` changes it.

## AutoHotkey

Any AutoHotkey v2 script can drive a running dAHKxodus through `Doc.ahk` (beside `dAHKxodus.ahk`):

```autohotkey
#Requires AutoHotkey v2.0
#Include "Doc.ahk"
Doc.InsertText("Dear Sir,`n")
Doc.Bold()
MsgBox Doc.Text
Doc.On("Saved", (e) => TrayTip(e.Path, "Saved"))
```

`Doc.Help()` lists every command. On the **Macros** tab:

- **Macros ▾** runs the macros in the program's `macros` folder and your own (`Macros` beside settings.ini); right-click one of yours to delete it.
- **Record macro** (Ctrl+Shift+R) records your typing and the commands you run as a new macro, each line a `Doc` call.
- **Hotkeys…** gives a macro a hotkey, active while dAHKxodus is the active window.
- **Event hooks…** gives an event (Started, Opened, NewDocument, BeforeSave, Saved, PdfExported, Closing) a macro that dAHKxodus runs by itself; it gets the event in `A_Args[1]` and the file in `A_Args[2]`. BeforeSave and Closing wait for it. The **PDF on save** macro switches itself on as a Saved hook.
- **Ribbon buttons…** puts macros on the ribbon as buttons of their own, in **My buttons**.
- **Command palette** (Ctrl+Shift+P) finds any command, macro, style or recent document.

## Settings

**File > Settings** (or Ctrl+,) opens dAHKxodus's settings:

- **Your name on comments and changes**, and your initials (see below).
- **Language**: English or Spanish, or Automatic (Windows's display language), for the ribbon and dAHKxodus's own dialogs and messages. The ribbon's translations are in `lang\<code>.ribbon.json`, keyed by its English (`tests\check-ribbon-lang.mjs` checks them). Still English: the status bar's running text.
- **Recent documents listed:** how many documents the Recent list keeps (0: no list).
- **Save a recovery copy every … minutes** (see Autosave and recovery; 0: never).
- **Open the last document when dAHKxodus starts without one.**

dAHKxodus also remembers the window's place and size, the view (page or continuous, zoom, comments shown, the side rail) and the theme (see Themes), and starts with them next time.

`settings.ini` is in `%APPDATA%\dAHKxodus`, with the list of recent documents. (Earlier versions kept it beside `dAHKxodus.ahk`; it is moved the first time.) dAHKxodus's other files on this computer, WebView2's profile among them, are in `%LOCALAPPDATA%\dAHKxodus`.

**Portable mode:** with a file named `portable` (or `portable.txt`) beside `dAHKxodus.ahk`, all of these go in a `data` folder beside it instead, so the folder can be carried to another computer.

### Your name on comments and changes

dAHKxodus puts your name and initials on the comments you add and the changes it tracks. It takes them from Office's user information (what Word uses) when Office is installed, otherwise from your Windows account. To choose them yourself, type them in Settings, or add them to `settings.ini`:

```ini
[User]
Name=Ada Lovelace
Initials=AL
```

## License

[MIT](LICENSE). Third-party components: [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
