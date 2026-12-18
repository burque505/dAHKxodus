# Scripts, events and macros

Any AutoHotkey v2 script can drive a running dAHKxodus through `Doc.ahk` (beside `dAHKxodus.ahk`):

```autohotkey
#Requires AutoHotkey v2.0
#Include "Doc.ahk"
Doc.InsertText("Dear Sir,`n")
Doc.Bold()
MsgBox Doc.Text
Doc.On("Saved", (e) => TrayTip(e.Path, "Saved"))
```

Everything a script can do is in the [API reference](api.md); `Doc.Help()` lists it too, from the dAHKxodus that is running.

## Calls

- **Any command by name:** `Doc.InsertText("…")`, `Doc.FontSize(14)`, the arguments in the order the reference shows them, or as one object by name: `Doc.Find({text: "Sir", matchCase: true})`. `Doc.Exec("fontSize", {pts: 14})` is the same as `Doc.FontSize(14)`.
- **Queries read as properties:** `Doc.Text`, `Doc.WordCount`, `Doc.Path`, `Doc.Modified` (or `Doc.Text()`).
- **Toggles** switch with no argument and set with one: `Doc.Bold()` toggles, `Doc.Bold(true)` sets.
- **The program's own:** `Doc.Open`, `Doc.New`, `Doc.Save`, `Doc.ExportPdf`, `Doc.SaveCopy`, `Doc.Close`, `Doc.SetStatus`…

Commands act where the user would: on the selection, or at the caret. Each editing command is one undo step. Results come back as AutoHotkey values: text, numbers, true/false (1/0), objects (`Doc.FormatState().bold`) and arrays; JSON null as `""`.

Calls wait for their result, at most `Doc.Timeout` milliseconds (30 seconds). The editor runs each call when the ones before it, from any script, have finished. Don't call `Doc` from a Critical thread: the answer comes as a message, which a Critical thread doesn't take.

### Which window

A script started from dAHKxodus's Macros tab talks to that window. Any other script talks to the dAHKxodus window used last (the frontmost), or to `Doc.Window` if it is set. `Doc.NewWindow(path)` opens a window and answers with its handle:

```autohotkey
w := Doc.NewWindow("C:\Letters\reply.docx")
Doc.Window := w      ; Doc calls go to the new window from here on
```

`Doc.IsRunning` is true while a dAHKxodus is running.

### Errors

A command that fails throws a `DocError`, whose `Code` says why:

| Code | |
|---|---|
| `unknown_command` | there is no command of that name |
| `bad_arguments` | the arguments don't fit the command |
| `closed` | there is no document (dAHKxodus is starting, or the window has closed) |
| `refused` | there is nothing to act on |
| `cancelled` | the user cancelled a dialog |
| `busy` | dAHKxodus is waiting for the user (a dialog is open) |
| `error` | anything else; the message says what |

```autohotkey
try Doc.GoToBookmark("Signature")
catch DocError as e
    MsgBox e.Code ": " e.Message
```

## Events

`Doc.On(Event, Callback)` calls `Callback(e)` whenever the event happens; `Doc.Off(Event [, Callback])` stops it, and `Doc.Off()` stops all. Callbacks run one at a time, in the order the events happened, in a thread of their own; they may call `Doc`. Every `e` has `e.Name`; some events say more:

| Event | When | Also in `e` |
|---|---|---|
| `Opened` | a document was opened, or a new one started | `e.Path` (`""` for a new document), `e.FileName` |
| `Saved` | the document was saved | `e.Path` |
| `Modified` | the document became changed, or saved | `e.Modified` (true: changes not saved) |
| `TextChanged` | when typing pauses (about 0.3 s), or after a command | |
| `Command` | a command ran (from the ribbon, a key or a script) | `e.Command` (its name), `e.Label`, `e.Args` |
| `Closed` | the window has closed | |

`Doc.On` makes the script persistent: exit with `ExitApp` (on the `Closed` event, for example).

## Macros

On the **Macros** tab:

![The Macros tab: Macros, Record macro, Hotkeys, Event hooks and Command palette, and My buttons with a macro's button (Insert date) and Ribbon buttons](../assets/macros.png)

- **Macros ▾** runs the macros in the program's `macros` folder and your own (`Macros` beside settings.ini); right-click one of yours to delete it.
- **Record macro** (Ctrl+Shift+R) records your typing and the commands you run as a new macro, each line a `Doc` call: a recorded macro is also a good way to learn the calls.
- **Hotkeys…** gives a macro (or a [snippet](../guide/templates.md#snippets)) a hotkey, active while dAHKxodus is the active window.
- **Event hooks…**: see below.
- **Hotstrings…**: see [Hotstrings](#hotstrings).
- **Ribbon buttons…** puts macros on the ribbon as buttons of their own, in **My buttons**.
- **Command palette** (Ctrl+Shift+P, or Alt+Q) finds any command, macro, style or recent document.

A macro started from a window has that window's handle in the environment variable `DAHKXODUS_HWND`, and `Doc` talks to it.

### The macros that come with it

- **Arrange windows:** puts the open dAHKxodus windows side by side on the screen of the active one, each page fitted to its window's width.
- **Document statistics:** the document's word, character and paragraph counts, and its file.
- **Event monitor:** shows the events as they happen; a way to see what `Doc.On` gets.
- **Insert date:** today's date at the caret.
- **Join Selected Lines:** joins the paragraphs the selection touches into one, keeping their formatting: text copied from a PDF, a paragraph for every printed line, becomes running text again.
- **PDF on save:** each save also makes a PDF beside the document. It is a Saved hook: run it to switch it on or off.
- **Selection to Title Case:** capitalizes each word of the selection (or the word at the caret), keeping its formatting.
- **Word goal tracker:** a small always-on-top window showing progress towards a word goal, updated as you type.

## Hotstrings

**Macros > Hotstrings…** keeps abbreviations that become something else as you type them. They are AutoHotkey's own hotstrings, run by your AutoHotkey v2 in processes of their own, so nothing AutoHotkey allows is taken away. None are on until you switch them on. You choose every abbreviation; no prefix is imposed.

- **The list.** Each entry is a real AutoHotkey hotstring, which dAHKxodus writes into a script (`Hotstrings list.ahk`) exactly as you would write it by hand, so nothing AutoHotkey offers is held back. Pick an entry to edit it below the list:
    - **Abbreviation** and **Options**: any of AutoHotkey's [hotstring options](https://www.autohotkey.com/docs/v2/Hotstrings.htm#Options), `X` included. The ticks set the usual ones (`*` at once, `?` inside words, `C`, `B0`, `O`, `T`, `R`, `Z`, `X`); the box takes the rest (`C1`, `Kn`, `Pn`, `S`, `SI`/`SP`/`SE`, `0` to turn one off).
    - **Kind**: **Text** is a replacement, sent by AutoHotkey as it sends one: `{Enter}`, `{Tab}` and `^ ! + #` are keys unless the options have `T` or `R`; line breaks in the box are kept. **Code** runs when typed: a block of any code (`Run`, `FileMove`, `Doc` calls …), or with `X` one line, an expression or a call. **As written** is AutoHotkey source copied into the script exactly as you write it, for what one entry can't say: several hotstrings stacked on one function, their own options on each, `#HotIf` lines; the Abbreviation box then just names it in the list. **Inserted as is** puts the text in exactly as you wrote it: nothing in it is a key or AutoHotkey, so template tags (`{{ client.name }}`, `{%p for borrower in borrowers %}`), quotes, `;` and `` ` `` need no escaping. In dAHKxodus the editor inserts it in one step (one undo), each line a paragraph; with **Everywhere** ticked, other programs get it typed as it is. It suits blocks of boilerplate, such as the tagged clauses you build templates from. Extensions add kinds of their own (dAHKxodus Pro: matter fields and matter templates).
    - **Everywhere**: the hotstring works in any program; unticked, only while a dAHKxodus window is active (not in its dialogs).
    - **Test** shows what a Text or Inserted as is entry inserts; **Check** has AutoHotkey load the whole list and says what it can't, naming the hotstring. OK checks the same way before anything is kept.
- **Your own file.** **Edit My Hotstrings File** opens `My hotstrings.ahk` (in `Hotstrings` beside settings.ini; it is made with examples the first time). It is an ordinary AutoHotkey v2 script: any hotstring, with any option, `#HotIf`, hotkeys, timers and code. A hotstring there can start Excel or a browser, rotate logs, or call `Doc`. Tick **Run my hotstrings file with dAHKxodus** and it starts with dAHKxodus, again when you press OK, and ends with dAHKxodus. An error in it is AutoHotkey's to report, and the list keeps working.

```autohotkey
#Requires AutoHotkey v2.0
#SingleInstance Force
#Include <Doc>
:X:xlx::Run("excel.exe")                   ; anywhere
::rotlogs:: {
    FileMove(A_MyDocuments "\app.log", A_MyDocuments "\app " FormatTime(, "yyyy-MM-dd") ".log")
}
#HotIf WinActive("ahk_exe dAHKxodus.exe")  ; only in dAHKxodus
::sig:: {
    Doc.Window := WinActive("A")
    Doc.InsertText("Kind regards,`n")
}
#HotIf
```

Scripts read the list with `Doc.Hotstrings()`; `Doc.ExpandHotstring(abbreviation)` gives what one inserts now.

## Event hooks

**Macros > Event hooks…** gives an event a macro that dAHKxodus runs by itself when it happens. Unlike a script with `Doc.On`, nothing has to keep running: the macro starts, does its work and ends.

| Event | When | `A_Args[2]` |
|---|---|---|
| Started | dAHKxodus has started | |
| Opened | a document was opened | its file |
| NewDocument | a new document was started | |
| BeforeSave | a document is about to be saved: dAHKxodus waits for the macro | the file |
| Saved | a document was saved | its file |
| PdfExported | a PDF was written | the PDF |
| Closing | the window is about to close: dAHKxodus waits for the macro | the file |

The macro gets the event's name in `A_Args[1]` (and in the environment variable `DAHKXODUS_EVENT`), and the file in `A_Args[2]` (`DAHKXODUS_EVENT_DETAIL`). **BeforeSave** and **Closing** wait for their macro, for up to 15 seconds, so that it can change the document before it is saved, or save it before the window closes; the other events don't wait.

Switch a hook off to keep its macro chosen without it running. Scripts use `Doc.SetHook("Saved", "PDF on save.ahk")`, `Doc.SetHookOn("Saved", false)` and `Doc.Hooks()`.

An example, a Saved hook that keeps a dated copy of each save in a `Backups` folder beside the document:

```autohotkey
#Requires AutoHotkey v2.0
SavedFile := A_Args.Length >= 2 ? A_Args[2] : ""
if SavedFile != "" {
    SplitPath(SavedFile, , &Dir, &Ext, &Stem)
    DirCreate(Dir "\Backups")
    FileCopy(SavedFile, Dir "\Backups\" Stem " " FormatTime(, "yyyy-MM-dd HHmm") "." Ext, true)
}
```
