# Settings and folders

## The Settings dialog

**File > Settings** (or Ctrl+,, or the button beside Save) opens dAHKxodus's settings:

- **Your name on comments and changes**, and your initials (see below).
- **Language:** English or Spanish, or **Automatic** (Windows's display language), for the ribbon and dAHKxodus's own dialogs and messages.
- **Recent documents listed:** how many documents the Recent list keeps (0: no list).
- **Save a recovery copy every … minutes** (see [Autosave and recovery](../guide/documents.md#autosave-and-recovery); 0: never).
- **Open the last document when dAHKxodus starts without one.**
- **Templates folder:** where your templates are kept; empty: `%APPDATA%\dAHKxodus\Templates`. **Browse…** picks any folder, a shared one on the network too.
- **New documents start from:** a blank document, or a template of your Templates folder.

dAHKxodus also remembers the window's place and size, the view (page or continuous, zoom, comments shown, the side panes) and the theme, and starts with them next time.

## Your name on comments and changes

dAHKxodus puts your name and initials on the comments you add and the changes it tracks. It takes them from Office's user information (what Word uses) when Office is installed, otherwise from your Windows account. To choose them yourself, type them in Settings, or add them to `settings.ini`:

```ini
[User]
Name=Ada Lovelace
Initials=AL
```

## Folders

| What | Where |
|---|---|
| `settings.ini`, with the recent documents | `%APPDATA%\dAHKxodus` |
| Your templates | `%APPDATA%\dAHKxodus\Templates`, or the folder chosen in Settings |
| Your snippets | `%APPDATA%\dAHKxodus\Snippets` |
| Mail-merge records | `%APPDATA%\dAHKxodus\Records` |
| Your macros | `%APPDATA%\dAHKxodus\Macros` |
| Recovery copies | `%LOCALAPPDATA%\dAHKxodus\Recovery` |
| WebView2's profile and other working files | `%LOCALAPPDATA%\dAHKxodus` |

Type a folder's name, such as `%APPDATA%\dAHKxodus`, into Explorer's address bar to go there.

**Portable mode:** with a file named `portable` (or `portable.txt`) beside `dAHKxodus.ahk`, all of these go in a `data` folder beside it instead, so the folder can be carried to another computer. A fresh portable copy has an empty `data\Templates`: copy your templates in from `%APPDATA%\dAHKxodus\Templates` to have them there.

(Earlier versions kept settings.ini beside `dAHKxodus.ahk`; it is moved the first time.)

## settings.ini

Most of settings.ini is written by the dialogs. A few entries you may want to know:

| Section and key | |
|---|---|
| `[User] Name`, `Initials` | your name and initials on comments and changes |
| `[General] Language` | the language (`en`, `es`, or empty for Automatic: Windows's display language when dAHKxodus has it, else English) |
| `[General] RecentMax` | how many recent documents are listed |
| `[General] AutosaveMinutes` | minutes between recovery copies (0: never) |
| `[General] OpenLastAtStart` | open the last document at a start without one |
| `[General] NewFrom` | the template New starts from (empty: blank) |
| `[General] PdfMarkup` | Export to PDF's last choice of markup |
| `[View] Theme` | the theme |
| `[Merge] Markers` | the markers of typed merge placeholders |

## Environment variables

| Variable | |
|---|---|
| `DAHKXODUS_LANGUAGE` | the language for this run (`en` or `es`), the settings left as they are |
| `DAHKXODUS_AUTOHOTKEY` | the AutoHotkey v2 that `dAHKxodus.exe` uses for the AutoHotkey bridge |
| `DAHKXODUS_HWND` | given to a macro started from a window: that window, for `Doc` |
| `DAHKXODUS_EVENT`, `DAHKXODUS_EVENT_DETAIL` | given to an event hook's macro: the event and its file |
