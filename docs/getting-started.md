# Getting started

## 1. Get dAHKxodus

=== "The installer"

    On the [Releases page](https://github.com/burque505/dAHKxodus/releases), the newest installer preview has:

    - **Light** (`dAHKxodus-…-light-setup.exe`, about 26 MB): uses the AutoHotkey v2 and the .NET 10 Desktop Runtime already on your computer. Setup offers to get them if it doesn't find them.
    - **Full** (`dAHKxodus-…-setup.exe`, about 59 MB): everything inside, nothing else to install.
    - **Portable** (`…-portable.zip`, in either edition): unzip it anywhere you can write to and run `dAHKxodus.exe`; nothing is installed.

    Both installers install for your Windows user only, without administrator rights. They aren't signed yet, so Windows may say *Windows protected your PC* the first time: click **More info**, then **Run anyway**. The release notes say the same.

    Some releases also have **-nowasm** builds: the same program without the WebAssembly copy of the editing engine, a smaller download. dAHKxodus edits through the native engine either way.

=== "From the repository"

    You need Windows 10 or 11 with the WebView2 runtime (Windows 11 has it), [AutoHotkey v2](https://www.autohotkey.com/) 64-bit, the .NET 10 SDK with the `wasm-tools` workload, Node.js, and Git for Windows.

    1. Clone [the repository](https://github.com/burque505/dAHKxodus) and, beside it, the Docxodus fork:
       `git clone https://github.com/burque505/Docxodus docxodus-src`
    2. In the fork's clone, check out the commit named in `docxodus.lock`.
    3. In dAHKxodus's folder, build the engine and the editor package (the WebAssembly build takes several minutes):
       `.\build-engine.ps1`
    4. Start it: `AutoHotkey64.exe dAHKxodus.ahk [file.docx]`

    [For developers](developers.md) has more: the exe build, the checks, and how the parts fit together.

## 2. The first start

dAHKxodus opens with a new blank document, or with the document you started it with. Double-click a `.docx` (once dAHKxodus is its program), drop one on the window, or use **File > Open** (Ctrl+O). See [Documents and files](guide/documents.md).

- **Alt+Q**, or the **Search** box in the title bar, finds any command by name, as Word's search box does. See [The ribbon and keyboard](guide/ribbon.md).
- Word 97-2003 documents (`.doc`) and RTF files open too, converted to .docx inside dAHKxodus; **Save** then writes a .docx beside the old file. See [File formats](reference/formats.md).

!!! tip "En español"
    dAHKxodus's interface is in English or Spanish, the ribbon included: **File > Settings > Language**. **Automatic** follows Windows's display language. See [Settings and folders](reference/settings.md).

!!! tip "Your name on comments"
    Comments and tracked changes carry your name and initials. dAHKxodus takes them from Office (what Word uses) or your Windows account; to choose them yourself, see [Settings](reference/settings.md#your-name-on-comments-and-changes).

## Where your settings are kept

`settings.ini`, your templates, snippets, records and macros are in `%APPDATA%\dAHKxodus` (type that into Explorer's address bar to go there); recovery copies and WebView2's profile are in `%LOCALAPPDATA%\dAHKxodus`.

**Portable mode:** with a file named `portable` (or `portable.txt`) beside `dAHKxodus.ahk`, all of these go in a `data` folder beside it instead, so the folder can be carried to another computer. [Settings and folders](reference/settings.md) has the details.

## New to AutoHotkey?

[AutoHotkey](https://www.autohotkey.com/) is a free scripting language for Windows, for hotkeys and small programs. dAHKxodus runs on it, but **you don't need to know it to write documents**.

What AutoHotkey adds is that dAHKxodus can be automated, if you want that:

- **Macros** (the Macros tab): scripts that do things in the document for you. **Record macro** (Ctrl+Shift+R) writes one from what you type and click, so you can make one without writing any code.
- **Hotkeys** for macros and snippets, and **event hooks**: a macro run by itself when a document is opened or saved.
- **Ribbon buttons** for your own macros.

[Scripts, events and macros](automation/index.md) has the details.

A macro is a program, and it can do anything a program can on your computer. Run, or hook to an event, only macros you wrote yourself or got from someone you trust.

## Next

- The [User guide](guide/documents.md), starting with opening and saving documents.
- [Troubleshooting](reference/troubleshooting.md), if the first start doesn't go as described.
