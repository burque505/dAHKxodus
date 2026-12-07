# For developers

## How it is put together

- **The page** (`web\index.html`): Docxodus's Word editor and ribbon, from the editor package built out of the [Docxodus fork](https://github.com/burque505/Docxodus), shown in a WebView2 window. The page adds dAHKxodus's own parts: the File menu, the command palette, themes, snippets, the Macros tab.
- **The engine**: Docxodus's editing engine, running natively in .NET in the host process; the page calls it through a WebView2 host object. (A WebAssembly copy also ships for a few rarely used functions; the `-nowasm` builds leave it out.)
- **The host** (`dAHKxodus.cs` and `host\*.cs`): the window, files, printing and PDF, the dialogs, settings, recovery, and the AutoHotkey bridge. [Csharp-in-AHK](https://github.com/burque505/Csharp-in-AHK) compiles it when `dAHKxodus.ahk` starts, so a change to a `.cs` file takes effect at the next start.
- **The AutoHotkey side** (`dAHKxodus.ahk`, `Doc.ahk`): starts the host, and carries scripts' calls and events (WM_COPYDATA messages) to the window.

Most changes to editing go into the fork, in small branches that can be offered upstream; `docxodus.lock` names the fork commit dAHKxodus is built with.

## Building

From the source, see [Getting started](getting-started.md) ("From the repository"). Then:

- `.\build-engine.ps1` builds the engine and the editor package from the fork's commit in `docxodus.lock` (the fork's clone must be clean and at that commit; `-UpdateLock` takes the clone's commit as the new lock).
- `vs\dAHKxodus.csproj` builds the same sources into `dAHKxodus.exe`, which starts without Csharp-in-AHK's compile. `.\build-exe.ps1` publishes it, precompiled, to `vs\publish`. `vs\dAHKxodus.slnx` opens in Visual Studio, where errors and the debugger point at the real files. The exe finds `web\` and `dAHKxodus.ahk` in the folder above it, and starts `dAHKxodus.ahk /companion` beside it for the AutoHotkey bridge (AutoHotkey v2 from `DAHKXODUS_AUTOHOTKEY`, beside the exe, or where its installer put it).
- `installer\make_installer.ps1` (PowerShell 7) makes the installers and portable zips.

## Checks

- `tests\engine`: headless checks of the editing engine (`dotnet run -c Release` in that folder).
- `AutoHotkey64.exe dAHKxodus.ahk file.docx /measure out.docx`: opens the file, makes an edit through the AutoHotkey bridge, checks Undo and Redo, adds a comment and a picture, saves a copy and closes; timings and results go to `logs\dahkxodus.log`. `tests\run-measure.ps1` runs it on a desktop of its own (`-Exe` for `dAHKxodus.exe`, `-Language es` in Spanish, `-Recovery` and `-RecoveryLater` for the recovery paths).
- `tests\check-lang.ps1`: each `lang\*.json` has every text of `lang\en.json`, with the same placeholders. `node tests\check-ribbon-lang.mjs` checks the ribbon's tables (`lang\*.ribbon.json`).
- `tests\check-saved.ps1 out.docx`: the saved copy's comment and picture.
- `tests\pdf-markup-check.ps1`: Export to PDF showing markup.
- `dotnet run -c Release` in `tests\merge`: mail merge.

## Translations

The program's texts are in `lang\en.json` and `lang\es.json`; the ribbon's in `lang\es.ribbon.json`, keyed by its English. A new language is a new pair of files, checked by the scripts above.

## This documentation

The pages are Markdown in `docs\`, built with [MkDocs](https://www.mkdocs.org/) and the [Material theme](https://squidfunk.github.io/mkdocs-material/) (`mkdocs.yml`), and published to GitHub Pages by `.github\workflows\docs.yml` on each push to `main` that changes them.

- `pip install -r docs\requirements.txt` installs the versions the site is built with.
- `python make_docs.py serve` shows the site at `http://127.0.0.1:8000`, rebuilt as the pages change; `python make_docs.py build` builds it into `site\`.
- `python make_docs.py api` writes the [API reference](automation/api.md) from a running dAHKxodus: start it first. Run it after a change to the commands, and commit the page.
- A Spanish page is `page.es.md` beside `page.md`; a page without one shows in English on the Spanish site.

## Contributing

Issues and pull requests are welcome at [github.com/burque505/dAHKxodus](https://github.com/burque505/dAHKxodus). dAHKxodus is under the MIT license; its components' licenses are in `THIRD-PARTY-NOTICES.md` and `licenses`.
