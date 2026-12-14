# Requirements

## To run it

- **Windows 10 or 11**, 64-bit.
- The **Microsoft Edge WebView2 Runtime**, which shows the editor. Windows 11 has it; on Windows 10 it usually comes with Microsoft Edge, or from [Microsoft's page](https://developer.microsoft.com/microsoft-edge/webview2/).
- The **Full** installer and its portable zip need nothing else.
- The **Light** installer and its portable zip use the **.NET 10 Desktop Runtime** (64-bit) and **AutoHotkey v2** (64-bit) already on the computer; Setup offers to get them if it doesn't find them. An older .NET (9 or before) is not enough.

The installers install for your Windows user only and need no administrator rights.

## To run it from the source

- AutoHotkey v2, 64-bit;
- the .NET 10 SDK, with the `wasm-tools` workload;
- Node.js;
- Git for Windows.

See [For developers](../developers.md).

## Optional

- **Microsoft Office**: dAHKxodus takes your name and initials from Office's user information when it is installed. An Access database as a mail-merge data source needs the Access Database Engine, which comes with Office.
- **AutoHotkey v2** installed, to write and edit your own macros in an editor of your choice.

Opening Word 97-2003 (.doc), RTF and OpenDocument text (.odt) files needs neither Word nor LibreOffice.
