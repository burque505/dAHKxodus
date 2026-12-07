# Troubleshooting

## dAHKxodus doesn't start

**"Windows protected your PC"** (SmartScreen) the first time: dAHKxodus isn't signed yet. Click **More info**, then **Run anyway**.

**"Smart App Control blocked an app that may be unsafe".** Smart App Control, which some new Windows 11 PCs have on, blocks programs that aren't signed by a publisher it knows, with no Run anyway. It is in **Windows Security > App & browser control > Smart App Control settings**. Think before you turn it off: on many versions of Windows 11 it can't be turned on again without resetting Windows.

**An error about .NET** (the Light edition). dAHKxodus needs the .NET 10 Desktop Runtime; an older .NET is not enough. Install it with `winget install Microsoft.DotNet.DesktopRuntime.10`, or use the Full edition, which has it inside.

**A blank window, or an error about WebView2.** The editor needs the Microsoft Edge WebView2 Runtime. Windows 11 has it; on Windows 10, install it from [Microsoft's page](https://developer.microsoft.com/microsoft-edge/webview2/).

## Typing

**After snapping the window to one side of the screen** (Windows+Left or Right, or dragging it to an edge), **click in the document before typing**: the snap takes the keyboard focus away from it. In an empty document, a click anywhere on the page below the first line puts the cursor there.

**The first pages of a long document don't take typing.** They are read-only until the rest of the document is laid out, usually a few seconds.

## Scripts

**"dAHKxodus is not running"** from a script: start dAHKxodus first, or check `Doc.IsRunning`.

**A `busy` error:** dAHKxodus is waiting for you in a dialog. Close the dialog, and the next call goes through.

**A script talks to the wrong window:** set `Doc.Window` to the window's handle (`Doc.NewWindow` answers with it), or start the script from the Macros tab of the window it is for.

## Recovering a document

If dAHKxodus ended without closing, its next start without a document offers the recovery copy (see [Autosave and recovery](../guide/documents.md#autosave-and-recovery)). The copies are in `%LOCALAPPDATA%\dAHKxodus\Recovery` until you recover or discard them.

## The log

dAHKxodus writes what it does, and any error, to its log: `logs\dahkxodus.log` in the program's folder. Please report a problem on the [issues page](https://github.com/burque505/dAHKxodus/issues), with what the log says about it (look it over first: it has the names of the files you opened).
