# dAHKxodus

**dAHKxodus is a word processor for Windows that opens and saves Word documents (.docx) as they are, and that AutoHotkey scripts can drive while you type.**

It has what everyday writing needs: styles, lists and legal numbering, tables, pictures and text boxes, headers and footers, sections and columns, footnotes, cross-references and tables of contents, comments and tracked changes, printing and PDF. What it doesn't understand in a document, it keeps: a .docx goes back to Microsoft Word with its formatting as it came.

And everything it does can be done from an [AutoHotkey](https://www.autohotkey.com/) script: insert text, apply styles, fill in templates, react to the document being saved, or record your own steps as a macro.

![dAHKxodus with a lease: the ribbon's Home tab, the page with a title, headings, a numbered list, a table with a shaded header row, and a comment card beside the page](assets/showcase.png)

## Where to start

- **New to dAHKxodus?** [Getting started](getting-started.md) installs it and opens your first document.
- **Writing:** the [User guide](guide/documents.md) goes through documents, formatting, styles, tables and pages.
- **Templates and form letters:** [Templates, snippets and mail merge](guide/templates.md).
- **Scripting:** [Automation](automation/index.md) shows how scripts control dAHKxodus, and the [API reference](automation/api.md) lists every call.

!!! note "A work in progress"
    dAHKxodus is built in milestones, and this documentation describes the latest. Version 1.0 comes when it can replace [AhkWord](https://github.com/burque505/AhkWord), its predecessor, for daily work; the [roadmap](https://github.com/burque505/dAHKxodus/blob/main/ROADMAP.md) has what is done and what is next.

## What it is made of

dAHKxodus is the successor of AhkWord. Its page is the Word editor of [Docxodus](https://github.com/JSv4/Docxodus), shown in a WebView2 window, and Docxodus's editing engine runs natively in .NET, so a long document opens in a few seconds. The program around it (files, printing, dialogs, the AutoHotkey bridge) is written in C# and started by AutoHotkey v2; [Csharp-in-AHK](https://github.com/burque505/Csharp-in-AHK) compiles it when it starts, or it runs as a precompiled `dAHKxodus.exe`. It is free and open source, under the MIT license, at [github.com/burque505/dAHKxodus](https://github.com/burque505/dAHKxodus).
