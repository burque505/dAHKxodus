# Templates, snippets and mail merge

## Templates

A template is a document to start new ones from: a letterhead, a pleading, a form. dAHKxodus keeps yours in one **Templates** folder, `%APPDATA%\dAHKxodus\Templates` (portable mode: `data\Templates`) unless you choose another in **Settings > Templates folder**: Word templates (`.dotx`, `.dotm`) and ordinary documents (`.docx`).

- **File > New from Template…** lists them and starts a new, untitled document from the one you choose. Folders you make inside the Templates folder (say `Letters` and `Reports`) group your templates: the dialog shows them as a tree, and the box above it finds a template by any words of its name or folder, in every folder at once. Its first Save asks for a .docx name, so the template stays as it was. **Browse…** starts from a template kept anywhere else (a `.dotx`, `.dotm` or `.docx`); the dialog remembers its folder for next time.
- **Settings > New documents start from** a template of the folder (or of a folder inside it) makes it what **New** (Ctrl+N) starts from.
- **Save As > Word template (\*.dotx)** saves the document as a template (the dialog starts in the Templates folder; open or make one of its folders there to put it in that group).
- **File > Open** on a template opens the template itself, to change it.

A template double-clicked in Explorer, or dropped on the window, starts a new document from it, as in Word.

## Snippets

**Insert > Snippets** keeps pieces of documents to insert again: a letterhead, a clause, a signature block.

- Select it and choose **Save Selection as Snippet…**; the list then inserts it at the caret with its own formatting (as Keep Source Formatting pastes it).
- **Manage Snippets…** inserts, renames (F2) and deletes them (to the Recycle Bin).
- A snippet can have a hotkey: the Macros tab's **Hotkeys…** lists the snippets after the macros. The command palette lists them as "Snippet: name".

A snippet is an `.html` file in `%APPDATA%\dAHKxodus\Snippets` (portable mode: `data\Snippets`), a page of its own that opens in a browser too. An `.html` or `.txt` file you put there yourself is listed as well; a `.txt` one goes in as plain text, taking the formatting where it lands. Like a paste, a snippet brings text, paragraphs, lists, tables, links and pictures, not fields, footnotes, comments or tracked changes.

## Filling in a form

A form made in Word can hold fields of its own (content controls): a name to type, a state to choose from a list, a date, a box to check. Click one and it is shaded.

- **Text**: the gray words in an empty field ("Click or tap here to enter text.") are selected with one click, and what you type takes their place. Delete all of it and they come back. Tab goes to the next field.
- **A list**: the arrow at its end, or Alt+Down, opens it. Click an item, or go to it with the arrow keys or its first letter and press Enter. Esc closes the list and changes nothing. In a **combo box** you can also type something that is not in the list.
- **A date**: the arrow, or Alt+Down, opens a calendar: click a day, or go to it with the arrow keys (Page Up and Page Down go four weeks) and press Enter. **Today**, or its first letter, picks today. A date you type is shown the way the field shows dates once you leave it.
- **A check box**: a click turns it, and so does the space bar.

Fields that stand for the same thing, such as a borrower's name in several places, change together, in headers and footers too. A field that its author locked can't be changed. With Track changes on, a choice is a tracked change like any other, and each choice is one step for Undo.

## Mail merge

A template with fields to fill, opened as a new document (**New from Template**, or **New** with a template set in Settings), opens with its fields, as the template has them. **File > Mail Merge…** fills them when you are ready: its dialog has a box for each field, and a check box for a yes/no field that an IF tests. **Merge** makes a new document with the values (the open one stays as it is). Until the new document is saved, the merge uses the template's data source, field matches and file-name pattern; when it is first saved, it keeps them.

### The fields it fills

- Word's **MERGEFIELD** (with its `\* \b \f \# \@` switches), **IF** (its text may run over several paragraphs), `=` formulas, **FILLIN**, **ASK** and the REF fields showing its answer;
- **content controls**, named by tag, title or the custom XML they are bound to;
- typed placeholders: `{{Name}}`, `{{Name|default}}` and `<<Name>>` (the markers are `[Merge] Markers` in settings.ini).

Text that only looks like a merge field (`«Name»` typed or pasted as text) stays as it is, as in Word. Word's data-source setting is removed from the new document, so Word doesn't ask for a data source.

### Data sources

At the top of the dialog, **Open…** a list of rows:

- CSV or tab-separated text;
- an Excel workbook (a sheet);
- JSON (an array of objects; nested keys as `a.b`);
- an Access database (a table or a saved select query; needs the Access Database Engine, which comes with Office).

**Paste…** takes a list copied from Excel. A column fills the field of the same name (case, spaces and `_` don't count); **Match Fields…** picks a column for the others, and a field with no column keeps what you type (the same in every row).

The arrows show a row at a time in the boxes; **Recipients…** lists the rows with a check box each and a Find box, for the ones to merge. **Merge** then makes:

- the row shown, as a new document;
- all checked rows in one new document, each from a new page;
- a Word file for each row, or a PDF for each row, in a folder you choose, named by a pattern such as `{LastName} letter` (`{#}`: the row's number).

The dialog remembers each template's data source, its field matches and its file-name pattern.

### Records

**Records** keep a set of values under a name (the Record box, **Save**): pick one to fill the boxes again. They are JSON files in `%APPDATA%\dAHKxodus\Records` (portable mode: `data\Records`); a script can write them too.

### The Mailings tab

The **Mailings** tab is Word's, for making merge documents:

- **Start Mail Merge**, **Select Recipients** (use an existing list, use a field list, edit the recipient list, clear recipients);
- the **Merge Fields** pane, to insert, format and edit merge fields; **Highlight Merge Fields**;
- **Address Block**, **Greeting Line** and **Rules**;
- **Envelopes**, printed on their own paper size, and **Labels**, in Avery and custom sizes;
- **Preview Results**, a record at a time, and **Finish & Merge**.

### From a script

`Doc.MergeFields()` lists the fields; `Doc.Merge(values)` merges this window's document (values: a Map of field name to text, or a record's name; left out, the dialog asks); `Doc.New(template, values)` starts a merged document from a template without the dialog.

```autohotkey
#Requires AutoHotkey v2.0
#Include "Doc.ahk"
Doc.New("Engagement letter", Map("ClientName", "Ada Lovelace", "Fee", "500"))
Doc.Save("C:\Letters\Lovelace.docx")
```
