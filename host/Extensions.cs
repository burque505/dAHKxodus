// What an extension (dax_extensions.cs, e.g. dAHKxodus Pro) can add to dAHKxodus: commands, in the File menu or
// as buttons on a ribbon tab (MainForm.AddCommand). The command palette (Alt+Q) lists them from there, scripts call them
// as Doc calls, and a macro being recorded records them. What a command can do with the document is MainForm's
// extension calls ("---- Extensions" in dAHKxodus.cs). Also mail merge data sources of their own (MainForm.AddMergeSource).
// An extension hears that a window's document was saved, and where (MainForm.DocumentSaved), and can tell a window's
// document from the next one it holds (MainForm.DocumentNumber). A folder of macros of its own, a section of the Macros
// tab's list (Macros.AddFolder, dAHKxodus.cs),
// a macro started by itself (MainForm.StartMacroAsync), such as one that stays running, and PDFs of documents it
// made, written as a mail merge writes its own (MainForm.WritePdfsAsync). A converter of its own for an older format,
// tried before dAHKxodus's own (MainForm.AddImporter).
// Loaded by dAHKxodus.cs (#load).
using System.Text.Json.Nodes;

/// A command an extension adds. Name: its name for scripts, a word in lowerCamel as dAHKxodus's own (myCommand:
/// Doc.MyCommand()), not one of the editor's or the program's. Label: what the File menu and the button say, and
/// Tip their tooltip, in the language in use (Lang.Code), the extension's own texts. FileMenu: listed in the File
/// menu, after Mail Merge. Tab and Group: a button in a group of that label on that ribbon tab ("home", "insert",
/// "layout", "references", "mailings", "review", "view"), or "extensions": the extensions' own tab, after Macros, shown
/// only while a command is on it; commands with the same tab and group share the group, in the order added. Run: what it does, on the window it was chosen in (on its UI thread); a script's call waits for it, and
/// an exception from it is logged and shown.
sealed record ExtensionCommand(string Name, string Label, Func<MainForm, Task> Run)
{
    public string Tip { get; init; } = "";
    public bool FileMenu { get; init; }
    public string Tab { get; init; } = "";
    public string Group { get; init; } = "";
    /// A shortcut that runs it while the window is active, named as a macro's hotkey is ("Alt+Shift+I": Ctrl, Alt, Shift,
    /// then the key); "" for none. Its button's tooltip names it, and the palette lists it. A macro's hotkey on the same
    /// keys goes first.
    public string Keys { get; init; } = "";
    /// For scripts: the arguments a call takes, in order (Doc.MyCommand(a, b)), "?" after one that may be left out; one
    /// whose name starts with "values" takes an object (or a string). Doc.Help() and Doc.Commands() show them.
    public string[] Args { get; init; } = [];
    /// What a script's call answers, for Doc.Help(); only with Call.
    public string Returns { get; init; } = "";
    /// What a script's call does, given the window and the call's arguments by name (as the script gave them), answering
    /// its value; it runs on the window's UI thread, a dialog it shows an ordinary one. Throw ExtensionCallError to refuse
    /// with a code (the script's DocError has it); any other exception is an "error". Null: a script's call runs Run and
    /// answers true (false when it could not).
    public Func<MainForm, JsonObject, Task<JsonNode?>>? Call { get; init; }
}

/// A script's call of an extension command refused (ExtensionCommand.Call). Code: what the script's DocError says, such
/// as "refused" (it can't be done now), "bad_arguments" or "cancelled".
sealed class ExtensionCallError(string code, string message) : Exception(message)
{
    public string Code { get; } = code;
}

/// A mail merge data source an extension offers (MainForm.AddMergeSource), beside the files the merge reads
/// (host\MergeData.cs): in the Mail Merge dialog's More Sources menu and under Mailings > Select Recipients. Name: its
/// name, a word in lowerCamel; a document's merge remembers it ([Merge Sources] "extension:name|table"), not a path.
/// Label: what the menus say, Tip their tooltip. Tables: the tables it holds now, by the names shown and remembered
/// (one, "": none to choose). Load: a table's rows; throw to refuse (the message is shown). Fallback: the data of a
/// document that has no data source or field list of its own: the Merge Fields pane lists its columns, Preview Results
/// shows its rows and the Mail Merge dialog starts from it; null when it has none now. Each runs on the window's UI
/// thread. When what they answer changes, call MainForm.MergeSourcesChanged().
/// A converter an extension offers for older formats (MainForm.AddImporter): File > Open, dropping, Recent and Review >
/// Compare try it before dAHKxodus's own converters (host\Import.cs) for a file of one of its Kinds (what the file's
/// first bytes say it is: Import.Kind.Doc, Rtf, Odt). Name: its name, a word in lowerCamel, for the log. Convert: the
/// file's bytes to .docx bytes; null, an exception (logged) or bytes that aren't a .docx leave the file to dAHKxodus's
/// own converters, as if there were none. It runs where the file is being opened (the window waits for it, as for
/// dAHKxodus's own): it should not take long, and must not show anything.
sealed record ExtensionImporter(string Name, Import.Kind[] Kinds, Func<byte[], byte[]?> Convert);

sealed record ExtensionMergeSource(string Name, string Label, Func<MainForm, List<string>> Tables, Func<MainForm, string, MergeTable> Load)
{
    public string Tip { get; init; } = "";
    public Func<MainForm, MergeTable?>? Fallback { get; init; }
}
