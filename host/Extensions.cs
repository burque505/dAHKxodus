// What an extension (dax_extensions.cs, e.g. dAHKxodus Pro) can add to dAHKxodus: commands, in the File menu or
// as buttons on a ribbon tab (MainForm.AddCommand). The command palette (Alt+Q) lists them from there, scripts call them
// as Doc calls, and a macro being recorded records them. What a command can do with the document is MainForm's
// extension calls ("---- Extensions" in dAHKxodus.cs). Loaded by dAHKxodus.cs (#load).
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
