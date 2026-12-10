// What an extension (dax_extensions.cs: dAHKxodus Pro's features) can add to dAHKxodus: commands, in the File menu or
// as buttons on a ribbon tab (MainForm.AddCommand). The command palette (Alt+Q) lists them from there, scripts call them
// as Doc calls, and a macro being recorded records them. What a command can do with the document is MainForm's
// extension calls ("---- Extensions" in dAHKxodus.cs). Loaded by dAHKxodus.cs (#load).

/// A command an extension adds. Name: its name for scripts, a word in lowerCamel as dAHKxodus's own (fillTemplate:
/// Doc.FillTemplate()), not one of the editor's or the program's. Label: what the File menu and the button say, and
/// Tip their tooltip, in the language in use (Lang.Code), the extension's own texts. FileMenu: listed in the File
/// menu, after Mail Merge. Tab and Group: a button in a group of that label on that ribbon tab ("home", "insert",
/// "layout", "references", "mailings", "review", "view"); commands with the same tab and group share the group, in the
/// order added. Run: what it does, on the window it was chosen in (on its UI thread); a script's call waits for it, and
/// an exception from it is logged and shown.
sealed record ExtensionCommand(string Name, string Label, Func<MainForm, Task> Run)
{
    public string Tip { get; init; } = "";
    public bool FileMenu { get; init; }
    public string Tab { get; init; } = "";
    public string Group { get; init; } = "";
}
