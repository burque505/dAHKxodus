// The right-click menu's table commands: added to the browser's own menu (which keeps Cut, Copy, Paste and the spelling
// suggestions) when the click, or the menu key, is in a table of the document. Word's items by Word's names: Insert,
// Delete, Merge Cells, Split Cells, Select, alignment, text direction, borders, shading, even rows and columns, AutoFit,
// Repeat Header Rows and Table Properties. Each acts on the cells selected (several: all of them, as one undo step), else
// on the caret's cell, through the editor's commands (window.dax.exec), so a macro being recorded gets them too.
// What the table is like (how many rows and columns are selected, a merged cell, the alignment now) comes from the page
// (window.dax.tableMenu, the editor's tableMenu()); null: not in a table, and nothing is added.
// Loaded by dAHKxodus.cs (#load).
using System.Drawing;
using System.Drawing.Imaging;
using System.Text.Json.Nodes;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;

/// One entry of the menu: a command with its arguments, a submenu (Items), or a line between groups (Label "").
sealed record TableMenuEntry(string Label, string Command = "", JsonObject? Args = null, List<TableMenuEntry>? Items = null, bool Enabled = true, bool? Checked = null, Color? Swatch = null) {
    public static readonly TableMenuEntry Line = new("");
}

static class TableMenu {
    /// The shades offered under Shading (Word's theme tints, light enough for black text), by their text's name.
    static readonly (string Key, string Fill)[] Shades = {
        ("lightGray", "#F2F2F2"), ("gray", "#D9D9D9"), ("darkGray", "#BFBFBF"), ("lightBlue", "#DEEAF6"), ("lightGreen", "#E2EFD9"),
        ("lightYellow", "#FFF2CC"), ("lightOrange", "#FBE4D5"),
    };

    static string T(string key) => Lang.T("tableMenu." + key);
    static TableMenuEntry Cmd(string key, string command, JsonObject? args = null, bool enabled = true, bool? on = null) => new(T(key), command, args, null, enabled, on);
    static TableMenuEntry Sub(string key, params TableMenuEntry[] items) => new(T(key), Items: items.ToList());

    /// The entries for a table as the page describes it (the editor's tableMenu()).
    public static List<TableMenuEntry> Entries(JsonObject table) {
        int Int(string name) => (int?)table[name] ?? 0;
        bool Is(string name) => (bool?)table[name] ?? false;
        // (single cells can't be put in, taken out, merged or split with their changes tracked: Word doesn't track that either)
        var free = !Is("tracking");
        string Text(string name) => (string?)table[name] ?? "";
        var several = Int("cells") > 1;
        var list = new List<TableMenuEntry> {
            Sub("insert",
                Cmd("columnsLeft", "insertColumn", new() { ["where"] = "left" }), Cmd("columnsRight", "insertColumn", new() { ["where"] = "right" }),
                Cmd("rowsAbove", "insertRow", new() { ["where"] = "above" }), Cmd("rowsBelow", "insertRow", new() { ["where"] = "below" }),
                TableMenuEntry.Line,
                Cmd("cellsRight", "insertCells", new() { ["shift"] = "right" }, free), Cmd("cellsDown", "insertCells", new() { ["shift"] = "down" }, free)),
            Sub("delete",
                Cmd("deleteRows", "deleteRow"), Cmd("deleteColumns", "deleteColumn"), Cmd("deleteTable", "deleteTable"),
                TableMenuEntry.Line,
                Cmd("cellsLeft", "deleteCells", new() { ["shift"] = "left" }, free), Cmd("cellsUp", "deleteCells", new() { ["shift"] = "up" }, free)),
        };
        if (several) list.Add(Cmd("merge", "mergeCells", enabled: free));
        list.Add(Cmd("split", SplitDialog, enabled: free));
        list.Add(Sub("select", new[] { "cell", "row", "column", "table" }.Select(p => Cmd("select." + p, "selectCells", new() { ["part"] = p })).ToArray()));
        list.Add(TableMenuEntry.Line);
        list.Add(Sub("alignment", new[] { "top", "center", "bottom" }.Select(a => Cmd("align." + a, "cellAlignment", new() { ["align"] = a }, on: Text("align") == a)).ToArray()));
        list.Add(Sub("direction", new[] { "horizontal", "down", "up" }.Select(d => Cmd("direction." + d, "textDirection", new() { ["direction"] = d }, on: Text("direction") == d)).ToArray()));
        list.Add(Sub("borders", new[] { "all", "outside", "inside", "none" }.Select(b => Cmd("borders." + b, "tableBorders",
            new() { ["spec"] = new JsonObject { ["scope"] = b == "none" ? "all" : b, ["style"] = b == "none" ? "none" : "single", ["size"] = 4 } })).ToArray()));
        list.Add(Sub("shading", Shades.Select(s => Cmd("shade." + s.Key, "cellShading", new() { ["fill"] = s.Fill }) with { Swatch = ColorTranslator.FromHtml(s.Fill) })
            .Append(TableMenuEntry.Line).Append(Cmd("shade.none", "cellShading", new() { ["fill"] = "" })).Append(Cmd("shade.more", MoreColors)).ToArray()));
        list.Add(TableMenuEntry.Line);
        list.Add(Cmd("evenRows", "distributeRows", enabled: Int("tableRows") > 1));
        list.Add(Cmd("evenColumns", "distributeColumns", enabled: Int("tableColumns") > 1));
        list.Add(Sub("autoFit", new[] { "contents", "window", "fixed" }.Select(f => Cmd("autoFit." + f, "autoFit", new() { ["fit"] = f })).ToArray()));
        list.Add(TableMenuEntry.Line);
        list.Add(Cmd("repeatHeader", "repeatHeaderRow", new() { ["on"] = !Is("headerRow") }, Is("atTop"), Is("headerRow")));
        list.Add(Cmd("properties", PropertiesDialog));
        return list;
    }

    /// What the host does itself: Shading > More Colors… (it asks for the color, then runs cellShading with it), the
    /// ribbon's dialogs, and Cut and Copy of the cells selected.
    public const string MoreColors = "moreColors", SplitDialog = "splitCellsDialog", PropertiesDialog = "tableDialog", Cut = "cut", Copy = "copy";

    /// With cells selected the browser sees no selection, so its Cut and Copy are off: these take their places.
    public static void OfferCutAndCopy(IList<CoreWebView2ContextMenuItem> menu, CoreWebView2Environment environment, Action<TableMenuEntry> run) {
        for (var i = 0; i < menu.Count; i++)
            if (menu[i].Name is Cut or Copy && !menu[i].IsEnabled) {
                var entry = new TableMenuEntry(menu[i].Label, menu[i].Name);
                menu.RemoveAt(i);
                menu.Insert(i, Item(environment, entry, run));
            }
    }

    /// Adds the entries to the browser's menu, after what it has; run is called with the one chosen.
    public static void AddTo(IList<CoreWebView2ContextMenuItem> menu, CoreWebView2Environment environment, List<TableMenuEntry> entries, Action<TableMenuEntry> run) {
        if (menu.Count > 0) menu.Add(environment.CreateContextMenuItem("", null, CoreWebView2ContextMenuItemKind.Separator));
        foreach (var entry in entries) menu.Add(Item(environment, entry, run));
    }

    static CoreWebView2ContextMenuItem Item(CoreWebView2Environment environment, TableMenuEntry entry, Action<TableMenuEntry> run) {
        if (entry.Label == "") return environment.CreateContextMenuItem("", null, CoreWebView2ContextMenuItemKind.Separator);
        var kind = entry.Items != null ? CoreWebView2ContextMenuItemKind.Submenu
            : entry.Checked != null ? CoreWebView2ContextMenuItemKind.CheckBox : CoreWebView2ContextMenuItemKind.Command;
        var item = environment.CreateContextMenuItem(entry.Label, entry.Swatch is { } color ? Icon(color) : null, kind);
        item.IsEnabled = entry.Enabled;
        if (entry.Checked is { } on) item.IsChecked = on;
        if (entry.Items != null) foreach (var child in entry.Items) item.Children.Add(Item(environment, child, run));
        else item.CustomItemSelected += (s, e) => run(entry);
        return item;
    }

    // a small square of the color, for a shade
    static MemoryStream Icon(Color color) {
        using var bitmap = new Bitmap(16, 16);
        using (var g = Graphics.FromImage(bitmap)) {
            using var fill = new SolidBrush(color);
            g.FillRectangle(fill, 1, 1, 13, 13);
            g.DrawRectangle(Pens.Gray, 1, 1, 13, 13);
        }
        var stream = new MemoryStream();
        bitmap.Save(stream, ImageFormat.Png);
        stream.Position = 0;
        return stream;
    }
}
