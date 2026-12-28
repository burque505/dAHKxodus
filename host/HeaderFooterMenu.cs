// The right-click menu's header and footer commands, as TableMenu.cs has the table's. Over a page's closed header or
// footer, or its empty margin, the menu is Edit Footer and a page number (Word's shows only Edit Footer); in an open one
// they come after Cut, Copy and Paste: Page Number, Different First Page, Different Odd & Even Pages, Same as Previous
// Section, Go to Header, Close Footer. They run through the editor's commands (window.dax.exec), so a macro being
// recorded gets them too. What is there (header or footer, its page, open or not, with text or not, the options now)
// comes from the page (window.dax.headerFooterMenu, the editor's headerFooterMenu()); null: neither, nothing is added.
// Loaded by dAHKxodus.cs (#load), after TableMenu.cs, whose entries these are.
using System.Text.Json.Nodes;
using Microsoft.Web.WebView2.Core;

static class HeaderFooterMenu {
    // (a single & in a menu's text underlines the letter after it)
    static string T(string key) => Lang.T("headerFooterMenu." + key).Replace("&", "&&");
    static TableMenuEntry Cmd(string key, string command, JsonObject? args = null, bool enabled = true, bool? on = null) => new(T(key), command, args, null, enabled, on);

    /// The command that opens the header or footer clicked, on its page: run first when a closed one takes a page number.
    public static JsonObject Open(JsonObject story) {
        var args = new JsonObject { ["which"] = Which(story) };
        if ((int?)story["page"] is { } page) args["page"] = page;
        return args;
    }

    public const string Paste = "paste";

    /// In an open header or footer beside its text the browser's menu has no Paste, as nothing there can be typed in: the
    /// click has put the caret in the text, and this pastes at it (as Word's menu does).
    public static void OfferPaste(IList<CoreWebView2ContextMenuItem> menu, CoreWebView2Environment environment, Action<TableMenuEntry> run) {
        if (menu.All(item => item.Name != Paste)) TableMenu.AddTo(menu, environment, new() { new(T(Paste), Paste) }, run);
    }

    public static bool IsOpen(JsonObject story) => (bool?)story["open"] ?? false;
    static string Which(JsonObject story) => (string?)story["which"] == "header" ? "header" : "footer";

    /// The entries for a header or footer as the page describes it.
    public static List<TableMenuEntry> Entries(JsonObject story) {
        bool Is(string name) => (bool?)story[name] ?? false;
        var which = Which(story);
        var other = which == "header" ? "footer" : "header";
        // (Word's gallery, Top or Bottom of Page: the number takes the place of what the header or footer holds)
        var places = new TableMenuEntry(T(Is("empty") ? "pageNumber" : "replace"), Items: new[] { "currentPage", "pageOfTotal" }
            .SelectMany(field => new[] { "left", "center", "right" }.Select(at => Cmd($"{field}.{at}", "pageNumber",
                new() { ["position"] = (which == "header" ? "top-" : "bottom-") + at, ["field"] = field })))
            .ToList());
        places.Items!.Insert(3, TableMenuEntry.Line);
        if (!IsOpen(story)) return new() { Cmd("edit." + which, "goToHeaderFooter", Open(story)), places };
        var free = !Is("tracking");    // (Word keeps no revision of these two, and the engine then refuses them)
        var list = new List<TableMenuEntry>();
        if (!Is("empty"))
            list.Add(new(T("pageNumber"), Items: new[] { "currentPage", "pageOfTotal", "totalPages" }
                .Select(field => Cmd(field + ".here", "pageNumber", new() { ["position"] = "current", ["field"] = field })).ToList()));
        list.Add(places);
        list.Add(TableMenuEntry.Line);
        list.Add(Cmd("firstPage", "headerFooterOption", new() { ["kind"] = "first", ["on"] = !Is("firstPage") }, on: Is("firstPage")));
        list.Add(Cmd("oddEven", "headerFooterOption", new() { ["kind"] = "even", ["on"] = !Is("oddEven") }, free, Is("oddEven")));
        list.Add(Cmd("sameAsPrevious", "headerFooterSameAsPrevious", new() { ["on"] = !Is("sameAsPrevious"), ["which"] = which }, free && Is("hasPrevious"), Is("sameAsPrevious")));
        list.Add(TableMenuEntry.Line);
        list.Add(Cmd("goTo." + other, "goToHeaderFooter", new() { ["which"] = other }));
        list.Add(Cmd("close." + which, "closeHeaderFooter"));
        return list;
    }
}
