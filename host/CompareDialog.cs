// Review > Compare: Word's Compare Documents dialog. The original and the revised document (this one, a recent file or
// one browsed for), the name the changes carry, and which changes to show. OK leaves the choice in Original, Revised
// ("" = this document), Author and Options; the options and the name are remembered in settings.ini ([Compare]).
// MainForm.CompareDocuments runs the comparison (Compare.Run). Loaded by dAHKxodus.cs (#load).
using System.Drawing;
using System.Windows.Forms;

public sealed class CompareDialog : Form {
    readonly ComboBox original = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 360 };
    readonly ComboBox revised = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 360 };
    readonly TextBox author = new() { Width = 220 };
    readonly CheckBox moves = new() { AutoSize = true }, formatting = new() { AutoSize = true }, caseChanges = new() { AutoSize = true },
        tables = new() { AutoSize = true }, headers = new() { AutoSize = true };
    // The documents the lists offer: "" = this document, else a file's full path (both lists hold the same ones).
    readonly List<string> paths = new();
    readonly string thisName, thisPath;

    public string Original => Pick(original);
    public string Revised => Pick(revised);
    public string Author => author.Text.Trim() is { Length: > 0 } a ? a : author.PlaceholderText;
    public CompareOptions Options => new(moves.Checked, formatting.Checked, caseChanges.Checked, tables.Checked, headers.Checked);

    // The changes to show as the dialog last left them (all, until it was used): Doc.Compare's.
    public static CompareOptions SavedOptions() => new(Settings.GetBool("Compare", "Moves", true),
        Settings.GetBool("Compare", "Formatting", true), Settings.GetBool("Compare", "CaseChanges", true),
        Settings.GetBool("Compare", "Tables", true), Settings.GetBool("Compare", "HeadersFooters", true));

    // thisName: the open document's name; thisPath: its file ("" for a new one). changed: it has unsaved changes; its
    // file is then offered too, "as last saved" (this document against it: the changes not saved yet).
    public CompareDialog(string thisName, string thisPath, bool changed, string defaultAuthor) {
        AppTheme.Dress(this);    // (host\Theme.cs: the dialog in the theme)
        this.thisName = thisName;
        this.thisPath = thisPath;
        Text = Lang.T("compare.title");
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Dpi;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Padding = new Padding(12);
        Font = SystemFonts.MessageBoxFont ?? Font;

        // As Word: this document is the revised one, compared with the file it was last (the first recent other file).
        Add("");
        var own = changed && thisPath != "" && File.Exists(thisPath);
        if (own) Add(thisPath);
        foreach (var p in RecentFiles.List())
            if (!string.Equals(p, thisPath, StringComparison.OrdinalIgnoreCase) && File.Exists(p)) Add(p);
        revised.SelectedIndex = 0;
        var firstOther = own ? 2 : 1;
        original.SelectedIndex = paths.Count > firstOther ? firstOther : -1;

        author.PlaceholderText = defaultAuthor;
        author.Text = Settings.Get("Compare", "Author");
        moves.Text = Lang.T("compare.moves");
        formatting.Text = Lang.T("compare.formatting");
        caseChanges.Text = Lang.T("compare.case");
        tables.Text = Lang.T("compare.tables");
        headers.Text = Lang.T("compare.headers");
        moves.Checked = Settings.GetBool("Compare", "Moves", true);
        formatting.Checked = Settings.GetBool("Compare", "Formatting", true);
        caseChanges.Checked = Settings.GetBool("Compare", "CaseChanges", true);
        tables.Checked = Settings.GetBool("Compare", "Tables", true);
        headers.Checked = Settings.GetBool("Compare", "HeadersFooters", true);

        var grid = new TableLayoutPanel { ColumnCount = 3, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink };
        void Heading(string text) {
            var l = new Label { Text = text, AutoSize = true, Font = new Font(Font, FontStyle.Bold), Margin = new Padding(0, 10, 0, 4) };
            grid.Controls.Add(l);
            grid.SetColumnSpan(l, 3);
        }
        Button Browse(ComboBox list) {
            var b = new Button { Text = Lang.T("compare.browse"), AutoSize = true, Anchor = AnchorStyles.Left };
            b.Click += (s, e) => {
                using var dlg = new OpenFileDialog { Filter = Lang.T("file.filterOpen"), Title = Text };
                var at = Pick(list);
                if (at != "") dlg.InitialDirectory = Path.GetDirectoryName(at);
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                var i = paths.FindIndex(p => string.Equals(p, dlg.FileName, StringComparison.OrdinalIgnoreCase));
                list.SelectedIndex = i >= 0 ? i : Add(dlg.FileName);
            };
            return b;
        }
        void Row(string label, ComboBox list) {
            Heading(label);
            list.Margin = new Padding(12, 4, 6, 4);
            list.Anchor = AnchorStyles.Left;
            grid.Controls.Add(list);
            grid.SetColumnSpan(list, 2);
            grid.Controls.Add(Browse(list));
        }
        Row(Lang.T("compare.original"), original);
        var swap = new Button { Text = Lang.T("compare.swap"), AutoSize = true, Margin = new Padding(12, 2, 0, 0) };
        swap.Click += (s, e) => (original.SelectedIndex, revised.SelectedIndex) = (revised.SelectedIndex, original.SelectedIndex);
        grid.Controls.Add(swap);
        grid.SetColumnSpan(swap, 3);
        Row(Lang.T("compare.revised"), revised);
        Heading(Lang.T("compare.label"));
        author.Margin = new Padding(12, 4, 0, 4);
        grid.Controls.Add(author);
        grid.SetColumnSpan(author, 3);
        Heading(Lang.T("compare.show"));
        var boxes = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.TopDown, Margin = new Padding(12, 0, 0, 0) };
        boxes.Controls.AddRange(new Control[] { moves, formatting, caseChanges, tables, headers });
        grid.Controls.Add(boxes);
        grid.SetColumnSpan(boxes, 3);

        var ok = new Button { Text = Lang.T("settings.ok"), AutoSize = true, MinimumSize = new Size(88, 0) };
        var cancel = new Button { Text = Lang.T("settings.cancel"), DialogResult = DialogResult.Cancel, AutoSize = true, MinimumSize = new Size(88, 0) };
        var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0, 14, 0, 0) };
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(ok);
        // (one panel that sizes itself, and the form to it: docked panels would take the form's size instead)
        var outer = new TableLayoutPanel { ColumnCount = 1, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Location = new Point(Padding.Left, Padding.Top) };
        outer.Controls.Add(grid);
        outer.Controls.Add(buttons);
        Controls.Add(outer);
        AcceptButton = ok;
        CancelButton = cancel;
        ok.Click += (s, e) => {
            var why = original.SelectedIndex < 0 || revised.SelectedIndex < 0 ? "compare.choose"
                : original.SelectedIndex == revised.SelectedIndex ? "compare.same" : null;
            if (why != null) { MessageBox.Show(this, Lang.T(why), Text, MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
            Settings.Update(() => {
                Settings.Set("Compare", "Author", author.Text.Trim());
                Settings.Set("Compare", "Moves", moves.Checked ? "1" : "0");
                Settings.Set("Compare", "Formatting", formatting.Checked ? "1" : "0");
                Settings.Set("Compare", "CaseChanges", caseChanges.Checked ? "1" : "0");
                Settings.Set("Compare", "Tables", tables.Checked ? "1" : "0");
                Settings.Set("Compare", "HeadersFooters", headers.Checked ? "1" : "0");
            });
            DialogResult = DialogResult.OK;
        };
    }

    // A document in both lists; its index.
    int Add(string path) {
        paths.Add(path);
        var label = path == "" ? Lang.T("compare.thisDocument", thisName)
            : string.Equals(path, thisPath, StringComparison.OrdinalIgnoreCase) ? Lang.T("compare.lastSaved", Path.GetFileName(path))
            : $"{Path.GetFileName(path)}  ({Path.GetDirectoryName(path)})";
        original.Items.Add(label);
        revised.Items.Add(label);
        return paths.Count - 1;
    }

    string Pick(ComboBox list) => list.SelectedIndex >= 0 ? paths[list.SelectedIndex] : "";
}
