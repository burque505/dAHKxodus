// The Settings dialog (the ribbon's Settings button, Ctrl+,): the user's name and initials, the language, the recent
// list's length, opening the last document at the start, the templates folder and the template new documents start from,
// a blank document's font and size, and how often a recovery copy is saved. OK writes them to
// settings.ini in one go; MainForm then applies them to the open window. Loaded by dAHKxodus.cs (#load).
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;

public sealed class SettingsDialog : Form {
    readonly TextBox name = new() { Width = 260 }, initials = new() { Width = 80 };
    readonly ComboBox language = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 260 };
    readonly NumericUpDown recent = new() { Minimum = 0, Maximum = 30, Width = 70 };
    readonly NumericUpDown autosave = new() { Minimum = 0, Maximum = 120, Width = 70 };
    readonly CheckBox openLast = new() { AutoSize = true };
    readonly ComboBox newFrom = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 260 };
    readonly List<string> newFromNames = new();    // ("" = a blank document; else a path from the templates folder: Memo.dotx, Letters\Memo.dotx)
    readonly TextBox templatesFolder = new() { Width = 260 };
    // a blank document's font and size (empty: the engine's, Calibri 11); any font typed, the installed ones listed
    readonly ComboBox defaultFont = new() { DropDownStyle = ComboBoxStyle.DropDown, Width = 260, AutoCompleteMode = AutoCompleteMode.SuggestAppend, AutoCompleteSource = AutoCompleteSource.ListItems };
    readonly ComboBox defaultSize = new() { DropDownStyle = ComboBoxStyle.DropDown, Width = 70 };
    readonly List<string> codes = new();

    public SettingsDialog() {
        AppTheme.Dress(this);    // (host\Theme.cs: the dialog in the theme)
        Text = Lang.T("settings.title");
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Dpi;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Padding = new Padding(12);
        Font = SystemFonts.MessageBoxFont ?? Font;

        var (fallbackName, fallbackInitials, from) = UserIdentity.ReadFallback();
        name.Text = Settings.Get("User", "Name");
        initials.Text = Settings.Get("User", "Initials");
        name.PlaceholderText = fallbackName;
        initials.PlaceholderText = fallbackInitials;

        // Automatic: Windows's display language when there is a file for it, else English (Lang.Load).
        var available = Lang.Available();
        var windows = System.Globalization.CultureInfo.CurrentUICulture.TwoLetterISOLanguageName;
        var automatic = available.FirstOrDefault(a => a.Code == windows).Name ?? available.FirstOrDefault(a => a.Code == "en").Name ?? "English";
        language.Items.Add(Lang.T("settings.languageAuto", automatic));
        codes.Add("");
        foreach (var (code, langName) in available) { language.Items.Add(langName); codes.Add(code); }
        language.SelectedIndex = Math.Max(0, codes.IndexOf(Settings.Get("General", "Language")));
        recent.Value = RecentFiles.Max;
        autosave.Value = Math.Clamp(Settings.GetInt("General", "AutosaveMinutes", 10), 0, 120);
        openLast.Text = Lang.T("settings.openLast");
        openLast.Checked = Settings.GetBool("General", "OpenLastAtStart", false);
        // the templates folder (empty: the default, shown greyed); the templates offered follow it as it is changed
        templatesFolder.Text = Settings.Get("Templates", "Folder").Trim();
        templatesFolder.PlaceholderText = Templates.DefaultFolder;
        FillNewFrom(Settings.Get("General", "NewFrom"));
        defaultFont.Items.Add("");
        foreach (var family in FontFamily.Families) defaultFont.Items.Add(family.Name);
        defaultFont.Text = Settings.Get("General", "DefaultFont").Trim();
        defaultSize.Items.AddRange(new object[] { "", "8", "9", "10", "10.5", "11", "12", "13", "14", "16", "18", "20", "24" });
        defaultSize.Text = Templates.FontSize(Settings.Get("General", "DefaultFontSize")) is { } pt ? pt.ToString(System.Globalization.CultureInfo.InvariantCulture) : "";
        templatesFolder.TextChanged += (s, e) => FillNewFrom(newFromNames[Math.Max(0, newFrom.SelectedIndex)]);
        var browseFolder = new Button { Text = Lang.T("templates.browse"), AutoSize = true, Margin = new Padding(6, 0, 0, 0) };
        browseFolder.Click += (s, e) => {
            using var dlg = new FolderBrowserDialog { Description = Lang.T("settings.templatesFolderPick"), UseDescriptionForTitle = true, SelectedPath = ChosenTemplatesFolder };
            if (dlg.ShowDialog(this) == DialogResult.OK)
                templatesFolder.Text = string.Equals(dlg.SelectedPath, Templates.DefaultFolder, StringComparison.OrdinalIgnoreCase) ? "" : dlg.SelectedPath;
        };
        var folderRow = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = Padding.Empty };
        folderRow.Controls.Add(templatesFolder);
        folderRow.Controls.Add(browseFolder);

        var grid = new TableLayoutPanel { ColumnCount = 2, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink };
        void Heading(string text) {
            var l = new Label { Text = text, AutoSize = true, Font = new Font(Font, FontStyle.Bold), Margin = new Padding(0, 10, 0, 4) };
            grid.Controls.Add(l);
            grid.SetColumnSpan(l, 2);
        }
        void Row(string label, Control control) {
            var l = new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(12, 6, 8, 6) };
            grid.Controls.Add(l);
            grid.Controls.Add(control);
            control.Anchor = AnchorStyles.Left;
        }
        void Whole(Control control, int left = 12) {
            control.Margin = new Padding(left, 4, 0, 4);
            grid.Controls.Add(control);
            grid.SetColumnSpan(control, 2);
        }
        Heading(Lang.T("settings.you"));
        Row(Lang.T("settings.name"), name);
        Row(Lang.T("settings.initials"), initials);
        Whole(new Label { Text = Lang.T("settings.empty", fallbackName, from), AutoSize = true, ForeColor = SystemColors.GrayText });
        Heading(Lang.T("settings.general"));
        Row(Lang.T("settings.language"), language);
        Row(Lang.T("settings.recent"), recent);
        Row(Lang.T("settings.autosave"), autosave);
        Row(Lang.T("settings.templatesFolder"), folderRow);
        Row(Lang.T("settings.newFrom"), newFrom);
        var fontRow = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = Padding.Empty };
        fontRow.Controls.Add(defaultFont);
        fontRow.Controls.Add(new Label { Text = Lang.T("settings.defaultSize"), AutoSize = true, Margin = new Padding(10, 6, 4, 0) });
        fontRow.Controls.Add(defaultSize);
        Row(Lang.T("settings.defaultFont"), fontRow);
        Whole(new Label { Text = Lang.T("settings.defaultFontNote"), AutoSize = true, ForeColor = SystemColors.GrayText });
        Whole(openLast);

        var folder = new LinkLabel { Text = Lang.T("settings.folder"), AutoSize = true, Anchor = AnchorStyles.Left };
        folder.LinkClicked += (s, e) => {
            try {
                Directory.CreateDirectory(AppFolders.Roaming);
                Process.Start(new ProcessStartInfo("explorer.exe", $"\"{AppFolders.Roaming}\"") { UseShellExecute = true });
            } catch (Exception ex) { MainForm.Log("settings folder: " + ex.Message); }
        };
        var ok = new Button { Text = Lang.T("settings.ok"), DialogResult = DialogResult.OK, AutoSize = true, MinimumSize = new Size(88, 0) };
        var cancel = new Button { Text = Lang.T("settings.cancel"), DialogResult = DialogResult.Cancel, AutoSize = true, MinimumSize = new Size(88, 0) };
        var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0, 14, 0, 0) };
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(ok);
        var bottom = new TableLayoutPanel { ColumnCount = 2, AutoSize = true, Dock = DockStyle.Fill };
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        bottom.Controls.Add(folder);
        bottom.Controls.Add(buttons);
        // (one panel that sizes itself, and the form to it: docked panels would take the form's size instead)
        var outer = new TableLayoutPanel { ColumnCount = 1, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Location = new Point(Padding.Left, Padding.Top) };
        outer.Controls.Add(grid);
        outer.Controls.Add(bottom);
        Controls.Add(outer);
        AcceptButton = ok;
        CancelButton = cancel;
        ok.Click += (s, e) => {
            // (a size that isn't one: said, and the dialog stays)
            var size = defaultSize.Text.Trim().Replace(',', '.');
            if (size != "" && Templates.FontSize(size) == null) {
                MessageBox.Show(this, Lang.T("settings.badSize", defaultSize.Text), Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DialogResult = DialogResult.None;
                defaultSize.Focus();
                return;
            }
            Store();
        };
    }

    string ChosenTemplatesFolder => templatesFolder.Text.Trim() is { Length: > 0 } chosen ? Environment.ExpandEnvironmentVariables(chosen) : Templates.DefaultFolder;

    // A blank document, then the templates in the folder now chosen; keep: the file name to keep chosen.
    void FillNewFrom(string keep) {
        newFrom.BeginUpdate();
        newFrom.Items.Clear();
        newFromNames.Clear();
        newFrom.Items.Add(Lang.T("settings.newBlank"));
        newFromNames.Add("");
        var folder = ChosenTemplatesFolder;
        foreach (var t in Templates.ListIn(folder)) {
            var rel = Templates.Relative(t, folder);    // (a template inside a folder: Letters\Memo)
            newFrom.Items.Add(Path.Combine(Path.GetDirectoryName(rel) ?? "", Path.GetFileNameWithoutExtension(t)));
            newFromNames.Add(rel);
        }
        newFrom.SelectedIndex = Math.Max(0, newFromNames.FindIndex(n => string.Equals(n, keep, StringComparison.OrdinalIgnoreCase)));
        newFrom.EndUpdate();
    }

    void Store() {
        Settings.Update(() => {
            Settings.Set("User", "Name", name.Text.Trim());
            Settings.Set("User", "Initials", initials.Text.Trim());
            Settings.Set("General", "Language", codes[Math.Max(0, language.SelectedIndex)]);
            Settings.Set("General", "RecentMax", ((int)recent.Value).ToString());
            Settings.Set("General", "AutosaveMinutes", ((int)autosave.Value).ToString());
            Settings.Set("General", "OpenLastAtStart", openLast.Checked ? "1" : "0");
            Settings.Set("Templates", "Folder", templatesFolder.Text.Trim());
            Settings.Set("General", "NewFrom", newFromNames[Math.Max(0, newFrom.SelectedIndex)]);
            Settings.Set("General", "DefaultFont", defaultFont.Text.Trim());
            Settings.Set("General", "DefaultFontSize", defaultSize.Text.Trim().Replace(',', '.'));
        });
        RecentFiles.Trim();
    }
}
