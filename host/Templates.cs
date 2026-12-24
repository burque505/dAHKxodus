// Templates (File > New from Template, Save as Template, Settings' "New documents start from"): Word templates
// (.dotx, .dotm) and documents kept in one folder: Templates beside settings.ini, or the one chosen in Settings
// ([Templates] Folder=, any folder; empty: the default), and in folders inside it, which group them (New from
// Template shows them as a tree, with a search box). A new document from one is untitled
// and saved under a new name, as in Word; File > Open on a template edits the template itself.
// The editor only ever gets a document: a template's package is turned into a document's on the way in (ToDocument),
// and back into a template's when it is written under a .dotx/.dotm name (ForPath). A blank document (no template set)
// is the engine's, in the font and size Settings gives new documents (Blank). Loaded by dAHKxodus.cs (#load).
using System.Drawing;
using System.Windows.Forms;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

public static class Templates {
    /// A blank document in the font and size Settings gives new documents ([General] DefaultFont, DefaultFontSize in
    /// points), or null when neither is set: then the engine's own blank (Calibri 11).
    public static byte[]? Blank() {
        var font = Settings.Get("General", "DefaultFont").Trim();
        var size = FontSize(Settings.Get("General", "DefaultFontSize"));
        if (font == "" && size == null) return null;
        try { return Blank(font, size); }
        catch (Exception ex) { MainForm.Log("blank in the default font: " + ex.Message); return null; }
    }

    /// The engine's blank document with its defaults (docDefaults, which Normal and every style without a font of its own
    /// take) in this font ("": the engine's) and size (null: the engine's).
    public static byte[] Blank(string font, double? size) {
        using var ms = new MemoryStream();
        ms.Write(Docxodus.DocxSession.CreateBlankDocxBytes());
        using (var doc = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ms, true)) {
            var styles = doc.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
            var defaults = styles.DocDefaults ??= new DocumentFormat.OpenXml.Wordprocessing.DocDefaults();
            var runDefault = defaults.RunPropertiesDefault ??= new DocumentFormat.OpenXml.Wordprocessing.RunPropertiesDefault();
            var rpr = runDefault.RunPropertiesBaseStyle ??= new DocumentFormat.OpenXml.Wordprocessing.RunPropertiesBaseStyle();
            if (font != "") rpr.RunFonts = new DocumentFormat.OpenXml.Wordprocessing.RunFonts { Ascii = font, HighAnsi = font, ComplexScript = font, EastAsia = font };
            if (size is { } points) {
                var half = ((int)Math.Round(points * 2)).ToString(System.Globalization.CultureInfo.InvariantCulture);
                rpr.FontSize = new DocumentFormat.OpenXml.Wordprocessing.FontSize { Val = half };
                rpr.FontSizeComplexScript = new DocumentFormat.OpenXml.Wordprocessing.FontSizeComplexScript { Val = half };
            }
            styles.Save();
        }
        return ms.ToArray();
    }

    /// A font size in points as Settings keeps it ("12", "10.5"; Word's 1 to 1638, in halves), or null: none, or not one.
    public static double? FontSize(string text) =>
        double.TryParse(text.Trim(), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var v)
        && v >= 1 && v <= 1638 && Math.Round(v * 2) == v * 2 ? v : null;

    /// The templates folder: the one chosen in Settings, else DefaultFolder.
    public static string Folder => Settings.Get("Templates", "Folder").Trim() is { Length: > 0 } chosen
        ? Environment.ExpandEnvironmentVariables(chosen) : DefaultFolder;

    /// Templates beside settings.ini.
    public static string DefaultFolder => Path.Combine(AppFolders.Roaming, "Templates");

    /// The templates in a folder and the folders inside it, any depth (.dotx, .dotm, .docx; hidden and system
    /// folders and Word's ~$ lock files left out), ordered by folder then name; none when there is no such folder.
    public static List<string> ListIn(string folder) {
        try {
            if (!Directory.Exists(folder)) return new();
            var options = new EnumerationOptions {
                RecurseSubdirectories = true, IgnoreInaccessible = true, AttributesToSkip = FileAttributes.Hidden | FileAttributes.System,
            };
            var culture = StringComparer.CurrentCultureIgnoreCase;
            return Directory.EnumerateFiles(folder, "*", options)
                .Where(f => Path.GetExtension(f).ToLowerInvariant() is ".dotx" or ".dotm" or ".docx" && !Path.GetFileName(f).StartsWith("~$"))
                .OrderBy(f => Path.GetDirectoryName(Path.GetRelativePath(folder, f)) ?? "", culture)
                .ThenBy(f => Path.GetFileNameWithoutExtension(f), culture)
                .ToList();
        } catch (Exception ex) {
            MainForm.Log("templates folder: " + ex.Message);
            return new();
        }
    }

    /// A template's path from the templates folder (Letters\Memo.dotx); a path outside it comes back whole.
    public static string Relative(string path, string? folder = null) {
        var rel = Path.GetRelativePath(folder ?? Folder, path);
        return rel.StartsWith("..") || Path.IsPathRooted(rel) ? path : rel;
    }

    /// The template a name stands for: a path from the templates folder (Letters\Memo, with or without its
    /// extension: .dotx first), else the first template of that name in any of its folders; null when none.
    public static string? Find(string name) {
        var tries = new[] { "", ".dotx", ".dotm", ".docx" };
        if (tries.Select(ext => Path.Combine(Folder, name + ext)).FirstOrDefault(File.Exists) is { } direct) return direct;
        if (name.Contains('\\') || name.Contains('/')) return null;
        var all = List();
        foreach (var ext in tries)
            if (all.FirstOrDefault(p => string.Equals(Path.GetFileName(p), name + ext, StringComparison.OrdinalIgnoreCase)) is { } found) return found;
        return null;
    }

    public static bool IsTemplate(string path) =>
        Path.GetExtension(path).ToLowerInvariant() is ".dotx" or ".dotm";

    /// The templates in the folder (.dotx, .dotm, .docx), by name; none when there is no folder yet.
    public static List<string> List() => ListIn(Folder);

    /// The template New starts from ([General] NewFrom, its path from the folder: Note.dotx,
    /// Letters\Memo.dotx); null for a blank document, or when that file is gone.
    public static string? Default {
        get {
            var name = Settings.Get("General", "NewFrom");
            if (name == "") return null;
            var path = Path.Combine(Folder, name);
            return File.Exists(path) ? path : null;
        }
    }

    public static void OpenFolder() {
        try {
            Directory.CreateDirectory(Folder);
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("explorer.exe", $"\"{Folder}\"") { UseShellExecute = true });
        } catch (Exception ex) { MainForm.Log("templates folder: " + ex.Message); }
    }

    /// The package as a document (a template's own type changed; macros kept: .dotm -> .docm). Bytes that are no
    /// Word package are given back as they came (the editor then says what is wrong with them).
    public static byte[] ToDocument(byte[] bytes) => Retype(bytes, template: false);

    /// The package typed for the file it is written to: a template under .dotx/.dotm, else a document.
    public static byte[] ForPath(byte[] bytes, string path) => Retype(bytes, template: IsTemplate(path));

    static byte[] Retype(byte[] bytes, bool template) {
        try {
            using var ms = new MemoryStream();
            ms.Write(bytes, 0, bytes.Length);
            using (var doc = WordprocessingDocument.Open(ms, true)) {
                var type = doc.DocumentType;
                var macros = type is WordprocessingDocumentType.MacroEnabledDocument or WordprocessingDocumentType.MacroEnabledTemplate;
                var isTemplate = type is WordprocessingDocumentType.Template or WordprocessingDocumentType.MacroEnabledTemplate;
                if (isTemplate == template) return bytes;
                doc.ChangeDocumentType(template
                    ? (macros ? WordprocessingDocumentType.MacroEnabledTemplate : WordprocessingDocumentType.Template)
                    : (macros ? WordprocessingDocumentType.MacroEnabledDocument : WordprocessingDocumentType.Document));
            }
            return ms.ToArray();
        } catch (Exception ex) {
            MainForm.Log("template type: " + ex.Message);
            return bytes;
        }
    }
}

// File > New from Template...: the templates in the folder, the folders inside it as a tree (closed but for the one
// holding New's template), a search box above (typing in the tree goes on there); OK (or a double-click) gives the
// chosen one's path.
// Browse... picks a template (or a document to start from) kept anywhere else, its folder remembered for next time
// ([Templates] BrowseFolder in settings.ini).
public sealed class TemplateDialog : Form {
    readonly TextBox search = new() { Width = 360, Margin = new Padding(0, 0, 0, 6) };
    readonly TreeView tree = new() { Width = 360, Height = 280, HideSelection = false, FullRowSelect = true, ShowLines = false };
    readonly Button ok = new() { AutoSize = true, MinimumSize = new Size(88, 0) };
    readonly List<string> paths;
    readonly string root = Templates.Folder;
    public string? Chosen { get; private set; }

    public TemplateDialog() {
        AppTheme.Dress(this);    // (host\Theme.cs: the dialog in the theme)
        Text = Lang.T("templates.title");
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Dpi;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Padding = new Padding(12);
        Font = SystemFonts.MessageBoxFont ?? Font;

        paths = Templates.List();
        search.PlaceholderText = Lang.T("templates.search");
        search.Enabled = paths.Count > 0;
        Fill("", Templates.Default);

        var note = new Label {
            Text = paths.Count == 0 ? Lang.T("templates.none", Templates.Folder) : Lang.T("templates.hint"),
            AutoSize = true, MaximumSize = new Size(360, 0), ForeColor = SystemColors.GrayText, Margin = new Padding(0, 6, 0, 0),
        };
        var folder = new LinkLabel { Text = Lang.T("templates.folder"), AutoSize = true, Anchor = AnchorStyles.Left };
        folder.LinkClicked += (s, e) => Templates.OpenFolder();
        ok.Text = Lang.T("settings.ok");
        ok.DialogResult = DialogResult.OK;
        var cancel = new Button { Text = Lang.T("settings.cancel"), DialogResult = DialogResult.Cancel, AutoSize = true, MinimumSize = new Size(88, 0) };
        var browse = new Button { Text = Lang.T("templates.browse"), AutoSize = true, MinimumSize = new Size(88, 0) };
        browse.Click += (s, e) => Browse();
        var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0, 14, 0, 0) };
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(ok);
        buttons.Controls.Add(browse);
        var bottom = new TableLayoutPanel { ColumnCount = 2, AutoSize = true, Dock = DockStyle.Fill };
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        bottom.Controls.Add(folder);
        bottom.Controls.Add(buttons);
        var outer = new TableLayoutPanel { ColumnCount = 1, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Location = new Point(Padding.Left, Padding.Top) };
        outer.Controls.Add(search);
        outer.Controls.Add(tree);
        outer.Controls.Add(note);
        outer.Controls.Add(bottom);
        Controls.Add(outer);
        AcceptButton = ok;
        CancelButton = cancel;
        Shown += (s, e) => tree.Focus();

        search.TextChanged += (s, e) => Fill(search.Text, Picked);
        search.KeyDown += (s, e) => {
            // (Down goes to the list, keeping its choice; Enter takes the choice, as OK)
            if (e.KeyCode == Keys.Down) { tree.Focus(); if (tree.SelectedNode == null && First(tree.Nodes) is { } f) tree.SelectedNode = f; e.Handled = e.SuppressKeyPress = true; }
        };
        tree.AfterSelect += (s, e) => ok.Enabled = Picked != null;
        ok.Click += (s, e) => Chosen = Picked;
        tree.NodeMouseDoubleClick += (s, e) => {
            if (e.Node?.Tag is not string path) return;
            Chosen = path;
            DialogResult = DialogResult.OK;
        };
        tree.KeyPress += (s, e) => {
            // (typing in the list goes on in the search box)
            if (char.IsControl(e.KeyChar) || char.IsWhiteSpace(e.KeyChar) && search.Text == "") return;
            search.Focus();
            search.AppendText(e.KeyChar.ToString());
            e.Handled = true;
        };
    }

    // Enter on a folder's line opens or closes it (on a template it is OK, the dialog's own Enter).
    protected override bool ProcessDialogKey(Keys keyData) {
        if (keyData == Keys.Enter && tree.Focused && tree.SelectedNode is { Tag: null } node) {
            if (node.IsExpanded) node.Collapse(); else node.Expand();
            return true;
        }
        return base.ProcessDialogKey(keyData);
    }

    // The chosen template (a folder's line: none).
    string? Picked => tree.SelectedNode?.Tag as string;

    // The tree: a node for each folder (inside its own folder's, before the templates) and each template; with
    // words to search for, only the templates whose path from the templates folder has every one of them, every
    // folder open. keep: the template to choose again (else the first one shown).
    void Fill(string words, string? keep) {
        var find = words.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        tree.BeginUpdate();
        tree.Nodes.Clear();
        var folders = new Dictionary<string, TreeNode>(StringComparer.OrdinalIgnoreCase);
        TreeNode? chosen = null;
        foreach (var p in paths) {
            var rel = Templates.Relative(p, root);
            if (!find.All(w => rel.Contains(w, StringComparison.CurrentCultureIgnoreCase))) continue;
            var ext = Path.GetExtension(p).ToLowerInvariant();
            var node = new TreeNode(Path.GetFileNameWithoutExtension(p) + (ext == ".dotx" ? "" : $"  ({ext})")) { Tag = p };
            Folder(Path.GetDirectoryName(rel) ?? "").Add(node);
            if (string.Equals(p, keep, StringComparison.OrdinalIgnoreCase)) chosen = node;
        }
        if (find.Length > 0) tree.ExpandAll();
        chosen ??= First(tree.Nodes);
        tree.SelectedNode = chosen;
        tree.EndUpdate();
        chosen?.EnsureVisible();
        ok.Enabled = Picked != null;

        // (a folder's nodes; folders go before the templates, as they come in order: each new one is put after the
        // folders already there)
        TreeNodeCollection Folder(string rel) {
            if (rel == "") return tree.Nodes;
            if (folders.TryGetValue(rel, out var known)) return known.Nodes;
            var parent = Folder(Path.GetDirectoryName(rel) ?? "");
            var node = new TreeNode(Path.GetFileName(rel));
            var at = 0;
            while (at < parent.Count && parent[at].Tag == null) at++;
            parent.Insert(at, node);
            folders[rel] = node;
            return node.Nodes;
        }
    }

    // The first template shown (folders looked into in order).
    static TreeNode? First(TreeNodeCollection nodes) {
        foreach (TreeNode n in nodes) {
            if (n.Tag != null) return n;
            if (First(n.Nodes) is { } inside) return inside;
        }
        return null;
    }

    // A template from anywhere: chosen, it is the one the new document starts from (the dialog closes as for OK).
    void Browse() {
        var last = Settings.Get("Templates", "BrowseFolder");
        using var dlg = new OpenFileDialog {
            Filter = Lang.T("templates.filterBrowse"), Title = Text,
            InitialDirectory = last != "" && Directory.Exists(last) ? last : Directory.Exists(Templates.Folder) ? Templates.Folder : "",
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        var folder = Path.GetDirectoryName(dlg.FileName) ?? "";
        if (!string.Equals(folder, last, StringComparison.OrdinalIgnoreCase)) Settings.Update(() => Settings.Set("Templates", "BrowseFolder", folder));
        Chosen = dlg.FileName;
        DialogResult = DialogResult.OK;
    }
}
