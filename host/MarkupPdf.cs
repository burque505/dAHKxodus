// Export to PDF showing markup (Word's Save as PDF > Options > "Document showing markup"). The page answers the
// engine's standalone export of the document (web/index.html, exportMarkup -> markupHtml): every page laid out again
// from the bytes Save would write, tracked changes marked as Word prints them, comments in balloons beside each page or
// listed after the text. That HTML is printed here, in a WebView2 of its own that is never shown, so the editor's view
// is not touched. Loaded by dAHKxodus.cs (#load).
using System.Drawing;
using System.Text;
using System.Text.Json;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;

/// What a PDF of a document with comments or tracked changes shows, as Word's Save as PDF > Options asks: the document
/// (the pages as the page view shows them) or the document showing markup, its comments in balloons beside the pages
/// or listed after the text. Asked after the file name; the choice is kept (settings.ini [General] PdfMarkup).
public sealed class PdfMarkupDialog : Form {
    readonly RadioButton document = new() { AutoSize = true };
    readonly RadioButton markup = new() { AutoSize = true, Margin = new Padding(3, 8, 3, 3) };
    readonly RadioButton balloons = new() { AutoSize = true };
    readonly RadioButton endnotes = new() { AutoSize = true };

    /// "" for the document; "balloons" or "endnotes" for the document showing markup.
    public string Markup => document.Checked ? "" : endnotes.Checked ? "endnotes" : "balloons";

    public PdfMarkupDialog(string documentName, int comments, int revisions, string last) {
        AppTheme.Dress(this);    // (host\Theme.cs: the dialog in the theme)
        Text = Lang.T("pdfMarkup.title", documentName);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MinimizeBox = MaximizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Padding = new Padding(12);
        var note = new Label { AutoSize = true, MaximumSize = new Size(420, 0), Margin = new Padding(0, 0, 0, 8),
            Text = Lang.T("pdfMarkup.note", comments, revisions) };
        document.Text = Lang.T("pdfMarkup.document");
        markup.Text = Lang.T("pdfMarkup.markup");
        balloons.Text = Lang.T("pdfMarkup.balloons");
        endnotes.Text = Lang.T("pdfMarkup.endnotes");
        // (the layouts are a group of their own, under "showing markup": choosing one chooses it)
        var layouts = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, AutoSize = true, WrapContents = false, Margin = new Padding(22, 0, 0, 0) };
        layouts.Controls.AddRange([balloons, endnotes]);
        balloons.CheckedChanged += (s, e) => { if (balloons.Checked) markup.Checked = true; };
        endnotes.CheckedChanged += (s, e) => { if (endnotes.Checked) markup.Checked = true; };
        // "Document" clears the layouts (they belong to "showing markup"); "showing markup" chosen again takes the
        // layout last used.
        var layout = last == "endnotes" ? endnotes : balloons;
        document.CheckedChanged += (s, e) => { if (document.Checked) balloons.Checked = endnotes.Checked = false; };
        markup.CheckedChanged += (s, e) => { if (markup.Checked && !balloons.Checked && !endnotes.Checked) layout.Checked = true; };
        balloons.CheckedChanged += (s, e) => { if (balloons.Checked) layout = balloons; };
        endnotes.CheckedChanged += (s, e) => { if (endnotes.Checked) layout = endnotes; };
        // The last choice ("none", "balloons", "endnotes"; balloons the first time).
        if (last == "none") document.Checked = true; else layout.Checked = true;

        var ok = new Button { Text = Lang.T("pdfMarkup.export"), DialogResult = DialogResult.OK, AutoSize = true, MinimumSize = new Size(88, 0) };
        var cancel = new Button { Text = Lang.T("settings.cancel"), DialogResult = DialogResult.Cancel, AutoSize = true, MinimumSize = new Size(88, 0) };
        var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0, 12, 0, 0) };
        buttons.Controls.AddRange([cancel, ok]);
        var column = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, AutoSize = true, WrapContents = false };
        column.Controls.AddRange([note, document, markup, layouts, buttons]);
        Controls.Add(column);
        AcceptButton = ok;
        CancelButton = cancel;
    }
}

public static class MarkupPdf {
    /// The layouts the page knows (web/index.html, MARKUP_LAYOUTS): comments in balloons beside each page (Word's All
    /// Markup print), or listed after the text.
    public static readonly string[] Layouts = ["balloons", "endnotes"];

    /// Prints the standalone HTML to a PDF at path, each page the size of its @page box (a section's paper; a balloon
    /// page is the page shrunk beside its markup area on the same paper). Returns the number of pages; throws with what
    /// went wrong.
    public static async Task<int> PrintAsync(CoreWebView2Environment env, IntPtr parent, string html, string path, Action<string> log) {
        var folder = Path.Combine(Path.GetTempPath(), "dAHKxodus-markup-" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(folder);
        CoreWebView2Controller? controller = null;
        try {
            File.WriteAllText(Path.Combine(folder, "export.html"), html, new UTF8Encoding(false));
            controller = await env.CreateCoreWebView2ControllerAsync(parent);
            controller.IsVisible = false;
            controller.Bounds = new Rectangle(0, 0, 1000, 800);
            var cw = controller.CoreWebView2;
            // The export is a fixed page tree with its resources inline and no script of its own: nothing in it may
            // run, open another page or leave its folder.
            cw.Settings.IsScriptEnabled = false;
            cw.Settings.AreDefaultContextMenusEnabled = false;
            cw.SetVirtualHostNameToFolderMapping("print.example", folder, CoreWebView2HostResourceAccessKind.Deny);
            cw.NavigationStarting += (s, e) => {
                if (!e.Uri.StartsWith("https://print.example/", StringComparison.OrdinalIgnoreCase)) e.Cancel = true;
            };
            cw.NewWindowRequested += (s, e) => { e.Handled = true; };
            var loaded = new TaskCompletionSource<CoreWebView2WebErrorStatus?>();
            cw.NavigationCompleted += (s, e) => loaded.TrySetResult(e.IsSuccess ? null : e.WebErrorStatus);
            cw.Navigate("https://print.example/export.html");
            if (await Task.WhenAny(loaded.Task, Task.Delay(30_000)) != loaded.Task) throw new TimeoutException("the export's pages did not load in 30 s");
            if (loaded.Task.Result is { } failed) throw new InvalidOperationException("the export's pages did not load: " + failed);
            // (its fonts are the system's, by name: wait for them before printing, and count the pages)
            var pages = 0;
            try {
                var json = await cw.CallDevToolsProtocolMethodAsync("Runtime.evaluate", JsonSerializer.Serialize(new {
                    expression = "document.fonts.ready.then(() => document.querySelectorAll('.page-box').length)",
                    awaitPromise = true, returnByValue = true,
                }));
                using var doc = JsonDocument.Parse(json);
                if (doc.RootElement.TryGetProperty("result", out var result) && result.TryGetProperty("value", out var value)
                    && value.ValueKind == JsonValueKind.Number) pages = value.GetInt32();
            } catch (Exception ex) {
                log("pdf markup: could not wait for the fonts (" + ex.Message + "); printing after a moment");
                await Task.Delay(500);
            }
            var printed = await cw.CallDevToolsProtocolMethodAsync("Page.printToPDF", JsonSerializer.Serialize(new {
                printBackground = true, preferCSSPageSize = true, displayHeaderFooter = false, scale = 1,
                marginTop = 0, marginBottom = 0, marginLeft = 0, marginRight = 0, generateTaggedPDF = true,
            }));
            using (var result = JsonDocument.Parse(printed)) {
                var bytes = Convert.FromBase64String(result.RootElement.GetProperty("data").GetString() ?? "");
                if (bytes.Length == 0) throw new InvalidOperationException("the browser printed an empty PDF");
                var temp = path + ".tmp";
                File.WriteAllBytes(temp, bytes);
                File.Move(temp, path, overwrite: true);
            }
            return pages;
        } finally {
            controller?.Close();
            try { Directory.Delete(folder, true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
    }
}
