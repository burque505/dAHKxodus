// Print and Export to PDF, the document or the document showing markup (Word's Save as PDF > Options). The page answers
// the engine's standalone export of the document (web/index.html, exportPages -> exportHtml): every page laid out
// again from the bytes Save would write, as Word lays it out - a paragraph runs on to the next page, which the page
// view never does (on a long document it runs pages longer than Word) - tracked changes accepted or marked as Word
// prints them, comments hidden, in balloons beside each page or listed after the text. That HTML is shown in a WebView2
// of its own (PagesView), printed to a PDF there or sent to a printer, so the editor's view is not touched. Loaded by
// dAHKxodus.cs (#load).
using System.Drawing;
using System.Text;
using System.Text.Json;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;

/// What a PDF of a document with comments or tracked changes shows, as Word's Save as PDF > Options asks: the document
/// (its tracked changes as accepted, no comments) or the document showing markup, its comments in balloons beside the pages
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

public static class PrintedPages {
    /// The layouts showing markup the page knows (web/index.html, MARKUP_LAYOUTS): comments in balloons beside each
    /// page (Word's All Markup print), or listed after the text.
    public static readonly string[] Layouts = ["balloons", "endnotes"];
}

/// The export's pages in a WebView2 of their own, inside a control of the window (hidden until Show): printed to a PDF,
/// or to a printer through the browser's print dialog or PrintAsync. Dispose closes it and deletes its folder.
public sealed class PagesView : IDisposable {
    readonly string folder;
    readonly CoreWebView2Controller controller;
    readonly Control host;

    public CoreWebView2 Web => controller.CoreWebView2;
    /// The number of pages, and each one's size in points ("612x792,792x612"), as PrintPages.Parse reads them.
    public int Pages { get; private set; }
    public string Sizes { get; private set; } = "";

    PagesView(string folder, CoreWebView2Controller controller, Control host) => (this.folder, this.controller, this.host) = (folder, controller, host);

    /// Loads the standalone HTML into a WebView2 filling host, waits for its fonts and reads its pages. Throws with
    /// what went wrong.
    public static async Task<PagesView> OpenAsync(CoreWebView2Environment env, Control host, string html, Action<string> log) {
        var folder = Path.Combine(Path.GetTempPath(), "dAHKxodus-print-" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(folder);
        CoreWebView2Controller? controller = null;
        try {
            File.WriteAllText(Path.Combine(folder, "export.html"), html, new UTF8Encoding(false));
            controller = await env.CreateCoreWebView2ControllerAsync(host.Handle);
            controller.IsVisible = false;
            controller.Bounds = host.ClientSize is { Width: > 0, Height: > 0 } size ? new Rectangle(Point.Empty, size) : new Rectangle(0, 0, 1000, 800);
            var cw = controller.CoreWebView2;
            // The export is a fixed page tree with its resources inline and no script of its own: nothing in it may
            // run, open another page or leave its folder (the host's own DevTools calls below still run).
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
            var view = new PagesView(folder, controller, host);
            controller = null;
            await view.ReadPagesAsync(log);
            return view;
        } catch {
            controller?.Close();
            try { Directory.Delete(folder, true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
            throw;
        }
    }

    // (its fonts are the system's, by name: wait for them, then each page's size, as the page view's print reads it:
    // the box's own width and height in points, else its drawn size; no margin on the paper, for a print dialog too)
    async Task ReadPagesAsync(Action<string> log) {
        const string script = """
            (() => {
              const style = document.createElement('style');
              style.textContent = '@page { margin: 0; }';
              document.head.append(style);
              return document.fonts.ready.then(() => Array.from(document.querySelectorAll('.page-box')).map((p) => {
                const w = parseFloat(p.style.width), h = parseFloat(p.style.height);
                if (/pt$/.test(p.style.width) && /pt$/.test(p.style.height) && w > 0 && h > 0) return Math.round(w) + 'x' + Math.round(h);
                const r = p.getBoundingClientRect();
                return Math.round(r.width * 0.75) + 'x' + Math.round(r.height * 0.75);
              }).join(','));
            })()
            """;
        try {
            var json = await Web.CallDevToolsProtocolMethodAsync("Runtime.evaluate", JsonSerializer.Serialize(new {
                expression = script, awaitPromise = true, returnByValue = true,
            }));
            using var doc = JsonDocument.Parse(json);
            if (doc.RootElement.TryGetProperty("result", out var result) && result.TryGetProperty("value", out var value)
                && value.ValueKind == JsonValueKind.String) {
                Sizes = value.GetString() ?? "";
                Pages = Sizes == "" ? 0 : Sizes.Split(',').Length;
            }
        } catch (Exception ex) {
            log("print: could not wait for the fonts (" + ex.Message + "); going on after a moment");
            await Task.Delay(500);
        }
    }

    /// Shows the pages over the window (the host control and the view), for the browser's print dialog.
    public void Show() {
        host.Visible = true;
        host.BringToFront();
        controller.Bounds = new Rectangle(Point.Empty, host.ClientSize);
        controller.IsVisible = true;
    }

    /// The pages as a PDF at path, each page the size of its @page box (a section's paper; a balloon page is the page
    /// shrunk beside its markup area on the same paper). Throws with what went wrong.
    public async Task PdfAsync(string path) {
        var printed = await Web.CallDevToolsProtocolMethodAsync("Page.printToPDF", JsonSerializer.Serialize(new {
            printBackground = true, preferCSSPageSize = true, displayHeaderFooter = false, scale = 1,
            marginTop = 0, marginBottom = 0, marginLeft = 0, marginRight = 0, generateTaggedPDF = true,
        }));
        using var result = JsonDocument.Parse(printed);
        var bytes = Convert.FromBase64String(result.RootElement.GetProperty("data").GetString() ?? "");
        if (bytes.Length == 0) throw new InvalidOperationException("the browser printed an empty PDF");
        var temp = path + ".tmp";
        File.WriteAllBytes(temp, bytes);
        File.Move(temp, path, overwrite: true);
    }

    /// The browser's print dialog, with its preview, printer and pages, over the window (Show first); returns when it
    /// closes (window.print() holds the page until then).
    public async Task PrintDialogAsync() =>
        await Web.CallDevToolsProtocolMethodAsync("Runtime.evaluate", JsonSerializer.Serialize(new {
            expression = "window.print()", userGesture = true,
        }));

    public void Dispose() {
        controller.Close();
        try { Directory.Delete(folder, true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
    }
}
