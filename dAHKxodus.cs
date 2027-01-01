#r "lib\webview2\Microsoft.Web.WebView2.Core.dll"
#r "lib\webview2\Microsoft.Web.WebView2.WinForms.dll"
// (from the NuGet package Microsoft.Web.WebView2 1.0.4314.35: lib_manual\netcoreapp3.0, which a plain package
// restore doesn't reference, and runtimes\win-x64\native\WebView2Loader.dll, found beside Core.dll)
#r "lib\docxodus\DocxodusNativeBridge.dll"
#r "lib\docxodus\Docxodus.dll"
#r "lib\docxodus\DocumentFormat.OpenXml.dll"
#r "lib\docxodus\DocumentFormat.OpenXml.Framework.dll"
#r "lib\docxodus\System.IO.Packaging.dll"
// (the Docxodus engine, run natively: build-engine.ps1 builds it from the Docxodus fork and copies it here)
#r "lib\docsharp\DocSharp.Binary.Common.dll"
#r "lib\docsharp\DocSharp.Binary.Doc.dll"
// (opening .doc: build-docsharp.ps1 builds it from the DocSharp fork and copies it here)
#r "lib\reglet\Reglet.Core.dll"
#r "lib\reglet\Reglet.Fonts.dll"
#r "lib\reglet\Reglet.Docx.dll"
#r "lib\reglet\Reglet.Odt.dll"
#r "lib\reglet\Reglet.Rtf.dll"
#r "lib\reglet\Reglet.Doc.dll"
// (opening .odt, and .doc or RTF the converters above can't read: build-reglet.ps1 builds it from the Reglet fork)
#load "host\Settings.cs"
#load "host\Lang.cs"
#load "host\SettingsDialog.cs"
#load "host\Templates.cs"
#load "host\Merge.cs"
#load "host\MergeData.cs"
#load "host\MergeDialog.cs"
#load "host\Compare.cs"
#load "host\CompareDialog.cs"
#load "host\Recovery.cs"
#load "host\Formats.cs"
#load "host\Import.cs"
#load "host\RtfDocx.cs"
#load "host\Privacy.cs"
#load "host\TextMetrics.cs"
#load "host\MacroHotkeys.cs"
#load "host\MacroDialog.cs"
#load "host\Hooks.cs"
#load "host\RibbonButtons.cs"
#load "host\Hotstrings.cs"
#load "host\Snippets.cs"
#load "host\PrintPages.cs"
#load "host\PrintedPages.cs"
#load "host\OpenDialog.cs"
#load "host\Theme.cs"
#load "host\Extensions.cs"
#load "host\TableMenu.cs"
#load "host\HeaderFooterMenu.cs"
#load "dax_extensions.cs"
// dAHKxodus: a WebView2 window showing Docxodus's ribbon editor (web\index.html), hosted by dAHKxodus.ahk.
// args: [0] the AHK script's window (bridge calls go there as WM_COPYDATA), [1] the program folder,
//       [2] a .docx to open (or ""), [3] measure mode: where to save the edited copy (or "").
// The window runs on its own thread so that this script returns and AutoHotkey stays free to answer bridge calls;
// when the window closes, the AHK script is told to exit (WM_APP + 1).
// Built as dAHKxodus.exe (vs\dAHKxodus.csproj), the roles swap: the exe is the program, and starts dAHKxodus.ahk
// /companion beside it, which tells the window its own (WM_COPYDATA "DAX0"); args[0] is then "0" until it does.
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

args = AppFolders.CompleteArgs?.Invoke(args) ?? args;
var ahk = (IntPtr)long.Parse(args[0]);
var dir = args[1];
var start = args.Length > 2 ? args[2] : "";
var measureOut = args.Length > 3 ? args[3] : "";
AppFolders.ProgramFolder = dir;
MainForm.LogPath = Path.Combine(dir, "logs", "dahkxodus.log");
MainForm.Log("---- start " + (start == "" ? "(no document)" : Path.GetFileName(start)) + (measureOut != "" ? " [measure]" : "")
    + (AppFolders.Portable ? " [portable]" : ""));
DaxExtensions.Starting();    // (an extension's folders of its own: dax_extensions.cs)
Settings.Init();
Lang.Load();

// dAHKxodus is running already (from this same folder): that one opens the file, or a new document, in a window of its
// own, and this start ends here. (Not for a measure run: it runs on a desktop of its own, by itself.)
if (measureOut == "" && Environment.GetEnvironmentVariable("DAHKXODUS_NEW_PROCESS") != "1" && MainForm.HandOff(dir, start)) {
    MainForm.Log("handed to the dAHKxodus already running: " + (start == "" ? "(a new document)" : Path.GetFileName(start)));
    if (ahk != IntPtr.Zero) MainForm.PostMessageW(ahk, 0x8001, IntPtr.Zero, IntPtr.Zero);    // (dAHKxodus.ahk: done)
    return 0;
}

// (host\TextMetrics.cs: the engine measures text with Windows' fonts, for its tab stops and line ends)
TextMetrics.Install();

var ui = new Thread(() => {
    try {
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
        Application.ThreadException += (s, e) => MainForm.Log("UI exception: " + e.Exception);
        try { Application.SetHighDpiMode(HighDpiMode.PerMonitorV2); } catch { }
        Application.EnableVisualStyles();
        AppTheme.Current.SetColorMode();    // (host\Theme.cs: the darker themes, before any control)
        // Every window runs on this thread; the program ends with the last of them (MainForm.OnFormClosed).
        new MainForm(ahk, dir, start, measureOut).Show();
        Application.Run(new ApplicationContext());
    } catch (Exception ex) {
        MainForm.Log("fatal: " + ex);
    }
    MainForm.PostMessageW(MainForm.Ahk, 0x8001, IntPtr.Zero, IntPtr.Zero);
});
ui.SetApartmentState(ApartmentState.STA);
ui.Start();
if (AppFolders.ProgramExe != null) ui.Join();    // (the exe ends with its window; under Csharp-in-AHK this returns)
return 0;

class MainForm : Form {
    /// dAHKxodus's version (four parts, the fourth always 0 for the Microsoft Store): the AutoHotkey side, the installer and the About box read it here.
    public const string Version = "0.0.12.30";
    public static string LogPath = "";
    static readonly DateTime ProcessStart = Process.GetCurrentProcess().StartTime;

    // (one writer at a time: two threads appending at once lost a line, the second finding the file in use)
    static readonly object logLock = new();
    public static void Log(string text) {
        try {
            lock (logLock) {
                Directory.CreateDirectory(Path.GetDirectoryName(LogPath)!);
                var since = (DateTime.Now - ProcessStart).TotalMilliseconds;
                File.AppendAllText(LogPath, $"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff} +{since,7:0} ms  {text}\r\n");
            }
        } catch { }
    }

    const int WM_COPYDATA = 0x004A, SMTO_ABORTIFHUNG = 2;
    // With dAHKxodus.ahk: "DAX0" (the companion's hello), "DAX1" (a call to a Bridge function: "id\tfn\targ"),
    // "DAX2", "DAX3" (its answer, its error: "id\ttext"), "DAX7" (run a macro: "id\tpath", or for an event hook
    // "id\tpath\tevent\tdetail"; answered as DAX1 is, with the macro's process id).
    // From another dAHKxodus starting: "DAX8" (HandOff).
    // With any script (Doc.ahk): "DAX4" (a call, JSON {id, name, args}), "DAX5" (its answer, JSON {id, result} or
    // {id, error, code}), "DAX6" (an event, JSON {event, ...}).
    const long Hello = 0x44415830, CallTag = 0x44415831, ReplyOk = 0x44415832, ReplyError = 0x44415833,
        DocCall = 0x44415834, DocReply = 0x44415835, DocEvent = 0x44415836, RunMacroTag = 0x44415837,
        // From a second start of dAHKxodus: "DAX8", "folder\tfile" (file "": a new document), to open in a window here.
        HandOffTag = 0x44415838;
    static string Untitled => Lang.T("file.untitled");

    [StructLayout(LayoutKind.Sequential)]
    struct COPYDATASTRUCT { public IntPtr dwData; public int cbData; public IntPtr lpData; }

    [DllImport("user32.dll")] public static extern bool PostMessageW(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")] static extern bool IsWindow(IntPtr hWnd);
    [DllImport("user32.dll")]
    static extern IntPtr SendMessageTimeoutW(IntPtr hWnd, int msg, IntPtr wParam, ref COPYDATASTRUCT lParam,
        int flags, int timeout, out IntPtr result);

    /// The AHK script's window: bridge calls go there, and it is told when this window has closed. (The exe: 0 until
    /// its companion says hello.)
    public static IntPtr Ahk { get; private set; }
    // The open windows, oldest first, all on the one UI thread. The first is the one the program started with: only it
    // offers recovery copies and the last document. Later ones are new windows (New, Open, a file handed over).
    static readonly List<MainForm> Windows = new();
    static Task<CoreWebView2Environment>? browser;    // (one browser for every window: one profile, one process group)
    static bool measureProcess;                        // (a measure run's windows leave the user's settings alone)
    readonly bool firstWindow;
    readonly string dir, measureOut;
    readonly WebView2 web = new() { Dock = DockStyle.Fill };
    readonly EngineHost Engine = new();
    readonly Stopwatch clock = Stopwatch.StartNew();

    // The document: its file ("" until it is saved), and whether it has changed since (the page's ribbon says).
    string current;
    // An older format's file the document was converted from (host\Import.cs: a .doc), while it is not saved yet:
    // it names the document (report.doc -> report.docx) and Save As starts in its folder. "" for anything else.
    string importedFrom = "";
    // A new document's own name until it is saved (Review > Compare's "Compare Result 1.docx"); "" for untitled.
    string newName = "";
    // The template a new, untitled document was started from (its name, no extension): until the document is saved, its
    // mail merge settings (data source, field matches, file-name pattern) are the template's. "" for anything else.
    string templateKey = "";
    // That template's file (full path), "" when templateKey is.
    string templatePath = "";
    bool fromFile;  // the document came from a file (a template, a merge, a Compare result): not an untouched blank
    bool importNotice;      // say on the status bar, once the page has it open, what the document was converted from
    // The document removes personal information on save (host\Privacy.cs): its new comments and changes are by
    // "Author". sentUser: the name the page has now, so it is sent again only when that changes.
    bool privacy;
    string sentUser = "";
    bool dirty;
    bool closeConfirmed;    // the user has answered the ask-to-save question; the next Close goes through
    bool asking;            // a question or a file dialog is up: another request waits its turn
    // Templates (host\Templates.cs): a template this window starts a new document from once its page is ready; a start
    // file that is a template to edit (File > Open, Recent) rather than to start a new document from; the next Save As
    // being Save as Template; a new document from a macro-enabled template (untitled.docm).
    string startTemplate = "";
    bool editTemplate, templateSave, newMacro;
    // Saves the host asked the page for (the page answers "saved" with the id): Save or Save As, and who waits.
    readonly Dictionary<int, (bool saveAs, string? target, TaskCompletionSource<bool> done)> pendingSaves = new();
    int nextSave;
    // The page's view as it last reported it ("view"): settings.ini's [View] when the window closes.
    Dictionary<string, string>? view;

    // Autosave (host\Recovery.cs): this window's recovery copy, written every AutosaveMinutes and when the window loses
    // focus while the document has changes not saved.
    readonly Recovery recovery;
    readonly System.Windows.Forms.Timer autosaveTimer = new();
    readonly Dictionary<int, TaskCompletionSource<byte[]?>> pendingSnapshots = new();
    int nextSnapshot;
    bool pageReady, autosaving, autosaveFailed;
    DateTime lastAutosave = DateTime.MinValue;
    // A document recovered from a copy left behind: changed (the page counts it unchanged once open) until saved or
    // replaced; the copy it came from goes once this window has a copy of its own.
    bool recovered;
    Recovery.Orphan? recovering;
    CloseReason closeReason = CloseReason.None;

    // Changes not saved: the page's, or a recovered document's.
    bool Changed => dirty || recovered;

    public MainForm(IntPtr ahk, string dir, string start, string measureOut, MainForm? from = null) {
        Ahk = ahk; this.dir = dir; current = start; this.measureOut = measureOut;
        firstWindow = Windows.Count == 0;
        if (measureOut != "") measureProcess = true;
        Windows.Add(this);
        // (a measure run's copies go to a folder of its own, never among the user's)
        recovery = new Recovery(measureProcess ? Path.Combine(dir, "logs", "measure-recovery") : Recovery.DefaultFolder);
        // (a measure run's macro hotkeys are its own: one for the page's check, the user's untouched)
        if (measureOut != "") MacroHotkeys.Override = new(StringComparer.OrdinalIgnoreCase) { ["Insert date.ahk"] = "Ctrl+Alt+J", ["Moved.ahk"] = "Ctrl+Alt+Shift+M" };
        // (and a macros folder of its own, as an extension adds one: sections, keys, Lib copies; never the user's)
        if (measureOut != "" && firstWindow) MeasureMacroFolder();
        // (and its event hooks: none, until its check sets some)
        if (measureOut != "") EventHooks.Override = new(StringComparer.OrdinalIgnoreCase);
        // (and its ribbon button: one for the page's check)
        if (measureOut != "") RibbonButtons.Override = [new("Insert date.ahk", "Date")];
        // (and its snippets: a folder of its own, emptied, and one hotkey for the page's check)
        if (measureOut != "") {
            Snippets.OverrideFolder = Path.Combine(dir, "logs", "measure-snippets");
            if (firstWindow) try { if (Directory.Exists(Snippets.OverrideFolder)) Directory.Delete(Snippets.OverrideFolder, true); } catch (IOException) { }
            Snippets.OverrideHotkeys = new(StringComparer.OrdinalIgnoreCase);
        }
        autosaveTimer.Tick += (s, e) => _ = AutosaveAsync();
        // Leaving the window (another program, a dialog of its own excepted) is a moment to keep the copy current; not
        // more than twice a minute.
        Deactivate += (s, e) => { if (!asking && (DateTime.Now - lastAutosave).TotalSeconds >= 30) _ = AutosaveAsync(); };
        Size = new System.Drawing.Size(1400, 950);
        StartPosition = FormStartPosition.CenterScreen;
        Controls.Add(web);
        if (!measureProcess) WindowPlacement.Restore(this);    // (a measure run keeps the defaults: its runs compare)
        // A new window: a step down and to the right of the one it came from, not on top of it.
        if (from != null && from.WindowState == FormWindowState.Normal) {
            StartPosition = FormStartPosition.Manual;
            var step = SystemInformation.CaptionHeight + LogicalToDeviceUnits(8);
            Bounds = Cascaded(from.Bounds, Screen.FromControl(from).WorkingArea, step);
        } else if (from != null && from.WindowState == FormWindowState.Maximized) WindowState = FormWindowState.Maximized;
        UpdateTitle();
        if (measureOut != "") {    // a measure run that goes wrong still closes
            var watchdog = new System.Windows.Forms.Timer { Interval = 120000 };
            watchdog.Tick += (s, e) => { Log("measure: gave up after 120 s"); closeConfirmed = true; Close(); };
            watchdog.Start();
        }
        // (the exe: one companion for every window, started with the first)
        if (AppFolders.StartCompanion != null && firstWindow) HandleCreated += (s, e) => AppFolders.StartCompanion(Handle);
        Load += async (s, e) => {
            try { await Init(); } catch (Exception ex) { Log("init failed: " + ex); if (measureOut != "") Close(); }
        };
        // (back in the window: Headline Case's word lists again, if the file was edited meanwhile)
        // (and Find's options, which another window may have changed)
        Activated += (s, e) => { if (pageReady) { SendHeadlineLists(); SendFindOptions(); } };
        // (View > Theme: the title bar, and the browser's own background until the page paints, in the theme's colors)
        HandleCreated += (s, e) => AppTheme.Current.PaintTitleBar(Handle);
        web.DefaultBackgroundColor = AppTheme.Current.Desk;
    }

    async Task Init() {
        var data = Path.Combine(AppFolders.Local, "WebView2");
        browser ??= CoreWebView2Environment.CreateAsync(null, data);
        var env = await browser;
        await web.EnsureCoreWebView2Async(env);
        Log($"dAHKxodus {Version}, webview2 ready {clock.ElapsedMilliseconds} ms (runtime {env.BrowserVersionString})");
        DaxExtensions.Started(this);
        // (a measure run's own extension command: the page checks it is drawn, listed and runs; host\Extensions.cs)
        if (measureOut != "") AddCommand(new("measureExtension", "Measure extension", async w => {
            var bytes = await w.DocumentBytesAsync();
            Log($"measure: extension command ran on {w.DocumentName} ({bytes?.Length ?? 0:N0} bytes)");
            w.Send(new { type = "measureReply", what = "extension", ok = bytes is { Length: > 0 } });
        }) { Tip = "A measure run's extension command.", FileMenu = true, Tab = "mailings", Group = "Measure" });
        // (one on the extensions' own tab, which shows because of it)
        if (measureOut != "") AddCommand(new("measureExtensionTab", "Measure tab", w => {
            w.Send(new { type = "measureReply", what = "extension", ok = true });
            return Task.CompletedTask;
        }) { Tip = "A measure run's command on the Extensions tab.", Tab = "extensions", Group = "Measure" });
        // (and one that takes a script's arguments and answers a value: tests\doc-check.ahk calls it)
        if (measureOut != "") AddCommand(new("measureExtensionCall", "Measure extension call", w => Task.CompletedTask) {
            Args = ["text", "values?"], Returns = "{text, values (how many), bytes (whether the document was read)}",
            Call = async (w, args) => {
                var text = args["text"]?.ToString() ?? "";
                if (text == "refuse") throw new ExtensionCallError("refused", "measureExtensionCall: refused, as asked");
                // (what the last save told extensions, file|file before|its document's number; this document's number)
                if (text == "saved") return new JsonObject { ["text"] = measureSaved, ["values"] = w.DocumentNumber, ["bytes"] = false };
                // (this document as a new one from its bytes, as an extension makes one: "new:" and its window's handle,
                // or "this", or "none"; its number there)
                if (text == "newDocument") {
                    var target = await w.OpenNewDocumentAsync(await w.DocumentBytesAsync() ?? []);
                    return new JsonObject { ["text"] = target == null ? "none" : target == w ? "this" : "new:" + (long)target.Handle, ["values"] = target?.DocumentNumber ?? -1, ["bytes"] = true };
                }
                // (an editor command run from an extension: its value; a refusal keeps the editor's code)
                if (text == "editor") return new JsonObject { ["text"] = "editor:" + await w.EditorAsync("paragraphText"), ["values"] = 0, ["bytes"] = false };
                if (text == "editorRefuse") await w.EditorAsync("insertRow", new JsonObject { ["where"] = "nowhere" });
                var bytes = await w.DocumentBytesAsync();
                return new JsonObject { ["text"] = text, ["values"] = (args["values"] as JsonObject)?.Count ?? -1, ["bytes"] = bytes is { Length: > 0 } };
            },
        });
        // (an extension hearing saves: once for the program, as an extension subscribes once)
        if (measureOut != "" && !measureSavedHeard) {
            measureSavedHeard = true;
            DocumentSaved += (w, path, before) => measureSaved = $"{Path.GetFileName(path)}|{Path.GetFileName(before)}|{w.DocumentNumber}";
        }
        // (a merge data source of an extension's: Select Recipients lists it; its fallback only while the page asks,
        // "measureFallback", so other documents' merge checks see no data)
        if (measureOut != "") AddMergeSource(new("measureSource", "Measure source", w => [""],
            (w, table) => new MergeTable { Name = "measure", Columns = ["Name", "City"], Rows = [["Ada", "Paris"], ["Bo", "Lima"]] }) {
            Tip = "A measure run's merge data source.",
            Fallback = w => measureFallback ? new MergeTable { Name = "Measure fallback", Columns = ["Matter"], Rows = [["M-1"]] } : null,
        });
        var cw = web.CoreWebView2;
        // The browser's own keys (Ctrl+S saves the page, Ctrl+P prints it, F5 reloads it, Ctrl+N opens a browser window,
        // ...) are off: the page gets those keys and acts as a word processor does. Editing keys are not affected.
        cw.Settings.AreBrowserAcceleratorKeysEnabled = false;
        cw.Settings.IsStatusBarEnabled = false;
        // (.example, not .local: a .local host name cost a fixed 2 s before the page's first script ran)
        cw.SetVirtualHostNameToFolderMapping("app.example", Path.Combine(dir, "web"), CoreWebView2HostResourceAccessKind.Allow);
        cw.WebMessageReceived += OnMessage;
        // A file dropped on the window that the page did not take (it takes .docx and .docm) must not replace the page.
        cw.NavigationStarting += (s, e) => {
            if (!e.Uri.StartsWith("https://app.example/", StringComparison.OrdinalIgnoreCase)) { e.Cancel = true; Log("navigation refused: " + e.Uri); }
        };
        cw.NewWindowRequested += (s, e) => { e.Handled = true; };
        // The ribbon's Paste (and Doc.Paste) reads the clipboard with the page's Clipboard API, which asks first.
        cw.PermissionRequested += (s, e) => {
            if (e.PermissionKind == CoreWebView2PermissionKind.ClipboardRead) e.State = CoreWebView2PermissionState.Allow;
        };
        // The right-click menu keeps the editing items (cut, copy, paste, spelling, emoji) and loses the browser's:
        // Refresh and Back would reload the editor and lose the document's changes without asking; Save as, Print,
        // Inspect and the rest are the page's, not the document's.
        cw.ContextMenuRequested += async (s, e) => {
            var items = e.MenuItems;
            for (var i = items.Count - 1; i >= 0; i--)
                if (BrowserMenuItems.Contains(items[i].Name)) items.RemoveAt(i);
            // (no separator first, last, or twice running)
            for (var i = items.Count - 1; i >= 0; i--)
                if (items[i].Kind == CoreWebView2ContextMenuItemKind.Separator
                    && (i == 0 || i == items.Count - 1 || items[i - 1].Kind == CoreWebView2ContextMenuItemKind.Separator))
                    items.RemoveAt(i);
            // In a table: Word's table commands after them (host\TableMenu.cs); on a header or footer, its own
            // (host\HeaderFooterMenu.cs), alone when it is closed. The page is asked first, so the menu waits.
            var wait = e.GetDeferral();
            try {
                var story = await PageCallAsync("window.dax && window.dax.headerFooterMenu ? window.dax.headerFooterMenu() : null") as JsonObject;
                var closed = story != null && !HeaderFooterMenu.IsOpen(story);
                if (closed) items.Clear();
                else if (await PageCallAsync("window.dax && window.dax.tableMenu ? window.dax.tableMenu() : null") is JsonObject table) {
                    void Run(TableMenuEntry entry) => _ = RunTableMenuAsync(entry);
                    if ((bool?)table["selected"] ?? false) TableMenu.OfferCutAndCopy(items, cw.Environment, Run);
                    TableMenu.AddTo(items, cw.Environment, TableMenu.Entries(table), Run);
                }
                if (story != null && !closed) HeaderFooterMenu.OfferPaste(items, cw.Environment, entry => _ = RunHeaderFooterMenuAsync(entry, null));
                if (story != null)
                    TableMenu.AddTo(items, cw.Environment, HeaderFooterMenu.Entries(story), entry => _ = RunHeaderFooterMenuAsync(entry, closed ? story : null));
                if (items.Count == 0) e.Handled = true;    // (nothing left: no empty menu)
            } catch (Exception ex) { Log("right-click menu: " + ex.Message); } finally { wait.Complete(); }
        };
        // The editing session runs here, in .NET, not in the page's WASM runtime: the page calls the engine through
        // this object (chrome.webview.hostObjects.sync.engine). DAHKXODUS_ENGINE=wasm keeps it in the page, to compare;
        // only the page's WASM engine can do that, and the no-WASM installers leave it out (then the native one runs).
        cw.AddHostObjectToScript("engine", Engine);
        var query = new List<string>();
        var window = Environment.GetEnvironmentVariable("DAHKXODUS_WINDOW");    // (paragraphs per mount window, for tests)
        if (!string.IsNullOrEmpty(window)) query.Add("window=" + Uri.EscapeDataString(window));
        var engine = Environment.GetEnvironmentVariable("DAHKXODUS_ENGINE");
        var verify = Environment.GetEnvironmentVariable("DAHKXODUS_VERIFY") == "1";
        if ((engine == "wasm" || verify) && !Directory.Exists(Path.Combine(dir, "web", "node_modules", "docxodus", "dist", "wasm"))) {
            Log("engine: DAHKXODUS_ENGINE=wasm / DAHKXODUS_VERIFY=1 ignored: this dAHKxodus has no WASM engine");
            engine = null; verify = false;
        }
        if (!string.IsNullOrEmpty(engine)) query.Add("engine=" + Uri.EscapeDataString(engine));
        if (verify) query.Add("verify=1");    // (both engines, compared)
        if (Environment.GetEnvironmentVariable("DAHKXODUS_AHEAD") == "0") query.Add("ahead=0");    // (no rendering ahead, to compare)
        // (log busy stretches from this many ms, not 500: DAHKXODUS_SLOW, or settings.ini's [Log] SlowMs on a portable)
        var slow = Environment.GetEnvironmentVariable("DAHKXODUS_SLOW");
        if (string.IsNullOrEmpty(slow)) slow = Settings.Get("Log", "SlowMs");
        if (!string.IsNullOrEmpty(slow)) query.Add("slow=" + Uri.EscapeDataString(slow));
        var (user, initials, from) = UserIdentity.Read();
        Log($"user \"{user}\"{(initials == "" ? "" : $" ({initials})")} from {from}; language {Lang.Code}");
        query.Add("user=" + Uri.EscapeDataString(user));
        if (initials != "") query.Add("initials=" + Uri.EscapeDataString(initials));
        sentUser = user + "\n" + initials;    // (what the page starts with: SendUser sends only a change)
        // The view the last window closed with: page or continuous, zoom, comments, the rail, Show/Hide ¶, the ruler, the
        // Navigation Pane, the Styles pane with its filter and Show Preview (not for a measure run).
        if (measureOut == "")
            foreach (var key in new[] { "Paginated", "Zoom", "Comments", "Rail", "Marks", "Ruler", "Nav", "Styles", "StylesFilter", "StylesPreview" }) {
                var value = Settings.Get("View", key);
                if (value != "") query.Add(key.ToLowerInvariant() + "=" + Uri.EscapeDataString(value));
            }
        // (View > Theme: from the first paint, no flash of the light ribbon; a measure run keeps Light)
        if (measureOut == "" && AppTheme.Current.Dark) query.Add("theme=" + AppTheme.Current.Name);
        cw.Navigate("https://app.example/index.html" + (query.Count == 0 ? "" : "?" + string.Join("&", query)));
    }

    // A table command chosen in the right-click menu.
    async Task RunTableMenuAsync(TableMenuEntry entry) {
        try {
            switch (entry.Command) {
                case TableMenu.SplitDialog or TableMenu.PropertiesDialog:
                    await PageCallAsync($"window.dax.tableDialog({JsonSerializer.Serialize(entry.Command)})");
                    break;
                case TableMenu.Cut or TableMenu.Copy:
                    // (as the keys: the editor puts the cells on the clipboard in the browser's own copy and cut)
                    foreach (var type in new[] { "rawKeyDown", "keyUp" })
                        await web.CoreWebView2.CallDevToolsProtocolMethodAsync("Input.dispatchKeyEvent", JsonSerializer.Serialize(entry.Command == TableMenu.Cut
                            ? new { type, modifiers = 2, windowsVirtualKeyCode = 0x58, code = "KeyX", key = "x" }
                            : new { type, modifiers = 2, windowsVirtualKeyCode = 0x43, code = "KeyC", key = "c" }));
                    break;
                case TableMenu.MoreColors:
                    using (var dialog = new ColorDialog { FullOpen = true, AnyColor = true, CustomColors = shadingColors })
                        if (dialog.ShowDialog(this) == DialogResult.OK) {
                            shadingColors = dialog.CustomColors;
                            await EditorAsync("cellShading", new() { ["fill"] = $"#{dialog.Color.R:X2}{dialog.Color.G:X2}{dialog.Color.B:X2}" });
                        }
                    break;
                default:
                    await EditorAsync(entry.Command, entry.Args?.DeepClone() as JsonObject);
                    break;
            }
            Log("table menu: " + entry.Command);
        } catch (Exception ex) { Log($"table menu, {entry.Command}: {ex.Message}"); ShowStatus(Lang.T("tableMenu.refused")); }
    }

    // A header or footer command chosen there; `closed`: the one clicked was closed, and is opened first (on its page).
    async Task RunHeaderFooterMenuAsync(TableMenuEntry entry, JsonObject? closed) {
        try {
            if (closed != null && entry.Command != "goToHeaderFooter") await EditorAsync("goToHeaderFooter", HeaderFooterMenu.Open(closed));
            if (entry.Command == HeaderFooterMenu.Paste)
                await web.CoreWebView2.CallDevToolsProtocolMethodAsync("Input.dispatchKeyEvent", JsonSerializer.Serialize(
                    new { type = "rawKeyDown", modifiers = 2, windowsVirtualKeyCode = 0x56, code = "KeyV", key = "v", commands = new[] { "paste" } }));
            else await EditorAsync(entry.Command, entry.Args?.DeepClone() as JsonObject);
            Log("header and footer menu: " + entry.Command);
        } catch (Exception ex) { Log($"header and footer menu, {entry.Command}: {ex.Message}"); ShowStatus(Lang.T("headerFooterMenu.refused")); }
    }
    int[] shadingColors = Array.Empty<int>();    // (the color dialog's custom colors, kept while the window is open)

    // The browser's own right-click items (WebView2's names), taken off the menu.
    static readonly HashSet<string> BrowserMenuItems = new(StringComparer.OrdinalIgnoreCase) {
        "back", "forward", "reload", "saveAs", "print", "createQrCode", "share", "webCapture", "inspectElement",
        "openLinkInNewWindow", "saveLinkAs", "copyLinkLocation", "copyLinkToHighlight", "saveImageAs", "copyImageLocation",
        "openImageInNewWindow", "saveMediaAs", "loop", "showAllControls", "pictureInPicture", "readAloud", "translate",
        "sendTabToSelf", "moreTools",
    };

    void Send(object message) => web.CoreWebView2.PostWebMessageAsJson(JsonSerializer.Serialize(message));

    string DocName => current != "" ? Path.GetFileName(current)
        : importedFrom != "" ? Path.ChangeExtension(Path.GetFileName(importedFrom), ".docx")
        : newName != "" ? newName
        : newMacro ? Path.ChangeExtension(Untitled, ".docm") : Untitled;

    // "*report.docx - dAHKxodus": the star while the document has changes not saved.
    void UpdateTitle() => Text = (Changed ? "*" : "") + DocName + " - dAHKxodus";

    // A line on the ribbon's status bar.
    void SendStatus(string text) => Send(new { type = "status", text });

    // ---- Autosave and recovery

    /// Writes the recovery copy every AutosaveMinutes ([General], 10 unless set; 0: never) while there are changes.
    void StartAutosave() {
        autosaveTimer.Stop();
        if (measureOut != "") return;    // (a measure run writes its copy when it asks: measureAutosave)
        var minutes = Math.Clamp(Settings.GetInt("General", "AutosaveMinutes", 10), 0, 120);
        if (minutes == 0) { ClearRecovery(); return; }
        autosaveTimer.Interval = minutes * 60_000;
        autosaveTimer.Start();
    }

    // The recovery copy: written while there are changes not saved (unless they are the ones written last), removed
    // once there are none. Returns whether a copy is there now.
    async Task<bool> AutosaveAsync() {
        if (autosaving || asking || !pageReady || web.CoreWebView2 == null) return recovery.HasCopy;
        autosaving = true;
        try {
            if (!recovered && !await IsDirtyAsync()) { ClearRecovery(); return false; }
            var bytes = await SnapshotAsync();
            if (bytes == null) return recovery.HasCopy;
            if (recovery.Write(bytes, current, DocName)) Log($"autosave: recovery copy written ({bytes.Length:N0} bytes)");
            lastAutosave = DateTime.Now;
            autosaveFailed = false;
            return true;
        } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) {
            Log("autosave failed: " + ex.Message);
            if (!autosaveFailed) SendStatus("⚠ " + Lang.T("recovery.notWritten", ex.Message));    // (once, not every time)
            autosaveFailed = true;
            return recovery.HasCopy;
        } finally { autosaving = false; }
    }

    // The document's bytes as Save would write them, without saving: the page answers "snapshot" with the id (null:
    // it couldn't, or took more than 20 s).
    async Task<byte[]?> SnapshotAsync() {
        var id = ++nextSnapshot;
        var done = new TaskCompletionSource<byte[]?>();
        pendingSnapshots[id] = done;
        Send(new { type = "snapshot", id });
        var first = await Task.WhenAny(done.Task, Task.Delay(20_000));
        pendingSnapshots.Remove(id);
        return first == done.Task ? done.Task.Result : null;
    }

    void ClearRecovery() {
        try { recovery.Clear(); } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
    }

    // At the start: a copy that a dAHKxodus which didn't close normally left behind is offered, the newest first (one
    // a start; the others at the next ones). Started with a file, it waits for a start without one.
    // Returns whether the copy is being recovered (its open is under way).
    bool OfferRecovery() {
        List<Recovery.Orphan> orphans;
        try { orphans = Recovery.Orphans(recovery.Folder); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return false; }
        if (orphans.Count == 0) return false;
        var newest = orphans[0];
        var when = Lang.T("recovery.when", newest.Info.Saved.ToShortTimeString(), newest.Info.Saved.ToShortDateString());
        Log($"recovery: {orphans.Count} copy(ies) left behind, the newest \"{newest.Info.Name}\" of {newest.Info.Saved:yyyy-MM-dd HH:mm}");
        if (current != "") {
            SendStatus(Lang.T("recovery.later", newest.Info.Name, when));
            return false;
        }
        // (DAHKXODUS_RECOVER=yes or no answers for a test run: its window is on a desktop of its own)
        var auto = Environment.GetEnvironmentVariable("DAHKXODUS_RECOVER");
        DialogResult answer;
        if (auto is "yes" or "no") answer = auto == "yes" ? DialogResult.Yes : DialogResult.No;
        else {
            var more = orphans.Count > 1 ? "\n\n" + Lang.T("recovery.more", orphans.Count - 1) : "";
            asking = true;
            try {
                answer = MessageBox.Show(this, Lang.T("recovery.offer", newest.Info.Name, when) + more, "dAHKxodus",
                    MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            } finally { asking = false; }
        }
        if (answer == DialogResult.No) { Recovery.Discard(newest); Log("recovery: discarded"); }
        if (answer != DialogResult.Yes) return false;

        byte[] bytes;
        try { bytes = Recovery.Read(newest); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) {
            Log("recovery: unreadable: " + ex.Message);
            MessageBox.Show(this, Lang.T("recovery.unreadable", ex.Message), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }
        // As changes not saved to the document it was: Save replaces that file, Save As keeps both.
        current = newest.Info.FileName;
        recovered = true;
        recovering = newest;
        UpdateTitle();
        Log($"recovery: recovering \"{newest.Info.Name}\" ({bytes.Length:N0} bytes)");
        Send(new { type = "open", name = newest.Info.Name, b64 = Convert.ToBase64String(bytes) });
        return true;
    }

    // The recovered document is open: this window writes a copy of its own, then the one left behind goes.
    async void RecoveredOpen() {
        var orphan = recovering!;
        recovering = null;
        if (await AutosaveAsync()) Recovery.Discard(orphan);
        var file = orphan.Info.FileName != "" ? Lang.T("recovery.hasFile", Path.GetFileName(orphan.Info.FileName)) : Lang.T("recovery.noFile");
        SendStatus(Lang.T("recovery.recovered", orphan.Info.Name, orphan.Info.Saved.ToShortTimeString()) + " " + file);
        Log($"recovery: recovered \"{orphan.Info.Name}\", title \"{Text}\", copy left behind {(File.Exists(orphan.DocxPath) ? "STILL THERE" : "removed")}");
    }

    // The fonts installed on this computer, for the ribbon's Font box and the Font and style dialogs (a page cannot
    // list them itself), read once, by the first window; and the recently used ones ([Fonts] Recent, newest first,
    // kept by "recentFonts"), listed first. A measure run starts with none. The caption labels the user made
    // ([Captions] Labels, kept by "captionLabels") ride along.
    static string[]? installedFonts;
    void SendFonts() {
        installedFonts ??= new System.Drawing.Text.InstalledFontCollection().Families.Select(f => f.Name).ToArray();
        var recent = measureOut != "" ? Array.Empty<string>()
            : Settings.Get("Fonts", "Recent").Split('|', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        var captionLabels = measureOut != "" ? Array.Empty<string>()
            : Settings.Get("Captions", "Labels").Split('|', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        // (Mailings > Envelopes' return address: [Envelopes] ReturnAddress, its lines as a JSON string)
        var returnAddress = "";
        if (measureOut == "")
            try { returnAddress = JsonSerializer.Deserialize<string>(Settings.Get("Envelopes", "ReturnAddress", "\"\"")) ?? ""; } catch (JsonException) { }
        Send(new { type = "fonts", names = installedFonts, recent, captionLabels, returnAddress });
    }

    // View > Theme chosen (here or in another window): the title bar, the browser's background, and the page if it
    // didn't choose it itself.
    // (chosenIn: the window whose page chose it, which has it already; null: a script's setTheme, every page is told)
    static void SetTheme(AppTheme theme, MainForm? chosenIn) {
        Settings.Set("View", "Theme", theme.Name);
        foreach (var w in Windows.ToList()) w.ApplyTheme(w != chosenIn);
    }

    void ApplyTheme(bool tellPage) {
        var theme = AppTheme.Current;
        theme.PaintTitleBar(Handle);
        web.DefaultBackgroundColor = theme.Desk;
        if (tellPage && pageReady) Send(new { type = "theme", name = theme.Name });
    }

    // The labels the page adds to the ribbon, in the user's language.
    void SendUi() => Send(new {
        type = "ui", locale = Lang.Locale, units = Lang.T("page.units"), settings = Lang.T("page.settings"), settingsTip = Lang.T("page.settingsTip"),
        ahk = Lang.T("page.ahk"), ahkTip = Lang.T("page.ahkTip"), macros = Lang.T("page.macros"), macrosTip = Lang.T("page.macrosTip"),
        extensions = Lang.T("page.extensions"),
        close = Lang.T("page.close"), closeTip = Lang.T("page.closeTip"), hint = Lang.T("page.hint"),
        closeDocument = Lang.T("page.closeDocument"), closeDocumentTip = Lang.T("page.closeDocumentTip"),
        print = Lang.T("page.print"), printTip = Lang.T("page.printTip"), pdf = Lang.T("page.pdf"), pdfTip = Lang.T("page.pdfTip"),
        copy = Lang.T("page.copy"), copyTip = Lang.T("page.copyTip"),
        newTemplate = Lang.T("page.newTemplate"), newTemplateTip = Lang.T("page.newTemplateTip"),
        merge = Lang.T("page.merge"), mergeTip = Lang.T("page.mergeTip"),
        saveTemplate = Lang.T("page.saveTemplate"), saveTemplateTip = Lang.T("page.saveTemplateTip"),
        palette = Lang.T("page.palette"), paletteTip = Lang.T("page.paletteTip"), palettePlaceholder = Lang.T("page.palettePlaceholder"),
        paletteOn = Lang.T("page.paletteOn"), paletteNotNow = Lang.T("page.paletteNotNow"), paletteFile = Lang.T("page.paletteFile"),
        paletteMacro = Lang.T("page.paletteMacro"), paletteTitleBar = Lang.T("page.paletteTitleBar"),
        paletteStatusBar = Lang.T("page.paletteStatusBar"), paletteNone = Lang.T("page.paletteNone"), search = Lang.T("page.search"),
        snippets = Lang.T("page.snippets"), snippetsTip = Lang.T("page.snippetsTip"), snippetSave = Lang.T("page.snippetSave"),
        compareGroup = Lang.T("page.compareGroup"), compare = Lang.T("page.compare"), compareTip = Lang.T("page.compareTip"),
        snippetSaveTip = Lang.T("page.snippetSaveTip"), snippetManage = Lang.T("page.snippetManage"),
        snippetManageTip = Lang.T("page.snippetManageTip"), snippetNone = Lang.T("page.snippetNone"), paletteSnippet = Lang.T("page.paletteSnippet"),
        record = Lang.T("page.record"), recordTip = Lang.T("page.recordTip"), recordStop = Lang.T("page.recordStop"),
        recording = Lang.T("page.recording"), nothingRecorded = Lang.T("page.nothingRecorded"),
        recordHeader = Lang.T("page.recordHeader"), recordMoved = Lang.T("page.recordMoved"), recordSkipped = Lang.T("page.recordSkipped"),
        macrosFolder = Lang.T("page.macrosFolder"), macroDeleteTip = Lang.T("page.macroDeleteTip"),
        hotkeys = Lang.T("page.hotkeys"), hotkeysTip = Lang.T("page.hotkeysTip"),
        hooks = Lang.T("page.hooks"), hooksTip = Lang.T("page.hooksTip"), hotstrings = Lang.T("page.hotstrings"), hotstringsTip = Lang.T("page.hotstringsTip"),
        myButtons = Lang.T("page.myButtons"), ribbonButtons = Lang.T("page.ribbonButtons"), ribbonButtonsTip = Lang.T("page.ribbonButtonsTip"),
        buttonMissing = Lang.T("page.buttonMissing"),
        controlLocked = Lang.T("page.controlLocked"), controlNoTyping = Lang.T("page.controlNoTyping"),
        theme = Lang.T("page.theme"), themeTip = Lang.T("page.themeTip"),
        themes = AppTheme.All.Select(t => new { name = t.Name, label = t.Label }).ToArray(),
        keyCut = Lang.T("page.keyCut"), keyNbsp = Lang.T("page.keyNbsp"), keyCopyFormat = Lang.T("page.keyCopyFormat"), keyPasteFormat = Lang.T("page.keyPasteFormat"),
        keyDocStart = Lang.T("page.keyDocStart"), keyDocEnd = Lang.T("page.keyDocEnd"),
        keyPrevPage = Lang.T("page.keyPrevPage"), keyNextPage = Lang.T("page.keyNextPage"),
        opening = Lang.T("page.opening"), openingCopy = Lang.T("page.openingCopy"), openingLabel = Lang.T("page.openingLabel"),
        openingProgress = Lang.T("page.openingProgress"),
        ribbon = Lang.Ribbon(),
        markup = Lang.Markup(),    // (Export to PDF showing markup: Word's words in this language)
    });

    // ---- Settings

    void ShowSettings() {
        if (asking || measureOut != "") return;
        DialogResult answer;
        asking = true;
        try {
            using var dlg = new SettingsDialog();
            answer = dlg.ShowDialog(this);
        } finally { asking = false; }
        if (answer != DialogResult.OK) return;
        Lang.Load();
        Everywhere(w => w.SettingsChanged());
    }

    // What changed applies now, in every window: the host's language, the recent list, the name on new comments and
    // changes, and the autosave interval.
    void SettingsChanged() {
        UpdateTitle();
        SendUi();
        SendRecent();
        var (user, initials, from) = UserIdentity.Read();
        Log($"settings changed: user \"{user}\" from {from}, language {Lang.Code}, recent {RecentFiles.Max}, autosave {Settings.GetInt("General", "AutosaveMinutes", 10)} min");
        SendUser(force: true);
        StartAutosave();
    }

    // The name and initials on the comments and changes made from now on: the user's (host\Settings.cs), or "Author"
    // and "A" in a document that removes personal information (host\Privacy.cs), as in Word.
    void SendUser(bool force = false) {
        var (user, initials, _) = UserIdentity.Read();
        if (privacy) (user, initials) = (Privacy.Author, Privacy.Initials);
        var key = user + "\n" + initials;
        if (!force && key == sentUser) return;
        sentUser = key;
        if (privacy) Log("this document removes personal information: comments and changes by \"Author\"");
        Send(new { type = "user", name = user, initials });
    }

    protected override void OnFormClosed(FormClosedEventArgs e) {
        autosaveTimer.Stop();
        RaiseEvent("Closed");
        // Closed as the user chose (saved, or Don't Save): the copy goes. Closed by Windows shutting down, nobody was
        // asked: a document with changes keeps its copy, which the next start offers.
        if (closeReason != CloseReason.WindowsShutDown || !Changed) ClearRecovery();
        else Log("closed by Windows with changes not saved: the recovery copy stays");
        Windows.Remove(this);
        if (!measureProcess) {
            try {
                WindowPlacement.Save(this);
                if (view != null)
                    Settings.Update(() => { foreach (var (k, v) in view) Settings.Set("View", k, v); });
            } catch (Exception ex) { Log("settings at close: " + ex.Message); }
        }
        base.OnFormClosed(e);
        if (Windows.Count == 0) {    // (the last window: the program ends, and the hotstrings with it)
            Hotstrings.StopAll();
            Application.ExitThread();
        }
    }

    void SendRecent() {
        if (web.CoreWebView2 == null) return;
        var entries = RecentFiles.List().Select(p => new { id = p, name = Path.GetFileName(p), title = p }).ToArray();
        Send(new { type = "recent", entries });
    }

    // ---- Opening

    // False when the file can't be read (the user is told, unless quiet); else the page is opening it. asNew: the file
    // is a template (or a document used as one) to start a new, untitled document from; the file itself stays as it is.
    // A template opened to edit comes to the page as a document too, and goes back to a template when saved (WriteDocument).
    // A new document from a template with fields to fill (host\Merge.cs) shows the template, fields and all: the user
    // fills them when ready (File > Mail Merge..., the Mailings tab); values given (a script's): filled with those.
    bool OpenFile(string path, bool quiet = false, bool asNew = false, Dictionary<string, string>? values = null) {
        byte[] bytes;
        string? resultName = null;
        var merged = false;
        try {
            bytes = File.ReadAllBytes(path);
            if (MergedFiles.Remove(path)) { merged = true; try { File.Delete(path); } catch (IOException) { } }
            ResultNames.Remove(path, out resultName);
        } catch (Exception ex) {
            Log($"open {path} failed: {ex.Message}");
            if (measureOut == "" && !quiet) MessageBox.Show(this, Lang.T("file.openFailed", path, ex.Message), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error);
            if (!asNew && ex is FileNotFoundException or DirectoryNotFoundException) { RecentFiles.Remove(path); Everywhere(w => w.SendRecent()); }
            return false;
        }
        // An older format (host\Import.cs): converted here, then opened as a new document named like the file.
        var imported = !asNew && Import.Handles(path);
        if (imported) {
            var started = clock.ElapsedMilliseconds;
            try {
                bytes = Import.ToDocx(bytes);
            } catch (Import.ImportException ex) {
                Log($"open {path}: not converted ({ex.Key} {ex.Detail})");
                if (measureOut == "" && !quiet) MessageBox.Show(this, Lang.T("file.openFailed", path, Lang.T(ex.Key, ex.Detail)), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
            Log($"open {Path.GetFileName(path)}: converted to .docx in {clock.ElapsedMilliseconds - started} ms");
        }
        if (asNew || Templates.IsTemplate(path)) bytes = Templates.ToDocument(bytes);
        if (asNew && values != null) bytes = Merge.Fill(bytes, values);
        Deliver(bytes);
        return true;

        void Deliver(byte[] bytes) {
            // (a converted file is not the document's file: the document has none until it is saved as .docx)
            current = asNew || imported ? "" : Path.GetFullPath(path);
            importedFrom = imported ? Path.GetFullPath(path) : "";
            newName = asNew ? resultName ?? "" : "";
            // (a merge's result is not from a template: its temp file's name means nothing)
            templateKey = asNew && !merged ? Path.GetFileNameWithoutExtension(path) : "";
            templatePath = templateKey != "" ? Path.GetFullPath(path) : "";
            fromFile = true;
            importNotice = imported;
            privacy = Privacy.Removes(bytes);
            newMacro =asNew && Path.GetExtension(path).ToLowerInvariant() is ".dotm" or ".docm";
            if (asNew) newRequested = true;    // (the page's "opened" then runs the NewDocument hook, as for a blank one)
            dirty = recovered = false;
            ClearRecovery();    // (the document before it went as the user chose)
            UpdateTitle();
            // (Recent keeps the old file itself: opening it from there converts it again)
            if (measureOut == "" && !asNew) { RecentFiles.Add(Path.GetFullPath(path)); Everywhere(w => w.SendRecent()); }
            Log($"open {Path.GetFileName(path)}{(asNew ? " as a new document" : "")} ({bytes.Length:N0} bytes) at {clock.ElapsedMilliseconds} ms");
            var b64 = Convert.ToBase64String(bytes);
            // (the engine starts on it now, while the page takes the bytes in; already started if picked in the Open dialog)
            EngineHost.BeginEarly(b64, "on its way to the page");
            Send(new { type = "open", name = asNew || imported ? DocName : Path.GetFileName(path), b64,
                showMarkup = asNew && resultName != null });
        }
    }

    // ---- Mail merge (host\Merge.cs, host\MergeDialog.cs)

    // Merged documents on their way to a window (File > Mail Merge...): a file in the temp folder that the window
    // opens as a new document, without asking again, and then deletes.
    static readonly HashSet<string> MergedFiles = new(StringComparer.OrdinalIgnoreCase);

    // The dialog: the document to open (the values typed or the row shown; all rows in one document), or null when
    // the user chose not to merge or the merge went to files (written: true; PDFs go on being written after).
    byte[]? AskMerge(byte[] bytes, List<MergeFieldInfo> fields, string name, out bool written) {
        written = false;
        asking = true;
        try {
            using var dlg = new MergeDialog(name, fields, Path.GetFileNameWithoutExtension(name));
            if (dlg.ShowDialog(this) != DialogResult.OK) { Log($"merge: {name} not merged"); return null; }
            switch (dlg.Output) {
                case MergeOutput.CurrentRow:
                    Log($"merge: {name}, {fields.Count} field(s) filled");
                    return Merge.Fill(bytes, dlg.Values);
                case MergeOutput.OneDocument: {
                    var clock = Stopwatch.StartNew();
                    // (a copy for each record: NEXT takes the next row into the same copy, SKIPIF leaves a record out)
                    var copies = Merge.MergeAll(bytes, dlg.Rows);
                    if (copies.Count == 0) { MessageBox.Show(this, Lang.T("mergeData.noRows"), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Information); return null; }
                    var sources = copies.Select(c => new Docxodus.Source(new Docxodus.WmlDocument($"row{c.Number}.docx", c.Bytes), true)).ToList();
                    var all = Docxodus.DocumentBuilder.BuildDocument(sources).DocumentByteArray;
                    Log($"merge: {name}, {dlg.Rows.Count} rows, {copies.Count} record(s) in one document ({all.Length:N0} bytes, {clock.ElapsedMilliseconds} ms)");
                    return all;
                }
                default: {
                    var pdf = dlg.Output == MergeOutput.PdfPerRow;
                    using var pick = new FolderBrowserDialog {
                        Description = Lang.T("mergeData.folderTitle"), UseDescriptionForTitle = true,
                        InitialDirectory = Settings.Get("Merge", "OutputFolder", Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)),
                    };
                    if (pick.ShowDialog(this) != DialogResult.OK) return null;
                    Settings.Set("Merge", "OutputFolder", pick.SelectedPath);
                    var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    var items = Merge.MergeAll(bytes, dlg.Rows).Select(c => (bytes: c.Bytes, path: MergedFileName(pick.SelectedPath, dlg.FilePattern, Path.GetFileNameWithoutExtension(name), c.First, c.Number, pdf ? ".pdf" : ".docx", names))).ToList();
                    written = true;
                    if (pdf) { _ = WriteMergedPdfsAsync(items, pick.SelectedPath); return null; }
                    foreach (var (merged, path) in items) File.WriteAllBytes(path, merged);
                    Log($"merge: {name}, {items.Count} file(s) written to {pick.SelectedPath}");
                    SendStatus(Lang.T("mergeData.written", items.Count, pick.SelectedPath));
                    OpenFolder(pick.SelectedPath);
                    return null;
                }
            }
        } catch (Exception ex) {
            Log("merge failed: " + ex);
            MessageBox.Show(this, Lang.T("merge.failed", ex.Message), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return null;
        } finally { asking = false; }
    }

    // A merged file's path: the pattern's {Field} as the row's value (names compared as MergeData.Key does), {#} the
    // row's number; the template's name and the number when there is no pattern. Characters a file name can't have
    // become _, and a name used already (in this merge or in the folder) gets " (2)", " (3)"...
    static string MergedFileName(string folder, string pattern, string template, IReadOnlyDictionary<string, string> values, int number, string ext, HashSet<string> used) {
        if (pattern == "") pattern = template + " {#}";
        var name = System.Text.RegularExpressions.Regex.Replace(pattern, @"\{([^{}]+)\}", m => {
            var key = m.Groups[1].Value.Trim();
            if (key == "#") return number.ToString();
            return values.FirstOrDefault(kv => MergeData.Key(kv.Key) == MergeData.Key(key)).Value ?? "";
        });
        name = string.Concat(name.Select(ch => Path.GetInvalidFileNameChars().Contains(ch) ? '_' : ch)).Trim().TrimEnd('.');
        if (name == "") name = $"{template} {number}";
        if (name.EndsWith(ext, StringComparison.OrdinalIgnoreCase)) name = name[..^ext.Length];
        var path = Path.Combine(folder, name + ext);
        for (var n = 2; used.Contains(path) || File.Exists(path); n++) path = Path.Combine(folder, $"{name} ({n}){ext}");
        used.Add(path);
        return path;
    }

    static void OpenFolder(string folder) {
        try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("explorer.exe", "\"" + folder + "\"") { UseShellExecute = true }); }
        catch (Exception ex) { Log("merge folder: " + ex.Message); }
    }

    // A PDF per row (WritePdfsAsync); this window's status bar counts.
    async Task WriteMergedPdfsAsync(List<(byte[] bytes, string path)> items, string folder) {
        var done = await WritePdfsAsync(items, (n, all) => SendStatus(Lang.T("mergeData.pdfProgress", n, all)));
        Log($"merge: {done} of {items.Count} PDF(s) written to {folder}");
        SendStatus(Lang.T("mergeData.written", done, folder));
        if (done < items.Count) MessageBox.Show(this, Lang.T("mergeData.pdfStopped", done, items.Count), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        if (done > 0) OpenFolder(folder);
    }

    /// PDFs of .docx files' bytes, each written to its path as File > Export to PDF writes one without markup (the pages
    /// as the page view shows them): a window of its own opens each document in turn and writes it, then closes (its
    /// hooks' Closing not run). progress: after each one, how many are done and of how many. How many were written: they
    /// stop at the first that can't be opened or written (the log says which). For a mail merge's PDFs, and extensions'.
    public async Task<int> WritePdfsAsync(IReadOnlyList<(byte[] bytes, string path)> items, Action<int, int>? progress = null) {
        if (items.Count == 0) return 0;
        var w = OpenWindow("", this);
        var done = 0;
        try {
            await w.firstDocument.Task;
            foreach (var (bytes, path) in items) {
                var temp = Path.Combine(Path.GetTempPath(), $"dAHKxodus-merge-{Guid.NewGuid():N}.docx");
                File.WriteAllBytes(temp, bytes);
                MergedFiles.Add(temp);
                if (!await w.WaitForDocument(() => w.OpenFile(temp, quiet: true, asNew: true))) { Log("pdf: could not open " + Path.GetFileName(path)); break; }
                if (!await w.ExportPdfAsync(Path.GetFullPath(path), quiet: true)) { Log("pdf: FAILED " + path); break; }
                done++;
                progress?.Invoke(done, items.Count);
            }
        } catch (Exception ex) {
            Log("pdfs failed: " + ex);
        } finally {
            if (!w.IsDisposed) { w.closeConfirmed = true; w.Close(); }
        }
        return done;
    }

    // File > Mail Merge...: this document's fields filled, as a new untitled document (this one stays as it is).
    async void MailMerge() {
        if (asking) return;
        var bytes = await SnapshotAsync();
        if (bytes == null) return;
        var fields = Merge.Scan(bytes);
        if (fields.Count == 0) {
            MessageBox.Show(this, Lang.T("merge.none"), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        var filled = AskMerge(bytes, fields, MergeName, out _);
        if (filled == null) return;
        OpenMerged(filled);
    }

    // The name the merge goes by (the dialog's title, merged files' default names): a new document's template's until
    // it is saved, else the document's. The key its data source, field matches and file-name pattern are kept under
    // ([Merge Sources] and the others) is that name without its extension.
    string MergeName => current == "" && templateKey != "" ? templateKey : DocName;
    string MergeKey => Path.GetFileNameWithoutExtension(MergeName);
    static readonly string[] MergeSections = ["Merge Sources", "Merge Skipped", "Merge Field Lists", "Merge Match", "Merge Patterns"];

    // A document from a template saved for the first time: it keeps the template's merge settings (Word keeps a
    // template's data source in the document), unless its new name has a data source or field list of its own.
    void KeepTemplateMergeSettings(string oldKey) {
        var key = MergeKey;
        if (oldKey == key || Settings.Get("Merge Sources", key, "") != "" || Settings.Get("Merge Field Lists", key, "") != "") return;
        if (MergeSections.All(section => Settings.Get(section, oldKey, "") == "")) return;
        foreach (var section in MergeSections) Settings.Set(section, key, Settings.Get(section, oldKey, ""));
        Log($"merge: {Path.GetFileName(current)} keeps the merge settings of template {oldKey}");
    }

    // Mailings > Select Recipients > Use an Existing List... (and the Merge Fields pane's Browse...): a data source for
    // this document (the merge dialog starts from it), its columns listed by the Merge Fields pane. It replaces a field
    // list.
    void SelectRecipients() {
        if (asking) return;
        var remembered = Settings.Get("Merge Sources", MergeKey, "").Split('|', 2)[0];
        string path;
        List<string> tables;
        asking = true;
        try {
            using var dlg = new OpenFileDialog { Filter = Lang.T("mergeData.filter", MergeData.Extensions), InitialDirectory = remembered != "" ? Path.GetDirectoryName(remembered) : "" };
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            path = dlg.FileName;
            try { tables = MergeData.Tables(path); }
            catch (Exception ex) { MessageBox.Show(this, Lang.T("mergeData.failed", path, ex.Message), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            var table = tables.Count == 1 ? tables[0] : MergeDialog.ChooseTable(this, Font, tables);
            if (table == null) return;
            MergeTable loaded;
            try { loaded = MergeData.Load(path, table); }
            catch (Exception ex) { MessageBox.Show(this, Lang.T("mergeData.failed", path, ex.Message), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            UseRecipients(path, table, loaded);
        } finally { asking = false; }
    }

    // Mailings > Select Recipients > an extension's source (host\Extensions.cs ExtensionMergeSource): as a file's.
    void SelectRecipientsFrom(string name) {
        var source = ExtensionMergeSources.FirstOrDefault(s => s.Name == name);
        if (asking || source == null) return;
        asking = true;
        try {
            var table = ChooseSourceTable(this, Font, source, this);
            if (table == null) return;
            MergeTable loaded;
            try { loaded = source.Load(this, table); }
            catch (Exception ex) { MessageBox.Show(this, Lang.T("mergeData.failed", source.Label, ex.Message), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            UseRecipients(MergeSourcePath(source), table, loaded);
        } finally { asking = false; }
    }

    // The data source chosen: remembered for this document, its columns to the Merge Fields pane.
    void UseRecipients(string path, string table, MergeTable loaded) {
        Settings.Set("Merge Sources", MergeKey, path + (table != "" ? "|" + table : ""));
        Settings.Set("Merge Skipped", MergeKey, "");
        Settings.Set("Merge Field Lists", MergeKey, "");
        Log($"merge: recipients {path} {table}, {loaded.Columns.Count} column(s), {loaded.Rows.Count} row(s)");
        Send(new { type = "mergeColumns", columns = loaded.Columns, source = SourceName(path, table), rows = PreviewRows(loaded) });
    }

    // The first rows of a data source, for Address Block's and Greeting Line's preview.
    // The rows the merge takes (the ones unticked in Edit Recipient List left out), for the previews and Preview Results.
    List<string[]> PreviewRows(MergeTable table) {
        var skipped = MergeDialog.LoadSkipped(MergeKey, table.Rows.Count);
        return table.Rows.Where((_, i) => !skipped.Contains(i)).Take(5000).ToList();
    }

    internal static string SourceName(string path, string table) => (MergeSourceOf(path)?.Label ?? Path.GetFileName(path)) + (table != "" ? " › " + table : "");

    // Mailings > Select Recipients > Use a Field List...: a list of field names (one a line, or a CSV of names) for the
    // Merge Fields pane, as MergeFielder reads one; no recipients. It replaces a data source.
    void SelectFieldList() {
        if (asking) return;
        asking = true;
        try {
            var remembered = Settings.Get("Merge Field Lists", MergeKey, "");
            using var dlg = new OpenFileDialog { Filter = Lang.T("mergeData.fieldListFilter"), InitialDirectory = remembered != "" ? Path.GetDirectoryName(remembered) : "" };
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            List<string> names;
            try { names = MergeData.FieldList(dlg.FileName); }
            catch (Exception ex) { MessageBox.Show(this, Lang.T("mergeData.failed", dlg.FileName, ex.Message), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            Settings.Set("Merge Field Lists", MergeKey, dlg.FileName);
            Settings.Set("Merge Sources", MergeKey, "");
            Settings.Set("Merge Skipped", MergeKey, "");
            Log($"merge: field list {dlg.FileName}, {names.Count} name(s)");
            Send(new { type = "mergeColumns", columns = names, source = Lang.T("mergeData.fieldListName", Path.GetFileName(dlg.FileName)) });
        } finally { asking = false; }
    }

    // Mailings > Select Recipients > Edit Recipient List...: the data source's rows, ticked or not; the merge leaves out
    // the unticked ones.
    void EditRecipientList() {
        if (asking) return;
        var parts = Settings.Get("Merge Sources", MergeKey, "").Split('|', 2);
        if (!MergeSourceThere(parts[0])) return;
        asking = true;
        try {
            MergeTable data;
            try { data = LoadMergeSource(parts[0], parts.Length > 1 ? parts[1] : ""); }
            catch (Exception ex) { MessageBox.Show(this, Lang.T("mergeData.failed", SourceName(parts[0], ""), ex.Message), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            var skipped = MergeDialog.LoadSkipped(MergeKey, data.Rows.Count);
            if (!MergeDialog.EditRows(this, Font, data, skipped, 0, out _)) return;
            MergeDialog.SaveSkipped(MergeKey, skipped, data.Rows.Count);
            Log($"merge: {data.Rows.Count - skipped.Count} of {data.Rows.Count} recipient(s) included");
            SendMergeColumns();
        } finally { asking = false; }
    }

    // Mailings > Select Recipients > Clear Recipients (and the Merge Fields pane's Clear): this document has no data
    // source or field list any more.
    void ClearRecipients() {
        foreach (var section in new[] { "Merge Sources", "Merge Skipped", "Merge Field Lists" }) Settings.Set(section, MergeKey, "");
        Log("merge: recipients cleared");
        SendMergeColumns();
    }

    // The columns of this document's remembered data source (or the names of its field list, or an extension's data for a
    // document with neither: ExtensionMergeSource.Fallback), for the Merge Fields pane; none: an empty list.
    async void SendMergeColumns() {
        var remembered = Settings.Get("Merge Sources", MergeKey, "");
        var parts = remembered.Split('|', 2);
        var list = Settings.Get("Merge Field Lists", MergeKey, "");
        List<string> columns = new();
        List<string[]> rows = new();
        var source = "";
        try {
            if (remembered != "" && MergeSourceThere(parts[0])) {
                var table = parts.Length > 1 ? parts[1] : "";
                var loaded = IsExtensionSource(parts[0]) ? LoadMergeSource(parts[0], table) : await Task.Run(() => MergeData.Load(parts[0], table));
                columns = loaded.Columns;
                rows = PreviewRows(loaded);
                source = SourceName(parts[0], table);
            } else if (list != "" && File.Exists(list)) {
                columns = await Task.Run(() => MergeData.FieldList(list));
                source = Lang.T("mergeData.fieldListName", Path.GetFileName(list));
            } else if (remembered == "" && list == "" && FallbackMergeData() is var (fallback, name)) {
                columns = fallback.Columns;
                rows = fallback.Rows.Take(5000).ToList();
                source = name;
            }
        } catch (Exception ex) { Log($"merge data {remembered}{list}: {ex.Message}"); }
        if (!web.IsDisposed) Send(new { type = "mergeColumns", columns, source, rows });
    }

    // A merged document in a new window (or this one, if it holds only an untouched new document).
    void OpenMerged(byte[] filled) {
        var temp = Path.Combine(Path.GetTempPath(), $"dAHKxodus-merge-{Guid.NewGuid():N}.docx");
        File.WriteAllBytes(temp, filled);
        MergedFiles.Add(temp);
        NewFromTemplate(temp);
    }

    // ---- Extensions (host\Extensions.cs; dax_extensions.cs sets them up: an extension, e.g. dAHKxodus Pro)

    // The commands extensions added (AddCommand), for every window, in the order added.
    static readonly List<ExtensionCommand> ExtensionCommands = new();
    // Script calls the program answers that HostCommands doesn't list: no extension command may take their names.
    static readonly HashSet<string> ReservedScriptNames = new(StringComparer.OrdinalIgnoreCase) { "subscribe", "unsubscribe", "commands", "measureDone" };
    // The editor's command names (window.dax.commands()), read once: an extension command doesn't take one of them.
    static HashSet<string>? editorCommandNames;

    /// Adds a command (host\Extensions.cs), or replaces the one with its name; the windows already open show it at once.
    /// Call it from DaxExtensions.Started: each window calls that, and adding the same command again changes nothing.
    public static void AddCommand(ExtensionCommand command) {
        if (!System.Text.RegularExpressions.Regex.IsMatch(command.Name, "^[a-z][A-Za-z0-9]*$"))
            throw new ArgumentException($"an extension command's name is a word in lowerCamel (myCommand), not \"{command.Name}\"");
        if (HostCommands.Any(c => c.name.Equals(command.Name, StringComparison.OrdinalIgnoreCase)) || ReservedScriptNames.Contains(command.Name))
            throw new ArgumentException($"\"{command.Name}\" is one of dAHKxodus's own commands");
        var i = ExtensionCommands.FindIndex(c => c.Name.Equals(command.Name, StringComparison.OrdinalIgnoreCase));
        if (i >= 0) ExtensionCommands[i] = command; else ExtensionCommands.Add(command);
        Everywhere(w => w.SendExtensionCommands());
    }

    /// Starts a macro (an .ahk file), as the Macros tab does: its own AutoHotkey process, its Doc calls going to this
    /// window. Waits for dAHKxodus.ahk if it isn't ready yet (at most 20 s). Returns the process's id, or null when it
    /// could not be started (logged). For a macro an extension starts itself, such as one that stays running.
    public async Task<int?> StartMacroAsync(string path) {
        for (var i = 0; i < 100 && Ahk == IntPtr.Zero; i++) await Task.Delay(200);
        if (!File.Exists(path)) { Log("macro not started: no " + path); return null; }
        var (ok, answer) = await AhkAsync(RunMacroTag, path);
        if (ok && int.TryParse(answer, out var pid)) { Log($"macro started: {Path.GetFileName(path)} (process {pid})"); return pid; }
        Log($"macro not started: {Path.GetFileName(path)}: {answer}");
        return null;
    }

    /// The AutoHotkey that runs dAHKxodus.ahk and the macros (its A_AhkPath), or null when it hasn't answered.
    public async Task<string?> AhkPathAsync() {
        for (var i = 0; i < 100 && Ahk == IntPtr.Zero; i++) await Task.Delay(200);
        var (ok, answer) = await AhkAsync(CallTag, "AhkPath\t");
        return ok && File.Exists(answer) ? answer : null;
    }

    // The page draws them: in the File menu, and as buttons in groups of their own on their tabs.
    void SendExtensionCommands() => Send(new { type = "extensionCommands", commands = ExtensionCommands.Select(c => new {
        name = c.Name, label = c.Label, tip = c.Tip, fileMenu = c.FileMenu, tab = c.Tab, group = c.Group, keys = c.Keys }).ToArray() });

    // ---- Extensions' mail merge data sources (host\Extensions.cs ExtensionMergeSource)

    static bool measureFallback;    // (the measure run's source: its fallback on)
    static bool measureSavedHeard;    // (the measure run listens to DocumentSaved: what the last save said)
    static string measureSaved = "";
    // The sources extensions added (AddMergeSource), in the order added.
    static readonly List<ExtensionMergeSource> ExtensionMergeSources = new();
    internal static IReadOnlyList<ExtensionMergeSource> MergeSources => ExtensionMergeSources;
    // How [Merge Sources] names an extension's source: no file path starts so (a colon only after a drive letter).
    const string ExtensionSourcePrefix = "extension:";

    /// Adds a mail merge data source (host\Extensions.cs), or replaces the one with its name; the windows already open
    /// offer it at once. Call it from DaxExtensions.Started, as AddCommand.
    public static void AddMergeSource(ExtensionMergeSource source) {
        if (!System.Text.RegularExpressions.Regex.IsMatch(source.Name, "^[a-z][A-Za-z0-9]*$"))
            throw new ArgumentException($"a merge source's name is a word in lowerCamel (mySource), not \"{source.Name}\"");
        var i = ExtensionMergeSources.FindIndex(s => s.Name == source.Name);
        if (i >= 0) ExtensionMergeSources[i] = source; else ExtensionMergeSources.Add(source);
        Everywhere(w => { w.SendMergeSources(); w.SendMergeColumns(); });
    }

    /// Adds a converter for older formats (host\Extensions.cs), tried before dAHKxodus's own (host\Import.cs), or
    /// replaces the one with its name. Call it from DaxExtensions.Started, as AddCommand.
    public static void AddImporter(ExtensionImporter importer) {
        if (!System.Text.RegularExpressions.Regex.IsMatch(importer.Name, "^[a-z][A-Za-z0-9]*$"))
            throw new ArgumentException($"an importer's name is a word in lowerCamel (myImporter), not \"{importer.Name}\"");
        Import.AddImporter(importer);
    }

    /// An extension's sources answer otherwise now (their tables, rows or fallback): the Merge Fields pane of every
    /// window reads its data again.
    public static void MergeSourcesChanged() => Everywhere(w => w.SendMergeColumns());

    // The page lists them under Mailings > Select Recipients.
    void SendMergeSources() => Send(new { type = "mergeSources", sources = ExtensionMergeSources.Select(s => new { name = s.Name, label = s.Label, tip = s.Tip }).ToArray() });

    internal static string MergeSourcePath(ExtensionMergeSource source) => ExtensionSourcePrefix + source.Name;
    static bool IsExtensionSource(string path) => path.StartsWith(ExtensionSourcePrefix, StringComparison.Ordinal);
    /// The extension's source a remembered path names; null: a file, or an extension no longer there.
    internal static ExtensionMergeSource? MergeSourceOf(string path) =>
        IsExtensionSource(path) ? ExtensionMergeSources.FirstOrDefault(s => s.Name == path[ExtensionSourcePrefix.Length..]) : null;
    /// Whether a remembered source can be read: its file is there, or its extension.
    internal static bool MergeSourceThere(string path) => IsExtensionSource(path) ? MergeSourceOf(path) != null : path != "" && File.Exists(path);
    /// A remembered source's rows: its file's, or its extension's (on this thread: the UI's).
    internal MergeTable LoadMergeSource(string path, string table) => IsExtensionSource(path)
        ? (MergeSourceOf(path) ?? throw new InvalidOperationException($"no extension offers {path}")).Load(this, table)
        : MergeData.Load(path, table);

    /// A source's table to use: its only one, else the one chosen (null: none, or cancelled; told why).
    internal static string? ChooseSourceTable(IWin32Window owner, System.Drawing.Font font, ExtensionMergeSource source, MainForm window) {
        List<string> tables;
        try { tables = source.Tables(window); }
        catch (Exception ex) { MessageBox.Show(owner, Lang.T("mergeData.failed", source.Label, ex.Message), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error); return null; }
        if (tables.Count == 0) { MessageBox.Show(owner, Lang.T("mergeData.noTables", source.Label), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Information); return null; }
        return tables.Count == 1 ? tables[0] : MergeDialog.ChooseTable(owner, font, tables);
    }

    /// The data a document with no source or field list of its own takes (the first extension's fallback that has one)
    /// and its name; null: none.
    internal (MergeTable table, string name)? FallbackMergeData() {
        foreach (var source in ExtensionMergeSources) {
            if (source.Fallback == null) continue;
            try {
                if (source.Fallback(this) is { } table) return (table, table.Name != "" ? table.Name : source.Label);
            } catch (Exception ex) { Log($"merge source {source.Name}: {ex.Message}"); }
        }
        return null;
    }

    static ExtensionCommand? FindExtensionCommand(string name) =>
        ExtensionCommands.FirstOrDefault(c => c.Name.Equals(name, StringComparison.OrdinalIgnoreCase));

    async Task<HashSet<string>> EditorCommandNamesAsync() => editorCommandNames ??=
        ((await PageCallAsync("window.dax.commands()") as JsonArray) ?? new JsonArray())
            .Select(c => c?["name"]?.ToString() ?? "").ToHashSet(StringComparer.OrdinalIgnoreCase);

    // A command chosen (the File menu, its button, the palette) or called by a script: it runs on this window, unless a
    // dialog is up. False when there is no such command, a dialog is up, or it failed (logged and shown).
    async Task<bool> RunExtensionCommandAsync(string name) {
        var command = FindExtensionCommand(name);
        if (command == null) { Log("extension: no command " + name); return false; }
        if (asking) return false;
        Log("extension: " + command.Name);
        try {
            await command.Run(this);
            return true;
        } catch (Exception ex) {
            Log($"extension: {command.Name} failed: {ex}");
            if (measureOut == "") MessageBox.Show(this, Lang.T("extension.failed", command.Label, ex.Message), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return false;
        }
    }

    // What an extension's command can do with its window.

    /// The document as Save would write it (a .docx), without saving; null when the page couldn't give it.
    public Task<byte[]?> DocumentBytesAsync() => SnapshotAsync();
    /// The document's name, as the title bar has it.
    public string DocumentName => DocName;
    /// The document's file; "" until it is saved.
    public string DocumentPath => current;
    /// The template an untitled document was started from (its file name without the extension); "" for any other.
    public string DocumentTemplate => current == "" ? templateKey : "";
    /// That template's file (its full path; e.g. for files a template names by a path relative to its folder); "" for any
    /// other document.
    public string DocumentTemplatePath => current == "" ? templatePath : "";
    /// A number for the document in this window now: another one each time another document comes into it (opened, a
    /// new one, a mail merge's result, the blank one Close Document leaves). Saving keeps it, Save As too. An extension
    /// that remembers something of a window's document can tell by it, later, whether that document is still the one.
    public int DocumentNumber => documentNumber;
    int documentNumber;
    /// A window's document was saved (Save, Save As, a script's Doc.Save): the window, the file written, and the file
    /// it had before ("" for a new document; another file after Save As). Raised on the window's UI thread once the file
    /// is written; what a handler throws is logged, and the save stays done.
    public static event Action<MainForm, string, string>? DocumentSaved;
    /// A new untitled document from a .docx's bytes: in a new window, or in this one if it holds only an untouched new
    /// document (as a mail merge's result).
    public void OpenNewDocument(byte[] bytes) => OpenMerged(bytes);
    /// As OpenNewDocument, waiting until the document is in the editor: the window it is in (this one or a new one),
    /// whose DocumentNumber is the new document's; null when it could not be opened.
    public async Task<MainForm?> OpenNewDocumentAsync(byte[] bytes) {
        var temp = Path.Combine(Path.GetTempPath(), $"dAHKxodus-merge-{Guid.NewGuid():N}.docx");
        File.WriteAllBytes(temp, bytes);
        MergedFiles.Add(temp);
        if (Untouched) {
            var started = false;
            var ok = await WaitForDocument(() => started = OpenFile(temp, asNew: true));
            if (!started) StartBlank();    // (as New from Template: it couldn't even start)
            return ok ? this : null;
        }
        var window = OpenWindow("", this, template: temp);
        var ready = await Task.WhenAny(window.firstDocument.Task, Task.Delay(180_000));
        return ready == window.firstDocument.Task && window.firstDocument.Task.Result && !window.IsDisposed ? window : null;
    }
    /// Opens a file as File > Open does: the window that has it already comes to the front; else it opens here if this
    /// window holds only an untouched new document, and in a new window if not.
    public void OpenDocument(string path) => OpenPath(path, editTemplate: true);
    /// This window's document replaced by a new untitled one from a .docx's bytes, as a script's Doc.Merge does (the
    /// script goes on with it): the user is asked first to save unsaved changes, as New asks. True once it is in the
    /// editor; false when the user kept the document.
    public async Task<bool> ReplaceDocumentAsync(byte[] bytes) {
        if (!await CanDiscard(hooks: false)) return false;
        var temp = Path.Combine(Path.GetTempPath(), $"dAHKxodus-merge-{Guid.NewGuid():N}.docx");
        File.WriteAllBytes(temp, bytes);
        MergedFiles.Add(temp);
        return await WaitForDocument(() => OpenFile(temp, quiet: true, asNew: true));
    }
    /// A line on the status bar.
    public void ShowStatus(string text) => SendStatus(text);
    /// A dialog of the extension's own: show opens it with this window as its owner. Meanwhile, as for dAHKxodus's own
    /// dialogs, nothing else asks (another dialog, a script's call waits or is refused).
    public T Ask<T>(Func<IWin32Window, T> show) {
        var was = asking;
        asking = true;
        try { return show(this); } finally { asking = was; }
    }
    /// Runs one of the editor's commands (window.dax.commands(): insertText, selectedText, tableInfo ...) on this
    /// window's document, as a script's Doc call does, and answers its value (null for none). Throws ExtensionCallError
    /// with the editor's code ("refused", "bad_arguments" ...) when the editor refuses it. For a window of the extension's
    /// own that works on the document while it stays open (a modeless one; a dialog shown with Ask can call it too).
    public async Task<JsonNode?> EditorAsync(string command, JsonObject? args = null) {
        var answer = await PageAwaitAsync($"window.dax.exec({JsonSerializer.Serialize(command)}, {(args ?? new JsonObject()).ToJsonString()})") as JsonObject
            ?? throw new ExtensionCallError("error", $"{command}: the editor did not answer");
        if (answer["error"] is JsonNode error)
            throw new ExtensionCallError(answer["code"]?.GetValue<string>() ?? "error", error.GetValue<string>());
        return answer["result"]?.DeepClone();
    }
    /// Calls one of the editor's methods by name on this window's document (DocxEditor in the docxodus package: what its
    /// commands don't offer), with its arguments in order, and answers its value (null for none). Throws
    /// ExtensionCallError ("bad_arguments" for a method the editor doesn't have, "error" for one that threw). As
    /// EditorAsync, for a window of the extension's own too.
    public async Task<JsonNode?> EditorCallAsync(string method, JsonArray? args = null) {
        var answer = await PageAwaitAsync($"window.dax.call({JsonSerializer.Serialize(method)}, {(args ?? new JsonArray()).ToJsonString()})") as JsonObject
            ?? throw new ExtensionCallError("error", $"{method}: the editor did not answer");
        if (answer["error"] is JsonNode error)
            throw new ExtensionCallError(answer["code"]?.GetValue<string>() ?? "error", error.GetValue<string>());
        return answer["result"]?.DeepClone();
    }
    /// Brings this window forward with the document focused (the caret where it was): after a window of the
    /// extension's own put something in.
    public void FocusDocument() {
        if (WindowState == FormWindowState.Minimized) WindowState = FormWindowState.Normal;
        Activate();
        web.Focus();
    }

    // ---- Review > Compare (host\Compare.cs, host\CompareDialog.cs)

    // Comparison results on their way to a window: the temp file (in MergedFiles too) and the name the new document has.
    static readonly Dictionary<string, string> ResultNames = new(StringComparer.OrdinalIgnoreCase);
    static int compareCount;

    // Review > Compare...: two versions compared, the differences as tracked changes in a new document ("Compare
    // Result 1"), in a new window, as in Word; the documents compared stay as they are (CompareAndOpenAsync). A notice
    // on the status bar says how many changes of each kind; none: the user is told, and no window opens.
    async void CompareDocuments() {
        if (asking) return;
        string originalPath, revisedPath, author;
        CompareOptions options;
        asking = true;
        try {
            using var dlg = new CompareDialog(DocName, current, Changed, UserIdentity.Read().Name);
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            (originalPath, revisedPath, author, options) = (dlg.Original, dlg.Revised, dlg.Author, dlg.Options);
        } finally { asking = false; }
        CompareCounts counts;
        try {
            (counts, _) = await CompareAndOpenAsync(originalPath, revisedPath, author, options);
        } catch (Exception ex) {
            var why = ex is Import.ImportException ie ? Lang.T(ie.Key, ie.Detail) : ex.Message;
            Log("compare failed: " + ex);
            SendStatus("");
            MessageBox.Show(this, Lang.T("compare.failed", why), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }
        if (counts.Total == 0)
            MessageBox.Show(this, Lang.T("compare.none", CompareName(originalPath), CompareName(revisedPath)), Lang.T("compare.title"), MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    string CompareName(string path) => path == "" ? DocName : Path.GetFileName(path);

    // The comparison (Review > Compare's and Doc.Compare's): original against revised ("" = this document, as the
    // editor has it now), the result opened in a new window, a notice in this window and the result's with the counts.
    // No differences: no window (null). Throws what reading or comparing throws.
    async Task<(CompareCounts Counts, MainForm? Window)> CompareAndOpenAsync(string originalPath, string revisedPath, string author, CompareOptions options) {
        var original = await CompareInput(originalPath) ?? throw new InvalidOperationException(Lang.T("compare.noSnapshot"));
        var revised = await CompareInput(revisedPath) ?? throw new InvalidOperationException(Lang.T("compare.noSnapshot"));
        SendStatus(Lang.T("compare.working", CompareName(originalPath), CompareName(revisedPath)));
        var clock = Stopwatch.StartNew();
        var (result, counts) = await Task.Run(() => Compare.Run(original, revised, author, options));
        Log($"compare: {CompareName(originalPath)} ({original.Length:N0} bytes) with {CompareName(revisedPath)} ({revised.Length:N0} bytes) by \"{author}\" ({options}) in {clock.ElapsedMilliseconds} ms, {result.Length:N0} bytes, {counts}");
        SendStatus("");
        if (counts.Total == 0) return (counts, null);
        var name = Lang.T("compare.resultName", ++compareCount);
        var done = Lang.T("compare.done", CompareName(originalPath), CompareName(revisedPath), CountsText(counts), name);
        // (a notice on the status bar, by the word count: the title bar's status line gives way to the editor's own;
        // the result's once its document is in, which ends the loading screen's)
        Send(new { type = "notice", text = done });
        var window = OpenResult(result, name);
        if (await window.firstDocument.Task && !window.IsDisposed) window.Send(new { type = "notice", text = done });
        return (counts, window);
    }

    // A document to compare: "" this one, as the editor has it; a file open in another window, as that window has it;
    // any other file read (converted if older: host\Compare.cs), this window's own file included: "This document"
    // against its own file compares the unsaved changes with the version saved. Null when a window does not answer.
    async Task<byte[]?> CompareInput(string path) {
        if (path == "") return await SnapshotAsync();
        var open = Windows.FirstOrDefault(w => w != this && !w.IsDisposed && string.Equals(w.current, path, StringComparison.OrdinalIgnoreCase));
        if (open != null) return await open.SnapshotAsync();
        return await Task.Run(() => Compare.Read(path));
    }

    // "3 insertions, 1 deletion, 2 formatting changes": the kinds found, in the user's language.
    static string CountsText(CompareCounts c) => string.Join(", ", new[] {
        (c.Insertions, "compare.insertion", "compare.insertions"), (c.Deletions, "compare.deletion", "compare.deletions"),
        (c.Moves, "compare.move", "compare.moves_"), (c.Formatting, "compare.format", "compare.formats"),
    }.Where(k => k.Item1 > 0).Select(k => Lang.T(k.Item1 == 1 ? k.Item2 : k.Item3, k.Item1)));

    // A comparison's result as a new document named name, in a new window.
    MainForm OpenResult(byte[] bytes, string name) {
        var temp = Path.Combine(Path.GetTempPath(), $"dAHKxodus-compare-{Guid.NewGuid():N}.docx");
        File.WriteAllBytes(temp, bytes);
        MergedFiles.Add(temp);
        ResultNames[temp] = name;
        return OpenWindow("", this, template: temp);
    }

    // New (Ctrl+N, File > New): a new window, as in Word, unless this one holds only an untouched new document. It
    // starts from the template in Settings ("New documents start from"), if one is set and still there.
    void NewDocument() {
        if (Templates.Default is { } template) NewFromTemplate(template);
        else if (Untouched) StartBlank();
        else OpenWindow("", this);
    }

    // File > New from Template..., a template opened from Explorer or dropped, New with a template in Settings: a new
    // untitled document from it, here if this window holds only an untouched new document, else in a new window.
    void NewFromTemplate(string path) {
        if (Untouched) { if (!OpenFile(path, asNew: true)) StartBlank(); }
        else OpenWindow("", this, template: path);
    }

    void ChooseTemplate() {
        if (asking) return;
        string? chosen;
        asking = true;
        try {
            using var dlg = new TemplateDialog();
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            chosen = dlg.Chosen;
        } finally { asking = false; }
        if (chosen != null) NewFromTemplate(chosen);
    }

    // File > Close Document (Ctrl+W, Word's Close): the document goes, the window stays, with a new blank document in
    // it. As closing the window: the Closing hook first, then a changed document is offered for saving (Cancel keeps
    // it). True when it went. A window with only an untouched new document has nothing to close.
    async Task<bool> CloseDocumentAsync() {
        if (closingHook || asking || !pageReady) return false;
        if (Untouched) return true;
        closingHook = true;
        try { await RunHookAsync(HookEvent.Closing, current); } finally { closingHook = false; }
        if (!await CanDiscard()) return false;
        Log("document closed: " + (current != "" ? Path.GetFileName(current) : DocName));
        StartBlank(newDocumentHook: false);
        return true;
    }

    // A blank document to the page: in the font and size Settings gives new documents, when it gives one (the engine's
    // blank so changed); a measure run's always the engine's own.
    void SendBlank() =>
        Send(measureOut == "" && Templates.Blank() is { } bytes ? new { type = "blank", name = Untitled, b64 = Convert.ToBase64String(bytes) } : (object)new { type = "blank", name = Untitled });

    void StartBlank(bool newDocumentHook = true) {
        newRequested = newDocumentHook;    // (the page's blankOpened then runs the NewDocument hook)
        current = importedFrom = newName = templateKey = templatePath = ""; fromFile = false;
        newMacro = false;
        dirty = recovered = false;
        ClearRecovery();
        UpdateTitle();
        SendBlank();
    }

    /// <summary>A link the user Ctrl+clicked, as Word follows one: an absolute http, https or mailto address goes to the
    /// program Windows has for it. Anything else (a file, a script, a relative address) is not run, only logged: the page
    /// checks the same, and a document's link must never start a program.</summary>
    static void OpenLink(string url) {
        if (!Uri.TryCreate(url, UriKind.Absolute, out var uri)
            || (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps && uri.Scheme != Uri.UriSchemeMailto)) {
            Log("link not followed (only web and mail addresses are): " + url);
            return;
        }
        try { Process.Start(new ProcessStartInfo(uri.AbsoluteUri) { UseShellExecute = true }); }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or InvalidOperationException) {
            Log("link: " + ex.Message);
        }
    }

    void OpenWithDialog() {
        if (asking) return;
        string? path;
        asking = true;
        try {
            // (a file selected starts opening in the engine before Open is pressed: EngineHost.BeginEarly)
            path = OpenDialog.Show(this, Lang.T("file.filterOpen"), current != "" ? Path.GetDirectoryName(current) ?? "" : "", selected => {
                if (!Windows.Any(w => string.Equals(w.current, selected, StringComparison.OrdinalIgnoreCase))) EngineHost.BeginEarlyFile(selected);
            });
        } finally { asking = false; }
        if (path == null) { EngineHost.DropEarly(); return; }
        OpenPath(path, editTemplate: true);
    }

    // Open (the dialog, Recent, a file dropped or handed over): the window that has it already comes to the front;
    // else it opens here if this window holds only an untouched new document, and in a new window if not. A template
    // (.dotx, .dotm) starts a new document, as a double-click on one does in Word, unless it is opened to be edited
    // (editTemplate: File > Open, Recent).
    void OpenPath(string path, bool editTemplate = false) {
        var full = Path.GetFullPath(path);
        if (Templates.IsTemplate(full) && !editTemplate) { NewFromTemplate(full); return; }
        var open = Windows.FirstOrDefault(w => string.Equals(w.current, full, StringComparison.OrdinalIgnoreCase)
            || string.Equals(w.importedFrom, full, StringComparison.OrdinalIgnoreCase));
        // (already open: that window, saying so; in this one nothing else would show that the Open was taken)
        if (open != null) { open.BringForward(); open.Send(new { type = "notice", text = Lang.T("file.alreadyOpen", Path.GetFileName(full)) }); return; }
        if (Untouched) OpenFile(full);
        else OpenWindow(full, this, editTemplate: true);
    }

    // Only a new document nobody has typed in yet: New and Open use this window instead of opening another. (A converted
    // .doc/.rtf/.odt and a Compare result have no file either, but they are documents: Close Document closes them.)
    bool Untouched => current == "" && importedFrom == "" && newName == "" && !fromFile && !Changed && !asking && pageReady && recovering == null;

    // ---- Several windows

    /// A new window with the file (or a new document: "", from a template if one is given), cascaded from the one it
    /// came from. editTemplate: a template file is opened to be edited, not to start a new document from.
    static MainForm OpenWindow(string file, MainForm? from, string template = "", bool editTemplate = false) {
        var window = new MainForm(Ahk, from?.dir ?? AppFolders.ProgramFolder, file, "", from) { startTemplate = template, editTemplate = editTemplate };
        window.Show();
        Log($"new window ({Windows.Count} open): " + (file != "" ? Path.GetFileName(file) : template != "" ? $"(a new document from {Path.GetFileName(template)})" : "(a new document)"));
        return window;
    }

    void BringForward() {
        if (WindowState == FormWindowState.Minimized) WindowState = FormWindowState.Normal;
        Activate();
    }

    /// Calls f for each open window whose page is ready (what the user changed applies to all of them).
    static void Everywhere(Action<MainForm> f) {
        foreach (var w in Windows.ToList())
            if (w.pageReady && !w.IsDisposed) f(w);
    }

    /// A window's place a step down and to the right of bounds, back at the top left of the working area once it would
    /// run off it. (AhkWord's.)
    static System.Drawing.Rectangle Cascaded(System.Drawing.Rectangle bounds, System.Drawing.Rectangle area, int step) {
        var moved = new System.Drawing.Rectangle(bounds.X + step, bounds.Y + step, bounds.Width, bounds.Height);
        if (moved.Right > area.Right || moved.Bottom > area.Bottom) moved.Location = new System.Drawing.Point(area.Left + step, area.Top + step);
        return moved;
    }

    // A second start of dAHKxodus (a .docx double-clicked, the Start menu) hands its file to the one running from the
    // same folder, which opens it in a window here. True when a running dAHKxodus took it.
    delegate bool EnumWindowsProc(IntPtr hwnd, IntPtr lParam);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumWindowsProc callback, IntPtr lParam);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr hwnd);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowTextW(IntPtr hwnd, System.Text.StringBuilder text, int max);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint processId);
    [DllImport("user32.dll")] static extern bool AllowSetForegroundWindow(uint processId);

    public static bool HandOff(string folder, string file) {
        var candidates = new List<(IntPtr hwnd, uint pid)>();
        var self = (uint)Environment.ProcessId;
        EnumWindows((hwnd, _) => {
            if (!IsWindowVisible(hwnd)) return true;
            var title = new System.Text.StringBuilder(512);
            GetWindowTextW(hwnd, title, title.Capacity);
            if (!title.ToString().EndsWith(" - dAHKxodus", StringComparison.Ordinal)) return true;
            GetWindowThreadProcessId(hwnd, out var pid);
            if (pid != self) candidates.Add((hwnd, pid));
            return true;
        }, IntPtr.Zero);
        foreach (var (hwnd, pid) in candidates) {
            AllowSetForegroundWindow(pid);    // (so the window it opens can come to the front)
            if (SendCopyData(hwnd, HandOffTag, Path.GetFullPath(folder) + "\t" + file, 10000, IntPtr.Zero)) return true;
        }
        return false;
    }

    // A file handed over by a second start: here, if it came from the same folder (another copy of dAHKxodus, such as
    // a portable one, keeps its own).
    bool TakeHandOff(string text) {
        var parts = text.Split('\t', 2);
        if (parts.Length != 2 || !string.Equals(Path.GetFullPath(parts[0]).TrimEnd('\\'), Path.GetFullPath(dir).TrimEnd('\\'), StringComparison.OrdinalIgnoreCase))
            return false;
        var file = parts[1];
        Log("handed over: " + (file == "" ? "(a new document)" : Path.GetFileName(file)));
        BeginInvoke(() => {
            if (file == "") OpenWindow("", this).BringForward();
            else OpenPath(file);
        });
        return true;
    }

    // ---- Saving

    // Asks the page for the document's bytes (it answers "saved" with the id); true once they are written. A target
    // (a script's Doc.Save(path)) is written without asking where. The BeforeSave hook runs first, and is waited for
    // (not for a script's save: the script that saves is the one to change the document first, and the hook's own Doc
    // calls would wait for that script's call to end).
    async Task<bool> SaveAsync(bool saveAs, string? target = null, bool hooks = true) {
        if (hooks) await RunHookAsync(HookEvent.BeforeSave, current);
        var id = ++nextSave;
        var done = new TaskCompletionSource<bool>();
        pendingSaves[id] = (saveAs, target, done);
        Send(new { type = "save", id });
        return await done.Task;
    }

    // The page's bytes for Save (Ctrl+S, the ribbon's Save), or for a save the host asked for (id).
    void OnSaved(byte[] bytes, int id) {
        var saveAs = false;
        string? target = null;
        TaskCompletionSource<bool>? done = null;
        if (id != 0 && pendingSaves.Remove(id, out var pending)) (saveAs, target, done) = pending;
        var ok = WriteDocument(bytes, saveAs, target);
        done?.TrySetResult(ok);
    }

    bool WriteDocument(byte[] bytes, bool saveAs, string? target = null) {
        var path = current;
        var before = current;
        // A measure run never writes over the document it opened, nor asks where: its saves go beside its copy.
        if (target != null) path = target;
        else if (measureOut != "") path = Path.ChangeExtension(measureOut, ".host.docx");
        else if (saveAs || path == "") {
            // Save as Template: the template types only, in the templates folder, the macros kept as they are.
            var asTemplate = templateSave;
            templateSave = false;
            var macros = DocName.EndsWith(".docm", StringComparison.OrdinalIgnoreCase) || DocName.EndsWith(".dotm", StringComparison.OrdinalIgnoreCase);
            asking = true;
            try {
                using var dlg = new SaveFileDialog {
                    Filter = Lang.T(asTemplate ? "file.filterTemplate" : "file.filterSave"), OverwritePrompt = true, AddExtension = true,
                    FileName = asTemplate ? Path.GetFileNameWithoutExtension(DocName) : DocName,
                    FilterIndex = asTemplate ? (macros ? 2 : 1)
                        : Path.GetExtension(DocName).ToLowerInvariant() switch { ".docm" => 2, ".dotx" => 3, ".dotm" => 4, _ => 1 },
                    InitialDirectory = asTemplate ? Templates.Folder : current != "" ? Path.GetDirectoryName(current)
                        : importedFrom != "" ? Path.GetDirectoryName(importedFrom) : "",
                };
                if (asTemplate) Directory.CreateDirectory(Templates.Folder);
                if (dlg.ShowDialog(this) != DialogResult.OK) return false;
                path = dlg.FileName;
            } finally { asking = false; }
        }
        // (a template under .dotx/.dotm, a document under any other name: the page's bytes are always a document's)
        bytes = Templates.ForPath(bytes, path);
        // (the saved bytes, not the open file, decide: a document that took the setting on since it opened too)
        if (Privacy.Removes(bytes)) bytes = Privacy.Scrub(bytes);
        try {
            WriteAtomically(path, bytes);
        } catch (Exception ex) {
            Log($"save {path} failed: {ex.Message}");
            MessageBox.Show(this, Lang.T("file.saveFailed", path, ex.Message), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return false;
        }
        var mergeKeyBefore = templateKey != "" && current == "" ? MergeKey : "";
        current = Path.GetFullPath(path);
        importedFrom = "";
        if (mergeKeyBefore != "") KeepTemplateMergeSettings(mergeKeyBefore);
        templateKey = templatePath = "";
        Log($"saved {Path.GetFileName(current)} ({bytes.Length:N0} bytes)");
        if (measureOut == "") { RecentFiles.Add(current); Everywhere(w => w.SendRecent()); }
        // The page marks the document saved (its ribbon's markSaved) and answers "dirty" false; the title loses its
        // star now, not a message later.
        Send(new { type = "savedOk", name = Path.GetFileName(current) });
        dirty = recovered = false;
        ClearRecovery();    // (saved: nothing left to recover)
        UpdateTitle();
        RaiseEvent("Saved", new JsonObject { ["path"] = current });
        ReportModified();
        foreach (var handler in DocumentSaved?.GetInvocationList().Cast<Action<MainForm, string, string>>() ?? [])
            try { handler(this, current, before); }
            catch (Exception ex) { Log("extension: what heard the save failed: " + ex); }
        _ = RunHookAsync(HookEvent.Saved, current);
        return true;
    }

    // (measure runs) The host's saved copy as a template and back: each package's type, and the text kept.
    static string MeasureTemplates(string docx) {
        try {
            var bytes = File.ReadAllBytes(docx);
            string TypeOf(byte[] b) {
                using var ms = new MemoryStream(b);
                using var d = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ms, false);
                return d.DocumentType + ":" + (d.MainDocumentPart?.Document?.Body?.InnerText.Length ?? -1);
            }
            var asTemplate = Templates.ForPath(bytes, "x.dotx");
            var back = Templates.ToDocument(asTemplate);
            var again = Templates.ForPath(bytes, "x.docx");
            string a = TypeOf(bytes), t = TypeOf(asTemplate), d = TypeOf(back);
            var ok = a.StartsWith("Document:") && t.StartsWith("Template:") && d.StartsWith("Document:")
                && a.Split(':')[1] == t.Split(':')[1] && t.Split(':')[1] == d.Split(':')[1] && ReferenceEquals(again, bytes);
            return $"{(ok ? "ok" : "FAILED")} ({a} -> {t} -> {d})";
        } catch (Exception ex) { return "FAILED: " + ex.Message; }
    }

    // The new file is written beside the old one and then takes its place, so a failure part-way (a full disk, a
    // lost network drive) leaves the old file as it was. File.Replace keeps the old file's attributes and permissions.
    static void WriteAtomically(string path, byte[] bytes) {
        var full = Path.GetFullPath(path);
        var tmp = Path.Combine(Path.GetDirectoryName(full)!, $"~dax{Guid.NewGuid():N}.tmp");
        File.WriteAllBytes(tmp, bytes);
        try {
            if (File.Exists(full)) File.Replace(tmp, full, null);
            else File.Move(tmp, full);
        } catch {
            try { File.Delete(tmp); } catch { }
            throw;
        }
    }

    // ---- Asking to save

    // The page's own answer (it counts typing not yet committed); the last "dirty" message if the page can't answer.
    async Task<bool> IsDirtyAsync() {
        try {
            var r = await web.CoreWebView2.ExecuteScriptAsync("window.dax ? window.dax.isDirty() : false");
            return r == "true";
        } catch (Exception ex) {
            Log("isDirty: " + ex.Message);
            return dirty;
        }
    }

    // Before the document is closed or replaced: true when it may go (unchanged, saved now, or the user said Don't Save).
    async Task<bool> CanDiscard(bool hooks = true) {
        if (measureOut != "" || web.CoreWebView2 == null) return true;
        if (asking) return false;
        if (!recovered && !await IsDirtyAsync()) return true;
        asking = true;
        DialogResult answer;
        try {
            answer = MessageBox.Show(this, Lang.T("file.askSave", DocName), "dAHKxodus",
                MessageBoxButtons.YesNoCancel, MessageBoxIcon.Warning);
        } finally { asking = false; }
        if (answer == DialogResult.Cancel) return false;
        if (answer == DialogResult.No) return true;
        return await SaveAsync(saveAs: false, hooks: hooks);
    }

    protected override async void OnFormClosing(FormClosingEventArgs e) {
        closeReason = e.CloseReason;
        if (closeConfirmed || measureOut != "" || web.CoreWebView2 == null || e.CloseReason == CloseReason.WindowsShutDown) {
            base.OnFormClosing(e);
            return;
        }
        e.Cancel = true;    // (decided below, after asking the page; then closed again)
        if (closingHook) return;    // (the Closing hook is running: this close waits for it)
        // The Closing hook first, waited for: it may save the document (then nobody is asked) or change it.
        closingHook = true;
        try { await RunHookAsync(HookEvent.Closing, current); } finally { closingHook = false; }
        if (!await CanDiscard()) return;
        closeConfirmed = true;
        BeginInvoke(Close);
    }

    // ---- Messages from the page

    void OnMessage(object? sender, CoreWebView2WebMessageReceivedEventArgs e) {
        try {
            using var doc = JsonDocument.Parse(e.WebMessageAsJson);
            var m = doc.RootElement;
            string Str(string name) => m.TryGetProperty(name, out var v) ? v.ToString() : "";
            switch (Str("type")) {
                case "ready":
                    Log($"editor ready {clock.ElapsedMilliseconds} ms ({Str("engine")} engine; page: {Str("sinceNavigation")} ms since navigation, scripts {Str("scripts")} ms, boot {Str("boot")} ms)");
                    SendUi();
                    SendFonts();
                    if (measureOut == "") SendRecent();
                    SendMacros();    // (their hotkeys work from the start)
                    SendSnippets();
                    SendHooks();
                    SendListDefaults();
                    SendHeadlineLists();
                    SendFindOptions();
                    SendExtensionCommands();
                    SendMergeSources();
                    pageReady = true;
                    StartAutosave();
                    // A copy left behind by a dAHKxodus that didn't close normally, offered before anything opens.
                    if (firstWindow && OfferRecovery()) break;
                    // Started without a document: the last one, if the user wants that (and it is still there).
                    if (firstWindow && current == "" && measureOut == "" && Settings.GetBool("General", "OpenLastAtStart", false))
                        current = RecentFiles.List().FirstOrDefault(File.Exists) ?? "";
                    // A template handed over (the command line, a second start) starts a new document from it.
                    if (current != "" && Templates.IsTemplate(current) && !editTemplate) { startTemplate = current; current = ""; }
                    if (current != "") OpenFile(current);
                    else if (startTemplate != "" && OpenFile(startTemplate, asNew: true)) { }
                    // (a start without a document: the template in Settings, if one is set; no NewDocument hook, as
                    // for the blank one)
                    else if (measureOut == "" && Templates.Default is { } template && OpenFile(template, quiet: true, asNew: true)) newRequested = false;
                    else SendBlank();
                    break;
                case "opened":
                    if (newRequested) { newRequested = false; _ = RunHookAsync(HookEvent.NewDocument, ""); }
                    Log($"opened {clock.ElapsedMilliseconds} ms (window {Environment.GetEnvironmentVariable("DAHKXODUS_WINDOW") ?? "default"}; open {Str("open")} ms: first window after {Str("firstWindow")} ms, first pages shown after {Str("preview")} ms, longest frozen {Str("longestGap")} ms; first paint {Str("paint")} ms, {Str("blocks")} blocks)");
                    if (recovering != null) RecoveredOpen();
                    if (measureOut != "" && !measureStarted) { measureStarted = true; Send(new { type = "measure" }); }
                    DocumentReady(true);
                    SendMergeColumns();
                    if (importNotice) { importNotice = false; Send(new { type = "notice", text = Lang.T("import.converted", Path.GetFileName(importedFrom)) }); }
                    SendUser();
                    break;
                case "measureFallback":    // (a measure run: its merge source's fallback on or off)
                    if (measureOut == "") break;
                    measureFallback = Str("on") == "True";
                    MergeSourcesChanged();
                    break;
                case "extensionCommand":    // an extension's command chosen (host\Extensions.cs), outside the page's message
                    var extensionName = Str("name");
                    BeginInvoke(async () => await RunExtensionCommandAsync(extensionName));
                    break;
                case "compareRequest":    // Review > Compare... (the dialog runs its own loop: not inside the page's message)
                    BeginInvoke(CompareDocuments);
                    break;
                case "mailings":    // Mailings > Start Mail Merge..., Select Recipients..., Finish & Merge...
                    switch (Str("command")) {
                        case "recipients": BeginInvoke(SelectRecipients); break;
                        case "fieldlist": BeginInvoke(SelectFieldList); break;
                        case "editrecipients": BeginInvoke(EditRecipientList); break;
                        case "clearrecipients": ClearRecipients(); break;
                        case var recip when recip.StartsWith("ext:"): { var sourceName = recip[4..]; BeginInvoke(() => SelectRecipientsFrom(sourceName)); break; }
                        default: BeginInvoke(MailMerge); break;
                    }
                    break;
                case "blankOpened":    // a new document (New, or a start without one) is in the editor
                    DocumentReady(true);
                    privacy = false;
                    SendUser();
                    if (newRequested) { newRequested = false; _ = RunHookAsync(HookEvent.NewDocument, ""); }
                    break;
                case "openFailed":
                    Log("open failed in the page: " + Str("error"));
                    if (recovering != null) { recovering = null; recovered = false; }    // (its copy stays for next time)
                    var scriptOpen = documentWait != null;
                    documentWait?.TrySetResult(false);
                    documentWait = null;
                    if (!scriptOpen) MessageBox.Show(this, Lang.T("file.openFailed", DocName, Str("error")), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    current = importedFrom = newName = templateKey = templatePath = ""; fromFile = false;
                    importNotice = false;
                    UpdateTitle();
                    SendBlank();
                    break;
                case "measured":
                    var bytes = Convert.FromBase64String(Str("b64"));
                    File.WriteAllBytes(measureOut, bytes);
                    var ahkInfo = m.GetProperty("ahk");
                    Log($"measured: AHK returned \"{ahkInfo.GetProperty("text")}\" in {ahkInfo.GetProperty("roundTrip")} ms; save {Str("save")} ms, {bytes.Length:N0} bytes");
                    closeConfirmed = true;
                    BeginInvoke(Close);    // (not inside the page's message: scripts are told Closed)
                    break;
                case "saved":
                    OnSaved(Convert.FromBase64String(Str("b64")), m.TryGetProperty("id", out var sid) && sid.ValueKind == JsonValueKind.Number ? sid.GetInt32() : 0);
                    break;
                case "saveFailed":
                    var failedId = m.TryGetProperty("id", out var fid) && fid.ValueKind == JsonValueKind.Number ? fid.GetInt32() : 0;
                    Log("save failed in the page: " + Str("error"));
                    if (pendingSaves.Remove(failedId, out var failed)) failed.done.TrySetResult(false);
                    MessageBox.Show(this, Lang.T("file.saveFailed", DocName, Str("error")), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case "snapshot":    // the document's bytes for the recovery copy (SnapshotAsync)
                    var snapId = m.TryGetProperty("id", out var snap) && snap.ValueKind == JsonValueKind.Number ? snap.GetInt32() : 0;
                    if (Str("error") != "") Log("autosave: the page could not give the document: " + Str("error"));
                    if (pendingSnapshots.Remove(snapId, out var waiting))
                        waiting.TrySetResult(Str("b64") is { Length: > 0 } b64 ? Convert.FromBase64String(b64) : null);
                    break;
                case "measureAutosave":    // (measure runs) autosave now: is the copy there, as a .docx of the document?
                    _ = MeasureAutosave();
                    break;
                case "measureRecoveryState":    // (measure runs) after the save: the copy must be gone
                    var still = File.Exists(recovery.DocxPath);
                    Log($"measure: recovery copy after the save {(still ? "STILL THERE" : "removed")}");
                    Send(new { type = "measureReply", what = "recoveryState", ok = !still });
                    break;
                case "printRequest":    // File > Print, Ctrl+P
                    BeginInvoke(Print);
                    break;
                case "pdfRequest":    // File > Export to PDF (with the document's comments and tracked changes counted)
                    var marks = (m.TryGetProperty("comments", out var nc) && nc.ValueKind == JsonValueKind.Number ? nc.GetInt32() : 0,
                        m.TryGetProperty("revisions", out var nr) && nr.ValueKind == JsonValueKind.Number ? nr.GetInt32() : 0);
                    BeginInvoke(() => ExportPdf(marks: marks));
                    break;
                case "copyRequest":    // File > Save a Copy As (HTML, Markdown, plain text)
                    BeginInvoke(() => _ = SaveCopyAsync(null));
                    break;
                case "measurePdf":    // (measure runs) a PDF beside the measure copy, no dialog
                    if (measureOut != "") ExportPdf(Path.ChangeExtension(measureOut, ".pdf"));
                    break;
                case "printReady":
                    var printId = m.TryGetProperty("id", out var pid) && pid.ValueKind == JsonValueKind.Number ? pid.GetInt32() : 0;
                    if (pendingPrints.Remove(printId, out var printWaiter)) printWaiter.TrySetResult(m.Clone());
                    break;
                case "exportHtml":    // the document's standalone export, its pages as Word lays them out (ExportPagesAsync)
                    var exportId = m.TryGetProperty("id", out var eid) && eid.ValueKind == JsonValueKind.Number ? eid.GetInt32() : 0;
                    if (pendingExports.Remove(exportId, out var exportWaiter)) exportWaiter.TrySetResult(m.Clone());
                    break;
                case "closeRequest":    // File > Close: as the window's own close (asks to save a changed document)
                    BeginInvoke(Close);
                    break;
                case "closeDocumentRequest":    // File > Close Document (Ctrl+W)
                    BeginInvoke(() => _ = CloseDocumentAsync());
                    break;
                case "settingsRequest":
                    BeginInvoke(ShowSettings);    // (not inside the page's message: the dialog runs its own loop)
                    break;
                case "view":    // the page's view changed: kept for settings.ini's [View] at close
                    view = new() {
                        ["Paginated"] = Str("paginated") is "True" or "true" ? "1" : "0",
                        // (a number, 1 = 100%; "width": Page width; "page": One page, a whole page in view)
                        ["Zoom"] = m.TryGetProperty("zoom", out var z) && z.ValueKind == JsonValueKind.Number
                            ? z.GetDouble().ToString(System.Globalization.CultureInfo.InvariantCulture)
                            : Str("zoom") is "width" or "page" ? Str("zoom") : "",
                        ["Comments"] = Str("comments") is "True" or "true" ? "1" : "0",
                        ["Rail"] = Str("rail") is "True" or "true" ? "1" : "0",
                        ["Marks"] = Str("marks") is "True" or "true" ? "1" : "0",
                        ["Ruler"] = Str("ruler") is "True" or "true" ? "1" : "0",
                        ["Nav"] = Str("nav") is "True" or "true" ? "1" : "0",
                        ["Styles"] = Str("styles") is "True" or "true" ? "1" : "0",
                        ["StylesFilter"] = Str("stylesFilter") is "recommended" or "inuse" or "all" ? Str("stylesFilter") : "",
                        ["StylesPreview"] = Str("stylesPreview") is "True" or "true" ? "1" : "0",
                    };
                    if (view["Zoom"] == "") view.Remove("Zoom");
                    if (view["StylesFilter"] == "") view.Remove("StylesFilter");
                    break;
                case "dirty":
                    dirty = Str("dirty") == "True" || Str("dirty") == "true";
                    UpdateTitle();
                    if (measureOut != "") Log($"measure: page says {(dirty ? "changed" : "unchanged")}, title \"{Text}\"");
                    ReportModified();
                    break;
                case "pointerDown":
                    // (a click in the document while a window of the program's own, e.g. an extension's tool window, is the
                    // active one: the keyboard comes here with the caret; WebView2 doesn't bring its form forward itself)
                    if (Form.ActiveForm is { } active && active != this && !asking) FocusDocument();
                    break;
                case "newRequest":
                    NewDocument();
                    break;
                case "openRequest":
                    OpenWithDialog();
                    break;
                case "openRecent":
                    OpenPath(Str("path"));
                    break;
                case "recentHover":    // the pointer rests on a Recent entry: the engine starts opening it (EngineHost.BeginEarly)
                    if (Str("path") is { Length: > 0 } hovered && !Windows.Any(w => string.Equals(w.current, hovered, StringComparison.OrdinalIgnoreCase)))
                        EngineHost.BeginEarlyFile(hovered, "pointed at in the Recent list");
                    break;
                case "saveAsRequest":
                    _ = SaveAsync(saveAs: true);
                    break;
                case "fileMenu":    // the host's own File menu commands that have no message of their own
                    switch (Str("id")) {
                        case "newTemplate": BeginInvoke(ChooseTemplate); break;    // (the dialog runs its own loop)
                        case "saveTemplate": templateSave = true; _ = SaveAsync(saveAs: true); break;
                        case "merge": BeginInvoke(MailMerge); break;
                        default: Log("file menu: unknown command " + Str("id")); break;
                    }
                    break;
                case "saveRequest":    // Save (Ctrl+S, the ribbon's) while a BeforeSave hook is set: the hook, then the save
                    _ = SaveAsync(saveAs: false);
                    break;
                case "ribbonButtonsRequest":    // the Macros tab's Ribbon buttons...
                    BeginInvoke(ShowRibbonButtons);
                    break;
                case "hooksRequest":    // the Macros tab's Event hooks...
                    BeginInvoke(ShowHooks);
                    break;
                case "hotstringsRequest":    // the Macros tab's Hotstrings...
                    BeginInvoke(ShowHotstrings);
                    break;
                case "headlineDefaults":    // the editor's own Headline Case lists, for a headline-case.txt not made yet
                    try {
                        if (!File.Exists(HeadlineListsPath)) {
                            Directory.CreateDirectory(Path.GetDirectoryName(HeadlineListsPath)!);
                            File.WriteAllText(HeadlineListsPath, Str("text").Replace("\r\n", "\n").Replace("\n", "\r\n"), new System.Text.UTF8Encoding(false));
                            Log("headline case: made " + HeadlineListsPath);
                        }
                    } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) {
                        Log("headline case: " + ex.Message);
                    }
                    break;
                case "recentFonts":    // a font was applied: [Fonts] Recent, for the next window and the next start
                    if (measureOut != "") { Log("recent fonts (measure run, not kept): " + Str("names")); break; }
                    if (m.TryGetProperty("names", out var names) && names.ValueKind == JsonValueKind.Array)
                        Settings.Set("Fonts", "Recent", string.Join("|", names.EnumerateArray().Select(n => n.GetString() ?? "")
                            .Where(n => n != "" && !n.Contains('|'))));
                    break;
                case "openLink":    // Ctrl+click on a link to a web or mail address: the default browser or mail program opens it
                    OpenLink(Str("url"));
                    break;
                case "returnAddress":  // Mailings > Envelopes' return address, for the next envelope
                    if (measureOut != "") break;
                    Settings.Set("Envelopes", "ReturnAddress", JsonSerializer.Serialize(Str("text")));
                    break;
                case "captionLabels":  // Insert Caption's New Label / Delete Label: [Captions] Labels, for the next window and start
                    if (measureOut != "") { Log("caption labels (measure run, not kept): " + Str("labels")); break; }
                    if (m.TryGetProperty("labels", out var labels) && labels.ValueKind == JsonValueKind.Array)
                        Settings.Set("Captions", "Labels", string.Join("|", labels.EnumerateArray().Select(n => n.GetString() ?? "")
                            .Where(n => n != "" && !n.Contains('|'))));
                    break;
                case "findOptions":    // the find bar's Options: [Find] Options, for every window
                    if (measureOut != "") { Log("find options (measure run, not kept): " + Str("options")); break; }
                    sentFindOptions = Str("options");
                    Settings.Set("Find", "Options", sentFindOptions);
                    break;
                case "theme":    // View > Theme: kept, and every window takes it (the host's dialogs as each one opens)
                    if (measureOut != "") { Log("theme (measure run, not kept): " + Str("name")); break; }
                    SetTheme(AppTheme.Named(Str("name")), this);
                    break;
                case "listDefaults":    // List levels > Also for new documents: [Lists] Defaults, for every window
                    if (measureOut != "") { Log("list defaults (measure run, not kept): " + Str("levels")); break; }
                    Settings.Set("Lists", "Defaults", Str("levels"));
                    break;
                case "measureResize":    // (measure runs) the window narrower or back, as a snap to one side does
                    if (measureOut != "") {
                        var width = m.TryGetProperty("width", out var w) && w.ValueKind == JsonValueKind.Number ? w.GetInt32() : 1400;
                        Size = new System.Drawing.Size(width, Height);
                        Log($"measure: window {Width} x {Height}");
                        Send(new { type = "measureReply", what = "resized", ok = true });
                    }
                    break;
                case "measureHooks":    // (measure runs) hooks of its own, then a save as Ctrl+S makes one
                    if (measureOut != "") _ = MeasureHooks();
                    break;
                case "measureSave":    // the measure run's check of the host's own save (SaveAsync)
                    _ = SaveAsync(saveAs: false).ContinueWith(t => {
                        Log($"measure: host save {(t.Result ? "written" : "FAILED")}, title \"{Text}\"");
                        Log("measure: templates " + MeasureTemplates(Path.ChangeExtension(measureOut, ".host.docx")));
                    }, TaskScheduler.FromCurrentSynchronizationContext());
                    break;
                case "drop":    // files dropped on the page (postMessageWithAdditionalObjects): open the first document
                    var dropped = e.AdditionalObjects?.OfType<CoreWebView2File>().Select(f => f.Path)
                        .FirstOrDefault(p => Path.GetExtension(p).ToLowerInvariant() is ".docx" or ".docm" or ".dotx" or ".dotm" || Import.Handles(p));
                    if (dropped != null) { Activate(); OpenPath(dropped); }
                    break;
                case "ahk":    // a Bridge function in dAHKxodus.ahk; its answer comes later (WndProc: ahkResult)
                    CallAhk(CallTag, m.GetProperty("id").GetInt32(), Str("fn") + "\t" + Str("arg"));
                    break;
                case "listMacros":    // the Macros tab's list is opening
                    try { Macros.UpdateLibs(dir); } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
                    SendMacros();
                    break;
                case "hotkeysRequest":    // the Macros tab's Hotkeys...: with the keys dAHKxodus itself uses (taken)
                    var takenNow = MacroHotkeys.Taken(m.TryGetProperty("taken", out var tk) ? tk.Clone() : default);
                    BeginInvoke(() => ShowHotkeys(takenNow));
                    break;
                case "runMacro":    // a macro from that list: dAHKxodus.ahk starts it, told this window (DAHKXODUS_HWND)
                    var macroId = m.GetProperty("id").GetInt32();
                    if (Macros.List(dir).Any(x => string.Equals(x.path, Str("path"), StringComparison.OrdinalIgnoreCase))) {
                        Log("macro: " + Path.GetFileName(Str("path")) + (Str("hotkey") != "" ? $" (hotkey {Str("hotkey")})" : ""));
                        CallAhk(RunMacroTag, macroId, Str("path"));
                    } else Send(new { type = "ahkResult", id = macroId, result = "", error = Lang.T("macro.notFound", Str("path")) });
                    break;
                case "deleteMacro":    // the Macros list, right-click: one of the user's own macros, after asking
                    var doomed = Str("path");
                    BeginInvoke(() => DeleteMacro(doomed));
                    break;
                case "listSnippets":    // Insert > Snippets is opening: the folder may have changed
                    SendSnippets();
                    break;
                case "insertSnippet":    // a snippet from that list, its hotkey or the palette
                    var snippetFile = Str("file");
                    _ = InsertSnippetAsync(snippetFile, Str("hotkey"));
                    break;
                case "saveSnippetRequest":    // Save Selection as Snippet...: the selection's HTML (the editor's copy of it)
                    var snippetHtml = Str("html");
                    var snippetText = Str("text");
                    BeginInvoke(() => SaveSnippet(snippetHtml, snippetText));    // (the dialog runs its own loop)
                    break;
                case "manageSnippets":
                    BeginInvoke(ManageSnippets);
                    break;
                case "measureSnippets":    // (measure runs) the page's selection kept as a snippet, and inserted back
                    if (measureOut != "") _ = MeasureSnippets(Str("html"));
                    break;
                case "openMacrosFolder":
                    try {
                        Directory.CreateDirectory(Macros.UserFolder);
                        Macros.UpdateLibs(dir);
                        Process.Start(new ProcessStartInfo("explorer.exe", $"\"{Macros.UserFolder}\"") { UseShellExecute = true });
                    } catch (Exception ex) { Log("macros folder: " + ex.Message); }
                    break;
                case "measureDocScript":    // (measure runs) tests\doc-check.ahk drives this window through Doc.ahk
                    if (measureOut != "") _ = MeasureDocScript();
                    break;
                case "recorded":    // a macro recording stopped: its script, to name and save
                    var recordedScript = Str("script");
                    var takenKeys = MacroHotkeys.Taken(m.TryGetProperty("taken", out var rt) ? rt.Clone() : default);
                    if (measureOut != "") MeasureRecorded(recordedScript);
                    else BeginInvoke(() => SaveRecordedMacro(recordedScript, takenKeys));    // (the dialog runs its own loop)
                    break;
                case "measureRunRecorded":    // (measure runs) the recorded macro, replayed
                    if (measureOut != "") CallAhk(RunMacroTag, 0, Path.Combine(dir, "logs", "measure-recorded.ahk"));
                    break;
                case "command":    // a ribbon command ran (onCommand): scripts' Command event
                    if (Subscribed("Command"))
                        RaiseEvent("Command", new JsonObject {
                            ["command"] = Str("name"), ["label"] = Str("label"),
                            ["args"] = m.TryGetProperty("args", out var ca) && ca.ValueKind == JsonValueKind.Object ? JsonNode.Parse(ca.GetRawText()) : new JsonObject(),
                        });
                    break;
                case "textChanged":    // typing paused, or a command changed the document: scripts' TextChanged event
                    RaiseEvent("TextChanged");
                    break;
                case "log":
                    Log("page: " + Str("text"));
                    break;
                case "capture":    // (measure runs) a picture of the editor as it shows: logs\<name>.png
                    if (measureOut != "") _ = CaptureAsync(Str("name"));
                    break;
                case "engineStats":    // time spent in the native engine itself (the page's own timing adds the crossing)
                    Log("host: " + Engine.TakeStats());
                    break;
            }
        } catch (Exception ex) {
            Log("message failed: " + ex);
        }
    }

    // ---- Printing and PDF: the engine's export of the document, its pages as Word lays them out (a paragraph runs on to
    // the next page), shown and printed in a WebView2 of its own (host\PrintedPages.cs); the page view's pages, printed by
    // WebView2 (the page's print CSS shows the pages only), only when the export fails.

    readonly Dictionary<int, TaskCompletionSource<JsonElement>> pendingPrints = new();
    int nextPrint;
    readonly Dictionary<int, TaskCompletionSource<JsonElement>> pendingExports = new();
    int nextExport;
    bool printing;

    // The export's pages: layout "" the document (tracked changes as accepted, no comments), "balloons" or "endnotes"
    // showing markup, "view" as Word's Print (showing markup, in the layout last chosen for a PDF, while Review >
    // Markup shows it and the document has some; else the document). The page updates the fields first, from pages
    // laid out as these are. Null (and a log line) when it can't.
    async Task<(string html, string layout, int pages, int ms)?> ExportPagesAsync(string layout) {
        var id = ++nextExport;
        var done = new TaskCompletionSource<JsonElement>();
        pendingExports[id] = done;
        var follow = Settings.Get("General", "PdfMarkup", "balloons") is "endnotes" ? "endnotes" : "balloons";
        Send(new { type = "exportPages", id, layout, follow, title = Path.GetFileNameWithoutExtension(DocName) });
        // (the export's own time limit is shorter: an answer, success or failure, comes before this)
        var first = await Task.WhenAny(done.Task, Task.Delay(180_000));
        pendingExports.Remove(id);
        if (first != done.Task) { Log("export pages: the page did not answer in 180 s"); return null; }
        var r = done.Task.Result;
        if (r.TryGetProperty("error", out var err) && err.GetString() is { Length: > 0 } message) { Log("export pages: the export failed: " + message); return null; }
        if (r.TryGetProperty("warnings", out var warnings) && warnings.ValueKind == JsonValueKind.Array)
            foreach (var w in warnings.EnumerateArray()) Log("export pages: " + w.GetString());
        var html = r.TryGetProperty("html", out var h) ? h.GetString() ?? "" : "";
        if (html == "") { Log("export pages: the page answered no pages"); return null; }
        return (html, r.TryGetProperty("layout", out var l) ? l.GetString() ?? "" : layout, r.GetProperty("pages").GetInt32(), r.GetProperty("ms").GetInt32());
    }

    // The page switches to page view at 100% and says the first page's size (inches), the count and every page's size
    // (points, "612x792,792x612"); null when it can't.
    async Task<(double width, double height, int pages, string sizes)?> PreparePrintAsync() {
        var id = ++nextPrint;
        var done = new TaskCompletionSource<JsonElement>();
        pendingPrints[id] = done;
        Send(new { type = "preparePrint", id });
        // (the page answers, ready or not, once it has laid the pages out: in page view and again after updating the
        // fields, a whole layout each, which for a 440-page novel on a 2012 i5 is about 8 s apiece; the limit is only
        // for a page that never answers, as Export with markup's)
        var first = await Task.WhenAny(done.Task, Task.Delay(180_000));
        pendingPrints.Remove(id);
        if (first != done.Task) { Log("print: the page did not get ready"); return null; }
        var r = done.Task.Result;
        if (r.TryGetProperty("error", out var err) && err.GetString() is { Length: > 0 } message) { Log("print: " + message); return null; }
        return (r.GetProperty("widthIn").GetDouble(), r.GetProperty("heightIn").GetDouble(), r.GetProperty("pages").GetInt32(),
            r.TryGetProperty("sizes", out var sizes) ? sizes.GetString() ?? "" : "");
    }

    // File > Print (Ctrl+P): the export's pages as Word's Print gives them (showing markup when Review > Markup shows
    // it), in the browser's print dialog, with its preview, printer and pages, over the window; pages of other paper
    // sizes by PrintBySizeAsync. The page view's pages when the export fails.
    async void Print() {
        if (asking || printing || web.CoreWebView2 == null) return;
        printing = true;
        try {
            var exported = await ExportPagesAsync("view");
            if (exported is { } e && await PrintExportAsync(e.html, e.layout, e.ms)) return;
            if (exported != null) Log("print: the export's pages could not be printed; the page view's pages instead");
            await PrintPageViewAsync();
        } finally { printing = false; }
    }

    // The export's pages printed; false when they could not be shown (the caller prints the page view's instead).
    async Task<bool> PrintExportAsync(string html, string layout, int ms) {
        var cover = new Panel { Visible = false, Bounds = web.Bounds, Anchor = web.Anchor, Dock = web.Dock };
        web.Parent!.Controls.Add(cover);
        try {
            using var view = await PagesView.OpenAsync(await browser!, cover, html, Log);
            Log($"print: {view.Pages} pages{(layout != "" ? $" showing markup ({layout})" : "")}, export {ms} ms, sizes {view.Sizes} pt");
            var pages = PrintPages.Parse(view.Sizes);
            if (pages.Count > 0 && !PrintPages.FitDefaultPaper(pages)) { await PrintBySizeAsync(view.Web, pages, pageView: false); return true; }
            view.Show();
            await view.PrintDialogAsync();
            return true;
        } catch (Exception ex) {
            Log("print: " + ex.Message);
            return false;
        } finally {
            web.Parent!.Controls.Remove(cover);
            cover.Dispose();
            web.Focus();
        }
    }

    // The page view's pages (as before the export printed them): the page switches to page view at 100%, prints, and
    // puts its view back when the dialog closes (afterprint).
    async Task PrintPageViewAsync() {
        var size = await PreparePrintAsync();
        if (size == null) { MessageBox.Show(this, Lang.T("print.failed", DocName), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
        Log($"print: {size.Value.pages} pages, {size.Value.width} x {size.Value.height} in");
        // (pages that are not the printer's default paper, an envelope: each on paper of its size, as Word sends them)
        var pages = PrintPages.Parse(size.Value.sizes);
        if (pages.Count > 0 && !PrintPages.FitDefaultPaper(pages)) { await PrintBySizeAsync(web.CoreWebView2, pages, pageView: true); return; }
        web.CoreWebView2.ShowPrintUI(CoreWebView2PrintDialogKind.Browser);
    }

    // Print pages of their own paper sizes: the printer, copies and pages asked here, then a job for each run of pages
    // of one size, with that paper size (the driver picks its form of that size: Envelope #10 for a #10 envelope), no
    // margins and none of the browser's headers and footers. pageView: the editor's page view printed (target is its
    // WebView2), whose view is put back after.
    async Task PrintBySizeAsync(CoreWebView2 target, List<(double w, double h)> pages, bool pageView) {
        string printer;
        int copies, first, last;
        asking = true;
        try {
            using var dlg = new PrintPagesDialog(DocName, pages);
            if (dlg.ShowDialog(this) != DialogResult.OK) { if (pageView) Send(new { type = "printDone" }); return; }
            (printer, copies, first, last) = (dlg.Printer, dlg.Copies, dlg.First, dlg.Last);
        } finally { asking = false; }
        var failed = new List<string>();
        foreach (var run in PrintPages.Runs(pages, first, last)) {
            var settings = target.Environment.CreatePrintSettings();
            settings.PrinterName = printer;
            settings.Copies = copies;
            settings.PageRanges = $"{run.first}-{run.last}";
            settings.ShouldPrintHeaderAndFooter = false;
            settings.ShouldPrintBackgrounds = true;
            settings.MarginTop = settings.MarginBottom = settings.MarginLeft = settings.MarginRight = 0;
            settings.ScaleFactor = 1;
            double wIn = run.w / 72, hIn = run.h / 72;
            var landscape = wIn > hIn;
            settings.Orientation = landscape ? CoreWebView2PrintOrientation.Landscape : CoreWebView2PrintOrientation.Portrait;
            // The printer's own form of that size (COM#10 for a #10 envelope), made this user's paper on it for the job
            // and put back after, as choosing it by hand does: a driver takes its own forms, where many ignore a
            // custom size. With no such form, a custom size (the short side across, a wide page turned on it).
            var form = PrintPages.FormOf(printer, (run.w, run.h));
            IDisposable? paper = form is { } f ? PrintPages.UsePaper(printer, f.kind, landscape) : null;
            if (paper != null) settings.MediaSize = CoreWebView2PrintMediaSize.Default;
            else {
                settings.MediaSize = CoreWebView2PrintMediaSize.Custom;
                settings.PageWidth = Math.Min(wIn, hIn);
                settings.PageHeight = Math.Max(wIn, hIn);
            }
            CoreWebView2PrintStatus status;
            try { status = await target.PrintAsync(settings); }
            catch (Exception ex) { Log("print: " + ex.Message); status = CoreWebView2PrintStatus.OtherError; }
            finally { paper?.Dispose(); }
            Log($"print: pages {run.first}-{run.last}, {PrintPages.Name((run.w, run.h))}, on {printer} " +
                (paper != null ? $"as its form {form!.Value.name} ({form.Value.kind})" : form != null ? $"(its form {form.Value.name} could not be set: a custom size)" : "(no form of that size: a custom size)") + $": {status}");
            if (status != CoreWebView2PrintStatus.Succeeded) failed.Add($"{run.first}-{run.last} ({status})");
        }
        if (pageView) Send(new { type = "printDone" });
        if (failed.Count > 0)
            MessageBox.Show(this, Lang.T("printPages.failed", printer, string.Join(", ", failed)), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        else SendStatus(Lang.T("printPages.sent", printer));
    }

    // File > Export to PDF: asks where (the document's name and folder to start), writes the PDF, puts the view back.
    async void ExportPdf(string? path = null, (int comments, int revisions) marks = default) => await ExportPdfAsync(path, marks: marks);

    // ---- Save a Copy As

    // The document in another format (Formats: .html, .md, .txt, .rtf), from the bytes Save would write; the window goes on
    // with the .docx, which stays as it is (changed or not). Quiet (a script's Doc.SaveCopy): no dialog, no message.
    async Task<bool> SaveCopyAsync(string? path, bool quiet = false) {
        if (asking || web.CoreWebView2 == null || !pageReady) return false;
        if (path == null) {
            asking = true;
            try {
                using var dlg = new SaveFileDialog {
                    Filter = Lang.T("file.filterCopy"), FileName = Path.GetFileNameWithoutExtension(DocName), OverwritePrompt = true, AddExtension = true,
                    FilterIndex = Math.Clamp(Settings.GetInt("General", "CopyFormat", 1), 1, Formats.Extensions.Length),
                    InitialDirectory = current != "" ? Path.GetDirectoryName(current) : "",
                };
                if (dlg.ShowDialog(this) != DialogResult.OK) return false;
                path = dlg.FileName;
                // (a name typed with another extension than the type chosen: the extension decides)
                if (!Formats.Supported(path)) path += Formats.Extensions[dlg.FilterIndex - 1];
                Settings.Set("General", "CopyFormat", dlg.FilterIndex.ToString());
            } finally { asking = false; }
        }
        var clock = Stopwatch.StartNew();
        try {
            var bytes = await SnapshotAsync() ?? throw new InvalidOperationException(Lang.T("file.copyNoDocument"));
            var title = Path.GetFileNameWithoutExtension(DocName);
            var target = path;
            var copy = await Task.Run(() => Formats.Convert(bytes, target, title));
            await Task.Run(() => Formats.Write(target, copy));
            Log($"copy: {Path.GetFileName(path)} written ({copy.Length:N0} bytes, {clock.ElapsedMilliseconds} ms)");
            if (!quiet) SendStatus(Lang.T("file.copySaved", path));
            return true;
        } catch (Exception ex) {
            Log($"copy {path} failed: {ex}");
            if (!quiet) MessageBox.Show(this, Lang.T("file.copyFailed", path, ex.Message), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return false;
        }
    }

    // Quiet (a script's Doc.ExportPdf): no message, no measure check; the result says whether the PDF was written.
    // markup: "" for the document; "balloons" or "endnotes" for the document showing markup (host\PrintedPages.cs).
    // marks: the document's comments and tracked changes (File > Export to PDF): with any, the user is asked which,
    // after the file name, as Word's Save as PDF > Options asks. The pages are the export's, as Word lays them out; the
    // document's are the page view's only when the export fails.
    async Task<bool> ExportPdfAsync(string? path, bool quiet = false, string markup = "", (int comments, int revisions) marks = default) {
        if (asking || printing || web.CoreWebView2 == null) return false;
        if (path == null) {
            asking = true;
            try {
                using var dlg = new SaveFileDialog {
                    Filter = Lang.T("file.filterPdf"), FileName = Path.ChangeExtension(DocName, ".pdf"), OverwritePrompt = true, AddExtension = true,
                    InitialDirectory = current != "" ? Path.GetDirectoryName(current) : "",
                };
                if (dlg.ShowDialog(this) != DialogResult.OK) return false;
                path = dlg.FileName;
                if (marks.comments + marks.revisions > 0) {
                    using var what = new PdfMarkupDialog(DocName, marks.comments, marks.revisions, Settings.Get("General", "PdfMarkup", "balloons"));
                    if (what.ShowDialog(this) != DialogResult.OK) return false;
                    markup = what.Markup;
                    Settings.Set("General", "PdfMarkup", markup == "" ? "none" : markup);
                }
            } finally { asking = false; }
        }
        printing = true;
        (bool ok, int pages, string sizes) written;
        try {
            written = await ExportedPdfAsync(path, markup);
            // (the document when the export fails: the page view's pages, as before the export printed them)
            if (!written.ok && markup == "") {
                Log("pdf: the export's pages could not be printed; the page view's pages instead");
                written = await PageViewPdfAsync(path);
            }
        } finally { printing = false; }
        if (written.ok) _ = RunHookAsync(HookEvent.PdfExported, path);
        if (quiet) return written.ok;
        if (measureOut != "") { MeasurePdf(path, written.ok, written.pages, written.sizes); return written.ok; }
        if (written.ok) SendStatus(Lang.T("print.pdfSaved", path));
        else MessageBox.Show(this, Lang.T("print.pdfFailed", path), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error);
        return written.ok;
    }

    // The export's pages as a PDF (layout: "" the document, "balloons" or "endnotes" showing markup), printed in a
    // hidden WebView2 of its own; the editor's view is not touched. Not ok (and a log line) when it can't. pages, sizes:
    // the export's, which the PDF must have (MeasurePdf).
    async Task<(bool ok, int pages, string sizes)> ExportedPdfAsync(string path, string layout) {
        var exported = await ExportPagesAsync(layout);
        if (exported is not { } e) return (false, 0, "");
        var clock = Stopwatch.StartNew();
        try {
            using var view = await PagesView.OpenAsync(await browser!, this, e.html, Log);
            await view.PdfAsync(path);
            Log($"pdf: written {Path.GetFileName(path)}{(layout != "" ? $" showing markup ({layout})" : "")}: export {e.ms} ms, " +
                $"{e.pages} pages; printed {view.Pages} pages in {clock.ElapsedMilliseconds} ms ({new FileInfo(path).Length:N0} bytes, {view.Sizes} pt)");
            return (true, view.Pages, view.Sizes);
        } catch (Exception ex) {
            Log("pdf: printing the export failed: " + ex.Message);
            return (false, 0, "");
        }
    }

    // The page view's pages as a PDF (the page switches to page view at 100% and back after).
    async Task<(bool ok, int pages, string sizes)> PageViewPdfAsync(string path) {
        var size = await PreparePrintAsync();
        var ok = false;
        try {
            if (size != null) {
                var clock = Stopwatch.StartNew();
                var how = "devtools";
                ok = await PrintPdfDevToolsAsync(path, size.Value.width, size.Value.height);
                if (!ok) {
                    // (WebView2's own: one paper size for every page; a landscape page is turned, other sizes are not)
                    how = "PrintToPdfAsync";
                    var settings = web.CoreWebView2.Environment.CreatePrintSettings();
                    settings.PageWidth = size.Value.width;
                    settings.PageHeight = size.Value.height;
                    settings.MarginTop = settings.MarginBottom = settings.MarginLeft = settings.MarginRight = 0;
                    settings.ShouldPrintBackgrounds = true;
                    settings.ShouldPrintHeaderAndFooter = false;
                    ok = await web.CoreWebView2.PrintToPdfAsync(path, settings);
                }
                Log($"pdf: {(ok ? "written" : "FAILED")} {Path.GetFileName(path)} from the page view by {how} ({(File.Exists(path) ? new FileInfo(path).Length : 0):N0} bytes, {size.Value.pages} pages, {size.Value.sizes} pt, {clock.ElapsedMilliseconds} ms)");
            }
        } catch (Exception ex) {
            Log("pdf failed: " + ex.Message);
        } finally {
            Send(new { type = "printDone" });
        }
        return (ok, size?.pages ?? 0, size?.sizes ?? "");
    }

    // The PDF through the DevTools protocol (Page.printToPDF), which gives each page the size of its @page box
    // (preferCSSPageSize): a document with landscape or other-sized sections keeps them. Paper and margins are only
    // the default, for anything without a size. False (and a log line) when it fails: the caller falls back.
    async Task<bool> PrintPdfDevToolsAsync(string path, double widthIn, double heightIn) {
        try {
            var args = JsonSerializer.Serialize(new {
                printBackground = true, preferCSSPageSize = true, displayHeaderFooter = false,
                paperWidth = widthIn, paperHeight = heightIn, marginTop = 0, marginBottom = 0, marginLeft = 0, marginRight = 0,
            });
            var json = await web.CoreWebView2.CallDevToolsProtocolMethodAsync("Page.printToPDF", args);
            using var result = JsonDocument.Parse(json);
            var bytes = Convert.FromBase64String(result.RootElement.GetProperty("data").GetString() ?? "");
            if (bytes.Length == 0) return false;
            var temp = path + ".tmp";
            File.WriteAllBytes(temp, bytes);
            File.Move(temp, path, overwrite: true);
            return true;
        } catch (Exception ex) {
            Log("pdf by devtools failed: " + ex.Message);
            return false;
        }
    }

    // (measure runs) The PDF is a PDF, with as many pages as were printed (the export's, or the page view's when the
    // export failed), each the size of its page there (points, rounded: the PDF's MediaBoxes in page order).
    void MeasurePdf(string path, bool ok, int pages, string sizes) {
        var text = File.Exists(path) ? System.Text.Encoding.Latin1.GetString(File.ReadAllBytes(path)) : "";
        var inPdf = System.Text.RegularExpressions.Regex.Matches(text, @"/Type\s*/Page[^s]").Count;
        var boxes = string.Join(",", System.Text.RegularExpressions.Regex.Matches(text, @"/MediaBox\s*\[\s*[-\d.]+\s+[-\d.]+\s+([-\d.]+)\s+([-\d.]+)\s*\]")
            .Select(b => $"{Math.Round(double.Parse(b.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture))}x{Math.Round(double.Parse(b.Groups[2].Value, System.Globalization.CultureInfo.InvariantCulture))}"));
        var good = ok && text.StartsWith("%PDF-") && inPdf == pages && pages > 0 && boxes == sizes;
        Log($"measure: pdf {(good ? "ok" : "FAILED")} ({inPdf} pages in the PDF, {pages} printed; sizes in the PDF {boxes}, printed {sizes})");
        Send(new { type = "measureReply", what = "pdf", ok = good });
    }

    async Task MeasureAutosave() {
        var wrote = await AutosaveAsync();
        var path = recovery.DocxPath;
        // (a .docx: a zip whose first entry Word wrote, "PK" first)
        var docx = File.Exists(path) && File.ReadAllBytes(path) is { Length: > 4 } b && b[0] == (byte)'P' && b[1] == (byte)'K';
        var info = Path.ChangeExtension(path, ".json");
        // (kept for tests\check-saved.ps1: the copy must be the document, its comment and picture included)
        if (docx) File.Copy(path, Path.ChangeExtension(measureOut, ".autosave.docx"), overwrite: true);
        Log($"measure: autosave {(wrote && docx && File.Exists(info) ? "copy written" : "FAILED")} ({(File.Exists(path) ? new FileInfo(path).Length : 0):N0} bytes, info {(File.Exists(info) ? "there" : "MISSING")})");
        Send(new { type = "measureReply", what = "autosave", ok = wrote && docx && File.Exists(info) });
    }

    async Task CaptureAsync(string name) {
        try {
            var path = Path.Combine(dir, "logs", Path.GetFileName(name) + ".png");
            using (var file = File.Create(path))
                await web.CoreWebView2.CapturePreviewAsync(CoreWebView2CapturePreviewImageFormat.Png, file);
            Log("captured " + path);
            Send(new { type = "captured", name });
        } catch (Exception ex) { Log("capture failed: " + ex.Message); Send(new { type = "captured", name }); }
    }

    // Asks dAHKxodus.ahk to call Bridge.<fn>(arg) (CallTag: "fn\targ") or to start a macro (RunMacroTag: its path).
    // AutoHotkey takes the call at once and runs it in a thread of its own, so the function may use Doc.ahk (which
    // talks to this window, now free); its answer comes back later as "DAX2"/"DAX3" with the id (WndProc), and goes
    // to the page as ahkResult.
    void CallAhk(long tag, int id, string text) {
        if (Ahk != IntPtr.Zero && SendCopyData(Ahk, tag, id + "\t" + text, 10000)) return;
        Send(new { type = "ahkResult", id, result = "", error = Lang.T(Ahk == IntPtr.Zero ? "bridge.notRunning" : "bridge.noAnswer") });
    }

    // WM_COPYDATA to another window (wParam: this one); true when it took it (answered 1).
    bool SendCopyData(IntPtr to, long tag, string text, int timeout) => SendCopyData(to, tag, text, timeout, Handle);

    static bool SendCopyData(IntPtr to, long tag, string text, int timeout, IntPtr from) {
        var ptr = Marshal.StringToHGlobalUni(text);
        try {
            var cds = new COPYDATASTRUCT { dwData = (IntPtr)tag, cbData = (text.Length + 1) * 2, lpData = ptr };
            return SendMessageTimeoutW(to, WM_COPYDATA, from, ref cds, SMTO_ABORTIFHUNG, timeout, out var answer) != IntPtr.Zero
                && answer == (IntPtr)1;
        } finally {
            Marshal.FreeHGlobal(ptr);
        }
    }

    // (Inside a message another process sent, a call to WebView2 fails: what these messages start runs afterwards,
    // through BeginInvoke.)
    protected override void WndProc(ref Message m) {
        if (m.Msg == WM_COPYDATA) {
            var cds = Marshal.PtrToStructure<COPYDATASTRUCT>(m.LParam);
            var tag = (long)cds.dwData;
            if (tag == HandOffTag) {
                m.Result = (IntPtr)(TakeHandOff(Marshal.PtrToStringUni(cds.lpData, cds.cbData / 2).TrimEnd('\0')) ? 1 : 0);
                return;
            }
            if (tag == Hello && AppFolders.ProgramExe != null) {
                Ahk = m.WParam;
                Log($"companion ready {clock.ElapsedMilliseconds} ms");
                m.Result = (IntPtr)1;
                return;
            }
            if (tag == ReplyOk || tag == ReplyError) {
                var text = Marshal.PtrToStringUni(cds.lpData, cds.cbData / 2).TrimEnd('\0');
                var tab = text.IndexOf('\t');
                var id = tab > 0 && int.TryParse(text.AsSpan(0, tab), out var n) ? n : 0;
                var result = tab >= 0 ? text[(tab + 1)..] : text;
                var ok = tag == ReplyOk;
                BeginInvoke(() => {
                    if (pendingAhk.Remove(id, out var waiter)) waiter.TrySetResult((ok, result));
                    else Send(new { type = "ahkResult", id, result = ok ? result : "", error = ok ? "" : result });
                });
                m.Result = (IntPtr)1;
                return;
            }
            if (tag == DocCall) {
                var caller = m.WParam;
                var text = Marshal.PtrToStringUni(cds.lpData, cds.cbData / 2).TrimEnd('\0');
                BeginInvoke(() => _ = RunScriptCallAsync(caller, text));
                m.Result = (IntPtr)1;
                return;
            }
        }
        base.WndProc(ref m);
    }

    // ---- Scripts: the Doc object (Doc.ahk). A call names an editor command (the page's ribbon.exec runs it) or one
    // of this window's own (HostCommands); calls run one at a time, in the order they came, from any script.

    sealed class ScriptError : Exception {
        public string Code { get; }
        public ScriptError(string code, string message) : base(message) { Code = code; }
    }

    readonly SemaphoreSlim scriptTurn = new(1, 1);
    // The scripts' windows that asked for events, and which.
    readonly Dictionary<IntPtr, HashSet<string>> subscribers = new();
    // A script's Open or New: done when the page has the document (true) or could not open it (false).
    TaskCompletionSource<bool>? documentWait;
    bool measureStarted;
    bool? reportedModified;

    // The program's own commands, as the page lists the editor's (name, group, description, arguments in order).
    static readonly (string name, string group, string description, string[] args, string? returns)[] HostCommands = [
        ("new", "file", "Start a new document (asks to save the one open first, if it has changes): blank, or from template (a .dotx, .dotm or .docx; a name alone is looked for in the templates folder). Settings' template is not used: a script's new document is blank unless it names one. The template's merge fields are filled from values (an object, field name: text, True/False for yes/no fields; or a saved record's name); without it they stay, and no dialog is shown.", ["template?", "values?"], "true, or false when the template could not be opened or the user cancelled"),
        ("merge", "file", "Mail merge: the document's fields filled, and the filled document becomes this window's, untitled. From values (an object, field name: text, True/False for yes/no fields; or a saved record's name); without it, the Mail Merge dialog asks.", ["values?"], "true, or false when the document has no fields or the user cancelled"),
        ("mergeFields", "query", "The document's merge fields: an array of {name, kind (merge, fillin, ask, placeholder, control), label, default, yesNo}.", [], "array"),
        ("open", "file", "Open a .docx (asks to save the one open first, if it has changes). A template (.dotx, .dotm) opens to be edited.", ["path"], "true, or false when it could not be opened or the user cancelled"),
        ("save", "file", "Save the document: to its file (asking where if it has none), or to path.", ["path?"], "true once written, false when not"),
        ("exportPdf", "file", "Write the document's pages as a PDF. markup \"balloons\" prints it showing markup as Word does (tracked changes marked, comments in balloons beside each page, a comment cut short there printed in full after the last page); \"endnotes\" lists the comments after the text instead. Without it, the pages as the page view shows them.", ["path", "markup?"], "true once written"),
        ("saveCopy", "file", "Write a copy in another format, by path's extension: .html (a web page), .md (Markdown), .txt (plain text), .rtf (Rich Text Format) or .odt (OpenDocument text). The document stays as it is.", ["path"], "true once written"),
        ("print", "file", "Show the print dialog.", [], null),
        ("closeDocument", "file", "Close the document (asks to save a changed one) and keep the window, with a new blank document.", [], "true when it closed; false when the user chose Cancel"),
        ("close", "file", "Close this window (asks to save a changed document); dAHKxodus ends with its last window.", [], null),
        ("newWindow", "file", "Open a new window, with path or a new document. Set Doc.Window to the answer to send Doc calls there.", ["path?"], "the new window (its handle)"),
        ("compare", "review", "Review > Compare: original against revised, the differences as tracked changes in a new document (\"Compare Result 1\") in a new window. Each is a file, or \"\" for this document as it is now (unsaved changes included); revised left out is this document. A file open in another window is compared as that window has it. author: the name the changes carry (Review > Compare's last, else yours). The Compare dialog's last choice of which changes to show is used.", ["original", "revised?", "author?"], "{insertions, deletions, moves, formatting, total, window}: window is the result's (its handle), 0 when there were no differences (no window opens)"),
        ("setView", "view", "Page view (paginated true) or continuous (false), and the zoom: \"width\" (page width), \"page\" (one page) or a scale (1 = 100%). Either may be left out.", ["paginated?", "zoom?"], null),
        ("view", "query", "The view: {paginated, zoom} (zoom: a scale, \"width\" or \"page\").", [], "object"),
        ("setTheme", "view", "View > Theme, for every window: Light, Dark, Teal, Navy, Forest, Plum, Burgundy or Bronze. The ribbon, the panes and the title bar change at once; dAHKxodus's own dialogs as each one opens. The page stays white.", ["name"], null),
        ("theme", "query", "The theme (View > Theme): Light, Dark, Teal, Navy, Forest, Plum, Burgundy or Bronze.", [], "string"),
        ("setStatus", "program", "Show a line on the status bar.", ["text"], null),
        ("log", "program", "Write a line to dAHKxodus's log (logs\\dahkxodus.log).", ["text"], null),
        ("path", "query", "The document's file; \"\" until it is saved.", [], "string"),
        ("name", "query", "The document's name, as the title bar shows it.", [], "string"),
        ("modified", "query", "Whether the document has changes not saved.", [], "true or false"),
        ("appVersion", "query", "dAHKxodus's version.", [], "string"),
        ("snippets", "query", "The snippets (Insert > Snippets): an array of {name, file, kind (html or text), hotkey}.", [], "array"),
        ("insertSnippet", "edit", "Insert a snippet at the caret, replacing the selection: its name (or file name) in the snippets folder. An HTML snippet keeps its own formatting; a text one takes the formatting where it lands.", ["name"], "true once inserted"),
        ("saveSnippet", "edit", "Keep the selection as a snippet called name (one of that name is replaced).", ["name"], "true once saved, false with nothing selected"),
        ("hooks", "hooks", "The event hooks: an array of {event, macro, on}, one per event (macro \"\": none).", [], "array"),
        ("setHook", "hooks", "Give an event (Started, Opened, NewDocument, BeforeSave, Saved, PdfExported, Closing) a macro to run: a file name in the macros folders, or a full path; \"\" takes it away.", ["event", "macro"], null),
        ("hotstrings", "hooks", "The Hotstrings list (Macros > Hotstrings…): an array of {on, abbreviation, options, kind, inserts}. Your own file's hotstrings are not in it.", [], "array"),
        ("expandHotstring", "hooks", "What a hotstring of the list inserts now (its kind makes the text: \"text\" as written, an extension's its own way); refused, saying why, when it can't.", ["abbreviation"], "the text"),
        ("setHookOn", "hooks", "Switch an event's hook on or off; its macro stays chosen.", ["event", "on"], null),
    ];

    async Task RunScriptCallAsync(IntPtr caller, string text) {
        JsonObject reply;
        var id = 0;
        string name = "";
        await scriptTurn.WaitAsync();
        try {
            var call = JsonNode.Parse(text) as JsonObject ?? throw new ScriptError("bad_arguments", "the call is not a JSON object");
            id = call["id"]?.GetValue<int>() ?? 0;
            name = call["name"]?.GetValue<string>() ?? "";
            reply = await ScriptCommandAsync(caller, name, call["args"] as JsonObject ?? new JsonObject());
        } catch (ScriptError ex) {
            reply = new JsonObject { ["error"] = ex.Message, ["code"] = ex.Code };
        } catch (Exception ex) {
            Log($"script: {name} failed: {ex}");
            reply = new JsonObject { ["error"] = $"{name}: {ex.Message}", ["code"] = "error" };
        } finally {
            scriptTurn.Release();
        }
        reply["id"] = id;
        if (IsWindow(caller) && !SendCopyData(caller, DocReply, reply.ToJsonString(), 5000)) Log($"script: the answer to {name} was not taken");
    }

    static JsonObject Ok(JsonNode? value) => new() { ["result"] = value };

    // A script's merge values: "values", an object (field name: text) or a saved record's name. Null when not given.
    static Dictionary<string, string>? MergeValues(string name, JsonObject args) {
        Dictionary<string, string>? values = null;
        var given = args["values"] switch {
            JsonObject o => o,
            JsonValue v when v.TryGetValue<string>(out var s) && s.Trim().StartsWith('{') =>
                JsonNode.Parse(s) as JsonObject ?? throw new ScriptError("bad_arguments", $"{name}: \"values\" must be an object or a record's name"),
            JsonValue v when v.TryGetValue<string>(out var record) && record.Trim() != "" =>
                (values = MergeRecords.Load(record.Trim())) != null ? null
                    : throw new ScriptError("refused", $"{name}: there is no record \"{record}\" in {MergeRecords.Folder}"),
            null => null,
            JsonValue v when v.TryGetValue<string>(out _) => null,
            _ => throw new ScriptError("bad_arguments", $"{name}: \"values\" must be an object or a record's name"),
        };
        if (given != null) {
            values ??= new(StringComparer.OrdinalIgnoreCase);
            foreach (var (k, v) in given)
                values[k] = v is JsonValue jv && jv.TryGetValue<string>(out var s) ? s
                    : v is JsonValue b && b.TryGetValue<bool>(out var flag) ? (flag ? "True" : "False")
                    : v?.ToJsonString() ?? "";
        }
        return values;
    }

    async Task<JsonObject> ScriptCommandAsync(IntPtr caller, string name, JsonObject args) {
        string Arg(string key) => args[key] is JsonValue v && v.TryGetValue<string>(out var s) ? s
            : throw new ScriptError("bad_arguments", $"{name}: argument \"{key}\" must be a string");
        string? OptArg(string key) => args[key] is null ? null : Arg(key);
        void NotAsking() { if (asking) throw new ScriptError("busy", $"{name}: dAHKxodus is waiting for the user (a dialog is open)"); }
        if (!pageReady || web.CoreWebView2 == null) throw new ScriptError("closed", $"{name}: dAHKxodus is still starting");

        switch (name) {
            case "appVersion": return Ok(Version);
            case "path": return Ok(current);
            case "name": return Ok(DocName);
            case "modified": return Ok(recovered || await IsDirtyAsync());
            case "setStatus": SendStatus(Arg("text")); return Ok(null);
            case "log": Log("script: " + Arg("text")); return Ok(null);
            case "subscribe":
            case "unsubscribe":
                var ev = Arg("event");
                if (!subscribers.TryGetValue(caller, out var set)) subscribers[caller] = set = new(StringComparer.OrdinalIgnoreCase);
                if (name == "subscribe") set.Add(ev); else set.Remove(ev);
                if (set.Count == 0) subscribers.Remove(caller);
                return Ok(null);
            case "commands":
                var list = await PageCallAsync("window.dax.commands()") as JsonArray ?? new JsonArray();
                foreach (var c in HostCommands) {
                    var info = new JsonObject {
                        ["name"] = c.name, ["group"] = c.group, ["description"] = c.description,
                        ["args"] = new JsonObject(c.args.Select(a => KeyValuePair.Create(a, (JsonNode?)(a.StartsWith("values") ? "object or string" : "string")))),
                        ["order"] = new JsonArray(c.args.Select(a => (JsonNode?)a).ToArray()),
                    };
                    if (c.returns != null) info["returns"] = c.returns;
                    list.Add(info);
                }
                // (an extension's commands, but none that would hide one of the editor's)
                var editorNames = await EditorCommandNamesAsync();
                foreach (var c in ExtensionCommands.Where(c => !editorNames.Contains(c.Name)))
                    list.Add(new JsonObject {
                        ["name"] = c.Name, ["group"] = "extension", ["description"] = c.Tip != "" ? c.Tip : c.Label,
                        ["args"] = new JsonObject(c.Args.Select(a => KeyValuePair.Create(a, (JsonNode?)(a.StartsWith("values") ? "object or string" : "string")))),
                        ["order"] = new JsonArray(c.Args.Select(a => (JsonNode?)a).ToArray()),
                        ["returns"] = c.Call != null ? c.Returns : "true once it has run; false when it could not (a dialog was up, or it failed)",
                    });
                return Ok(list);
            case "new":
                NotAsking();
                var template = OptArg("template") ?? "";
                if (template != "" && !Path.IsPathRooted(template)) {
                    // (a name alone: the templates folder's file of that name, .dotx first, else one in its folders;
                    // Letters\Memo: the one in that folder)
                    template = Templates.Find(template) ?? Path.Combine(Templates.Folder, template);
                }
                if (template != "" && !File.Exists(template)) throw new ScriptError("refused", $"new: there is no template {template}");
                var newValues = MergeValues(name, args);
                if (!await CanDiscard(hooks: false)) return Ok(false);
                return Ok(await WaitForDocument(() => { if (template == "") { StartBlank(); return true; } return OpenFile(template, quiet: true, asNew: true, newValues); }));
            case "mergeFields": {
                var bytes = await SnapshotAsync() ?? throw new ScriptError("error", "mergeFields: the document could not be read");
                return Ok(new JsonArray(Merge.Scan(bytes).Select(f => (JsonNode?)new JsonObject {
                    ["name"] = f.Name, ["kind"] = f.Kind.ToString().ToLowerInvariant(), ["label"] = f.Label,
                    ["default"] = f.Default, ["yesNo"] = f.InCondition,
                }).ToArray()));
            }
            case "merge": {
                NotAsking();
                var mergeValues = MergeValues(name, args);
                var bytes = await SnapshotAsync() ?? throw new ScriptError("error", "merge: the document could not be read");
                var fields = Merge.Scan(bytes);
                if (fields.Count == 0) return Ok(false);
                byte[]? filled;
                if (mergeValues != null) filled = Merge.Fill(bytes, mergeValues);
                else {
                    var done = new TaskCompletionSource<byte[]?>();
                    var written = false;
                    BeginInvoke(() => done.SetResult(AskMerge(bytes, fields, MergeName, out written)));
                    filled = await done.Task;
                    if (written) return Ok(true);    // (to files: this window's document stays)
                    if (filled == null) return Ok(false);
                }
                // (this window's document becomes the merged one, untitled: the script goes on with it)
                return Ok(await ReplaceDocumentAsync(filled));
            }
            case "open":
                NotAsking();
                var path = Arg("path");
                if (!File.Exists(path)) throw new ScriptError("refused", $"open: there is no file {path}");
                if (!await CanDiscard(hooks: false)) return Ok(false);
                return Ok(await WaitForDocument(() => OpenFile(path, quiet: true)));
            case "save":
                NotAsking();
                var target = OptArg("path");
                return Ok(await SaveAsync(saveAs: false, target is null or "" ? null : Path.GetFullPath(target), hooks: false));
            case "exportPdf":
                NotAsking();
                var markup = OptArg("markup") ?? "";
                if (markup != "" && !PrintedPages.Layouts.Contains(markup, StringComparer.OrdinalIgnoreCase))
                    throw new ScriptError("bad_arguments", $"exportPdf: markup is \"balloons\" or \"endnotes\", not \"{markup}\"");
                return Ok(await ExportPdfAsync(Path.GetFullPath(Arg("path")), quiet: true, markup: markup.ToLowerInvariant()));
            case "saveCopy":
                NotAsking();
                var copyPath = Path.GetFullPath(Arg("path"));
                if (!Formats.Supported(copyPath)) throw new ScriptError("bad_arguments", "saveCopy: a copy is .html, .md, .txt, .rtf or .odt, not " + Path.GetExtension(copyPath));
                return Ok(await SaveCopyAsync(copyPath, quiet: true));
            case "print":
                NotAsking();
                BeginInvoke(Print);
                return Ok(null);
            case "close":
                BeginInvoke(Close);    // (after this answer)
                return Ok(null);
            case "closeDocument":
                NotAsking();
                return Ok(await CloseDocumentAsync());
            case "newWindow": {
                var file = OptArg("path") is { Length: > 0 } np ? Path.GetFullPath(np) : "";
                if (file != "" && !File.Exists(file)) throw new ScriptError("refused", $"newWindow: there is no file {file}");
                var window = OpenWindow(file, this);
                var ready = await Task.WhenAny(window.firstDocument.Task, Task.Delay(60000));
                if (ready != window.firstDocument.Task || !window.firstDocument.Task.Result)
                    throw new ScriptError("error", "newWindow: the new window did not get its document");
                return Ok((long)window.Handle);
            }
            case "compare": {
                NotAsking();
                string FileArg(string key) {
                    var value = OptArg(key) ?? "";
                    if (value == "") return "";
                    var full = Path.GetFullPath(value);
                    if (!File.Exists(full)) throw new ScriptError("refused", $"compare: there is no file {full}");
                    return full;
                }
                var originalFile = FileArg("original");
                var revisedFile = FileArg("revised");
                if (originalFile == revisedFile) throw new ScriptError("bad_arguments", "compare: original and revised are the same document");
                var author = OptArg("author") is { Length: > 0 } a ? a
                    : Settings.Get("Compare", "Author") is { Length: > 0 } last ? last : UserIdentity.Read().Name;
                var (counts, result) = await CompareAndOpenAsync(originalFile, revisedFile, author, CompareDialog.SavedOptions());
                return Ok(new JsonObject {
                    ["insertions"] = counts.Insertions, ["deletions"] = counts.Deletions, ["moves"] = counts.Moves,
                    ["formatting"] = counts.Formatting, ["total"] = counts.Total, ["window"] = (long)(result?.Handle ?? IntPtr.Zero),
                });
            }
            case "setView": {
                var v = new JsonObject();
                if (args["paginated"] is JsonValue pv)
                    v["paginated"] = pv.TryGetValue<bool>(out var pb) ? pb
                        : pv.TryGetValue<double>(out var pn) ? pn != 0
                        : pv.TryGetValue<string>(out var ps) && ps.Trim() is "1" or "true" or "True" or "on";
                if (args["zoom"] is JsonValue zv) {
                    if (zv.TryGetValue<double>(out var zn)) v["zoom"] = zn;
                    else if (zv.TryGetValue<string>(out var zs) && zs.Trim().ToLowerInvariant() is var zt) {
                        if (zt is "width" or "page") v["zoom"] = zt;
                        else if (double.TryParse(zt.TrimEnd('%'), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var zp))
                            v["zoom"] = zt.EndsWith('%') ? zp / 100 : zp;
                        else throw new ScriptError("bad_arguments", "setView: zoom is \"width\", \"page\" or a scale (1 = 100%)");
                    }
                }
                web.CoreWebView2.PostWebMessageAsJson(new JsonObject { ["type"] = "applyView", ["view"] = v }.ToJsonString());
                return Ok(null);
            }
            case "setTheme": {
                var themeArg = Arg("name").Trim();
                var chosen = AppTheme.All.FirstOrDefault(t => string.Equals(t.Name, themeArg, StringComparison.OrdinalIgnoreCase))
                    ?? throw new ScriptError("bad_arguments", "setTheme: the theme is one of " + string.Join(", ", AppTheme.All.Select(t => t.Name)));
                SetTheme(chosen, null);
                return Ok(null);
            }
            case "theme":
                return Ok(AppTheme.Current.Name);
            case "view": {
                var paginated = view != null && view.TryGetValue("Paginated", out var vp) && vp == "1";
                JsonNode? zoom = view != null && view.TryGetValue("Zoom", out var vz)
                    ? (double.TryParse(vz, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var zd) ? zd : vz)
                    : null;
                return Ok(new JsonObject { ["paginated"] = paginated, ["zoom"] = zoom });
            }
            case "snippets":
                var snippetKeys = Snippets.Hotkeys();
                return Ok(new JsonArray(Snippets.List().Select(sn => (JsonNode?)new JsonObject {
                    ["name"] = sn.Name, ["file"] = sn.File, ["kind"] = sn.Html ? "html" : "text", ["hotkey"] = snippetKeys.GetValueOrDefault(sn.File) ?? "",
                }).ToArray()));
            case "insertSnippet": {
                NotAsking();
                var sn = Snippets.Find(Arg("name")) ?? throw new ScriptError("refused", $"insertSnippet: there is no snippet \"{Arg("name")}\" in {Snippets.Folder}");
                return Ok(await InsertSnippetAsync(sn.File));
            }
            case "saveSnippet": {
                var snippetName = Arg("name").Trim();
                if (!Snippets.ValidName(snippetName)) throw new ScriptError("bad_arguments", $"saveSnippet: \"{snippetName}\" can't be a file name");
                var html = (await PageAwaitAsync("window.dax.exec(\"selectedHtml\")") as JsonObject)?["result"]?.ToString() ?? "";
                if (html == "") return Ok(false);
                var saved = Snippets.Save(snippetName, html);
                Log("snippet saved: " + saved);
                Everywhere(w => w.SendSnippets());
                return Ok(true);
            }
            case "hooks":
                var hookList = EventHooks.All();
                var hooksOff = EventHooks.Off();
                return Ok(new JsonArray(Enum.GetValues<HookEvent>().Select(ev => (JsonNode?)new JsonObject {
                    ["event"] = ev.ToString(), ["macro"] = hookList.GetValueOrDefault(ev.ToString()) ?? "", ["on"] = !hooksOff.Contains(ev.ToString()),
                }).ToArray()));
            case "setHook":
            case "hotstrings":
                return Ok(JsonSerializer.SerializeToNode(Hotstrings.All().Select(h => new { on = h.On, abbreviation = h.Abbreviation, options = h.Options, kind = h.Kind, inserts = h.Inserts })));
            case "expandHotstring": {
                var abbr = Arg("abbreviation");
                var h = Hotstrings.All().FirstOrDefault(x => x.Abbreviation == abbr) ?? throw new ScriptError("bad_arguments", $"{name}: there is no hotstring \"{abbr}\"");
                var (text, why) = Hotstrings.Expand(h);
                return text != null ? Ok(text) : throw new ScriptError("refused", why ?? "");
            }
            case "setHookOn":
                if (!EventHooks.TryParse(Arg("event"), out var hookEvent))
                    throw new ScriptError("bad_arguments", $"{name}: there is no event \"{Arg("event")}\" (events: {string.Join(", ", Enum.GetNames<HookEvent>())})");
                if (name == "setHook") EventHooks.Set(hookEvent, Arg("macro"));
                else {
                    var onArg = args["on"] as JsonValue ?? throw new ScriptError("bad_arguments", "setHookOn: argument \"on\" is missing");
                    var on = onArg.TryGetValue<bool>(out var bv) ? bv : onArg.TryGetValue<int>(out var iv) ? iv != 0
                        : onArg.TryGetValue<string>(out var sv) && sv.Trim() is "1" or "true" or "True" or "on";
                    EventHooks.SetOn(hookEvent, on);
                }
                Log($"script: hook {hookEvent} = \"{EventHooks.MacroFor(hookEvent)}\"{(EventHooks.IsOn(hookEvent) ? "" : " (off)")}");
                Everywhere(w => w.SendHooks());
                return Ok(null);
            case "measureDone":
                if (measureOut == "") break;
                var good = args["ok"] is JsonValue okv && (okv.TryGetValue<bool>(out var b) ? b : okv.TryGetValue<int>(out var i) && i == 1);
                Log($"measure: doc api {(good ? "ok" : "FAILED")}: {OptArg("text")}");
                measureDocDone?.TrySetResult(good);
                return Ok(null);
        }
        // An extension's command (one with an editor command's name stays the editor's).
        if (FindExtensionCommand(name) is { } extension && !(await EditorCommandNamesAsync()).Contains(name)) {
            NotAsking();
            if (extension.Call == null) return Ok(await RunExtensionCommandAsync(extension.Name));
            Log("extension: " + extension.Name + " (a script's call)");
            // (out of the call's message first, as Merge's dialog: a dialog the command shows is then an ordinary one)
            await Task.Yield();
            try {
                return Ok(await extension.Call(this, args));
            } catch (ExtensionCallError ex) {
                throw new ScriptError(ex.Code, ex.Message);
            }
        }
        // An editor command: the page runs it (ribbon.exec) and answers {result} or {error, code}; a command that takes
        // a while (paste) answers when it is done.
        var answer = await PageAwaitAsync($"window.dax.exec({JsonSerializer.Serialize(name)}, {args.ToJsonString()})") as JsonObject
            ?? throw new ScriptError("error", $"{name}: the editor did not answer");
        if (answer["error"] is JsonNode error)
            throw new ScriptError(answer["code"]?.GetValue<string>() ?? "error", error.GetValue<string>());
        return Ok(answer["result"]?.DeepClone());
    }

    // A script in the page; its value as JSON.
    async Task<JsonNode?> PageCallAsync(string script) => JsonNode.Parse(await web.CoreWebView2.ExecuteScriptAsync(script));

    // A script in the page whose value may be a promise: its value, once settled, as JSON (ExecuteScriptAsync answers
    // a promise as {}). Through DevTools' Runtime.evaluate, in the page's own world.
    async Task<JsonNode?> PageAwaitAsync(string script) {
        var json = await web.CoreWebView2.CallDevToolsProtocolMethodAsync("Runtime.evaluate",
            JsonSerializer.Serialize(new { expression = script, awaitPromise = true, returnByValue = true }));
        var reply = JsonNode.Parse(json);
        if (reply?["exceptionDetails"] is JsonNode failure)
            throw new ScriptError("error", failure["exception"]?["description"]?.ToString() ?? failure["text"]?.ToString() ?? "the page failed");
        return reply?["result"]?["value"]?.DeepClone();
    }

    // Starts an Open or a New and waits for the page to have the document.
    async Task<bool> WaitForDocument(Func<bool> start) {
        var wait = new TaskCompletionSource<bool>();
        documentWait = wait;
        if (!start()) { documentWait = null; return false; }
        var first = await Task.WhenAny(wait.Task, Task.Delay(180_000));
        if (documentWait == wait) documentWait = null;
        return first == wait.Task && wait.Task.Result;
    }

    // The page has a document (opened, or a new one): a script's Open or New is done, and scripts hear Opened.
    // Done when this window's first document is in the editor (Doc.NewWindow waits for it).
    readonly TaskCompletionSource<bool> firstDocument = new(TaskCreationOptions.RunContinuationsAsynchronously);

    void DocumentReady(bool ok) {
        documentNumber++;    // (first: what waits for the document may go on inside TrySetResult, and read it)
        documentWait?.TrySetResult(ok);
        documentWait = null;
        RaiseEvent("Opened", new JsonObject { ["path"] = current, ["fileName"] = DocName });
        ReportModified();
        if (!ok) return;
        // The hooks: Started once, when the first document is in; Opened for each document opened from a file.
        if (!startedHookRun && firstWindow) {
            startedHookRun = true;
            _ = RunHookAsync(HookEvent.Started, current);
            if (measureOut == "") _ = Hotstrings.RestartAsync(this, dir);    // (the list's script and the user's own file, when on)
        }
        firstDocument.TrySetResult(ok);
        if (current != "" && !newRequested) _ = RunHookAsync(HookEvent.Opened, current);
    }

    // Scripts' Modified event: when the document goes from saved to changed, or back.
    void ReportModified() {
        if (reportedModified == Changed) return;
        reportedModified = Changed;
        RaiseEvent("Modified", new JsonObject { ["modified"] = Changed });
    }

    bool Subscribed(string name) => subscribers.Values.Any(s => s.Contains(name));

    // Tells the scripts that asked for this event ("DAX6"); a script whose window has gone is forgotten.
    void RaiseEvent(string name, JsonObject? data = null) {
        if (!Subscribed(name)) return;
        var message = data ?? new JsonObject();
        message["event"] = name;
        var text = message.ToJsonString();
        foreach (var (window, events) in subscribers.ToList()) {
            if (!IsWindow(window)) { subscribers.Remove(window); continue; }
            if (events.Contains(name)) SendCopyData(window, DocEvent, text, 2000);
        }
    }

    // ---- Event hooks (host\Hooks.cs): a macro dAHKxodus runs by itself when something happens

    // Answers from dAHKxodus.ahk that the host itself waits for (a hook's macro started: its process id).
    readonly Dictionary<int, TaskCompletionSource<(bool ok, string text)>> pendingAhk = new();
    int nextAhk = 1_000_000;    // (apart from the page's ids)
    // The events whose macro is running: the event doesn't start it again meanwhile.
    readonly HashSet<HookEvent> hooksRunning = new();
    bool newRequested, startedHookRun, closingHook;
    // (measure runs) the hooks run: event, detail, how it went
    readonly List<string> hookRuns = new();

    // Asks dAHKxodus.ahk for something and waits for its answer (at most 10 s).
    async Task<(bool ok, string text)> AhkAsync(long tag, string text) {
        if (Ahk == IntPtr.Zero) return (false, Lang.T("bridge.notRunning"));
        var id = ++nextAhk;
        var done = new TaskCompletionSource<(bool, string)>();
        pendingAhk[id] = done;
        if (!SendCopyData(Ahk, tag, id + "\t" + text, 10000)) { pendingAhk.Remove(id); return (false, Lang.T("bridge.noAnswer")); }
        var first = await Task.WhenAny(done.Task, Task.Delay(10_000));
        pendingAhk.Remove(id);
        return first == done.Task ? done.Task.Result : (false, Lang.T("bridge.noAnswer"));
    }

    // The event's hook, if it has one switched on and not running already: its macro, told the event and the detail.
    // BeforeSave and Closing wait for it to end (at most EventHooks.WaitSeconds); the others only start it. force: Run
    // now in the dialog (switched off or not).
    async Task RunHookAsync(HookEvent e, string detail, string? macro = null) {
        var force = macro != null;
        macro ??= EventHooks.MacroFor(e);
        if (macro == "" || (!force && !EventHooks.IsOn(e)) || hooksRunning.Contains(e)) return;
        var path = EventHooks.PathOf(macro, dir);
        if (!File.Exists(path)) {
            Log($"hook {e}: no macro {path}");
            SendStatus("⚠ " + Lang.T("hooks.missing", e, macro));
            return;
        }
        hooksRunning.Add(e);
        try {
            Log($"hook {e}: {Path.GetFileName(path)} \"{detail}\"");
            var (ok, answer) = await AhkAsync(RunMacroTag, path + "\t" + e + "\t" + detail);
            if (!ok) {
                Log($"hook {e} not started: {answer}");
                SendStatus("⚠ " + Lang.T("hooks.failed", e, answer));
                hookRuns.Add($"{e} not started");
                return;
            }
            Process? process = null;
            try { if (int.TryParse(answer, out var pid)) process = Process.GetProcessById(pid); } catch (ArgumentException) { }    // (ended already)
            if (EventHooks.Waits(e) && process != null) {
                var ended = await Task.WhenAny(process.WaitForExitAsync(), Task.Delay(EventHooks.WaitSeconds * 1000));
                if (!process.HasExited) { Log($"hook {e}: still running after {EventHooks.WaitSeconds} s, not waited for"); SendStatus(Lang.T("hooks.slow", e, EventHooks.WaitSeconds)); }
            } else if (process != null) await process.WaitForExitAsync();
            hookRuns.Add($"{e} {detail}");
        } finally {
            hooksRunning.Remove(e);
        }
    }

    // The page saves through the host when a BeforeSave hook is on (it runs before the document's bytes are taken).
    // The list levels new lists start from (List levels > Also for new documents): a JSON array of levels, as the
    // editor's setListLevels takes them. A measure run starts from the engine's own.
    void SendListDefaults() {
        var levels = measureOut == "" ? Settings.Get("Lists", "Defaults") : "";
        if (levels != "") Send(new { type = "listDefaults", levels });
    }

    // Find's options (the find bar's Options menu: Match case, Find whole words only, Use wildcards...): [Find] Options,
    // the names of those that are on, comma-separated (matchCase,wholeWord,matchPrefix,matchSuffix,ignorePunctuation,
    // ignoreSpace,wildcards,regex). Sent when the page is ready and again when the window is active and they changed.
    // A measure run starts with none.
    string? sentFindOptions;

    void SendFindOptions() {
        var options = measureOut == "" ? Settings.Get("Find", "Options") : "";
        if (options == sentFindOptions) return;
        sentFindOptions = options;
        Send(new { type = "findOptions", options });
    }

    // Headline Case's word lists (Change Case > Headline Case): headline-case.txt beside the settings, as AhkWord's, to
    // be edited. Made with the editor's own lists the first time (the page sends them); sent to the page when it is
    // ready and when the window is active again after the file changed. A measure run uses the editor's own.
    static string HeadlineListsPath => Path.Combine(AppFolders.Roaming, "headline-case.txt");
    DateTime headlineListsTime;

    void SendHeadlineLists() {
        if (measureOut != "" || web.CoreWebView2 == null) return;
        try {
            if (!File.Exists(HeadlineListsPath)) { Send(new { type = "headlineLists", create = true }); return; }
            var time = File.GetLastWriteTimeUtc(HeadlineListsPath);
            if (time == headlineListsTime) return;
            headlineListsTime = time;
            Send(new { type = "headlineLists", text = File.ReadAllText(HeadlineListsPath) });
        } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) {
            Log("headline case: " + ex.Message);
        }
    }

    void SendHooks() {
        if (web.CoreWebView2 == null) return;
        Send(new { type = "hooks", beforeSave = EventHooks.MacroFor(HookEvent.BeforeSave) != "" && EventHooks.IsOn(HookEvent.BeforeSave) });
    }

    // The Macros tab's Event hooks...: a macro for each event; OK keeps them.
    // The Macros tab's Hotstrings...: the list and the user's own file; OK keeps them and starts the scripts again.
    void ShowHotstrings() {
        if (asking || measureOut != "") return;
        asking = true;
        try {
            using var dlg = new HotstringsDialog(Hotstrings.All(), Hotstrings.OwnFileOn, dir);
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            Hotstrings.Save(dlg.Result);
            Hotstrings.OwnFileOn = dlg.OwnFileResult;
            Log($"hotstrings saved ({dlg.Result.Count}, {dlg.Result.Count(h => h.On)} on; own file {(dlg.OwnFileResult ? "on" : "off")})");
        } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) {
            MessageBox.Show(this, Lang.T("macro.saveFailed", ex.Message), Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        } finally { asking = false; }
        _ = Hotstrings.RestartAsync(this, dir);
    }

    void ShowHooks() {
        if (asking || measureOut != "") return;
        asking = true;
        try {
            using var dlg = new EventHooksDialog(dir, (ev, macro) => _ = RunHookAsync(ev, ev == HookEvent.PdfExported ? "" : current, macro));
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            EventHooks.Save(dlg.Result, dlg.OffResult);
            Log("hooks: " + string.Join(", ", EventHooks.All().Select(p => $"{p.Key}={p.Value}{(EventHooks.IsOn(Enum.Parse<HookEvent>(p.Key)) ? "" : " (off)")}")));
        } finally { asking = false; }
        Everywhere(w => w.SendHooks());
    }

    // (Measure runs) tests\hook-check.ahk as the BeforeSave and Saved hooks; the page then saves as Ctrl+S does. The
    // BeforeSave hook types a mark at the end, which the saved file must have; then both must have run, in order.
    async Task MeasureHooks() {
        var script = Path.Combine(dir, "tests", "hook-check.ahk");
        EventHooks.Override = new(StringComparer.OrdinalIgnoreCase) { ["BeforeSave"] = script, ["Saved"] = script };
        hookRuns.Clear();
        SendHooks();
        Send(new { type = "measureReply", what = "hooksSet", ok = true });
        var until = DateTime.Now.AddSeconds(30);
        while (DateTime.Now < until && !hookRuns.Any(r => r.StartsWith("Saved"))) await Task.Delay(200);
        EventHooks.Override = new(StringComparer.OrdinalIgnoreCase);
        SendHooks();
        var file = Path.ChangeExtension(measureOut, ".host.docx");
        var marked = false;
        try {
            using var zip = System.IO.Compression.ZipFile.OpenRead(file);
            using var reader = new StreamReader(zip.GetEntry("word/document.xml")!.Open());
            marked = reader.ReadToEnd().Contains("[hook before save]");
        } catch (Exception ex) { Log("measure: hooks: " + ex.Message); }
        var order = string.Join(" | ", hookRuns);
        var good = marked && hookRuns.Count == 2 && hookRuns[0].StartsWith("BeforeSave") && hookRuns[1] == "Saved " + Path.GetFullPath(file);
        Log($"measure: hooks {(good ? "ok" : "FAILED")} (ran: {order}; BeforeSave's mark {(marked ? "in" : "NOT in")} the saved file)");
        Send(new { type = "measureReply", what = "hooks", ok = good });
    }

    // ---- Recorded macros

    // The recording's script: named and saved in the user's Macros folder (the program's may be read-only), where the
    // Macros tab lists it. The user may change the script first, or discard it.
    void SaveRecordedMacro(string script, Dictionary<string, string> taken) {
        if (asking) return;
        string name, hotkey;
        asking = true;
        try {
            using var dlg = new MacroDialog(Macros.UniqueName(Lang.T("macro.defaultName")), script, MacroHotkeys.All(), taken);
            if (dlg.ShowDialog(this) != DialogResult.OK) { SendStatus(Lang.T("macro.discarded")); return; }
            name = dlg.MacroName;
            hotkey = dlg.Hotkey;
            script = dlg.Script;
            var path = Macros.UserPath(name);
            if (File.Exists(path) && MessageBox.Show(this, Lang.T("macro.replace", name), "dAHKxodus",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) {
                SendStatus(Lang.T("macro.notSaved"));
                return;
            }
            Macros.Save(path, script, dir);
            // (its hotkey, or none: a macro it replaces loses its own; another macro may have given it up)
            var hotkeys = dlg.Hotkeys;
            if (hotkey == "") hotkeys.Remove(Path.GetFileName(path)); else hotkeys[Path.GetFileName(path)] = hotkey;
            MacroHotkeys.Save(hotkeys);
            Log($"macro recorded: {Path.GetFileName(path)} ({script.Split('\n').Length} lines){(hotkey != "" ? ", hotkey " + hotkey : "")}");
        } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) {
            Log("macro not saved: " + ex.Message);
            MessageBox.Show(this, Lang.T("macro.saveFailed", ex.Message), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        } finally { asking = false; }
        SendStatus(hotkey != "" ? Lang.T("macro.savedHotkey", name, hotkey) : Lang.T("macro.saved", name));
        Everywhere(w => w.SendMacros());
    }

    // The macros, with their hotkeys, for the page's Macros list, palette and keys; and the user's ribbon buttons, each
    // with its macro (path "": the macro is not there any more).
    void SendMacros() {
        if (web.CoreWebView2 == null) return;
        var entries = Macros.List(dir);
        var buttons = RibbonButtons.All().Select(b => {
            var m = Macros.Find(b.Macro, dir, entries);
            return new { label = b.Label, macro = b.Macro, path = m?.path ?? "", title = m?.title ?? "", hotkey = m?.hotkey ?? "" };
        }).ToArray();
        Send(new { type = "macros", entries, buttons });
    }

    // ---- Snippets (host\Snippets.cs): Insert > Snippets lists them; the page sends the selection's HTML to keep, and
    // the host reads a snippet back and pastes it (exec pasteHtml, Keep Source Formatting; a .txt one exec pasteText).

    void SendSnippets() {
        if (web.CoreWebView2 == null) return;
        var hotkeys = Snippets.Hotkeys();
        var entries = Snippets.List().Select(x => new { file = x.File, name = x.Name, html = x.Html, preview = x.Preview, hotkey = hotkeys.GetValueOrDefault(x.File) ?? "" }).ToArray();
        Send(new { type = "snippets", entries });
    }

    // A snippet at the caret, replacing the selection: true once the editor took it.
    async Task<bool> InsertSnippetAsync(string file, string hotkey = "") {
        var snippet = Snippets.List().FirstOrDefault(x => x.File.Equals(file, StringComparison.OrdinalIgnoreCase));
        if (snippet == null) {
            SendStatus(Lang.T("snippets.notFound", Path.GetFileNameWithoutExtension(file)));
            SendSnippets();
            return false;
        }
        try {
            var (html, content) = Snippets.Read(snippet);
            Log("snippet: " + snippet.File + (hotkey != "" ? $" (hotkey {hotkey})" : ""));
            var call = html
                ? "window.dax.exec(\"pasteHtml\", " + JsonSerializer.Serialize(new { html = content, formatting = "keep" }) + ")"
                : "window.dax.exec(\"pasteText\", " + JsonSerializer.Serialize(new { text = content }) + ")";
            var answer = await PageAwaitAsync(call) as JsonObject;
            if (answer?["result"] is JsonValue v && v.TryGetValue<bool>(out var done) && done) return true;
            Log($"snippet {snippet.File} not inserted: {answer?["error"]?.ToString() ?? "the editor refused it"}");
        } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ScriptError or ArgumentException) {
            Log($"snippet {snippet.File} not inserted: {ex.Message}");
        }
        SendStatus(Lang.T("snippets.notInserted", snippet.Name));
        return false;
    }

    // Save Selection as Snippet...: its name asked, then kept.
    void SaveSnippet(string html, string text) {
        if (asking) return;
        if (html == "") { SendStatus(Lang.T("snippets.noSelection")); return; }
        string file;
        asking = true;
        try {
            using var dlg = new SnippetNameDialog(text.Length > 200 ? text[..200] + "…" : text);
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            try { file = Snippets.Save(dlg.SnippetName, html); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) {
                MessageBox.Show(this, Lang.T("snippets.saveFailed", ex.Message), "dAHKxodus", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        } finally { asking = false; }
        Log($"snippet saved: {file} ({html.Length:N0} characters of HTML)");
        SendStatus(Lang.T("snippets.saved", Path.GetFileNameWithoutExtension(file)));
        Everywhere(w => w.SendSnippets());
    }

    // Manage Snippets...: insert, rename, delete; the list drawn again in every window after.
    void ManageSnippets() {
        if (asking) return;
        Snippets.Entry? insert;
        bool changed;
        asking = true;
        try {
            using var dlg = new SnippetsDialog();
            dlg.ShowDialog(this);
            insert = dlg.ToInsert;
            changed = dlg.Changed;
        } finally { asking = false; }
        if (changed) Everywhere(w => w.SendSnippets());
        if (insert != null) _ = InsertSnippetAsync(insert.File);
    }

    // (Measure runs) The page's selection (its HTML) kept as a snippet in the run's own folder, a text snippet beside
    // it; both inserted at the caret; then a rename takes the hotkey along. The page checks the document's text.
    async Task MeasureSnippets(string html) {
        var notes = new List<string>();
        var ok = true;
        void Check(string what, bool good) { notes.Add($"{what} {(good ? "ok" : "FAILED")}"); ok &= good; }
        try {
            var file = Snippets.Save("Measure", html);
            File.WriteAllText(Path.Combine(Snippets.Folder, "Measure text.txt"), "plain line");
            var list = Snippets.List();
            Check("listed", list.Count == 2 && list[0].File == "Measure.html" && list[0].Html && !list[1].Html);
            Check("read back", Snippets.Read(list[0]).Content == html);
            Check("found by name", Snippets.Find("measure")?.File == "Measure.html" && Snippets.Find("Measure text")?.Html == false);
            Check("html inserted", await InsertSnippetAsync(file));
            Check("text inserted", await InsertSnippetAsync("Measure text.txt"));
            Snippets.SetHotkey(file, "Ctrl+Alt+9");
            var renamed = Snippets.Rename(list[0], "Measure 2");
            Check("rename keeps the hotkey", Snippets.HotkeyOf(renamed) == "Ctrl+Alt+9" && Snippets.HotkeyOf(file) == "");
            SendSnippets();
        } catch (Exception ex) { notes.Add("FAILED: " + ex.Message); ok = false; }
        Log("measure: snippets host " + string.Join(", ", notes));
        Send(new { type = "measureReply", what = "snippets", ok });
    }

    // The Macros tab's Ribbon buttons...: the user's own buttons, each a macro; OK keeps them.
    void ShowRibbonButtons() {
        if (asking || measureOut != "") return;
        asking = true;
        try {
            var files = Macros.List(dir).Select(x => x.key).Distinct(StringComparer.OrdinalIgnoreCase)
                .Order(StringComparer.OrdinalIgnoreCase).ToList();
            using var dlg = new RibbonButtonsDialog(files, RibbonButtons.All());
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            RibbonButtons.Save(dlg.Result);
            Log("ribbon buttons: " + string.Join(", ", RibbonButtons.All().Select(b => $"{b.Label}={b.Macro}")));
        } finally { asking = false; }
        Everywhere(w => w.SendMacros());
    }

    // The Macros tab's Hotkeys...: every macro with its hotkey; OK keeps what the user set.
    void ShowHotkeys(Dictionary<string, string> taken) {
        if (asking || measureOut != "") return;
        asking = true;
        try {
            // (the macros, then the snippets: one list, so a hotkey is never both a macro's and a snippet's)
            var macros = Macros.List(dir).GroupBy(x => x.key, StringComparer.OrdinalIgnoreCase).Select(g => g.OrderBy(x => x.user ? 0 : 1).First())
                .Select(x => (x.key, Macros.Shown(x), Lang.T(x.user ? "hotkeys.mine" : "hotkeys.program"))).ToList();
            var snippets = Snippets.List().Select(x => (Snippets.HotkeyPrefix + x.File, x.Name, Lang.T("hotkeys.snippet"))).ToList();
            var all = MacroHotkeys.All();
            foreach (var (file, keys) in Snippets.Hotkeys()) all[Snippets.HotkeyPrefix + file] = keys;
            using var dlg = new MacroHotkeysDialog(macros.Concat(snippets), all, taken);
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            // (only the macros and snippets there are: a hotkey of one deleted or renamed meanwhile goes)
            var names = macros.Select(x => x.Item1).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var snippetNames = snippets.Select(x => x.Item1).ToHashSet(StringComparer.OrdinalIgnoreCase);
            MacroHotkeys.Save(dlg.Result.Where(p => names.Contains(p.Key)).ToDictionary(p => p.Key, p => p.Value, StringComparer.OrdinalIgnoreCase));
            Snippets.SaveHotkeys(dlg.Result.Where(p => snippetNames.Contains(p.Key))
                .ToDictionary(p => p.Key[Snippets.HotkeyPrefix.Length..], p => p.Value, StringComparer.OrdinalIgnoreCase));
            Log("macro hotkeys: " + string.Join(", ", MacroHotkeys.All().Select(p => $"{p.Key}={p.Value}")));
            Log("snippet hotkeys: " + string.Join(", ", Snippets.Hotkeys().Select(p => $"{p.Key}={p.Value}")));
        } finally { asking = false; }
        Everywhere(w => { w.SendMacros(); w.SendSnippets(); });
    }

    // A macro of the user's (not one that came with the program), to the Recycle Bin once the user says yes.
    void DeleteMacro(string path) {
        if (asking) return;
        var name = Path.GetFileNameWithoutExtension(path);
        var entry = Macros.List(dir).FirstOrDefault(m => m.user && string.Equals(m.path, path, StringComparison.OrdinalIgnoreCase));
        if (entry == null) { SendStatus(Lang.T("macro.notYours", name)); return; }
        asking = true;
        try {
            if (MessageBox.Show(this, Lang.T("macro.deleteAsk", name), "dAHKxodus", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            try {
                Microsoft.VisualBasic.FileIO.FileSystem.DeleteFile(path, Microsoft.VisualBasic.FileIO.UIOption.OnlyErrorDialogs,
                    Microsoft.VisualBasic.FileIO.RecycleOption.SendToRecycleBin);
            } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or OperationCanceledException) {
                Log("macro not deleted: " + ex.Message);
                return;
            }
        } finally { asking = false; }
        Log("macro deleted: " + Path.GetFileName(path));
        // (its hotkey goes too, unless a macro of the same key is left in the program's folder)
        if (!Macros.List(dir).Any(x => string.Equals(x.key, entry.key, StringComparison.OrdinalIgnoreCase)))
            MacroHotkeys.Set(entry.key, "");
        SendStatus(Lang.T("macro.deleted", name));
        Everywhere(w => w.SendMacros());
    }

    // (Measure runs) Macro subfolders: logs\measure-macros added as an extension's folder ("Measure"), its subfolder Sub
    // a section "Measure / Sub" with Insert date.ahk (the program's name: kept apart, the hotkey the program's) and
    // Moved.ahk (its hotkey kept by the bare name "Moved.ahk", as before a move; it types a line through `#Include <Doc>`,
    // the Lib copy UpdateLibs keeps in Sub). The page checks the list and runs Moved; here, the keys and the copies.
    void MeasureMacroFolder() {
        var root = Path.Combine(dir, "logs", "measure-macros");
        var checks = new List<string>();
        try {
            if (Directory.Exists(root)) Directory.Delete(root, true);
            var sub = Path.Combine(root, "Sub");
            Directory.CreateDirectory(sub);
            Macros.Save(Path.Combine(sub, "Insert date.ahk"), "#Requires AutoHotkey v2.0\n#Include <Doc>\n; The measure run's: the program's name, in a section.\nDoc.InsertText(\"section date\")\n", dir);
            Macros.Save(Path.Combine(sub, "Moved.ahk"), "#Requires AutoHotkey v2.0\n#Include <Doc>\n; The measure run's: a macro in a section.\nDoc.InsertText(\"moved macro ran\")\n", dir);
            Directory.Delete(Path.Combine(sub, "Lib"), true);    // (UpdateLibs must make it again)
            Macros.AddFolder(root, "Measure");
            Macros.UpdateLibs(dir, root);
            checks.Add($"lib copies {(File.Exists(Path.Combine(root, "Lib", "Doc.ahk")) && File.Exists(Path.Combine(sub, "Lib", "Doc.ahk")) ? "ok" : "FAILED")}");
            var entries = Macros.List(dir);
            var moved = entries.FirstOrDefault(e => e.label == "Moved");
            checks.Add($"key {(moved?.key == "Measure\\Sub\\Moved.ahk" && moved.section == "Measure / Sub" ? "ok" : $"FAILED ({moved?.key} | {moved?.section})")}");
            checks.Add($"no Lib section {(!entries.Any(e => e.section.Contains("Lib")) ? "ok" : "FAILED")}");
            checks.Add($"bare name finds it {(Macros.Find("Moved.ahk", dir, entries)?.path == moved?.path ? "ok" : "FAILED")}");
            checks.Add($"full key finds it {(Macros.Find(moved?.key ?? "", dir, entries)?.path == moved?.path ? "ok" : "FAILED")}");
            var date = Macros.Find("Insert date.ahk", dir, entries);
            checks.Add($"same name kept apart {(date != null && date.section == "" && entries.Count(e => e.label == "Insert date") == 2 ? "ok" : "FAILED")}");
            checks.Add($"hook path {(EventHooks.PathOf("Moved.ahk", dir) == moved?.path ? "ok" : "FAILED")}");
        } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { checks.Add("FAILED (" + ex.Message + ")"); }
        Log("measure: macro folders: " + string.Join(", ", checks));
        _ = MeasureStartMacro(root);
        MeasureHotstrings();
        MeasureBlankFont();
        _ = MeasureWritePdfs();
        MeasureFilePattern();
    }

    // (Measure runs) Mail merge's File names box: its example, its tip, the ▾ menu of the data's columns and the row's
    // number, put in where the cursor is; the names a pattern makes.
    void MeasureFilePattern() {
        try {
            using var dlg = new MergeDialog("Measure pattern.docx", new List<MergeFieldInfo>(), "Measure pattern");
            dlg.UseData(new MergeTable { Name = "m", Columns = new() { "Last Name", "City" }, Rows = new() { new[] { "Smith", "Taos" } } });
            var menu = dlg.PatternMenu();
            var items = menu.Items.OfType<ToolStripMenuItem>().Select(i => i.Text).ToList();
            dlg.PatternBox.Text = " letter";
            dlg.PatternBox.SelectionStart = 0;
            ((ToolStripMenuItem)menu.Items[0]).PerformClick();
            menu.Dispose();
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var row = new Dictionary<string, string> { ["Last Name"] = "Smith", ["City"] = "Taos" };
            string name = Path.GetFileName(MergedFileName(Path.GetTempPath(), dlg.FilePattern, "T", row, 3, ".pdf", used));
            bool ok = items.SequenceEqual(new[] { "Last Name", "City", Lang.T("mergeData.patternNumber") }) && dlg.FilePattern == "{Last Name} letter"
                && dlg.PatternBox.PlaceholderText != "" && dlg.Tips.GetToolTip(dlg.PatternBox).Contains("{Column}") && dlg.Tips.GetToolTip(dlg.PatternBox).Contains("Measure pattern 1")
                && name == "Smith letter.pdf";
            Log($"measure: file pattern {(ok ? "ok" : $"FAILED ({string.Join("|", items)} / {dlg.FilePattern} / {name} / {dlg.Tips.GetToolTip(dlg.PatternBox)})")}");
        } catch (Exception ex) { Log("measure: file pattern FAILED (" + ex.Message + ")"); }
    }

    // (Measure runs) PDFs of documents' bytes (WritePdfsAsync, as an extension or a mail merge asks): each written, counted.
    async Task MeasureWritePdfs() {
        var folder = Path.Combine(dir, "logs", "measure-pdfs");
        try {
            Directory.CreateDirectory(folder);
            foreach (var old in Directory.GetFiles(folder, "*.pdf")) File.Delete(old);
            var blank = Templates.Blank("Times New Roman", 12);
            var items = new List<(byte[], string)> { (blank, Path.Combine(folder, "one.pdf")), (blank, Path.Combine(folder, "two.pdf")) };
            var counted = new List<int>();
            var done = await WritePdfsAsync(items, (n, all) => counted.Add(n * 10 + all));
            bool Pdf(string name) => File.Exists(Path.Combine(folder, name)) && File.ReadAllBytes(Path.Combine(folder, name)) is [0x25, 0x50, 0x44, 0x46, ..];
            Log($"measure: write pdfs {(done == 2 && Pdf("one.pdf") && Pdf("two.pdf") && string.Join(",", counted) == "12,22" && await WritePdfsAsync(new List<(byte[], string)>()) == 0 ? "ok" : $"FAILED ({done}, {string.Join(",", counted)})")}");
        } catch (Exception ex) { Log("measure: write pdfs FAILED (" + ex.Message + ")"); }
    }

    // (Measure runs) A blank document in the font and size Settings gives new documents: its defaults carry them.
    void MeasureBlankFont() {
        try {
            using var doc = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(new MemoryStream(Templates.Blank("Times New Roman", 12.5)), false);
            var rpr = doc.MainDocumentPart!.StyleDefinitionsPart!.Styles!.DocDefaults!.RunPropertiesDefault!.RunPropertiesBaseStyle!;
            bool ok = rpr.RunFonts?.Ascii?.Value == "Times New Roman" && rpr.RunFonts.HighAnsi?.Value == "Times New Roman" && rpr.FontSize?.Val?.Value == "25"
                && Templates.FontSize("10.5") == 10.5 && Templates.FontSize("10.3") == null && Templates.FontSize("abc") == null && Templates.FontSize("") == null;
            Log($"measure: blank font {(ok ? "ok" : "FAILED")}");
        } catch (Exception ex) { Log("measure: blank font FAILED (" + ex.Message + ")"); }
    }

    // (Measure runs) The Hotstrings list: what OK refuses, what a hotstring inserts, an extension's kind, the Doc calls'
    // list (a list of the run's own, never the user's).
    void MeasureHotstrings() {
        var checks = new List<string>();
        try {
            Hotstrings.Override = new();
            Hotstrings.AddKind(new("measureUpper", "Upper", h => h.Inserts == "none" ? (null, "nothing to make") : (h.Inserts.ToUpperInvariant(), null)) {
                Check = text => text.Contains('{') ? "no braces" : null,
            });
            Hotstring H(string a, string o = "", string k = "text", string i = "x", bool on = true) => new(on, a, o, k, i);
            int Count(params Hotstring[] list) => Hotstrings.Problems(list.ToList()).Count;
            checks.Add($"good options {(Count(H("a", "*"), H("b", "*?C B0"), H("c", "O Z K10 P2 SE T"), H("d", "C1 R0"), H("e", "S S0 b o")) == 0 ? "ok" : "FAILED")}");
            checks.Add($"bad options {(Count(H("a", "*1")) == 1 && Count(H("b", "Q")) == 1 && Count(H("c", ":")) == 1 ? "ok" : "FAILED")}");
            checks.Add($"abbreviations {(Count(H("")) == 1 && Count(H("a"), H("a")) == 1 && Count(H("a\tb")) == 1 && Count(H(new string('a', 41))) == 1 && Count(H("ab", i: " ")) == 1 ? "ok" : "FAILED")}");
            checks.Add($"kinds {(Count(H("a", k: "measureUpper", i: "{x}")) == 1 && Count(H("a", k: "noSuchKind")) == 1 && Count(H("a", k: "measureUpper")) == 0 ? "ok" : "FAILED")}");
            checks.Add($"expand {(Hotstrings.Expand(H("a", i: "Dear Sir")).Text == "Dear Sir" && Hotstrings.Expand(H("a", k: "measureUpper", i: "abc")).Text == "ABC"
                && Hotstrings.Expand(H("a", k: "measureUpper", i: "none")).Why == "nothing to make" && Hotstrings.Expand(H("a", k: "noSuchKind")).Text == null ? "ok" : "FAILED")}");
            Hotstrings.Save(new() { H("tst", "*", i: "Test text"), H("off", on: false) });
            checks.Add($"saved {(Hotstrings.All().Count == 2 && Hotstrings.All()[0].Options == "*" ? "ok" : "FAILED")}");
            var script = Hotstrings.Build(new() {
                H("t;x", "* C", i: "Dear Sir,`{Enter}"), H("c", "", "code", "Run(\"x\")\nMsgBox()", on: true) with { Everywhere = true },
                H("x", "X", "code", "MsgBox()"), H("u", "O", "measureUpper", "abc"), H("off", on: false) }, out var spans);
            checks.Add($"script {(script.Contains(":*C:t`;x::Dear Sir,``{Enter}") && script.Contains(":X:x::MsgBox()") && script.Contains("DaxExpand(\"u\", true)")
                && script.IndexOf("::c:: {") > 0 && script.IndexOf("::c:: {") < script.IndexOf("#HotIf DaxWindow()") && script.Contains("    Run(\"x\")") && !script.Contains(":off:") && spans.Count == 4 ? "ok" : "FAILED")}");
            checks.Add($"options ticked {(Hotstrings.WithOption("*?", "C", true) == "* ? C" && Hotstrings.HasOption("C1", "C") == false && Hotstrings.HasOption("* *0", "*") == false
                && Hotstrings.WithOption("B0 O", "B0", false) == "O" ? "ok" : "FAILED")}");
            // inserted as is: one quoted string, nothing in it AutoHotkey's (braces, quotes, ; and ` kept), O given
            var tags = "Made on { today }, by: \"x\";\n{ each b in list }`{Enter}";
            var literal = Hotstrings.Build(new() { H("pn", "O", "literal", tags) with { Everywhere = true } }, out _);
            checks.Add($"as is {(literal.Contains(":O:pn:: {") && literal.Contains("DaxInsert(\"Made on { today }, by: `\"x`\"`;`n{ each b in list }``{Enter}\", true)")
                && !literal.Contains("#HotIf DaxWindow()") && Hotstrings.Expand(H("pn", k: "literal", i: tags)).Text == tags
                && Count(H("pn", "X", "literal", "x")) == 1 && Count(H("pn", "", "literal", tags)) == 0 ? "ok" : "FAILED")}");
            checks.Add($"x needs code {(Count(H("a", "X")) == 1 && Count(H("a", "X", "code", "a\nb")) == 1 && Count(H("a", "X", "code", "MsgBox()")) == 0 ? "ok" : "FAILED")}");
        } catch (Exception ex) { checks.Add("FAILED (" + ex.Message + ")"); }
        Log("measure: hotstrings: " + string.Join(", ", checks));
        _ = MeasureHotstringsLoad();
        // (the list stays the run's: tests\doc-check.ahk reads it through Doc.Hotstrings and Doc.ExpandHotstring)
    }

    // (Measure runs) An extension starts a macro itself (StartMacroAsync): one that ends at once, its process id back.
    async Task MeasureStartMacro(string root) {
        var path = Path.Combine(root, "Starts.ahk");
        try { Macros.Save(path, "#Requires AutoHotkey v2.0\n; The measure run's: started by StartMacroAsync, ends at once.\nExitApp\n", dir); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { Log("measure: start macro FAILED (" + ex.Message + ")"); return; }
        var pid = await StartMacroAsync(path);
        var none = await StartMacroAsync(Path.Combine(root, "No such macro.ahk"));
        Log($"measure: start macro {(pid > 0 && none == null ? "ok" : $"FAILED ({pid}, {none})")}");
    }

    // (Measure runs) AutoHotkey itself loads a list of every kind (/validate), and names the one it can't load.
    async Task MeasureHotstringsLoad() {
        Hotstrings.AhkPath = await AhkPathAsync();
        Hotstring H(string a, string o, string k, string i) => new(true, a, o, k, i);
        var good = new List<Hotstring> {
            H("t;x", "* C", "text", "Dear Sir,`{Enter} 50% {{} "), H("blk", "?", "code", "Run(\"notepad.exe\")\nMsgBox(\"x\")") with { Everywhere = true },
            H("one", "X", "code", "MsgBox(\"y\")"), H("u", "O", "measureUpper", "abc"), H("{", "B0 T", "text", "{"),
            H("pn", "", "literal", "This list (the \"Items\") ; 50% `n { today },\n{ each item in items }\n{ item.number }\n{ end }") with { Everywhere = true },
            // (AutoHotkey's own example of stacked hotstrings on one function, as written)
            H("btw cases", "", "script", ":C:BTW::\n:C:Btw::\n: :btw::\n    case_conform_btw(hs)\n    {\n        if (hs == \":C:BTW\")\n            Send \"BY THE WAY\"\n        else if (hs == \":C:Btw\")\n            Send \"By the way\"\n        else\n            Send \"by the way\"\n    }") with { Everywhere = true },
        };
        var bad = good.Append(H("oops", "", "code", "MsgBox(\"unclosed")).ToList();
        var goodSaid = await Task.Run(() => Hotstrings.Validate(good, dir));
        var badSaid = await Task.Run(() => Hotstrings.Validate(bad, dir));
        Log($"measure: hotstrings load {(goodSaid == null && badSaid != null && badSaid.Contains("\"oops\"") ? "ok" : $"FAILED ({goodSaid} / {badSaid})")}");
    }

    // (Measure runs) The recording goes to logs\measure-recorded.ahk, no dialog; measureRunRecorded replays it.
    void MeasureRecorded(string script) {
        var path = Path.Combine(dir, "logs", "measure-recorded.ahk");
        var ok = false;
        try {
            Macros.Save(path, script, dir);
            ok = true;
        } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { Log("measure: recorded macro not written: " + ex.Message); }
        Log($"measure: recorded macro {(ok ? "written" : "FAILED")}: {script.Replace("\r\n", "\n").Replace("\n", " | ")}");
        Send(new { type = "measureReply", what = "recorded", ok });
    }

    // (Measure runs) tests\doc-check.ahk drives this window through Doc.ahk and says how it went (measureDone).
    TaskCompletionSource<bool>? measureDocDone;
    async Task MeasureDocScript() {
        measureDocDone = new TaskCompletionSource<bool>();
        CallAhk(RunMacroTag, 0, Path.Combine(dir, "tests", "doc-check.ahk"));
        var first = await Task.WhenAny(measureDocDone.Task, Task.Delay(60_000));
        var ok = first == measureDocDone.Task && measureDocDone.Task.Result;
        if (first != measureDocDone.Task) Log("measure: doc api FAILED: tests\\doc-check.ahk did not finish in 60 s");
        Send(new { type = "measureReply", what = "docScript", ok });
    }
}

// The Macros tab's list: the .ahk files in the program's macros folder, in the user's (Macros beside settings.ini) and in
// the folders extensions add (Macros.AddFolder), each with its first comment line as its tip. A subfolder (one level;
// Lib never) is a section of the list: a heading, its macros under it; a folder of one name in the program's and the
// user's is one section, an extension's folder a section of its own (its subfolders "Extras / Tools"). A macro is known by
// its key, its path below its folder ("Insert date.ahk", "Tools\Report.ahk"; an extension's "Extras\Tools\Word check.ahk"),
// which hotkeys, event hooks and ribbon buttons keep; a bare name kept before still finds a macro moved into a subfolder.
static class Macros {
    /// user: one of the user's own (their Macros folder), which they may delete from the list. hotkey: its keys, or "".
    /// key: what settings keep it by. section: the heading it is listed under ("": none, at the top).
    public record Entry(string path, string label, string title, bool user, string hotkey, string key, string section);

    // The folders extensions added: (folder, section), in the order added.
    static readonly List<(string Folder, string Section)> extra = new();

    /// An extension's macros folder, listed after the program's and the user's as a section of its own (section: its
    /// heading, as "Extras"; its subfolders' "Extras / Tools"). Its macros start with `#Include` of Doc.ahk by a path of their
    /// own (the program's macros: "..\Doc.ahk"). Call it from DaxExtensions.Starting or Started; again changes nothing.
    public static void AddFolder(string folder, string section) {
        folder = Path.GetFullPath(folder);
        lock (extra) if (!extra.Any(x => string.Equals(x.Folder, folder, StringComparison.OrdinalIgnoreCase))) extra.Add((folder, section.Trim()));
    }

    public static List<Entry> List(string programFolder) {
        var list = new List<Entry>();
        var hotkeys = MacroHotkeys.All();
        (string, bool, string)[] roots;
        lock (extra) roots = new[] { (Path.Combine(programFolder, "macros"), false, ""), (UserFolder, true, "") }
            .Concat(extra.Select(x => (x.Folder, false, x.Section))).ToArray();
        var topLevel = new List<Entry>();
        var sections = new List<Entry>();
        foreach (var (folder, user, own) in roots) {
            if (!Directory.Exists(folder)) continue;
            string Key(string file) => (own != "" ? own + "\\" : "") + Path.GetRelativePath(folder, file);
            Entry Make(string file, string section) {
                var key = Key(file);
                var keys = hotkeys.GetValueOrDefault(key)
                    ?? (key.Contains('\\') ? hotkeys.GetValueOrDefault(Path.GetFileName(file)) : null) ?? "";    // (a bare name, kept before it moved)
                return new Entry(file, Path.GetFileNameWithoutExtension(file), Tip(file), user, keys, key, section);
            }
            foreach (var file in Directory.EnumerateFiles(folder, "*.ahk").Order(StringComparer.OrdinalIgnoreCase))
                (own == "" ? topLevel : sections).Add(Make(file, own));
            foreach (var sub in SubFolders(folder))
                foreach (var file in Directory.EnumerateFiles(sub, "*.ahk").Order(StringComparer.OrdinalIgnoreCase))
                    sections.Add(Make(file, (own != "" ? own + " / " : "") + Path.GetFileName(sub)));
        }
        // (a bare name's hotkey goes to one macro only: the top level's, if one has that name)
        var bare = topLevel.Select(e => e.key).ToHashSet(StringComparer.OrdinalIgnoreCase);
        sections = sections.Select(e => e.hotkey != "" && !hotkeys.ContainsKey(e.key) && bare.Contains(Path.GetFileName(e.path)) ? e with { hotkey = "" } : e).ToList();
        // (the program's and the user's sections by name, then the extensions', each in the order added)
        var order = roots.Select(r => r.Item3).ToList();
        list.AddRange(topLevel);
        list.AddRange(sections.OrderBy(e => order.IndexOf(e.section.Split(" / ")[0]) is var i && i > 0 ? i : 0)
            .ThenBy(e => e.section, StringComparer.OrdinalIgnoreCase));    // (stable: each section's own order kept)
        return list;
    }

    // A folder's subfolders listed as sections: one level, Lib (Doc.ahk's copy) and hidden ones never.
    static IEnumerable<string> SubFolders(string folder) =>
        Directory.EnumerateDirectories(folder).Where(d => !Path.GetFileName(d).Equals("Lib", StringComparison.OrdinalIgnoreCase)
            && !new DirectoryInfo(d).Attributes.HasFlag(FileAttributes.Hidden)).Order(StringComparer.OrdinalIgnoreCase);

    /// The macro a key names (as hotkeys, hooks and ribbon buttons keep it): the user's before the program's, then the
    /// extensions'; a bare name ("Report.ahk") kept before the macro moved into a subfolder still finds it. Null: none.
    public static Entry? Find(string key, string programFolder, List<Entry>? entries = null) {
        entries ??= List(programFolder);
        Entry? Best(IEnumerable<Entry> found) => found.OrderBy(e => e.user ? 0 : 1).FirstOrDefault();
        return Best(entries.Where(e => string.Equals(e.key, key, StringComparison.OrdinalIgnoreCase)))
            ?? (key.Contains('\\') ? null : Best(entries.Where(e => string.Equals(Path.GetFileName(e.path), key, StringComparison.OrdinalIgnoreCase))));
    }

    /// How a macro is named where its section matters (the Hotkeys and Ribbon buttons dialogs): "Tools / Report".
    public static string Shown(Entry e) => e.section == "" ? e.label : e.section + " / " + e.label;

    /// The user's own macros: recorded ones are saved here (Macros beside settings.ini).
    public static string UserFolder => Path.Combine(AppFolders.Roaming, "Macros");

    public static string UserPath(string name) => Path.Combine(UserFolder, name + ".ahk");

    /// "Recorded macro 3": the first number not taken in the user's folder.
    public static string UniqueName(string stem) {
        for (var i = 1; ; i++)
            if (!File.Exists(UserPath($"{stem} {i}"))) return $"{stem} {i}";
    }

    /// Writes a macro (CRLF, UTF-8 without BOM), and beside it Lib\Doc.ahk, a copy of the program's, so its
    /// `#Include <Doc>` finds Doc.ahk wherever the program is (AutoHotkey looks in the script's Lib folder first).
    public static void Save(string path, string script, string programFolder) {
        var folder = Path.GetDirectoryName(Path.GetFullPath(path))!;
        Directory.CreateDirectory(folder);
        UpdateLib(folder, programFolder);
        File.WriteAllText(path, script.Replace("\r\n", "\n").Replace("\n", "\r\n"), new System.Text.UTF8Encoding(false));
    }

    /// Keeps Lib\Doc.ahk current in the user's Macros folder and in each of its subfolders (`#Include <Doc>` looks only in
    /// the script's own Lib).
    public static void UpdateLibs(string programFolder, string? folder = null) {
        folder ??= UserFolder;
        UpdateLib(folder, programFolder);
        if (Directory.Exists(folder)) foreach (var sub in SubFolders(folder)) UpdateLib(sub, programFolder);
    }

    /// Keeps <folder>\Lib\Doc.ahk the same as the program's Doc.ahk (a newer dAHKxodus may have changed it).
    public static void UpdateLib(string folder, string programFolder) {
        var source = Path.Combine(programFolder, "Doc.ahk");
        if (!File.Exists(source) || !Directory.Exists(folder)) return;
        var lib = Path.Combine(folder, "Lib");
        var copy = Path.Combine(lib, "Doc.ahk");
        var bytes = File.ReadAllBytes(source);
        if (File.Exists(copy) && File.ReadAllBytes(copy).AsSpan().SequenceEqual(bytes)) return;
        Directory.CreateDirectory(lib);
        File.WriteAllBytes(copy, bytes);
    }

    static string Tip(string file) {
        try {
            foreach (var line in File.ReadLines(file).Take(30)) {
                var t = line.Trim();
                if (t.StartsWith(';')) return t.TrimStart(';').Trim();
            }
        } catch (IOException) { }
        return "";
    }
}

// The Docxodus engine, called by the page as chrome.webview.hostObjects.sync.engine (a COM object WebView2 hands to
// the page; each call blocks the page's script until it returns, as a WASM call does). Manifest() lists the bridge
// methods and their types; Call(method, argsJson) runs one (DocxodusNative.NativeSessionBridge has the wire forms).
// A result that is null, or an exception, comes back as text starting with a NUL character: "\0null", "\0error:...".
// WebView2 calls it on the window's thread, one call at a time. A session takes one caller at a time, so every call
// into the page's sessions, from any window or from the rendering ahead below, holds engineLock.
//
// Rendering ahead (PrefetchRanges): a long document opens window by window (editor.ts mountWindowed); once the first
// window is in, the page names the rest, and they are rendered in the background while the page places the ones before.
// The page's own RenderEditorRangeHtml call for a window then waits for that result instead of rendering it again.
// Only reads (Render*, List*, Get*) leave what is rendered ahead standing: any other call (an edit, a save, closing the
// session) cancels what has not been used, so nothing stale is ever handed out.
//
// Helper sessions: a large document's windows render on several sessions at once. Right after the page opens one
// (OpenSession), or with the early open below when there is one, helpers open in the background from the same bytes
// and settings; each is used only if its render plan
// is the page's session's to the byte, and only by its own thread, so it needs no lock. The engine renders a window the
// same in any of them (the anchors come from the content); the helpers' renders are byte-identical (tested on Skee99,
// 3,806 paragraphs). With server GC (vs\dAHKxodus.csproj) four sessions render about 4-5x as fast as one. Any call that
// is not a read closes the helpers: a helper opened from the file no longer matches an edited session.
[ComVisible(true)]
[ClassInterface(ClassInterfaceType.AutoDual)]
public class EngineHost {
    static readonly object engineLock = new();
    readonly Dictionary<string, (int n, double ms)> stats = new();
    // (the page's thread only; the background tasks complete the sources)
    readonly Dictionary<string, TaskCompletionSource<string>> ahead = new();
    CancellationTokenSource? aheadCancel;
    long aheadTicks, aheadCount, aheadOnMain, helpersUsed, helpersRefused;
    // How long the page's calls waited for the engine's lock (behind a window rendered ahead on its session), and how many did.
    long lockWaitTicks, lockWaits;
    // The helpers opened for the page's last session, until a PrefetchRanges takes them (the page's thread only).
    HelperBatch? helpers;

    // Helper sessions being opened for one session. Whoever claims the batch first closes it in the end: a
    // PrefetchRanges (State 1: its workers close each when done), or a call that is not a read or the 60 s timer
    // (State 2: closed as soon as they are open).
    sealed class HelperBatch(int main, Task<int[]> opened) {
        public readonly int Main = main;
        public readonly Task<int[]> Opened = opened;
        int state;
        public bool Claim() => Interlocked.CompareExchange(ref state, 1, 0) == 0;
        public void Drop() {
            if (Interlocked.CompareExchange(ref state, 2, 0) == 0)
                Opened.ContinueWith(t => CloseHelpers(t.Result), TaskScheduler.Default);
        }
    }

    const string RangeMethod = "DocxSessionBridge.RenderEditorRangeHtml";
    // Helpers only for a document whose OpenSession arguments are this long (base64: a .docx of about 220 KB): a
    // shorter one opens in a few windows, and the helpers would cost more than they save.
    const int HelperMinArgsLength = 300_000;
    // Half the logical processors less one, up to three (8: three helpers; 4: one; 2: none): the page's thread and
    // WebView2's renderer need theirs. (On an i5-3470, 4 cores, two helpers made Skee99 open in 15-16 s and its first
    // pages show after 3.4-4.2 s; one helper, 12.1 s and 2.6 s.) Once two helpers are at work, the page's own session
    // renders no more windows in the background, so its lock stays free for the page's calls; with one, it keeps
    // rendering (the page's GetVersion and ListComments then waited about 1.5 s on that i5, still the faster way).
    static readonly int HelperCount = Math.Clamp(Environment.ProcessorCount / 2 - 1, 0, 3);

    // Calls that take no lock: GetVersion reads one field of the session (a long; the session registry is a
    // ConcurrentDictionary), which only an edit changes, and edits come from the page's thread, as GetVersion does.
    // Behind the lock it waited for the window being rendered ahead: 0.7-1 s of Skee99's open on an i5-3470.
    static readonly HashSet<string> Lockless = ["DocxSessionBridge.GetVersion"];

    static string Raw(string method, string argsJson) =>
        DocxodusNative.NativeSessionBridge.Call(method, argsJson) ?? "\0null";
    static string Args(params object[] a) => System.Text.Json.JsonSerializer.Serialize(a);

    public string Manifest() => DocxodusNative.NativeSessionBridge.Manifest();

    public string Call(string method, string argsJson) {
        var t = Stopwatch.GetTimestamp();
        var name = method.Substring(method.IndexOf('.') + 1);
        try {
            if (method == RangeMethod && ahead.Count > 0 && TakeAhead(argsJson) is { } early) {
                name += " (ahead)";
                return early;
            }
            if (!(name.StartsWith("Render") || name.StartsWith("List") || name.StartsWith("Get"))) {
                CancelAhead();
                DropHelpers();
            }
            string result;
            Task<int[]>? earlyHelpers = null;
            if (name == "OpenSession" && TakeEarly(argsJson, out earlyHelpers) is { } early2) result = early2;
            else if (Lockless.Contains(method)) result = Raw(method, argsJson);
            else {
                var waiting = Stopwatch.GetTimestamp();
                lock (engineLock) {
                    var waited = Stopwatch.GetTimestamp() - waiting;
                    if (Stopwatch.GetElapsedTime(0, waited).TotalMilliseconds >= 5) { lockWaitTicks += waited; lockWaits++; }
                    result = Raw(method, argsJson);
                }
            }
            if (name == "OpenSession" && int.TryParse(result, out var handle) && handle > 0) {
                if (earlyHelpers != null) AdoptHelpers(handle, earlyHelpers);
                else if (HelperCount > 0 && argsJson.Length >= HelperMinArgsLength) AdoptHelpers(handle, OpenHelpers(argsJson));
            }
            return result;
        } catch (Exception ex) {
            MainForm.Log($"engine: {method} failed: {ex}");
            return "\0error:" + ex.GetType().Name + ": " + ex.Message;
        } finally {
            stats.TryGetValue(name, out var s);
            stats[name] = (s.n + 1, s.ms + Stopwatch.GetElapsedTime(t).TotalMilliseconds);
        }
    }

    // ---- Opening early: the host has a document's bytes before the page does (a file selected in File > Open's
    // dialog, host\OpenDialog.cs; a file on its way to the page, MainForm.OpenFile), so it starts the engine's
    // OpenSession on them itself, on another thread, with the settings the page's last OpenSession passed (the page's
    // first, a new window's blank document, comes before any file). The page's own OpenSession then takes that session
    // if it passes the same bytes and settings; else it opens its own as before. One at a time, for all windows (a file
    // may open in a new window); one nobody takes is closed after 60 s, or when another starts.
    sealed class Early(string b64, string settings, long started) {
        public readonly string B64 = b64, Settings = settings;
        public readonly long Started = started;
        public Task<int> Handle = Task.FromResult(0);
        // The helper sessions opened with it (null: a document too short for helpers), handed on to the page's
        // OpenSession that takes it: they are ready by the time the page asks for windows, where helpers opened after
        // that OpenSession let the page's own session render the first windows alone (2-4 of Skee99's 10 on an 8-core
        // machine).
        public Task<int[]>? Helpers;
        int state;
        public bool Claim() => Interlocked.CompareExchange(ref state, 1, 0) == 0;
        public void Drop() {
            if (Claim()) DropOpened();
        }
        // (claimed already: the sessions this early open opened, which nobody is going to use)
        public void DropOpened() {
            Handle.ContinueWith(t => { if (t.Result > 0) CloseHelpers([t.Result]); }, TaskScheduler.Default);
            Helpers?.ContinueWith(t => CloseHelpers(t.Result), TaskScheduler.Default);
        }
    }
    static readonly object earlyLock = new();
    static Early? early;
    static string? lastSettings;
    // (Base64 of a .docx of about 75 KB: a shorter one opens in a few milliseconds anyway.)
    const int EarlyMinLength = 100_000;

    /// Starts opening these bytes (base64) in the engine, unless they are already being opened.
    public static void BeginEarly(string b64, string why) {
        if (b64.Length < EarlyMinLength) return;
        lock (earlyLock) {
            if (early != null && early.B64 == b64) return;
            early?.Drop();
            early = null;
            if (lastSettings is not { } settings) return;
            var e = early = new Early(b64, settings, Stopwatch.GetTimestamp());
            e.Handle = Task.Run(() => {
                try { return int.TryParse(Raw("DocxSessionBridge.OpenSession", Args(b64, settings)), out var h) ? h : 0; }
                catch { return 0; }
            });
            var openArgs = Args(b64, settings);
            // (once it is open: opened alongside, they slowed it down, and the page waits for it)
            if (HelperCount > 0 && openArgs.Length >= HelperMinArgsLength)
                e.Helpers = e.Handle.ContinueWith(t => t.Result > 0 ? OpenHelpers(openArgs) : Task.FromResult(Array.Empty<int>()),
                    TaskScheduler.Default).Unwrap();
            e.Handle.ContinueWith(t => MainForm.Log($"engine: early open ({why}) ready after {Stopwatch.GetElapsedTime(e.Started).TotalMilliseconds:0} ms"), TaskScheduler.Default);
            Task.Delay(TimeSpan.FromSeconds(60)).ContinueWith(_ => { lock (earlyLock) if (early == e) early = null; e.Drop(); }, TaskScheduler.Default);
        }
    }

    /// A file selected in the Open dialog, or pointed at in the Recent list: read and opened early if it would reach
    /// the page as it is.
    public static void BeginEarlyFile(string path, string why = "selected in the Open dialog") {
        if (Path.GetExtension(path).ToLowerInvariant() is not (".docx" or ".docm")) return;
        Task.Run(() => {
            try {
                var info = new FileInfo(path);
                if (!info.Exists || info.Length * 4 / 3 < EarlyMinLength || info.Length > 200 * 1024 * 1024) return;
                BeginEarly(Convert.ToBase64String(File.ReadAllBytes(path)), why);
            } catch { }
        });
    }

    /// Drops the early open (the Open dialog was cancelled).
    public static void DropEarly() {
        lock (earlyLock) { if (early != null) MainForm.Log("engine: early open dropped (dialog cancelled)"); early?.Drop(); early = null; }
    }

    // The page's OpenSession: the session opened early for the same bytes and settings (waiting for it if it is still
    // opening), or null. Also remembers the settings for the next early open.
    static string? TakeEarly(string argsJson, out Task<int[]>? helpers) {
        helpers = null;
        string? b64, settings;
        try {
            using var args = System.Text.Json.JsonDocument.Parse(argsJson);
            var a = args.RootElement;
            if (a.GetArrayLength() < 2 || a[0].ValueKind != System.Text.Json.JsonValueKind.String) return null;
            b64 = a[0].GetString();
            settings = a[1].ValueKind == System.Text.Json.JsonValueKind.String ? a[1].GetString() : null;
        } catch (Exception ex) { MainForm.Log("engine: early open check failed: " + ex.Message); return null; }
        if (settings == null) { MainForm.Log("engine: OpenSession without settings"); return null; }        Early? e;
        lock (earlyLock) {
            lastSettings = settings;
            e = early;
            // (another document, such as a new window's blank one: the early open stays for the page it is meant for)
            if (e == null) {
                if (b64 is { Length: >= EarlyMinLength }) MainForm.Log("engine: no early open waiting");
                return null;
            }
            if (e.B64 != b64) {
                if (b64 is { Length: >= EarlyMinLength }) MainForm.Log($"engine: early open not used (other bytes: {b64.Length:N0} vs {e.B64.Length:N0} chars of base64)");
                return null;
            }
            early = null;
            if (e.Settings != settings) { e.Drop(); MainForm.Log("engine: early open not used (settings differ)"); return null; }
            if (!e.Claim()) { MainForm.Log("engine: early open already claimed"); return null; }
        }
        var ready = e.Handle.IsCompleted;
        var waited = Stopwatch.GetTimestamp();
        var handle = e.Handle.Result;
        MainForm.Log($"engine: OpenSession from the early open ({(ready ? "ready" : $"waited {Stopwatch.GetElapsedTime(waited).TotalMilliseconds:0} ms")}, started {Stopwatch.GetElapsedTime(e.Started).TotalMilliseconds:0} ms before"
            + (e.Helpers is { } h ? $"; {(h.IsCompleted ? $"{h.Result.Length} helpers ready" : "helpers still opening")})" : ")"));
        if (handle <= 0) { e.DropOpened(); return null; }
        helpers = e.Helpers;
        return handle.ToString();
    }

    // Helper sessions opened from these OpenSession arguments, in the background.
    static Task<int[]> OpenHelpers(string openArgs) => Task.Run(() => {
        var opened = new int[HelperCount];
        Parallel.For(0, HelperCount, i => {
            try { opened[i] = int.TryParse(Raw("DocxSessionBridge.OpenSession", openArgs), out var h) ? h : 0; } catch { }
        });
        return opened.Where(h => h > 0).ToArray();
    });

    // The page's session's helpers, until a PrefetchRanges takes them.
    void AdoptHelpers(int main, Task<int[]> opened) {
        DropHelpers();
        var batch = helpers = new HelperBatch(main, opened);
        // Helpers the page never asks for (a document that fits a few windows) do not stay open.
        Task.Delay(TimeSpan.FromSeconds(60)).ContinueWith(_ => batch.Drop(), TaskScheduler.Default);
    }

    // Close the helpers no PrefetchRanges has taken (those it took close when their windows are done or cancelled).
    void DropHelpers() {
        helpers?.Drop();
        helpers = null;
    }

    static void CloseHelpers(IEnumerable<int> helpers) {
        foreach (var h in helpers) try { Raw("DocxSessionBridge.CloseSession", Args(h)); } catch { }
    }

    // The page's PrefetchEditorRanges(handle, windowsJson, optionsJson): windowsJson is an array of the anchor-id JSON
    // strings the later RenderEditorRangeHtml calls will pass, in the order they will come.
    public void PrefetchRanges(int handle, string windowsJson, string optionsJson) {
        CancelAhead();
        var windows = System.Text.Json.JsonSerializer.Deserialize<string[]>(windowsJson) ?? [];
        var cancel = aheadCancel = new CancellationTokenSource();
        var work = new List<(string ids, TaskCompletionSource<string> done)>();
        foreach (var ids in windows) {
            var done = new TaskCompletionSource<string>(TaskCreationOptions.RunContinuationsAsynchronously);
            ahead[AheadKey(handle, ids, optionsJson)] = done;
            work.Add((ids, done));
        }
        int next = -1, helping = 0;
        // One worker per session, all taking the windows in order from one queue; the page's session (locked) only
        // until two helpers are at work.
        void Work(int session, bool locked) {
            for (int i; !(locked && Volatile.Read(ref helping) >= 2) && (i = Interlocked.Increment(ref next)) < work.Count;) {
                var (ids, done) = work[i];
                if (cancel.IsCancellationRequested) { done.TrySetCanceled(); continue; }
                try {
                    var t = Stopwatch.GetTimestamp();
                    string result;
                    if (locked) lock (engineLock) result = Raw(RangeMethod, Args(session, ids, optionsJson));
                    else result = Raw(RangeMethod, Args(session, ids, optionsJson));
                    Interlocked.Add(ref aheadTicks, Stopwatch.GetTimestamp() - t);
                    Interlocked.Increment(ref aheadCount);
                    if (locked) Interlocked.Increment(ref aheadOnMain);
                    done.TrySetResult(result);
                } catch (Exception ex) {
                    // (the page's own call renders that window again, and reports the error if it recurs)
                    done.TrySetException(ex);
                }
            }
        }
        // The helpers opened for this session join in as they are ready; from here on they are this prefetch's to close.
        var batch = helpers is { } b && b.Main == handle && b.Claim() ? b : null;
        if (batch != null) helpers = null;
        // Two or more already open (an early open's, from File > Open's dialog): the page's session renders nothing ahead
        // unless fewer than two of them pass the plan check. Started at once, it rendered the first two windows while
        // they were checked (about 100 ms), and the page's next calls (ListComments) waited behind them.
        var helpersFirst = batch != null && batch.Opened.IsCompletedSuccessfully && batch.Opened.Result.Length >= 2;
        if (!helpersFirst) Task.Run(() => Work(handle, true));
        if (batch == null) return;
        var mainPlan = new Lazy<string>(() => { lock (engineLock) return Raw("DocxSessionBridge.ListRenderedBlocks", Args(handle, true)); });
        batch.Opened.ContinueWith(t => {
            var toCheck = t.Result.Length;
            // (each helper once, when it passes or fails the check: after the last, the page's session takes over if needed)
            void Checked() {
                if (Interlocked.Decrement(ref toCheck) == 0 && helpersFirst && Volatile.Read(ref helping) < 2)
                    Task.Run(() => Work(handle, true));
            }
            foreach (var h in t.Result) Task.Run(() => {
                var accepted = false;
                try {
                    if (cancel.IsCancellationRequested) return;
                    if (Raw("DocxSessionBridge.ListRenderedBlocks", Args(h, true)) != mainPlan.Value) {
                        Interlocked.Increment(ref helpersRefused);
                        return;
                    }
                    accepted = true;
                    Interlocked.Increment(ref helpersUsed);
                    Interlocked.Increment(ref helping);
                    Checked();
                    Work(h, false);
                } catch { } finally {
                    if (!accepted) Checked();
                    CloseHelpers([h]);
                }
            });
        }, CancellationToken.None, TaskContinuationOptions.None, TaskScheduler.Default);
    }

    static string AheadKey(int handle, string ids, string options) => $"{handle}\n{ids}\n{options}";

    // The window rendered ahead for these arguments (waiting for it if it is still being rendered), or null: then the
    // call renders it itself.
    string? TakeAhead(string argsJson) {
        using var args = System.Text.Json.JsonDocument.Parse(argsJson);
        var a = args.RootElement;
        if (a.GetArrayLength() < 3 || a[0].ValueKind != System.Text.Json.JsonValueKind.Number) return null;
        var key = AheadKey(a[0].GetInt32(), a[1].GetString() ?? "", a[2].GetString() ?? "");
        if (!ahead.Remove(key, out var done)) return null;
        try { done.Task.Wait(); } catch { return null; }
        return done.Task.Result;
    }

    void CancelAhead() {
        aheadCancel?.Cancel();
        aheadCancel = null;
        foreach (var done in ahead.Values) done.TrySetCanceled();
        ahead.Clear();
    }

    // A pasted picture the page cannot read itself (paste-html.ts, resolvePasteImage): Word's clipboard HTML names its
    // pictures as files in the temporary folder (file:///C:/Users/.../AppData/Local/Temp/msohtmlclip1/01/clip_image001.png).
    // Answers a data: URL, or "" for anything else: only pictures in the temporary folder, up to 20 MB, are read.
    public string ReadPastedImage(string src) {
        try {
            if (!Uri.TryCreate(src, UriKind.Absolute, out var uri)) return "";
            if (uri.Scheme == Uri.UriSchemeHttps || uri.Scheme == Uri.UriSchemeHttp) return DownloadPastedImage(uri);
            if (!uri.IsFile) return "";
            var path = Path.GetFullPath(uri.LocalPath);
            var temp = Path.GetFullPath(Path.GetTempPath());
            if (!path.StartsWith(temp, StringComparison.OrdinalIgnoreCase)) return "";
            var type = Path.GetExtension(path).ToLowerInvariant() switch {
                ".png" => "image/png", ".jpg" or ".jpeg" => "image/jpeg", ".gif" => "image/gif", ".bmp" => "image/bmp",
                _ => "",
            };
            var info = new FileInfo(path);
            if (type == "" || !info.Exists || info.Length > 20 * 1024 * 1024) return "";
            return $"data:{type};base64,{Convert.ToBase64String(File.ReadAllBytes(path))}";
        } catch (Exception ex) {
            MainForm.Log($"paste: picture {src} not read: {ex.Message}");
            return "";
        }
    }

    // A picture on the web that the page could not fetch itself (the site does not let other pages read it): the host
    // downloads it, as Word does when it pastes a web page. 6 s and 20 MB at most; only images.
    static readonly System.Net.Http.HttpClient web = new() { Timeout = TimeSpan.FromSeconds(6) };
    static string DownloadPastedImage(Uri uri) {
        try {
            using var response = web.GetAsync(uri, System.Net.Http.HttpCompletionOption.ResponseHeadersRead).GetAwaiter().GetResult();
            var type = response.Content.Headers.ContentType?.MediaType ?? "";
            if (!response.IsSuccessStatusCode || !type.StartsWith("image/") || type == "image/svg+xml") return "";
            if (response.Content.Headers.ContentLength > 20 * 1024 * 1024) return "";
            var bytes = response.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult();
            return bytes.Length > 20 * 1024 * 1024 ? "" : $"data:{type};base64,{Convert.ToBase64String(bytes)}";
        } catch (Exception ex) {
            MainForm.Log($"paste: picture {uri} not downloaded: {ex.Message}");
            return "";
        }
    }

    // "engine N ms; Method Kx M ms; ..." since the last call (busiest first), then starts counting again.
    public string TakeStats() {
        var total = stats.Values.Sum(s => s.ms);
        var top = stats.OrderByDescending(kv => kv.Value.ms).Take(6).Select(kv => $"{kv.Key} {kv.Value.n}x {kv.Value.ms:0} ms").ToList();
        stats.Clear();
        var aheadText = "";
        if (Interlocked.Exchange(ref aheadCount, 0) is var n and > 0)
            aheadText = $"; rendered ahead: {n} windows ({Interlocked.Exchange(ref aheadOnMain, 0)} on the page's session), {Stopwatch.GetElapsedTime(0, Interlocked.Exchange(ref aheadTicks, 0)).TotalMilliseconds:0} ms of rendering"
                + $" on the page's session and {Interlocked.Exchange(ref helpersUsed, 0)} helpers"
                + (Interlocked.Exchange(ref helpersRefused, 0) is var refused and > 0 ? $" ({refused} helpers refused: plan differs)" : "");
        var waitText = lockWaits > 0
            ? $"; page calls waited for the engine {lockWaits}x {Stopwatch.GetElapsedTime(0, lockWaitTicks).TotalMilliseconds:0} ms" : "";
        lockWaits = lockWaitTicks = 0;
        return $"engine {total:0} ms; " + string.Join("; ", top) + aheadText + waitText;
    }
}

// Who is editing: the name and initials the editor stamps on comments and tracked changes. The first that has a name:
// settings.ini ([User] Name=, Initials=; host\Settings.cs says where it is), then Office's own user information (what
// Word stamps on the same machine), then the Windows account name. Initials are "" when nothing names them: the
// editor then takes them from the name, as Word does.
static class UserIdentity {
    public static (string Name, string Initials, string From) Read() {
        var name = Settings.Get("User", "Name");
        if (name != "") return (name, Settings.Get("User", "Initials"), "settings.ini");
        return ReadFallback();
    }

    /// Who the user is when settings.ini doesn't say (the Settings dialog shows it).
    public static (string Name, string Initials, string From) ReadFallback() {
        try {
            using var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\Common\UserInfo");
            var name = (key?.GetValue("UserName") as string)?.Trim() ?? "";
            if (name != "") return (name, (key?.GetValue("UserInitials") as string)?.Trim() ?? "", Lang.T("identity.office"));
        } catch { }
        return (Environment.UserName, "", Lang.T("identity.windows"));
    }
}
