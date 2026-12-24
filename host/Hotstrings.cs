// Hotstrings: abbreviations typed that become something else. They are AutoHotkey's own hotstrings, nothing taken away:
// every option, X included, replacement text sent as AutoHotkey sends it, code of any kind, anywhere or only in
// dAHKxodus. None are on at first; every abbreviation is the user's own (no prefix asked for). Two places, both the user's:
//   - The list (the Macros tab's Hotstrings…), kept in Hotstrings.json. dAHKxodus writes it out as an AutoHotkey script,
//     Hotstrings list.ahk (Build), each hotstring defined as one would write it by hand:
//       Text   :opts:abbr::replacement          (sent by AutoHotkey; {Enter}, ^ ! + # are keys unless T or R)
//       Code   :opts:abbr:: { code }            (any code: Run, FileMove, Doc calls ...); with X, :X:abbr::expression
//       As written  AutoHotkey source copied in as it is: stacked hotstrings, their own options, functions, #HotIf
//       Inserted as is  :opts:abbr:: { DaxInsert("text") }: the text exactly as written, nothing in it a key or AutoHotkey
//              (braces, quotes, ; and `): in dAHKxodus put in by the editor in one step (Doc.InsertText,
//              each line a paragraph), elsewhere typed as it is (SendText); the ending character given back unless O
//       an extension's kind (Hotstrings.AddKind, the extension's own): a body that asks dAHKxodus for the
//              text when typed (Doc.ExpandHotstring) and inserts it, giving back the ending character unless O
//     Each one works everywhere or only while a dAHKxodus window (not one of its dialogs) is active (#HotIf). OK checks
//     the script with AutoHotkey itself (/validate) before it is kept, naming the hotstring at fault.
//   - The user's own file (My hotstrings.ahk, beside it), an ordinary AutoHotkey v2 script, started with dAHKxodus when
//     "Run my hotstrings file" is ticked (off at first). An error in it is AutoHotkey's to show, and leaves the list working.
// Both start with the first window (once dAHKxodus.ahk is ready: it is AutoHotkey that runs them, as it runs macros),
// start again when OK changes them, and end with the last window. `#Include <Doc>` finds the Lib\Doc.ahk kept beside
// them. In AppFolders.Roaming\Hotstrings (an edition with folders of its own, its own).
//   settings.ini [Hotstrings]: OwnFile=1 (the user's file runs).
// Loaded by dAHKxodus.cs (#load).
using System.Diagnostics;
using System.Drawing;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Windows.Forms;

/// A hotstring of the list. Options: AutoHotkey's hotstring options ("*", "*?C", "X"). Kind: "text", "code", "script",
/// "literal" (inserted as is) or an extension's. Inserts: the replacement text, the code, or what the extension's kind makes the text from. Everywhere:
/// in any window (else only in dAHKxodus's; an extension's kind always only there).
public sealed record Hotstring(bool On, string Abbreviation, string Options, string Kind, string Inserts, bool Everywhere = false);

/// A kind of hotstring an extension adds (Hotstrings.AddKind). Name: kept in the list ("field"). Label: shown in the
/// Kind column. Expand: what a hotstring inserts now, or why it can't (Text null). Check: what is wrong with what it
/// inserts (null: nothing), when OK is pressed. Pick: a button beside the editor (PickLabel) that fills in Inserts
/// (null back: nothing chosen).
public sealed record HotstringKind(string Name, string Label, Func<Hotstring, (string? Text, string? Why)> Expand) {
    public Func<string, string?>? Check { get; init; }
    public string? PickLabel { get; init; }
    public Func<IWin32Window, string?>? Pick { get; init; }
}

static class Hotstrings {
    public static string Folder => Path.Combine(AppFolders.Roaming, "Hotstrings");
    public static string FilePath => Path.Combine(Folder, "Hotstrings.json");
    public static string ListScript => Path.Combine(Folder, "Hotstrings list.ahk");
    public static string OwnFile => Path.Combine(Folder, "My hotstrings.ahk");
    public const string OptionsHelp = "https://www.autohotkey.com/docs/v2/Hotstrings.htm#Options";

    static readonly JsonSerializerOptions Json = new() {
        WriteIndented = true, PropertyNamingPolicy = JsonNamingPolicy.CamelCase, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
    };

    // ---- kinds

    static readonly List<HotstringKind> kinds = new() {
        new("text", "", h => (h.Inserts, null)),
        new("code", "", h => (null, Lang.T("hot.codeRuns"))),
        new("script", "", h => (null, Lang.T("hot.scriptRuns"))),
        new("literal", "", h => (h.Inserts, null)),
    };

    /// The kinds: "text", "code", "script" (AutoHotkey as written) and "literal" (inserted as is), then the extensions', in the order added.
    public static IReadOnlyList<HotstringKind> Kinds { get { lock (kinds) return kinds.ToList(); } }

    /// Adds a kind of hotstring (or replaces the one of its name). Call it from DaxExtensions.Starting or Started.
    public static void AddKind(HotstringKind kind) {
        if (!Regex.IsMatch(kind.Name, "^[a-z][A-Za-z0-9]*$") || IsOwn(kind.Name))
            throw new ArgumentException($"a hotstring kind's name is a word in lowerCamel, not \"text\", \"code\", \"script\" or \"literal\": \"{kind.Name}\"");
        lock (kinds) {
            var i = kinds.FindIndex(k => k.Name == kind.Name);
            if (i >= 0) kinds[i] = kind; else kinds.Add(kind);
        }
    }

    public static HotstringKind? Kind(string name) { lock (kinds) return kinds.FirstOrDefault(k => k.Name == name); }

    static bool IsOwn(string kind) => kind is "text" or "code" or "script" or "literal";

    public static string KindLabel(HotstringKind k) => k.Name switch { "text" => Lang.T("hot.kindText"), "code" => Lang.T("hot.kindCode"), "script" => Lang.T("hot.kindScript"), "literal" => Lang.T("hot.kindLiteral"), _ => k.Label };

    // ---- the list

    /// (Measure runs) a list of their own, never the user's: kept here, not written.
    public static List<Hotstring>? Override { get; set; }

    public static List<Hotstring> All() {
        if (Override != null) return Override.ToList();
        try {
            if (File.Exists(FilePath) && JsonSerializer.Deserialize<List<Hotstring?>>(File.ReadAllText(FilePath), Json) is { } list)
                return list.OfType<Hotstring>().Where(h => !string.IsNullOrWhiteSpace(h.Abbreviation))
                    .Select(h => h with { Options = h.Options ?? "", Kind = h.Kind ?? "text", Inserts = h.Inserts ?? "" }).ToList();
        } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException) {
            MainForm.Log("hotstrings not read: " + ex.Message);
        }
        return new();
    }

    public static void Save(List<Hotstring> list) {
        if (Override != null) { Override = list.ToList(); return; }
        Directory.CreateDirectory(Folder);
        File.WriteAllText(FilePath, JsonSerializer.Serialize(list, Json), new UTF8Encoding(false));
    }

    // ---- options

    /// AutoHotkey's hotstring options (Hotstrings.htm#Options): * ? B C O R T Z X, with 0 (or C1) where it has one, Kn,
    /// Pn, S, SI/SP/SE; spaces between them allowed.
    static readonly Regex OptionToken = new(@"\*0?|\?0?|B0?|C[01]?|O0?|R0?|T0?|Z0?|X|K-?\d+|P\d+|S[IPE0]?", RegexOptions.IgnoreCase);

    public static bool OptionsAreValid(string options) => OptionToken.Replace(options, "").Trim() == "";

    /// Whether the options have this one (as written, case aside), not turned off by a later one ("*" in "* *0": no).
    public static bool HasOption(string options, string option) {
        bool on = false;
        foreach (Match m in OptionToken.Matches(options)) {
            var t = m.Value.ToUpperInvariant();
            if (t == option.ToUpperInvariant()) on = true;
            else if (Family(t) == Family(option.ToUpperInvariant())) on = false;
        }
        return on;
    }

    /// The options with this one put in, or taken out (a C1 stays when C is taken out, and goes when C is put in).
    public static string WithOption(string options, string option, bool on) {
        var family = Family(option.ToUpperInvariant());
        var kept = OptionToken.Matches(options).Select(m => m.Value).Where(t => Family(t.ToUpperInvariant()) != family).ToList();
        if (on) kept.Add(option);
        return string.Join(" ", kept);
    }

    // which options undo each other: * and *0, B and B0, C, C0 and C1, ...; SI, SP and SE one family, S and S0 another
    static string Family(string token) => token switch {
        "SI" or "SP" or "SE" => "S-mode",
        "S" or "S0" => "S",
        _ when token.Length > 0 && token[0] is 'K' or 'P' => token[..1],
        _ => token.TrimEnd('0', '1'),
    };

    // ---- problems

    /// What is wrong with the list, a sentence each (none: it can be written). AutoHotkey's own check comes after (OK).
    public static List<string> Problems(List<Hotstring> list) {
        var problems = new List<string>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (var h in list) {
            var a = h.Abbreviation;
            if (a.Trim() == "") { problems.Add(Lang.T("hot.noAbbr")); continue; }
            if (h.Kind == "script") {    // (AutoHotkey as written: a name for the list; AutoHotkey's check sees the rest)
                if (a.Length > 60 || a.IndexOfAny(['\n', '\r']) >= 0) problems.Add(Lang.T("hot.badName", a));
                if (!seen.Add("script\u0001" + a)) problems.Add(Lang.T("hot.twice", a));
                if (h.Inserts.Trim() == "") problems.Add(Lang.T("hot.nothing", a));
                continue;
            }
            if (a.Length > 40 || a.IndexOfAny(['\n', '\r', '\t']) >= 0 || a.Contains("::") || a.EndsWith(':')) problems.Add(Lang.T("hot.badAbbr", a));
            // (one of each abbreviation and options: AutoHotkey would take the second for the first)
            if (!seen.Add(StripSpaces(h.Options).ToUpperInvariant() + "\u0001" + a)) problems.Add(Lang.T("hot.twice", a));
            if (!OptionsAreValid(h.Options)) problems.Add(Lang.T("hot.badOptions", a, h.Options));
            bool x = HasOption(h.Options, "X");
            if (h.Inserts.Trim() == "") problems.Add(Lang.T("hot.nothing", a));
            else if (Kind(h.Kind) is not { } k) problems.Add(Lang.T("hot.noKind", a, h.Kind));
            else if (x && h.Kind != "code") problems.Add(Lang.T("hot.xIsCode", a));
            else if (x && h.Inserts.Trim().Contains('\n')) problems.Add(Lang.T("hot.xOneLine", a));
            else if (k.Check?.Invoke(h.Inserts) is { } why) problems.Add($"\"{a}\": {why}");
        }
        return problems;
    }

    /// What a hotstring inserts now: its text, or why it can't (code: it runs, inserting nothing of dAHKxodus's).
    public static (string? Text, string? Why) Expand(Hotstring h) =>
        Kind(h.Kind) is { } k ? k.Expand(h) : (null, Lang.T("hot.noKind", h.Abbreviation, h.Kind));

    // ---- the script

    static string StripSpaces(string s) => Regex.Replace(s, @"\s+", "");

    // An abbreviation or replacement as a hotstring definition writes it: ` and ; escaped, line breaks and tabs as `n
    // and `t, spaces at either end as `s (AutoHotkey would drop them), a lone { as {{} (else it opens a body).
    static string Escape(string text, bool replacement) {
        var s = text.Replace("\r\n", "\n").Replace('\r', '\n').Replace("`", "``").Replace(";", "`;").Replace("\n", "`n").Replace("\t", "`t");
        var lead = s.Length - s.TrimStart(' ').Length;
        var trail = s.TrimStart(' ').Length - s.Trim(' ').Length;
        s = string.Concat(Enumerable.Repeat("`s", lead)) + s.Trim(' ') + string.Concat(Enumerable.Repeat("`s", trail));
        if (replacement && s == "{") s = "{{}";
        return s;
    }

    static string Quoted(string text) => "\"" + text.Replace("`", "``").Replace("\"", "`\"").Replace("\r", "`r").Replace("\n", "`n").Replace("\t", "`t") + "\"";

    // (inserted as is: line breaks as `n, and ; escaped too, never a comment's start)
    static string QuotedText(string text) => Quoted(text.Replace("\r\n", "\n").Replace('\r', '\n')).Replace(";", "`;");

    /// The list as an AutoHotkey script: the hotstrings that are on, those for everywhere first, then dAHKxodus's under
    /// #HotIf. lines: for each hotstring, the script's lines that are its own (first, last), to name it in an error.
    public static string Build(List<Hotstring> list, out List<(Hotstring H, int First, int Last)> lines) {
        var sb = new List<string> {
            "#Requires AutoHotkey v2.0",
            "#SingleInstance Force",
            "#Include <Doc>",
            "; Made by dAHKxodus from the Hotstrings list (Macros > Hotstrings…): changes here are lost when the list is saved.",
            "; Your own hotstrings belong in My hotstrings.ahk.",
            "Persistent",
            "DaxPid := 0",
            "try DaxPid := WinGetPID(\"ahk_id \" EnvGet(\"DAHKXODUS_HWND\"))",
            "if DaxPid",
            "    SetTimer(() => ProcessExist(DaxPid) || ExitApp(), 2000)    ; (ends with dAHKxodus)",
            "",
            "; one of dAHKxodus's windows active, not one of its dialogs (an owned window)",
            "DaxWindow(*) {",
            "    hwnd := DaxPid ? WinActive(\"ahk_pid \" DaxPid) : 0",
            "    return hwnd && !DllCall(\"GetWindow\", \"ptr\", hwnd, \"uint\", 4, \"ptr\")",
            "}",
            "",
            "; an extension's kind: the text asked of dAHKxodus as typed, inserted, the ending character given back unless O",
            "DaxExpand(abbreviation, omitEnd) {",
            "    endChar := A_EndChar",
            "    Doc.Window := WinActive(\"A\")",
            "    try Doc.InsertText(Doc.ExpandHotstring(abbreviation) (omitEnd ? \"\" : endChar))",
            "    catch DocError as e {",
            "        ToolTip(e.Message)",
            "        SetTimer(() => ToolTip(), -3000)",
            "    }",
            "}",
            "",
            "; inserted as is: in dAHKxodus by the editor, one step, each line a paragraph; elsewhere typed as it is",
            "DaxInsert(text, omitEnd) {",
            "    text .= omitEnd ? \"\" : A_EndChar",
            "    if DaxWindow() {",
            "        Doc.Window := WinActive(\"A\")",
            "        try {",
            "            Doc.InsertText(text)",
            "            return",
            "        }",
            "    }",
            "    SendText(text)",
            "}",
            "",
        };
        var spans = new List<(Hotstring H, int First, int Last)>();
        var on = list.Where(h => h.On).ToList();
        var scripts = on.Where(h => h.Kind == "script").ToList();
        var everywhere = on.Where(h => h.Everywhere && IsOwn(h.Kind)).Except(scripts).ToList();
        var dax = on.Except(everywhere).Except(scripts).ToList();
        void Write(Hotstring h) {
            int first = sb.Count + 1;
            var opts = StripSpaces(h.Options);
            var head = ":" + opts + ":" + Escape(h.Abbreviation, false) + "::";
            if (h.Kind == "text") sb.Add(head + Escape(h.Inserts, true));
            else if (h.Kind == "code" && HasOption(h.Options, "X")) sb.Add(head + h.Inserts.Trim());
            else {
                sb.Add(head + " {");
                if (h.Kind == "code") sb.AddRange(h.Inserts.Replace("\r\n", "\n").TrimEnd('\n').Split('\n').Select(l => "    " + l));
                else if (h.Kind == "literal") sb.Add($"    DaxInsert({QuotedText(h.Inserts)}, {(HasOption(h.Options, "O") ? "true" : "false")})");
                else sb.Add($"    DaxExpand({Quoted(h.Abbreviation)}, {(HasOption(h.Options, "O") ? "true" : "false")})");
                sb.Add("}");
            }
            spans.Add((h, first, sb.Count));
        }
        if (everywhere.Count > 0) { sb.Add("; everywhere"); everywhere.ForEach(Write); sb.Add(""); }
        if (dax.Count > 0) {
            sb.Add("; only in dAHKxodus");
            sb.Add("#HotIf DaxWindow()");
            dax.ForEach(Write);
            sb.Add("#HotIf");
        }
        // AutoHotkey as written: each under its own #HotIf (its own #HotIf lines rule inside it), the context reset after
        foreach (var h in scripts) {
            sb.Add("");
            sb.Add("; " + h.Abbreviation.Replace("\r", " ").Replace("\n", " "));
            sb.Add(h.Everywhere ? "#HotIf" : "#HotIf DaxWindow()");
            int first = sb.Count + 1;
            sb.AddRange(h.Inserts.Replace("\r\n", "\n").TrimEnd('\n').Split('\n'));
            spans.Add((h, first, sb.Count));
            sb.Add("#HotIf");
        }
        lines = spans;
        return string.Join("\r\n", sb) + "\r\n";
    }

    /// Writes a script beside Lib\Doc.ahk (kept current), UTF-8 with a BOM (AutoHotkey reads it so whatever the code page).
    static void WriteScript(string path, string text, string programFolder) {
        Directory.CreateDirectory(Folder);
        Macros.UpdateLib(Folder, programFolder);
        File.WriteAllText(path, text, new UTF8Encoding(true));
    }

    /// AutoHotkey, as dAHKxodus.ahk runs it (null until it has said: RestartAsync asks).
    public static string? AhkPath { get; set; }

    /// AutoHotkey's own check of the list as a script (/validate): null when it loads, else what AutoHotkey says, with
    /// the hotstring at fault named when the line is one of a hotstring's.
    public static string? Validate(List<Hotstring> list, string programFolder) {
        if (AhkPath is not { Length: > 0 } ahk || !File.Exists(ahk)) return Lang.T("hot.noAhk");
        var text = Build(list, out var lines);
        var path = Path.Combine(Folder, "Hotstrings list (check).ahk");
        try {
            WriteScript(path, text, programFolder);
            var psi = new ProcessStartInfo(ahk) { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true,
                StandardOutputEncoding = Encoding.UTF8, StandardErrorEncoding = Encoding.UTF8, WorkingDirectory = Folder };
            psi.ArgumentList.Add("/ErrorStdOut=UTF-8");
            psi.ArgumentList.Add("/validate");
            psi.ArgumentList.Add(path);
            using var p = Process.Start(psi)!;
            var output = p.StandardOutput.ReadToEndAsync();
            var errors = p.StandardError.ReadToEndAsync();
            if (!p.WaitForExit(15_000)) { try { p.Kill(); } catch (InvalidOperationException) { } return Lang.T("hot.checkSlow"); }
            if (p.ExitCode == 0) return null;
            var said = (output.Result + errors.Result).Replace(path, "").Trim();
            // (the line: AutoHotkey says "(60)", Keysharp "60:12:")
            var at = Regex.Match(said, @"\((\d+)\)|(?<!\S)(\d+):\d+:");
            if (at.Success && int.TryParse(at.Groups[1].Success ? at.Groups[1].Value : at.Groups[2].Value, out var line) && lines.FirstOrDefault(l => line >= l.First && line <= l.Last) is { H: { } h })
                return Lang.T("hot.checkFailedAt", h.Abbreviation, said);
            return Lang.T("hot.checkFailed", said);
        } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.ComponentModel.Win32Exception or InvalidOperationException) {
            return Lang.T("hot.checkFailed", ex.Message);
        } finally {
            try { File.Delete(path); } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        }
    }

    /// Whether the user's own file runs with dAHKxodus.
    public static bool OwnFileOn {
        get => Settings.Get("Hotstrings", "OwnFile").Trim() == "1";
        set => Settings.Update(() => Settings.Set("Hotstrings", "OwnFile", value ? "1" : "0"));
    }

    /// The user's own file, made if it isn't there yet (with how to write one), and Lib\Doc.ahk kept current beside it.
    public static string MakeOwnFile(string programFolder) {
        Directory.CreateDirectory(Folder);
        Macros.UpdateLib(Folder, programFolder);
        if (!File.Exists(OwnFile))
            File.WriteAllText(OwnFile, OwnFileStart.Replace("\r\n", "\n").Replace("\n", "\r\n"), new UTF8Encoding(false));
        return OwnFile;
    }

    const string OwnFileStart = """
        #Requires AutoHotkey v2.0
        #SingleInstance Force
        #Include <Doc>
        ; My hotstrings: an ordinary AutoHotkey v2 script. dAHKxodus starts it with itself while the Hotstrings dialog's
        ; "Run my hotstrings file" is ticked, again when you press OK there, and ends it with its last window.
        ; Anything AutoHotkey allows goes here: hotstrings with any options, #HotIf, code, hotkeys, timers.
        ; Doc talks to dAHKxodus (Doc.ahk lists the calls): Doc.Window := WinActive("A") sends them to the window typed in.

        ; Examples (remove the ; to use one):
        ; ::btw::by the way
        ; :X:xlx::Run("excel.exe")
        ; ::rotlogs:: {
        ;     FileMove(A_MyDocuments "\app.log", A_MyDocuments "\app " FormatTime(, "yyyy-MM-dd") ".log")
        ; }
        ; #HotIf WinActive("ahk_exe dAHKxodus.exe")
        ; ::sig:: {
        ;     Doc.Window := WinActive("A")
        ;     Doc.InsertText("Kind regards,`n" Doc.Name)
        ; }
        ; #HotIf

        """;

    // ---- running: the list's script while a hotstring is on, the user's file while ticked

    static int? listPid, ownPid;

    /// Hooks for tests: how a script is started and stopped (null: through the window, and by its process).
    public static Func<MainForm, string, Task<int?>>? StartScript { get; set; }
    public static Action<int>? StopScript { get; set; }

    /// Writes the list's script and starts it if a hotstring is on, and the user's file if ticked; each stopped first.
    public static async Task RestartAsync(MainForm form, string programFolder) {
        StopAll();
        AhkPath ??= await form.AhkPathAsync();
        var list = All();
        if (list.Any(h => h.On)) {
            try {
                WriteScript(ListScript, Build(list, out _), programFolder);
                listPid = await Start(form, ListScript);
            } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { MainForm.Log("hotstrings: not written: " + ex.Message); }
        } else MainForm.Log("hotstrings: none on");
        if (OwnFileOn && File.Exists(OwnFile)) {
            try { Macros.UpdateLib(Folder, programFolder); } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
            ownPid = await Start(form, OwnFile);
        }
    }

    static Task<int?> Start(MainForm form, string path) => StartScript != null ? StartScript(form, path) : form.StartMacroAsync(path);

    /// Ends both (the last window closing, or before they start again).
    public static void StopAll() {
        foreach (var pid in new[] { listPid, ownPid }.OfType<int>()) Stop(pid);
        listPid = ownPid = null;
    }

    static void Stop(int pid) {
        if (StopScript != null) { StopScript(pid); return; }
        try {
            using var p = Process.GetProcessById(pid);
            if (p.ProcessName.StartsWith("AutoHotkey", StringComparison.OrdinalIgnoreCase)) p.Kill();    // (only the script, never a process that took its id)
        } catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or System.ComponentModel.Win32Exception) { }
    }
}

/// The Macros tab's Hotstrings…: the list above (On ticked there), the selected one edited below it (abbreviation,
/// options as typed and as ticks for the usual ones, kind, everywhere, the replacement or code), Test and Check; the
/// user's own file (Run it, Edit it).
sealed class HotstringsDialog : Form {
    internal readonly DataGridView Grid = new() {
        AllowUserToAddRows = false, AllowUserToResizeRows = false, RowHeadersVisible = false, SelectionMode = DataGridViewSelectionMode.FullRowSelect,
        MultiSelect = false, Dock = DockStyle.Fill, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None,
        ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize,    // (the headers as tall as their text in the dialog's font)
        EditMode = DataGridViewEditMode.EditOnEnter,
    };
    internal readonly TextBox Abbreviation = new() { Width = 150 };
    internal readonly TextBox Options = new() { Width = 110 };
    // the kinds as radio buttons, every one in sight: Text, Code, then the extensions' (a kind none adds now, kept by its name)
    internal readonly FlowLayoutPanel KindBox = new() { AutoSize = true, Dock = DockStyle.Top, WrapContents = true, Padding = new Padding(0, 4, 0, 0) };
    readonly List<(RadioButton Button, string Name)> kindButtons = new();
    internal readonly CheckBox Everywhere = new() { AutoSize = true };
    internal readonly TextBox Inserts = new() { Multiline = true, AcceptsReturn = true, AcceptsTab = true, ScrollBars = ScrollBars.Both, WordWrap = false, Dock = DockStyle.Fill };
    readonly Label insertsLabel = new() { AutoSize = true, Margin = new Padding(0, 8, 0, 2) };
    readonly Button pick = new() { AutoSize = true, Visible = false, Margin = new Padding(8, 3, 0, 0) };
    readonly List<(CheckBox Box, string Option)> ticks = new();
    // (Test's and Check's answers: a few lines that scroll, never squeezing the list)
    readonly TextBox test = new() { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Dock = DockStyle.Bottom, Height = 64, BorderStyle = BorderStyle.None, TabStop = false };
    readonly Label abbrCaption = new() { AutoSize = true, Margin = new Padding(0, 7, 4, 0) };
    readonly Label optionsCaption = new() { AutoSize = true, Margin = new Padding(0, 7, 4, 0) };
    readonly FlowLayoutPanel tickRow = new() { AutoSize = true, Dock = DockStyle.Top, WrapContents = true, Padding = new Padding(0, 4, 0, 0) };
    internal readonly CheckBox OwnFile = new() { AutoSize = true, Margin = new Padding(0, 6, 0, 0) };
    readonly List<HotstringKind> kinds = Hotstrings.Kinds.ToList();
    readonly List<Hotstring> rows;
    readonly string programFolder;
    readonly Panel editor = new() { Dock = DockStyle.Bottom, Height = 250 };
    bool loading;

    public List<Hotstring> Result { get; private set; } = new();
    public bool OwnFileResult { get; private set; }

    public HotstringsDialog(List<Hotstring> list, bool ownFileOn, string programFolder) {
        AppTheme.Dress(this);    // (host\Theme.cs: the dialog in the theme)
        this.programFolder = programFolder;
        rows = list.ToList();
        Text = Lang.T("hot.title");
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = SystemFonts.MessageBoxFont ?? Font;
        ClientSize = new Size(960, 760);
        MinimumSize = new Size(780, 600);
        Padding = new Padding(12);

        var intro = new Label { Text = Lang.T("hot.intro"), AutoSize = true, MaximumSize = new Size(900, 0), Dock = DockStyle.Top, Padding = new Padding(0, 0, 0, 8) };

        // the list: what each one is at a glance; On ticked here
        Grid.Columns.Add(new DataGridViewCheckBoxColumn { Name = "On", HeaderText = Lang.T("hot.on"), Width = 44 });
        foreach (var (name, header, width) in new[] { ("Abbreviation", "hot.abbr", 130), ("Options", "hot.options", 80), ("Kind", "hot.kind", 120), ("Where", "hot.where", 110) })
            Grid.Columns.Add(new DataGridViewTextBoxColumn { Name = name, HeaderText = Lang.T(header), Width = width, ReadOnly = true });
        Grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Inserts", HeaderText = Lang.T("hot.inserts"), ReadOnly = true, AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
        foreach (var h in rows) Grid.Rows.Add();
        for (int i = 0; i < rows.Count; i++) ShowRow(i);
        Grid.CurrentCellChanged += (s, e) => { if (!loading) LoadEditor(); };
        Grid.CurrentCellDirtyStateChanged += (s, e) => { if (Grid.IsCurrentCellDirty && Grid.CurrentCell is DataGridViewCheckBoxCell) Grid.CommitEdit(DataGridViewDataErrorContexts.Commit); };
        Grid.CellValueChanged += (s, e) => {
            if (loading || e.RowIndex < 0 || e.ColumnIndex != 0) return;
            rows[e.RowIndex] = rows[e.RowIndex] with { On = Grid.Rows[e.RowIndex].Cells["On"].Value is true };
        };
        Grid.DataError += (s, e) => e.ThrowException = false;

        Button Small(string text, Action click) { var b = new Button { Text = text, AutoSize = true, Margin = new Padding(0, 0, 6, 0) }; b.Click += (s, e) => click(); return b; }
        var listButtons = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Bottom, WrapContents = false, Padding = new Padding(0, 6, 0, 0) };
        listButtons.Controls.AddRange([
            Small(Lang.T("hot.add"), () => AddRow(new Hotstring(true, "", "", "text", ""))),
            Small(Lang.T("hot.copy"), () => { if (Current() is { } h) AddRow(h with { Abbreviation = h.Abbreviation + "2" }); }),
            Small(Lang.T("hot.remove"), RemoveRow),
            Small(Lang.T("hot.test"), Test),
            Small(Lang.T("hot.check"), Check),
        ]);

        // the editor: the selected one
        KindBox.Controls.Add(new Label { Text = Lang.T("hot.kind"), AutoSize = true, Margin = new Padding(0, 4, 8, 0) });
        foreach (var name in kinds.Select(k => k.Name).Concat(rows.Select(h => h.Kind).Where(n => !kinds.Any(k => k.Name == n)).Distinct())) {
            var button = new RadioButton { Text = KindText(name), AutoSize = true, Margin = new Padding(0, 2, 14, 0) };
            button.CheckedChanged += (s, e) => { if (!button.Checked) return; ShowKind(); Edited(); };
            kindButtons.Add((button, name));
            KindBox.Controls.Add(button);
        }
        Everywhere.Text = Lang.T("hot.everywhere");
        var top = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Top, WrapContents = true };
        Abbreviation.Margin = Options.Margin = new Padding(0, 3, 14, 0);
        Everywhere.Margin = new Padding(0, 6, 0, 0);
        optionsCaption.Text = Lang.T("hot.options");
        top.Controls.AddRange([abbrCaption, Abbreviation, optionsCaption, Options, Everywhere]);

        var tip = new ToolTip();
        foreach (var (option, key) in new[] { ("*", "hot.optStar"), ("?", "hot.optQuestion"), ("C", "hot.optC"), ("B0", "hot.optB0"), ("O", "hot.optO"), ("T", "hot.optT"), ("R", "hot.optR"), ("Z", "hot.optZ"), ("X", "hot.optX") }) {
            var box = new CheckBox { Text = Lang.T(key) + " (" + option + ")", AutoSize = true, Margin = new Padding(0, 0, 12, 0) };
            box.CheckedChanged += (s, e) => { if (!loading) Options.Text = Hotstrings.WithOption(Options.Text, option, box.Checked); };
            ticks.Add((box, option));
            tickRow.Controls.Add(box);
        }
        var help = new LinkLabel { Text = Lang.T("hot.allOptions"), AutoSize = true, Margin = new Padding(0, 0, 0, 0) };
        help.LinkClicked += (s, e) => { try { Process.Start(new ProcessStartInfo(Hotstrings.OptionsHelp) { UseShellExecute = true }); } catch (System.ComponentModel.Win32Exception) { } };
        tickRow.Controls.Add(help);
        tip.SetToolTip(Options, Lang.T("hot.optionsTip"));

        var insertsHead = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Top, WrapContents = false };
        insertsHead.Controls.AddRange([insertsLabel, pick]);
        Inserts.Font = new Font(FontFamily.GenericMonospace, Font.SizeInPoints);
        var insertsHost = new Panel { Dock = DockStyle.Fill };
        insertsHost.Controls.Add(Inserts);
        editor.Controls.Add(insertsHost);
        editor.Controls.Add(insertsHead);
        editor.Controls.Add(tickRow);
        editor.Controls.Add(KindBox);
        editor.Controls.Add(top);
        var editorBox = new GroupBox { Text = Lang.T("hot.editor"), Dock = DockStyle.Fill, Padding = new Padding(8) };
        editor.Dock = DockStyle.Fill;
        editorBox.Controls.Add(editor);

        Abbreviation.TextChanged += (s, e) => Edited();
        Options.TextChanged += (s, e) => { if (!loading) { loading = true; SyncTicks(); loading = false; } Edited(); };
        Everywhere.CheckedChanged += (s, e) => Edited();
        Inserts.TextChanged += (s, e) => Edited();
        pick.Click += (s, e) => {
            if (SelectedKind()?.Pick is { } choose && choose(this) is { } chosen) Inserts.Text = chosen;
        };

        OwnFile.Text = Lang.T("hot.ownFile");
        OwnFile.Checked = ownFileOn;
        var editOwn = new Button { Text = Lang.T("hot.editOwn"), AutoSize = true, Margin = new Padding(10, 3, 0, 0) };
        editOwn.Click += (s, e) => EditOwnFile();
        var own = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Bottom, WrapContents = false, Padding = new Padding(0, 8, 0, 0) };
        own.Controls.AddRange([OwnFile, editOwn]);
        var ownNote = new Label { Text = Lang.T("hot.ownNote"), AutoSize = true, MaximumSize = new Size(900, 0), Dock = DockStyle.Bottom };

        var ok = new Button { Text = Lang.T("settings.ok"), AutoSize = true, MinimumSize = new Size(80, 0) };
        var cancel = new Button { Text = Lang.T("settings.cancel"), AutoSize = true, MinimumSize = new Size(80, 0), DialogResult = DialogResult.Cancel };
        ok.Click += (s, e) => Accept();
        var bottom = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Bottom, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(0, 10, 0, 0) };
        bottom.Controls.AddRange([cancel, ok]);
        AcceptButton = null;    // (Enter is a new line in the replacement or code)
        CancelButton = cancel;

        // (docked: Fill first, then the edges from the inside out)
        // the list above, the editor below, a divider between them to drag
        var split = new SplitContainer { Orientation = Orientation.Horizontal, Dock = DockStyle.Fill };
        split.Panel1.Controls.Add(Grid);
        split.Panel1.Controls.Add(listButtons);
        split.Panel1.Controls.Add(test);
        test.Visible = false;
        test.TextChanged += (s, e) => test.Visible = test.Text != "";    // (shown only with something to say)
        split.Panel2.Controls.Add(editorBox);
        // (the least each part keeps only once the dialog has its size: before, they don't fit and WinForms throws)
        Shown += (s, e) => {
            split.SplitterDistance = Math.Max(150, split.Height * 2 / 5);
            split.Panel1MinSize = Math.Min(150, split.Height / 3);
            split.Panel2MinSize = Math.Min(260, split.Height / 2);
        };
        Controls.Add(split);
        Controls.Add(intro);
        Controls.Add(ownNote);
        Controls.Add(own);
        Controls.Add(bottom);
        if (rows.Count > 0) Grid.CurrentCell = Grid.Rows[0].Cells["Abbreviation"];
        LoadEditor();
    }

    string KindText(string name) => kinds.FirstOrDefault(k => k.Name == name) is { } k ? Hotstrings.KindLabel(k) : name;

    string SelectedKindName() => kindButtons.FirstOrDefault(b => b.Button.Checked).Name ?? "text";

    HotstringKind? SelectedKind() => kinds.FirstOrDefault(k => k.Name == SelectedKindName());

    int Index => Grid.CurrentRow?.Index ?? -1;

    Hotstring? Current() => Index >= 0 && Index < rows.Count ? rows[Index] : null;

    void ShowRow(int i) {
        var h = rows[i];
        var r = Grid.Rows[i];
        var wasLoading = loading;
        loading = true;
        r.Cells["On"].Value = h.On;
        r.Cells["Abbreviation"].Value = h.Abbreviation;
        r.Cells["Options"].Value = h.Options;
        r.Cells["Kind"].Value = KindText(h.Kind);
        r.Cells["Where"].Value = Lang.T(h.Everywhere && h.Kind is "text" or "code" or "script" or "literal" ? "hot.whereAll" : "hot.whereDax");
        var first = h.Inserts.Replace("\r\n", "\n").Split('\n');
        r.Cells["Inserts"].Value = first[0] + (first.Length > 1 ? " …" : "");
        loading = wasLoading;
    }

    void AddRow(Hotstring h) {
        rows.Add(h);
        Grid.Rows.Add();
        ShowRow(rows.Count - 1);
        Grid.CurrentCell = Grid.Rows[^1].Cells["Abbreviation"];
        LoadEditor();
        Abbreviation.Focus();
        Abbreviation.SelectAll();
    }

    void RemoveRow() {
        if (Index < 0) return;
        var i = Index;
        rows.RemoveAt(i);
        Grid.Rows.RemoveAt(i);
        LoadEditor();
    }

    // the selected one into the editor (none: the editor greyed)
    void LoadEditor() {
        loading = true;
        var h = Current();
        editor.Enabled = h != null;
        Abbreviation.Text = h?.Abbreviation ?? "";
        Options.Text = h?.Options ?? "";
        foreach (var (button, name) in kindButtons) button.Checked = h != null && name == h.Kind;
        Everywhere.Checked = h?.Everywhere ?? false;
        Inserts.Text = (h?.Inserts ?? "").Replace("\r\n", "\n").Replace("\n", "\r\n");
        SyncTicks();
        ShowKind();
        test.Text = "";
        loading = false;
    }

    void SyncTicks() { foreach (var (box, option) in ticks) box.Checked = Hotstrings.HasOption(Options.Text, option); }

    // what the editor's parts mean for this kind: the replacement, the code or the text; Everywhere only for dAHKxodus's own kinds
    void ShowKind() {
        var k = SelectedKind();
        bool own = k?.Name is "text" or "code" or "script" or "literal" or null, script = k?.Name == "script";
        insertsLabel.Text = Lang.T(script ? "hot.script" : k?.Name == "code" ? "hot.code" : k?.Name == "literal" ? "hot.literal" : k?.Name == "text" || k == null ? "hot.replacement" : "hot.makesText");
        abbrCaption.Text = Lang.T(script ? "hot.name" : "hot.abbr");
        Everywhere.Enabled = own;
        // (as written: its options are in its own lines)
        Options.Enabled = optionsCaption.Enabled = tickRow.Enabled = !script;
        pick.Visible = k?.Pick != null && k.PickLabel != null;
        if (pick.Visible) pick.Text = k!.PickLabel!;
    }

    // the editor's values back into the selected one, and its row
    void Edited() {
        if (loading || Current() is null) return;
        rows[Index] = rows[Index] with {
            Abbreviation = Abbreviation.Text, Options = SelectedKindName() == "script" ? "" : Options.Text.Trim(), Kind = SelectedKindName(),
            Everywhere = Everywhere.Checked, Inserts = Inserts.Text.Replace("\r\n", "\n"),
        };
        ShowRow(Index);
    }

    /// The list as edited.
    internal List<Hotstring> Rows() => rows.ToList();

    /// For tests: why OK didn't close (null: it did); Unattended: no message box, and AutoHotkey's check left out.
    internal string? Refused { get; private set; }
    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    internal bool Unattended { get; set; }

    internal void Accept() {
        var problems = Hotstrings.Problems(rows);
        if (problems.Count == 0 && !Unattended && Hotstrings.Validate(rows, programFolder) is { } said) problems.Add(said);
        if (problems.Count > 0) {
            Refused = string.Join("\n", problems);
            if (!Unattended) MessageBox.Show(this, Refused, Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        Refused = null;
        Result = rows.ToList();
        OwnFileResult = OwnFile.Checked;
        DialogResult = DialogResult.OK;
    }

    // what the selected one inserts now
    void Test() {
        if (Current() is not { } h) return;
        var (text, why) = Hotstrings.Expand(h);
        test.Text = text != null ? Lang.T("hot.testShows", h.Abbreviation, text) : why ?? "";
    }

    // AutoHotkey's own check of the whole list
    void Check() {
        var problems = Hotstrings.Problems(rows);
        test.Text = problems.Count > 0 ? string.Join("\n", problems)
            : Hotstrings.Validate(rows, programFolder) is { } said ? said : Lang.T("hot.checkOk");
    }

    // the user's own file, made if new, in the editor Windows has for scripts (AutoHotkey's Edit), or Notepad
    void EditOwnFile() {
        string path;
        try { path = Hotstrings.MakeOwnFile(programFolder); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) {
            MessageBox.Show(this, Lang.T("macro.saveFailed", ex.Message), Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }
        try { Process.Start(new ProcessStartInfo(path) { UseShellExecute = true, Verb = "edit" }); }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or InvalidOperationException) {
            Process.Start(new ProcessStartInfo("notepad.exe") { ArgumentList = { path }, UseShellExecute = false });
        }
    }
}
