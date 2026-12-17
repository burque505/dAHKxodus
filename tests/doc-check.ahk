#Requires AutoHotkey v2.0
#SingleInstance Off
#NoTrayIcon
#Include "..\Doc.ahk"
; The measure run's check of Doc.ahk (tests\run-measure.ps1): dAHKxodus starts this script beside its window, as it
; starts a macro, near the end of the run. It drives the editor through Doc as a macro would, and reports what it found
; to the log (Doc.Exec("measureDone")), "doc api: ..." lines.

results := [], failed := false
Check(name, ok, detail := "") {
    global failed
    results.Push(name " " (ok ? "ok" : "FAILED") (detail != "" ? " (" detail ")" : ""))
    if !ok
        failed := true
}
ErrorCode(fn) {
    try {
        fn()
        return "no error"
    } catch DocError as e
        return e.Code
    catch as e
        return "not a DocError: " e.Message
}

events := Map()
Seen(e) {
    events[e.Name] := events.Get(e.Name, 0) + 1
    if e.Name = "Command"
        events["Command:" e.Command] := 1
    if e.Name = "Modified"
        events["Modified:" (e.Modified ? 1 : 0)] := 1
}

try {
    Check("running", Doc.IsRunning)
    Check("version", Doc.AppVersion ~= "^\d+\.\d+\.\d+\.\d+$", Doc.AppVersion)
    names := Map()
    for c in Doc.Commands()
        names[c.Name] := c
    Check("commands", names.Has("bold") && names.Has("insertText") && names.Has("save")
        && names["find"].Args.Length = 10 && names["find"].Args[2] = "matchCase?" && names["find"].Args[10] = "index?",
        names.Count " commands")
    Check("help", InStr(Doc.Help(), "InsertText(text)"))
    ; (an extension's command, as a Doc call: the measure run's own, host\Extensions.cs)
    Check("extension command", names.Has("measureExtension") && names["measureExtension"].Group = "extension"
        && Doc.MeasureExtension() = true, names.Has("measureExtension") ? "listed" : "not listed")
    ; (one that takes arguments and answers a value; a refusal comes as a DocError with the extension's code)
    callArgs := names.Has("measureExtensionCall") ? names["measureExtensionCall"].Args : []
    try r := Doc.MeasureExtensionCall("abc", {one: 1, two: 2})
    catch as e
        r := {text: e.Message, values: "", bytes: ""}
    Check("extension call", callArgs.Length = 2 && callArgs[2] = "values?" && r.text = "abc" && r.values = 2 && r.bytes = true,
        r.text " " r.values " " r.bytes)
    Check("extension call refused", ErrorCode(() => Doc.MeasureExtensionCall("refuse")) = "refused")
    ; (an extension running an editor command: its value; the editor's refusal with its own code)
    try r := Doc.MeasureExtensionCall("editor")
    catch as e
        r := {text: e.Message}
    Check("extension runs an editor command", SubStr(r.text, 1, 7) = "editor:", r.text)
    Check("extension's editor command refused", ErrorCode(() => Doc.MeasureExtensionCall("editorRefuse")) = "bad_arguments")
    ; the Hotstrings list (the measure run's own: "tst" on, "off" off)
    hs := Doc.Hotstrings()
    Check("hotstrings list", hs.Length = 2 && hs[1].abbreviation == "tst" && hs[1].options == "*" && hs[1].on && !hs[2].on && hs[1].kind == "text")
    Check("hotstring expands", Doc.ExpandHotstring("tst") == "Test text")
    Check("no such hotstring", ErrorCode(() => Doc.ExpandHotstring("nope")) = "bad_arguments")
    for name in ["Opened", "Saved", "Modified", "TextChanged", "Command"]
        Doc.On(name, Seen)

    Check("new", Doc.New() = true && Doc.Path = "" && Doc.Text = "")
    newNumber := Doc.MeasureExtensionCall("saved").values    ; (the new document's number, for extensions)
    Doc.InsertText("Hello from Doc.ahk`nSecond line, ñ € 😀")
    Check("insertText and text", Doc.Text == "Hello from Doc.ahk`nSecond line, ñ € 😀", Doc.Text)
    Check("find", Doc.Find("Doc.ahk") = 1 && Doc.SelectedText == "Doc.ahk", Doc.SelectedText)
    Doc.Bold(true)
    Check("bold", Doc.FormatState().bold = true && Doc.SelectedText == "Doc.ahk")
    Doc.Undo()
    Check("undo", Doc.FormatState().bold = false)
    Check("find by object", Doc.Find({text: "second", matchCase: true}) = 0 && Doc.Find({text: "Second"}) = 1)
    Check("replaceAll", Doc.ReplaceAll("Second", "Next") = 1 && InStr(Doc.Text, "Next line"))

    ; Paste: HTML (a list), plain text (one undo step), the clipboard as Ctrl+V reads it, and a Word picture (a file in
    ; the temporary folder, which the host reads for the page). The text pasted here is undone again.
    Doc.MoveCaret("documentEnd")
    before := Doc.Text
    Check("pasteHtml", Doc.PasteHtml("<p>Pasted</p><ol><li>one</li><li>two</li></ol>") = true
        && InStr(Doc.Text, "Pasted`none`ntwo"), Doc.Text)
    Check("pasteText", Doc.PasteText("p1`tx`np2") = true && InStr(Doc.Text, "twop1`tx`np2"), Doc.Text)
    Doc.Undo()
    Check("paste is one undo step", !InStr(Doc.Text, "p1") && InStr(Doc.Text, "Pasted"), Doc.Text)
    saved := ClipboardAll()
    A_Clipboard := "from the clipboard"
    try ok := Doc.Paste("text")
    catch as e
        ok := e.Message
    A_Clipboard := saved
    Check("paste (clipboard)", ok = true && InStr(Doc.Text, "from the clipboard"), ok " | " Doc.Text)
    clipDir := A_Temp "\dax-measure-clip"
    DirCreate(clipDir)
    WritePng(clipDir "\clip_image001.png")
    pictureUrl := "file:///" StrReplace(clipDir "\clip_image001.png", "\", "/")
    pasted := Doc.PasteHtml('<p>pic <img src="' pictureUrl '" width="1" height="1"/></p>')
    Doc.SaveCopy(clipDir "\pasted.html")    ; (a web page copy carries the document's pictures)
    Check("paste picture (Word's clip file)", pasted = true && InStr(FileRead(clipDir "\pasted.html", "UTF-8"), "<img"), pasted)
    try DirDelete(clipDir, true)
    Loop 3    ; (the clipboard's paste, the picture's, the HTML's: the text's is undone already)
        Doc.Undo()
    Check("pastes undone", Doc.Text == before, Doc.Text)

    ; Text boxes: insert one (the caret goes in), format it (AutoHotkey's true/false are 1/0, and the editor takes
    ; them), wrap it, select it, delete it.
    Doc.TextBox("In a box", 150)
    tb := Doc.SelectedTextBox
    Check("textBox", IsObject(tb) && tb.widthPoints = 150 && tb.selected = false, IsObject(tb) ? tb.id : "no box")
    Doc.TextBoxFormat({autoFit: false, heightPoints: 48, fillColor: "none", lineColor: "C00000", verticalAnchor: "center"})
    tb := Doc.SelectedTextBox
    Check("textBoxFormat", tb.autoFit = false && tb.heightPoints = 48 && tb.fillColor = "none" && tb.lineColor = "C00000"
        && tb.verticalAnchor = "center", tb.autoFit " " tb.heightPoints " " tb.fillColor " " tb.lineColor " " tb.verticalAnchor)
    Doc.TextBoxWrap("topAndBottom")
    Check("textBoxWrap", Doc.SelectedTextBox.wrap = "topAndBottom", Doc.SelectedTextBox.wrap)
    Doc.SelectTextBox()
    Check("selectTextBox", Doc.SelectedTextBox.selected = true)
    Doc.DeleteTextBox()
    Check("deleteTextBox", Doc.SelectedTextBox = "" && Doc.Text == before, Doc.Text)
    Check("textBoxWrap without a box refused", ErrorCode(() => Doc.TextBoxWrap("square")) = "refused")
    Check("unknown command (here)", ErrorCode(() => Doc.NoSuchCommand()) = "unknown_command")
    Check("unknown command (editor)", ErrorCode(() => Doc.Exec("noSuchCommand")) = "unknown_command")
    Check("bad arguments", ErrorCode(() => Doc.FontSize("big")) = "bad_arguments")
    Check("query as a command refused", ErrorCode(() => Doc.Bold) = "error")
    Check("modified", Doc.Modified = true)

    t := A_TickCount
    Loop 20
        Doc.WordCount
    perCall := Round((A_TickCount - t) / 20, 1)
    Check("call time", perCall < 200, perCall " ms a call")

    path := A_ScriptDir "\..\logs\measure-doc.docx"
    try FileDelete(path)
    Check("save", Doc.Save(path) = true && FileExist(path) && Doc.Path = Doc_FullPath(path) && Doc.Modified = false, Doc.Path)
    ; (an extension hears the save: the file, none before it, the same document's number, which saving keeps)
    r := Doc.MeasureExtensionCall("saved")
    Check("extension hears the save", r.text = "measure-doc.docx||" newNumber && r.values = newNumber, r.text " " r.values " (" newNumber ")")
    Check("open", Doc.Open(path) = true && InStr(Doc.Text, "Hello from Doc.ahk") = 1 && Doc.Name = "measure-doc.docx", Doc.Name)
    openNumber := Doc.MeasureExtensionCall("saved").values
    Check("another document, another number", openNumber > newNumber, openNumber " " newNumber)
    ; (Save As: the file it had before; then back, as the checks below expect)
    path2 := A_ScriptDir "\..\logs\measure-doc-2.docx"
    try FileDelete(path2)
    Doc.Save(path2)
    r := Doc.MeasureExtensionCall("saved")
    Doc.Save(path)
    r2 := Doc.MeasureExtensionCall("saved")
    try FileDelete(path2)
    Check("extension hears Save As", r.text = "measure-doc-2.docx|measure-doc.docx|" openNumber
        && r2.text = "measure-doc.docx|measure-doc-2.docx|" openNumber && r2.values = openNumber && Doc.Path = Doc_FullPath(path), r.text " / " r2.text)
    ; Review > Compare from a script: the document as saved against itself (no differences, no window), then with a
    ; sentence typed and not saved (this document, as it is now, against its file: one insertion at least, in a new
    ; window whose document has the tracked change).
    r := Doc.Compare(path)
    Check("compare unchanged", r.total = 0 && r.window = 0, r.total " " r.window)
    Doc.MoveCaret("documentEnd")
    Doc.InsertText("`nA sentence typed for the comparison.")
    r := Doc.Compare(path)
    Check("compare unsaved edits", r.insertions >= 1 && r.window != 0, r.insertions " ins, " r.deletions " del, " r.formatting " fmt, window " r.window)
    if r.window {
        home := Doc.Window
        Doc.Window := r.window
        Check("compare result window", (InStr(Doc.Name, "Compare Result") = 1 || InStr(Doc.Name, "Resultado de la comparación") = 1) && InStr(Doc.Text, "A sentence typed for the comparison."),
            Doc.Name)
        Doc.Close()
        Doc.Window := home
        Sleep(500)
    }
    Doc.Undo()
    pdf := A_ScriptDir "\..\logs\measure-doc.pdf"
    try FileDelete(pdf)
    Check("exportPdf", Doc.ExportPdf(pdf) = true && FileExist(pdf))
    for ext in [".html", ".md", ".txt", ".rtf"] {
        copy := A_ScriptDir "\..\logs\measure-doc" ext
        try FileDelete(copy)
        Check("saveCopy " ext, Doc.SaveCopy(copy) = true && InStr(FileRead(copy, "UTF-8"), "Hello from Doc.ahk")
            && (ext != ".rtf" || SubStr(FileRead(copy, "UTF-8"), 1, 6) = "{\rtf1")    ; (RTF: Reglet's writer, not a text copy)
            && Doc.Path = Doc_FullPath(path), copy)
    }
    ; (OpenDocument: a package, its text in content.xml)
    odt := A_ScriptDir "\..\logs\measure-doc.odt"
    try FileDelete(odt)
    Check("saveCopy .odt", Doc.SaveCopy(odt) = true && FileExist(odt) && FileRead(odt, "m2 CP0") = "PK" && Doc.Path = Doc_FullPath(path), odt)

    ; a second window: Doc.NewWindow opens it and answers with it; Doc.SetView and Doc.View there; then it closes
    first := Doc.Window || EnvGet("DAHKXODUS_HWND") + 0
    second := Doc.NewWindow()
    Check("newWindow", second && second != first && WinExist("ahk_id " second) && WinGetPID("ahk_id " second) = WinGetPID("ahk_id " first), second)
    Doc.Window := second
    Doc.SetView(true, "width")
    Sleep(500)
    v := Doc.View
    Check("setView", v.paginated = true && v.zoom = "width", v.paginated " " v.zoom)
    ; (Doc.Theme only: a measure run must not change the user's theme; SetTheme's check of its name)
    Check("theme", RegExMatch(Doc.Theme, "^(Light|Dark|Teal|Navy|Forest|Plum|Burgundy|Bronze)$"), Doc.Theme)
    Check("setTheme refused", ErrorCode(() => Doc.SetTheme("Purple")) = "bad_arguments")
    Doc.Close()
    Doc.Window := first
    Sleep(1000)
    Check("closeWindow", !WinExist("ahk_id " second) && WinExist("ahk_id " first) && Doc.Name = "measure-doc.docx")
    ; (an extension's new document from bytes: in a new window, as this one has a document; answered once it is in,
    ; with its number there)
    r := Doc.MeasureExtensionCall("newDocument")
    if SubStr(r.text, 1, 4) = "new:" {
        Doc.Window := SubStr(r.text, 5) + 0
        n := Doc.MeasureExtensionCall("saved").values
        Check("extension's new document", InStr(Doc.Text, "Hello from Doc.ahk") = 1 && Doc.Path = "" && n = r.values, Doc.Name " " n " " r.values)
        Doc.Close()
        Doc.Window := first
        Sleep(1000)
    } else
        Check("extension's new document", false, r.text)

    Sleep(600)    ; (events come as they happen: TextChanged after a pause)
    Check("events", events.Has("Opened") && events.Has("Saved") && events.Has("TextChanged")
        && events.Has("Command:bold") && events.Has("Modified:1") && events.Has("Modified:0"))
} catch as e {
    Check("script", false, Type(e) ": " e.Message " (" e.What ")")
}

text := ""
for r in results
    text .= (A_Index > 1 ? "; " : "") r
for k in events
    text .= (A_Index = 1 ? "; events: " : ", ") k
try Doc.Exec("measureDone", {ok: !failed, text: text})
ExitApp

Doc_FullPath(path) {
    buf := Buffer(2048)
    DllCall("GetFullPathNameW", "str", path, "uint", 1024, "ptr", buf, "ptr", 0)
    return StrGet(buf)
}

; A 1x1 PNG, as Word leaves a copied picture in the temporary folder.
WritePng(path) {
    b64 := "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=="
    size := 0
    DllCall("crypt32\CryptStringToBinaryW", "str", b64, "uint", 0, "uint", 1, "ptr", 0, "uint*", &size, "ptr", 0, "ptr", 0)
    buf := Buffer(size)
    DllCall("crypt32\CryptStringToBinaryW", "str", b64, "uint", 0, "uint", 1, "ptr", buf, "uint*", &size, "ptr", 0, "ptr", 0)
    FileOpen(path, "w").RawWrite(buf, size)
}
