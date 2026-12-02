#Requires AutoHotkey v2.0
#SingleInstance Off
#NoTrayIcon
#Include "..\Doc.ahk"
; Driven by tests\pdf-markup-check.ps1: Doc.ExportPdf without markup, with "balloons" and with "endnotes", and a bad
; markup value, on the open document; one line each to <out>\results.txt, then the window closes.
out := A_Args[1]
text := ""
deadline := A_TickCount + 90000
while A_TickCount < deadline {
    try if Doc.IsRunning
        break
    Sleep 500
}
Sleep 5000    ; (the document opens and lays out)
for m in ["", "balloons", "endnotes"] {
    name := m = "" ? "pageview" : m
    pdf := out "\" name ".pdf"
    try FileDelete pdf
    try ok := m = "" ? Doc.ExportPdf(pdf) : Doc.ExportPdf(pdf, m)
    catch as e
        ok := "error " e.Message
    text .= name "=" ok "`n"
}
try {
    Doc.ExportPdf(out "\bad.pdf", "nope")
    text .= "bad=no error`n"
} catch as e
    text .= "bad=" (e.HasOwnProp("Code") ? e.Code : e.Message) "`n"
FileAppend text, out "\results.txt", "UTF-8"
try Doc.Close()
