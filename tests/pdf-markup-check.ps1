# Checks Export to PDF showing markup (host\MarkupPdf.cs): dAHKxodus opens samples\markup-test.docx (a comment far
# longer than its balloon, tracked changes), and tests\pdf-markup-check.ahk exports it through Doc.ExportPdf as the
# page view's pages, showing markup in balloons, and with the comments listed after the text. Every PDF must be
# written; the balloon one has more pages than the document (the cut comment printed in full after the last), the
# listed one at least as many; a markup value it doesn't know is refused (bad_arguments). Close dAHKxodus first.
#   .\tests\pdf-markup-check.ps1
param([string]$AutoHotkey = "C:\Program Files\AutoHotkey\v2\AutoHotkey64.exe")
$ErrorActionPreference = "Stop"
$root = Split-Path $PSScriptRoot
$out = Join-Path $root "logs\pdf-markup-check"
if (Test-Path $out) { Remove-Item $out -Recurse -Force }
New-Item -ItemType Directory -Force $out | Out-Null
$app = Start-Process $AutoHotkey -ArgumentList "`"$root\dAHKxodus.ahk`"", "`"$root\samples\markup-test.docx`"" -WorkingDirectory $root -PassThru
$check = Start-Process $AutoHotkey -ArgumentList "`"$PSScriptRoot\pdf-markup-check.ahk`"", "`"$out`"" -WorkingDirectory $PSScriptRoot -PassThru
if (-not $check.WaitForExit(240000)) { Stop-Process -Id $check.Id -Force }
Start-Sleep -Seconds 3
if (-not $app.HasExited) { Stop-Process -Id $app.Id -Force }

$results = @{}
if (Test-Path "$out\results.txt") { foreach ($line in Get-Content "$out\results.txt") { $k, $v = $line -split "=", 2; $results[$k] = $v } }
$pages = { param($name) $f = "$out\$name.pdf"; if (Test-Path $f) { ([regex]::Matches([IO.File]::ReadAllText($f, [Text.Encoding]::Latin1), "/Type\s*/Page[^s]")).Count } else { 0 } }
$plain, $balloons, $endnotes = (& $pages "pageview"), (& $pages "balloons"), (& $pages "endnotes")
$failed = 0
function Check($name, $ok, $detail) { Write-Host ("{0,-6} {1} ({2})" -f ($(if ($ok) { "ok" } else { "FAILED" })), $name, $detail); if (-not $ok) { $script:failed++ } }
Check "page view PDF" ($results.pageview -eq "1" -and $plain -gt 0) "$($results.pageview), $plain pages"
Check "balloons PDF, cut comment printed after the last page" ($results.balloons -eq "1" -and $balloons -gt $plain) "$($results.balloons), $balloons pages"
Check "comments listed after the text" ($results.endnotes -eq "1" -and $endnotes -ge $plain) "$($results.endnotes), $endnotes pages"
Check "unknown markup refused" ($results.bad -eq "bad_arguments") "$($results.bad)"
if ($failed) { Write-Host "FAILED: $failed"; exit 1 } else { Write-Host "PASSED" }
