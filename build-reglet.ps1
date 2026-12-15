# Builds the converter dAHKxodus opens OpenDocument text with, from the Reglet fork commit named in reglet.lock:
#   .odt: Reglet's ODT reader and DOCX writer (Reglet.Odt, Reglet.Docx, Reglet.Core, Reglet.Fonts)
#   and, when DocSharp or AhkWord's RTF converter can't read a file, Reglet's .doc and RTF readers
#   (Reglet.Doc, Reglet.Rtf) -> lib\reglet
# Only these packages: Reglet's facade would bring its PDF, CSS, image and font code too.
# The output is not kept in git: a clean clone runs this once (as build-engine.ps1 for the engine).
#
#   .\build-reglet.ps1 [-Source <fork clone>] [-NoReadyToRun] [-UpdateLock]
#
# -Source: a clone of the fork (default ..\Reglet), checked out at the lock's commit with no local changes.
# -UpdateLock: build whatever the clone has checked out (a newer commit) and write its commit into reglet.lock.
param(
    [string]$Source = (Join-Path $PSScriptRoot "..\Reglet"),
    [switch]$NoReadyToRun,
    [switch]$UpdateLock
)
$ErrorActionPreference = "Stop"
$lockPath = Join-Path $PSScriptRoot "reglet.lock"
$lock = [ordered]@{}
foreach ($line in Get-Content $lockPath) {
    if ($line -match '^\s*([\w-]+)=(.*)$') { $lock[$Matches[1]] = $Matches[2].Trim() }
}

# The fork clone must be at the lock's commit, with nothing changed, so the build is the one the lock names.
$Source = (Resolve-Path $Source).Path
$head = (git -C $Source rev-parse HEAD).Trim()
if ($LASTEXITCODE -ne 0) { throw "$Source is not a git clone of the Reglet fork" }
$dirty = git -C $Source status --porcelain --untracked-files=no
if ($dirty) { throw "The fork clone $Source has uncommitted changes; commit them first." }
if (-not $UpdateLock -and $head -ne $lock.commit) {
    throw "The fork clone is at $head, but reglet.lock names $($lock.commit). Check that out (git -C `"$Source`" checkout $($lock.commit)), or build with -UpdateLock to move the lock."
}
Write-Host "Reglet fork at $head"

# For win-x64 as dAHKxodus is; ReadyToRun so the first file opened doesn't wait for .NET to compile the converter.
$out = Join-Path $Source "artifacts\publish-dahkxodus"
if (Test-Path $out) { Remove-Item $out -Recurse -Force }
$r2r = if ($NoReadyToRun) { "false" } else { "true" }
foreach ($package in "Reglet.Docx", "Reglet.Odt", "Reglet.Doc") {
    dotnet publish (Join-Path $Source "src\$package\$package.csproj") -c Release -f net10.0 -r win-x64 --self-contained false -p:PublishReadyToRun=$r2r -o $out --nologo -v quiet
    if ($LASTEXITCODE -ne 0) { throw "Reglet build failed ($package)" }
}
$lib = Join-Path $PSScriptRoot "lib\reglet"
if (Test-Path $lib) { Remove-Item $lib -Recurse -Force }
New-Item -ItemType Directory -Force $lib | Out-Null
foreach ($name in "Reglet.Core", "Reglet.Fonts", "Reglet.Docx", "Reglet.Odt", "Reglet.Rtf", "Reglet.Doc") {
    Copy-Item (Join-Path $out "$name.dll") $lib -Force
}
Write-Host "Reglet -> lib\reglet"

if ($UpdateLock) {
    $text = (Get-Content $lockPath) | ForEach-Object {
        if ($_ -match '^\s*commit=') { "commit=$head" } else { $_ }
    }
    Set-Content $lockPath $text -Encoding utf8NoBOM
    Write-Host "reglet.lock now names $head"
}
