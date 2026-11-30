# Regenerate the CodeGraph mirror of the VBA sources and rebuild the index.
#
# CodeGraph has no VBA grammar. Its closest supported language is vbnet, but the
# vbnet grammar requires every member to sit inside a Module/Class, while VBA
# allows bare members at file scope -- so src/*.bas parses to nothing.
#
# This script writes a mirror into .cgraph-src/ that wraps each file in a
# Module/Class. The wrapper is placed by REPLACING the VBA export header in
# place, never by inserting a line, so every mirrored file has exactly the same
# line numbers as src/. Indexed line numbers therefore point at the real source.
#
# The mirror directory must NOT be named ".codegraph*" -- CodeGraph ignores any
# path carrying that prefix (it is its own data dir namespace).
#
# Usage:  powershell -ExecutionPolicy Bypass -File .\build\codegraph.ps1
$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
$srcDir = Join-Path $root 'src'
$outDir = Join-Path $root '.cgraph-src'
$utf8 = New-Object System.Text.UTF8Encoding($false)

if (-not (Test-Path -LiteralPath $srcDir)) { throw "src directory not found: $srcDir" }
if (Test-Path -LiteralPath $outDir) { Remove-Item -LiteralPath $outDir -Recurse -Force }
New-Item -ItemType Directory -Path $outDir | Out-Null

$written = 0
foreach ($file in Get-ChildItem -LiteralPath $srcDir -File | Sort-Object Name) {
    $name = $file.Name
    $decl = $null
    $isClass = $false

    if ($name -match '\.bas$') {
        $decl = 'Public Module ' + (($name -replace '\.bas$', '') -replace '[^A-Za-z0-9_]', '_')
    }
    elseif ($name -match '\.cls$' -or $name -match '\.code\.txt$') {
        $isClass = $true
        $decl = 'Public Class ' + (($name -replace '(\.cls|\.code\.txt)$', '') -replace '[^A-Za-z0-9_]', '_')
    }
    else { continue }

    $lines = [System.Collections.Generic.List[string]]::new()
    foreach ($l in [System.IO.File]::ReadAllLines($file.FullName, [System.Text.Encoding]::UTF8)) { $lines.Add($l) }
    if ($lines.Count -eq 0) { continue }

    # Pass 1: turn the VBA export header into the wrapper, in place.
    $declared = $false
    if ($lines[0] -match '^\s*Attribute\s+VB_Name') {
        $lines[0] = $decl + " 'mirror of src/$name"
        $declared = $true
    }
    elseif ($lines[0] -match '^\s*VERSION\s+\d') {
        $lines[0] = $decl + " 'mirror of src/$name"
        $declared = $true
        # VERSION / BEGIN / MultiUse / END / Attribute* block: blank out, keep count.
        for ($i = 1; $i -lt $lines.Count; $i++) {
            if ($lines[$i] -match '^\s*(BEGIN|END|MultiUse\s*=|Attribute\s+VB_)') { $lines[$i] = '' }
            else { break }
        }
    }
    elseif ($lines[0] -match '^\s*Option\s+Explicit\s*$') {
        $lines[0] = $decl + " 'mirror of src/$name"
        $declared = $true
    }

    if (-not $declared) {
        throw "Unrecognised header in $name -- refusing to shift line numbers. First line: $($lines[0])"
    }

    # Pass 2: Option statements are file-scoped; inside a class body they are syntax
    # errors, so comment them out in place (keeps line numbering).
    if ($isClass) {
        for ($i = 1; $i -lt $lines.Count; $i++) {
            if ($lines[$i] -match "^\s*Option\s+(Explicit|Base|Compare|Strict)\b") { $lines[$i] = "' " + $lines[$i] }
        }
    }

    $lines.Add($(if ($isClass) { 'End Class' } else { 'End Module' }))

    [System.IO.File]::WriteAllText((Join-Path $outDir $name), ($lines -join "`r`n") + "`r`n", $utf8)
    $written++
}

Write-Output "mirror: $written file(s) -> .cgraph-src"

$cg = Get-Command codegraph -ErrorAction SilentlyContinue
if ($null -eq $cg) { throw "codegraph CLI not found on PATH -- install it with: npm i -g @colbymchenry/codegraph" }

# A live MCP/daemon session owns the writer lock and auto-syncs the project, so a
# CLI index would fail with "writer lock held". Detect it up front and skip.
$lockPid = $null
$pidFile = Join-Path $root '.codegraph\writer.pid'
if (Test-Path -LiteralPath $pidFile) {
    try {
        $holder = (Get-Content -LiteralPath $pidFile -Raw | ConvertFrom-Json).pid
        if ($null -ne (Get-Process -Id $holder -ErrorAction SilentlyContinue)) { $lockPid = $holder }
    }
    catch { }
}

if ($null -ne $lockPid) {
    Write-Output "index: skipped -- writer lock held by live process $lockPid (CodeGraph MCP/daemon session)."
    Write-Output "       That session auto-syncs this project, so the regenerated mirror is already reflected."
}
else {
    & codegraph index $root
    if ($LASTEXITCODE -ne 0) { throw "codegraph index failed with exit code $LASTEXITCODE" }
}
