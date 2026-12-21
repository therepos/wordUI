# Rebuilds src/dotm/wordUI.dotm from source:
#   - src/bas/*.bas            -> the standard modules of the add-in's VBA project
#   - src/ribbon/customUI14.xml -> the ribbon definition inside the add-in
# The existing .dotm is the base, so its styles, theme and ThisDocument are kept.
# Standard modules in the .dotm that have no .bas file are removed.
# Needs Word, with "Trust access to the VBA project object model" turned on.
# The .dotm is only replaced when every step, including a VBA compile, succeeds.
param(
    [string]$Dotm = "src/dotm/wordUI.dotm",
    [string]$BasDir = "src/bas",
    [string]$RibbonXml = "src/ribbon/customUI14.xml",
    [int]$CompileTimeoutSeconds = 120
)

$ErrorActionPreference = "Stop"
$ribbonPart = "customUI/customUI14.xml"
$vbextStdModule = 1

$dotmPath = (Resolve-Path $Dotm).Path
$ribbonPath = (Resolve-Path $RibbonXml).Path
$basFiles = @(Get-ChildItem -Path $BasDir -Filter *.bas | Sort-Object Name)
if ($basFiles.Count -eq 0) { throw "No .bas files found in $BasDir" }

# ---- Read the modules (UTF-8 in the repository, any line ending) -------------
$modules = [ordered]@{}
foreach ($f in $basFiles) {
    $text = [IO.File]::ReadAllText($f.FullName, [Text.UTF8Encoding]::new($false))
    $lines = @($text -split "`r`n|`n|`r" | Where-Object { $_ -notmatch '^Attribute VB_' })
    $modules[$f.BaseName] = ($lines -join "`r`n").TrimEnd()
}

# ---- Check the ribbon: well-formed, and every button has its macro -----------
$ribbonText = [IO.File]::ReadAllText($ribbonPath)
[void][xml]$ribbonText
$subs = @{}
foreach ($code in $modules.Values) {
    foreach ($m in [regex]::Matches($code, '(?im)^[ \t]*(?:Public[ \t]+)?Sub[ \t]+(\w+)')) {
        $subs[$m.Groups[1].Value] = $true
    }
}
$missing = @()
foreach ($m in [regex]::Matches($ribbonText, '<[^<>]*\bonAction="RunByName"[^<>]*>')) {
    $tag = [regex]::Match($m.Value, '\btag="([^"]*)"').Groups[1].Value
    if (-not $tag) { $tag = [regex]::Match($m.Value, '\bid="([^"]*)"').Groups[1].Value }
    if (-not $subs.ContainsKey($tag)) { $missing += $tag }
}
if ($missing.Count -gt 0) {
    throw "Ribbon buttons point to macros that are not in ${BasDir}: $($missing -join ', ')"
}

# ---- Work on a copy; put the ribbon in first so Word loads and re-saves it ---
$work = Join-Path ([IO.Path]::GetTempPath()) ("wordUI-build-" + [guid]::NewGuid().ToString("N") + ".dotm")
Copy-Item $dotmPath $work

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [IO.Compression.ZipFile]::Open($work, [IO.Compression.ZipArchiveMode]::Update)
try {
    $old = $zip.GetEntry($ribbonPart)
    if (-not $old) { throw "$Dotm has no $ribbonPart part to replace." }
    $old.Delete()
    $entry = $zip.CreateEntry($ribbonPart, [IO.Compression.CompressionLevel]::Optimal)
    $stream = $entry.Open()
    try {
        $bytes = [IO.File]::ReadAllBytes($ribbonPath)
        $stream.Write($bytes, 0, $bytes.Length)
    } finally { $stream.Dispose() }
} finally { $zip.Dispose() }
Write-Host "Ribbon: replaced $ribbonPart"

# ---- Update the VBA project in Word ------------------------------------------
$word = New-Object -ComObject Word.Application
$ok = $false
try {
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($work, $false, $false, $false)
    try { $proj = $doc.VBProject } catch {
        throw "Cannot reach the VBA project. Turn on 'Trust access to the VBA project object model' in Word. ($($_.Exception.Message))"
    }

    foreach ($name in $modules.Keys) {
        $comp = $null
        foreach ($c in $proj.VBComponents) { if ($c.Name -ieq $name) { $comp = $c } }
        if ($comp -and $comp.Type -ne $vbextStdModule) {
            throw "'$name' exists in the add-in but is not a standard module."
        }
        if (-not $comp) {
            $comp = $proj.VBComponents.Add($vbextStdModule)
            $comp.Name = $name
            Write-Host "Module: added   $name"
        } else {
            Write-Host "Module: updated $name"
        }
        $cm = $comp.CodeModule
        if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
        $cm.AddFromString($modules[$name])
    }

    $stale = @()
    foreach ($c in $proj.VBComponents) {
        if ($c.Type -eq $vbextStdModule -and -not $modules.Contains($c.Name)) { $stale += $c }
    }
    foreach ($c in $stale) {
        Write-Host "Module: removed $($c.Name) (no .bas file)"
        $proj.VBComponents.Remove($c)
    }

    # Compile. A compile error opens a dialog nobody can answer, so a watchdog
    # closes Word after a while and the build fails instead of hanging.
    $vbe = $word.VBE
    try { $vbe.ActiveVBProject = $proj } catch { Write-Host "Note: could not select the project ($($_.Exception.Message))" }
    $compile = $vbe.CommandBars.FindControl(1, 578)
    if (-not $compile) { throw "Could not find the VBA editor's Compile command." }
    Write-Host "Compile: needed before = $($compile.Enabled)"
    $watchdog = Start-Job -ArgumentList $CompileTimeoutSeconds -ScriptBlock {
        param($s)
        Start-Sleep -Seconds $s
        Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force
    }
    try {
        if ($compile.Enabled) { $compile.Execute() }
        $stillNeeded = $compile.Enabled
    } catch {
        throw "VBA compile failed or timed out: the code in $BasDir has a compile error. ($($_.Exception.Message))"
    } finally {
        Stop-Job $watchdog -ErrorAction SilentlyContinue
        Remove-Job $watchdog -Force -ErrorAction SilentlyContinue
    }
    Write-Host "Compile: needed after  = $stillNeeded"
    if ($stillNeeded) { throw "VBA compile failed: the code in $BasDir has a compile error." }

    $names = @(); foreach ($c in $proj.VBComponents) { $names += $c.Name }
    Write-Host "VBA project now holds: $($names -join ', ')"

    $doc.Save()
    $doc.Close(0)
    $ok = $true
} finally {
    try { $word.Quit(0) } catch {}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if (-not $ok) { Remove-Item $work -Force -ErrorAction SilentlyContinue }
}

# ---- Check the result, then put it in place ----------------------------------
$zip = [IO.Compression.ZipFile]::OpenRead($work)
try {
    $entry = $zip.GetEntry($ribbonPart)
    if (-not $entry) { throw "The saved add-in lost its ribbon part." }
    $reader = New-Object IO.StreamReader($entry.Open())
    try { $saved = $reader.ReadToEnd() } finally { $reader.Dispose() }
    if ($saved -ne $ribbonText) { throw "The ribbon in the saved add-in differs from $RibbonXml." }
    if (-not $zip.GetEntry("word/vbaProject.bin")) { throw "The saved add-in has no VBA project." }
} finally { $zip.Dispose() }

Move-Item $work $dotmPath -Force
Write-Host "Built $Dotm ($((Get-Item $dotmPath).Length) bytes)"
