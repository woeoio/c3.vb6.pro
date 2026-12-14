# Static lock: ImageList_AddIcon/ReplaceIcon stubs call ImageList_ReplaceIcon
$ErrorActionPreference = "Stop"
$root = Join-Path $PSScriptRoot ".."
$f = Join-Path $root "src\rtl\core\di\vb6_di_user32_stubs.c"
if (-not (Test-Path $f)) { Write-Host "FAIL I0: file not found"; exit 1 }
$text = [IO.File]::ReadAllText($f)
$fails = @()

function Body([string]$fname) {
    # Grab function body from definition line to closing brace (heuristic)
    $idx = $text.IndexOf("vb6_di_$fname(")
    if ($idx -lt 0) { return "" }
    $end = $text.IndexOf("`n}", $idx)
    if ($end -lt 0) { $end = $idx + 800 }
    return $text.Substring($idx, [Math]::Min(800, $end - $idx + 2))
}

$b1 = Body "ImageList_AddIcon"
if ($b1 -eq "") { $fails += "I0a: vb6_di_ImageList_AddIcon definition not found" }
elseif ($b1 -notmatch "ImageList_ReplaceIcon") { $fails += "I1: AddIcon stub must call ImageList_ReplaceIcon" }
elseif ($b1 -match "\)ImageList_Add\)") { $fails += "I1b: AddIcon stub still calls ImageList_Add (bad)" }

$b2 = Body "ImageList_ReplaceIcon"
if ($b2 -eq "") { $fails += "I0b: vb6_di_ImageList_ReplaceIcon definition not found" }
elseif ($b2 -notmatch "ImageList_ReplaceIcon") { $fails += "I2: ReplaceIcon stub must call ImageList_ReplaceIcon" }
elseif ($b2 -match "\)ImageListReplace\)") { $fails += "I2b: ReplaceIcon stub still calls ImageList_Replace (bad)" }

if ($fails.Count -eq 0) { Write-Host "PASS: ImageList icon stubs call correct API (I1..I2)"; exit 0 }
Write-Host "FAIL: ImageList icon stubs"; $fails | ForEach-Object { Write-Host "  $_" }; exit 1
