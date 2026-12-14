# check_controls_enum_snapshot.ps1 - ledger #305 blade 367 structural sentinel (scans RTL source only, no cl)
#
# Why this gate exists: vb6_UC_ControlsEnumNext used to re-run vb6_uc_collectChildren on EVERY
# element, so `For Each x In UserControl.ParentControls` was O(N^2) per loop (collectChildren walks
# the whole global host table + GetWindow + OcxHost each step). ComCtlsDemo's ListView1 1000-item
# populate hit this family repeatedly -> measured ~300K getter calls / ~40 seconds (VB6 is near
# instant). Blade 367 snapshots the child list ONCE in vb6_UC_ControlsEnumInit, so EnumNext is O(1).
#
# Rules (they go red if the snapshot regresses, not decoration):
#   E1  vb6_UC_ControlsEnumInit body must CALL vb6_uc_collectChildren (that is the snapshot point)
#   E2  vb6_UC_ControlsEnumInit must allocate the array block (3 header slots + children), i.e.
#       `sizeof(intptr_t) * (3` -- a bare 2-slot alloc means the snapshot array was dropped
#   E3  vb6_UC_ControlsEnumNext body must NOT call vb6_uc_collectChildren (this is the O(1) lock)
#   E4  vb6_UC_ControlsEnumNext must read the snapshot count (e[2]) and index into the array (e[3)
#
# Usage:    pwsh -File scripts\check_controls_enum_snapshot.ps1
# Exit:     0 = green; 1 = red

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$bad = @()

$src = Join-Path $root "src\rtl\core\vb6forms\uc\uc_controls.c"
if (-not (Test-Path -LiteralPath $src)) {
    Write-Host "FAIL missing src\rtl\core\vb6forms\uc\uc_controls.c" -ForegroundColor Red
    exit 1
}
$text = [System.IO.File]::ReadAllText($src)

$mInit = [regex]::Match($text, 'vb6_UC_ControlsEnumInit\s*\([^)]*\)\s*\{([\s\S]*?)\r?\n\}')
if (-not $mInit.Success) {
    $bad += 'E1 vb6_UC_ControlsEnumInit body not found'
} else {
    $init = $mInit.Groups[1].Value
    if ($init -notmatch 'vb6_uc_collectChildren') {
        $bad += 'E1 EnumInit no longer snapshots the child list (must call vb6_uc_collectChildren)'
    }
    if ($init -notmatch 'sizeof\(intptr_t\)\s*\*\s*\(\s*3') {
        $bad += 'E2 EnumInit does not allocate the snapshot array block (sizeof(intptr_t) * (3 ...))'
    }
}

$mNext = [regex]::Match($text, 'vb6_UC_ControlsEnumNext\s*\([^)]*\)\s*\{([\s\S]*?)\r?\n\}')
if (-not $mNext.Success) {
    $bad += 'E3 vb6_UC_ControlsEnumNext body not found'
} else {
    $next = $mNext.Groups[1].Value
    if ($next -match 'vb6_uc_collectChildren') {
        $bad += 'E3 EnumNext calls vb6_uc_collectChildren again -> O(N^2) For Each regressed (blade 367)'
    }
    if ($next -notmatch 'e\[2\]') {
        $bad += 'E4 EnumNext does not read the snapshot count (e[2])'
    }
    if ($next -notmatch 'e\[3') {
        $bad += 'E4 EnumNext does not index into the snapshot array (e[3 + ...])'
    }
}

if ($bad.Count -eq 0) {
    Write-Host "PASS controls enum snapshot: Init collects once, Next is O(1) (no per-step collectChildren)" -ForegroundColor Green
    exit 0
}
foreach ($b in $bad) { Write-Host ("FAIL " + $b) -ForegroundColor Red }
exit 1
