# check_b936_uc_design_image_stretch.ps1 - b936 static gates
#   1) .ctl design child windows carry WS_CLIPSIBLINGS (sibling paint must not
#      erase an overlapping higher-z sibling, e.g. iScroll Thumb under Picture5)
#   2) .ctl design Image.Stretch=-1 emits vb6_SetImageStretch (full track image)
#   3) b936 fixture + run_tests registration.
# ASCII only (PS 5.1 + pwsh 7 compatible).

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$ucHost = Join-Path $root 'src\rtl\core\vb6forms\uc\uc_host.c'
$formCpp = Join-Path $root 'src\backend\module\cgen_form.cpp'
$runner = Join-Path $root 'tests\run_tests.ps1'
$fx = Join-Path $root 'tests\b936_uc_design_image_stretch'
$vbp = Join-Path $fx 'B936.vbp'
$frm = Join-Path $fx 'Form936.frm'
$ctl = Join-Path $fx 'ScrollCtl936.ctl'
$bas = Join-Path $fx 'Mod936.bas'
$redBmp = Join-Path $fx 'red936.bmp'
$blueBmp = Join-Path $fx 'blue936.bmp'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Count-Of($hay, $needle) { return [regex]::Matches($hay, [regex]::Escape($needle)).Count }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$uch = Read-Text $ucHost
Has "R1 design Picture/Image/Label/ListBox/ListView/Edit/Combo In carry WS_CLIPSIBLINGS" (
    $uch.Contains('WS_CHILD | WS_VISIBLE | WS_CLIPCHILDREN | WS_CLIPSIBLINGS | SS_NOTIFY') -and
    $uch.Contains('WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | SS_NOTIFY') -and
    $uch.Contains('WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | SS_LEFT') -and
    $uch.Contains('WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | WS_BORDER | WS_VSCROLL | LBS_NOTIFY') -and
    $uch.Contains('WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | LVS_SHOWSELALWAYS') -and
    $uch.Contains('WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | WS_TABSTOP | WS_VSCROLL') -and
    (Count-Of $uch 'DWORD st = WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS;') -ge 3)
Has "R1 all 11 CreateDesign* child styles include WS_CLIPSIBLINGS" (
    ((Count-Of $uch 'WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS') -eq 9) -and
    ((Count-Of $uch 'WS_CHILD | WS_VISIBLE | WS_CLIPCHILDREN | WS_CLIPSIBLINGS') -eq 2))

$cpp = Read-Text $formCpp
Has "R2 .ctl late property loop emits Image design Stretch" (
    $cpp.Contains('auto stIt = child.properties.find("Stretch");') -and
    $cpp.Contains('vb6_SetImageStretch((void*)" + dh + ", 1);  /* design Stretch */') -and
    $cpp.Contains('if (child.controlType == FrmControlType::Image) {'))
Has "R2 Stretch emission is inside the madeKids late loop near Orientation" (
    ($cpp.IndexOf('/* design Orientation */') -gt 0) -and
    ($cpp.IndexOf('/* design Stretch */') -gt $cpp.IndexOf('/* design Orientation */')) -and
    ($cpp.IndexOf('/* design Stretch */') -lt $cpp.IndexOf('/* design Orientation */') + 1200))

Has "R3 fixture VBP/CTL/FRM/BAS/BMP in place" (
    (Test-Path -LiteralPath $vbp) -and (Test-Path -LiteralPath $frm) -and
    (Test-Path -LiteralPath $ctl) -and (Test-Path -LiteralPath $bas) -and
    (Test-Path -LiteralPath $redBmp) -and (Test-Path -LiteralPath $blueBmp))
$ctlt = Read-Text $ctl
$fmt = Read-Text $frm
$bast = Read-Text $bas
Has "R3 fixture .ctl has two overlapping Stretch=-1 Images + Stretch probe" (
    $ctlt.Contains('Begin VB.Image Knob') -and $ctlt.Contains('Begin VB.Image Track') -and
    $ctlt.Contains('Begin VB.Image StretchOnly') -and
    (Count-Of $ctlt 'Stretch         =   -1') -ge 3 -and
    $ctlt.Contains('red936.bmp') -and $ctlt.Contains('blue936.bmp') -and
    $ctlt.Contains('StretchOnly.Stretch'))
Has "R3 fixture pixel assertions + needles" (
    $fmt.Contains('GetPixel') -and $fmt.Contains('RepaintTrack') -and
    $bast.Contains('B936-REDBEFORE=') -and $bast.Contains('B936-REDAFTER=') -and
    $bast.Contains('B936-STRETCH=') -and $bast.Contains('B936-DONE'))

$rt = Read-Text $runner
Has "R4 run_tests registers static gate" ($rt.Contains('check_b936_uc_design_image_stretch.ps1'))
Has "R4 run_tests registers runtime fixture x64/x86" (
    $rt.Contains("Test-Vbp 'b936_uc_design_image_stretch' `"`$Tests\b936_uc_design_image_stretch\B936.vbp`" `$b936Needles") -and
    $rt.Contains("Test-Vbp 'b936_uc_design_image_stretch_x86' `"`$Tests\b936_uc_design_image_stretch\B936.vbp`" `$b936Needles -Arch 'x86'"))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " items)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b936 .ctl design child WS_CLIPSIBLINGS + design Image Stretch" -ForegroundColor Green
exit 0