# check_b980_anigifuc.ps1 - static gate for b980 (aniGIFuc / prjGIFViewer project)
#
# Fixture tests\b980_anigifuc is a trimmed copy of Desktop\aniGIFuc (prjGIFViewer.vbp +
# ucAniGIF.ctl + Form1.frm/.frx). It compiles x86 with C3 and asserts:
#   (1) build succeeds and prjGIFViewer.exe exists (SetDIBColorTable/GetFileAttributesA
#       DI stubs + Frame/UC PropBag/frx binary loading link and compile)
#   (2) ucAniGIF.c: Windowless=-1 desc slot=1 and UserControl.hWnd read lowers to
#       vb6_UC_VisibleHwnd() (VB6 semantics: windowless UC hWnd returns 0)
#   (3) ucAniGIF.c: SetDIBColorTable gets the real array-element address
#       &(stripBMP.bmiPalette[0]) instead of a by-value stack temporary
#   (4) Form1.c: frx binary GIF blobs go through vb6_UC_BagPutBinLB (lLBound=1)
#   (5) RTL: VisibleHwnd / PictureBox composeBelow background / PropBag lBound helpers
#   (6) DI stubs and manifest include SetDIBColorTable + GetFileAttributesA
param([string]$Root = "")
$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrEmpty($Root)) { $Root = Split-Path -Parent $PSScriptRoot }
$c3 = Join-Path $Root ".build\C3.exe"
$vbp = Join-Path $Root "tests\b980_anigifuc\prjGIFViewer.vbp"
$outDir = Join-Path $Root "output"
if (-not (Test-Path -LiteralPath $c3)) { Write-Host "[FAIL] no C3.exe at $c3"; exit 1 }
if (-not (Test-Path -LiteralPath $vbp)) { Write-Host "[FAIL] no fixture at $vbp"; exit 1 }
$prevEap = $ErrorActionPreference
$ErrorActionPreference = 'Continue'
$out = & $c3 $vbp --arch x86 --output-dir $outDir --dpi-unaware --keep-for-debug 2>&1
$ErrorActionPreference = $prevEap
if ($LASTEXITCODE -ne 0) {
    Write-Host ("[FAIL] fixture build exit=" + $LASTEXITCODE)
    $out | Select-Object -Last 15 | ForEach-Object { Write-Host $_ }
    exit 1
}
$genDir = $null
foreach ($line in $out) {
    $t = "$line"
    $at = $t.IndexOf("intermediates kept at: ")
    if ($at -ge 0) { $genDir = $t.Substring($at + 23).Trim(); break }
}
if (-not $genDir) { Write-Host "[FAIL] no intermediates dir in output"; exit 1 }
$ucC = Join-Path $genDir "ucAniGIF.c"
$formC = Join-Path $genDir "Form1.c"
if (-not (Test-Path -LiteralPath $ucC)) { Write-Host "[FAIL] no ucAniGIF.c under $genDir"; exit 1 }
if (-not (Test-Path -LiteralPath $formC)) { Write-Host "[FAIL] no Form1.c under $genDir"; exit 1 }
$ucText = [IO.File]::ReadAllText($ucC)
$formText = [IO.File]::ReadAllText($formC)
$fail = 0
function Check([string]$what, [bool]$ok, [string]$needle) {
    if ($ok) { Write-Host ("  ok   " + $what) }
    else { Write-Host ("  FAIL " + $what + "  <- " + $needle); $script:fail++ }
}
$exe = Join-Path $outDir "prjGIFViewer.exe"
Check "build emits prjGIFViewer.exe" (Test-Path -LiteralPath $exe) "prjGIFViewer.exe"
$n1 = 'if (vb6_UC_VisibleHwnd()) {'
Check "ucAniGIF.c: UserControl.hWnd read uses vb6_UC_VisibleHwnd()" ($ucText.IndexOf($n1) -ge 0) $n1
$n2 = ', 1  /* .ctl Windowless=-1'
Check "ucAniGIF.c: ucHostDesc windowless slot = 1" ($ucText.IndexOf($n2) -ge 0) $n2
$n3 = '&(stripBMP.bmiPalette[0])'
Check "ucAniGIF.c: SetDIBColorTable receives array element address" ($ucText.IndexOf($n3) -ge 0) $n3
$n4 = 'vb6_UC_BagPutBinLB(_bag, L"GIF",'
Check "Form1.c: frx GIF blob uses BagPutBinLB with frx lBound" ($formText.IndexOf($n4) -ge 0) $n4
$hostC = Join-Path $Root "src\rtl\core\vb6forms\uc\uc_host.c"
$hostWinC = Join-Path $Root "src\rtl\core\vb6forms\uc\uc_host_window.c"
$propBagC = Join-Path $Root "src\rtl\core\vb6forms\uc\uc_propbag.c"
$hostText = [IO.File]::ReadAllText($hostC)
$hostWinText = [IO.File]::ReadAllText($hostWinC)
$propBagText = [IO.File]::ReadAllText($propBagC)
Check "uc_host.c: vb6_UC_VisibleHwnd returns NULL for windowless desc" ($hostText.IndexOf("void* vb6_UC_VisibleHwnd(void)") -ge 0 -and $hostText.IndexOf("desc->windowless") -ge 0) "vb6_UC_VisibleHwnd"
Check "uc_host_window.c: composeBelow paints PictureBox parent via WM_PRINTCLIENT" ($hostWinText.IndexOf("VB6_ImageOrigProc") -ge 0 -and $hostWinText.IndexOf("SendMessageW(parent, WM_PRINTCLIENT") -ge 0) "VB6_ImageOrigProc/WM_PRINTCLIENT"
Check "uc_propbag.c: vb6_UC_BagPutBinLB honours lBound" ($propBagText.IndexOf("void vb6_UC_BagPutBinLB") -ge 0 -and $propBagText.IndexOf("bound.lLbound = (LONG)lBound") -ge 0) "vb6_UC_BagPutBinLB"
$diText = [IO.File]::ReadAllText((Join-Path $Root "src\rtl\core\di\vb6_di_user32_stubs.c")) + [IO.File]::ReadAllText((Join-Path $Root "src\rtl\core\di\vb6_di_win32_stubs.c"))
$manifestText = [IO.File]::ReadAllText((Join-Path $Root "scripts\di_stubs_manifest.txt"))
Check "DI stubs: SetDIBColorTable + GetFileAttributesA present" ($diText.IndexOf("vb6_di_SetDIBColorTable") -ge 0 -and $diText.IndexOf("vb6_di_GetFileAttributesA") -ge 0) "SetDIBColorTable/GetFileAttributesA"
Check "di_stubs_manifest registers SetDIBColorTable + GetFileAttributesA" ($manifestText.IndexOf("vb6_di_SetDIBColorTable") -ge 0 -and $manifestText.IndexOf("vb6_di_GetFileAttributesA") -ge 0) "manifest"
if ($fail -ne 0) { Write-Host ("[FAIL] b980 anigifuc: " + $fail + " assertion(s)"); exit 1 }
Write-Host "[OK] b980 anigifuc"
exit 0
