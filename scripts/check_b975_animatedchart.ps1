# check_b975_animatedchart.ps1 - static gate for b975-b979 (AnimatedChart project)
#
# Fixture tests\b975_animatedchart is a trimmed copy of Desktop\AnimatedChart (ChartTest.vbp +
# AnimatedChart.ctl + frmTest.frm + bas modules). It compiles x86 with C3 and the gate asserts:
#   (1) build succeeds and ChartTest.exe exists (covers b975 menu separator, UserControl.Print/
#       Line/FontName/FontSize, UDT BSTR packing, String-in-arithmetic codegen, design label)
#   (2) AnimatedChart.c emits b979 transparent AutoSize Label creation with font/BackStyle props
#   (3) AnimatedChart.c emits b978 vb6_CDbl around String ItemID in Mod arithmetic
#   (4) RTL b979 transparent-label backdrop helpers + HOLLOW brush branch are present
param([string]$Root = "")
$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrEmpty($Root)) { $Root = Split-Path -Parent $PSScriptRoot }
$c3 = Join-Path $Root ".build\C3.exe"
$vbp = Join-Path $Root "tests\b975_animatedchart\ChartTest.vbp"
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
$acC = Join-Path $genDir "AnimatedChart.c"
if (-not (Test-Path -LiteralPath $acC)) { Write-Host "[FAIL] no AnimatedChart.c under $genDir"; exit 1 }
$acText = [IO.File]::ReadAllText($acC)
$fail = 0
function Check([string]$what, [bool]$ok, [string]$needle) {
    if ($ok) { Write-Host ("  ok   " + $what) }
    else { Write-Host ("  FAIL " + $what + "  <- " + $needle); $script:fail++ }
}
$exe = Join-Path $outDir "ChartTest.exe"
Check "build emits ChartTest.exe" (Test-Path -LiteralPath $exe) "ChartTest.exe"
$n1 = 'vb6_hwnd_lblInfo = vb6_UC_CreateDesignLabelIn(0, 0, 60, 210, (void*)vb6_UserControl_hWnd, 0, -1);'
Check "AnimatedChart.c: lblInfo uses CreateDesignLabelIn(alignment,autosize)" ($acText.IndexOf($n1) -ge 0) $n1
$n2 = 'vb6_SetControlFontNameW((void*)vb6_hwnd_lblInfo, L"Tahoma");'
Check "AnimatedChart.c: lblInfo Tahoma font emitted" ($acText.IndexOf($n2) -ge 0) $n2
$n3 = 'vb6_SetControlFontSize((void*)vb6_hwnd_lblInfo, 9.0f);'
Check "AnimatedChart.c: lblInfo font size 9 emitted" ($acText.IndexOf($n3) -ge 0) $n3
$n4 = 'vb6_SetLabelBackStyle((void*)vb6_hwnd_lblInfo, 0);'
Check "AnimatedChart.c: lblInfo BackStyle=0 emitted" ($acText.IndexOf($n4) -ge 0) $n4
$n5 = 'vb6_Num_Mod((vb6_CDbl(oChartItem.ItemID) - 1), 10)'
Check "AnimatedChart.c: String ItemID wrapped by vb6_CDbl in Mod" ($acText.IndexOf($n5) -ge 0) $n5
$hostC = Join-Path $Root "src\rtl\core\vb6forms\uc\uc_host_window.c"
$ctrlC = Join-Path $Root "src\rtl\core\vb6forms\vb6forms_ctrl.c"
$widgetC = Join-Path $Root "src\rtl\core\vb6forms\vb6forms_widget.c"
$hostText = [IO.File]::ReadAllText($hostC)
$ctrlText = [IO.File]::ReadAllText($ctrlC)
$widgetText = [IO.File]::ReadAllText($widgetC)
Check "uc_host_window.c: transparent label backdrop helper" ($hostText.IndexOf("int vb6_UC_RepaintChildBackdrop(HWND child)") -ge 0) "vb6_UC_RepaintChildBackdrop"
Check "uc_host_window.c: WM_CTLCOLORSTATIC HOLLOW_BRUSH branch" ($hostText.IndexOf("GetStockObject(HOLLOW_BRUSH)") -ge 0) "HOLLOW_BRUSH"
Check "vb6forms_ctrl.c: UC transparent label show defers to host WM_PAINT sync" ($ctrlText.IndexOf("InvalidateRect(par, NULL, FALSE);") -ge 0) "InvalidateRect(par, NULL, FALSE)"
Check "vb6forms_ctrl.c: UC host branch present" ($ctrlText.IndexOf("VB6_UserControlHost") -ge 0) "VB6_UserControlHost"
Check "vb6forms_widget.c: UC host skips WS_EX_TRANSPARENT" ($widgetText.IndexOf("VB6_UserControlHost") -ge 0) "VB6_UserControlHost"
if ($fail -ne 0) { Write-Host ("[FAIL] b975 animatedchart: " + $fail + " assertion(s)"); exit 1 }
Write-Host "[OK] b975 animatedchart"
exit 0
