# check_b982_udt_nd_array_copy.ps1 - static gate for b982
#
# Regression: clicking "Grayscale Cheetah" in aniGIFuc crashed in CacheColorTables
# (vb6_udtcpy_ColorTableSTRCUT -> vb6_ArrayAssign1D_Cb). The UDT dynamic array
# member Tables() holds a multi-dimensional vb6_SafeArrayND, whose layout differs
# from vb6_SafeArray1D: offset 12 is totalElements, so the old 1D clone treated
# 257 (0x101) as src->data and memcpy faulted 0xC0000005. Unchecking hit the same
# layout mismatch in the generated old-dst destroy (Destroy1D on ND).
#
# Assert:
#   (1) tests\b982_udt_nd_array_copy.vbp compiles x86
#   (2) generated C calls vb6_udtcpy_TColorTables (UDT deep copy with array member)
#   (3) RTL vb6_ArrayAssign1D_Cb has the ND clone branch (vb6_SaNdIsOurs(src))
#   (4) RTL vb6_SafeArrayDestroy1D dispatches ND carriers to vb6_SafeArrayDestroyND
param([string]$Root = "")
$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrEmpty($Root)) { $Root = Split-Path -Parent $PSScriptRoot }
$c3 = Join-Path $Root ".build\C3.exe"
$vbp = Join-Path $Root "tests\b982_udt_nd_array_copy.vbp"
$outDir = Join-Path $Root "output\b982_udt_nd_array_copy"
if (-not (Test-Path -LiteralPath $c3)) { Write-Host "[FAIL] no C3.exe at $c3"; exit 1 }
if (-not (Test-Path -LiteralPath $vbp)) { Write-Host "[FAIL] no fixture at $vbp"; exit 1 }
if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
$prevEap = $ErrorActionPreference
$ErrorActionPreference = 'Continue'
$out = & $c3 $vbp --arch x86 --output-dir $outDir --keep-for-debug 2>&1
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
$genC = Join-Path $genDir "B982UdtNdArrayCopy.c"
if (-not (Test-Path -LiteralPath $genC)) { Write-Host "[FAIL] no B982UdtNdArrayCopy.c under $genDir"; exit 1 }
$genText = [IO.File]::ReadAllText($genC)
$fail = 0
function Check([string]$what, [bool]$ok, [string]$needle) {
    if ($ok) { Write-Host ("  ok   " + $what) }
    else { Write-Host ("  FAIL " + $what + "  <- " + $needle); $script:fail++ }
}
Check "fixture emits B982UdtNdArrayCopy.exe" (Test-Path -LiteralPath (Join-Path $outDir "B982UdtNdArrayCopy.exe")) "B982UdtNdArrayCopy.exe"
Check "generated C deep-copies UDT TColorTables" ($genText.IndexOf('vb6_udtcpy_TColorTables') -ge 0) "vb6_udtcpy_TColorTables"
Check "UDT copy clones Tables via vb6_ArrayAssign1D_Cb" ($genText.IndexOf('vb6_ArrayAssign1D_Cb(NULL, s->Tables') -ge 0) "vb6_ArrayAssign1D_Cb(NULL, s->Tables"
$rtlPath = Join-Path $Root "src\rtl\core\vb6rtl\vb6rtl_array.c"
$rtlText = [IO.File]::ReadAllText($rtlPath)
Check "vb6_ArrayAssign1D_Cb dispatches ND source (vb6_SaNdIsOurs)" ($rtlText.IndexOf('if (src && vb6_SaNdIsOurs(src))') -ge 0) "if (src && vb6_SaNdIsOurs(src))"
Check "vb6_SafeArrayDestroy1D dispatches ND carrier" ($rtlText.IndexOf('if (vb6_SaNdIsOurs(arr)) { vb6_SafeArrayDestroyND((vb6_SafeArrayND*)arr); return; }') -ge 0) "Destroy1D ND dispatch"
if ($fail -ne 0) { Write-Host ("[FAIL] b982 udt nd array copy: " + $fail + " assertion(s)"); exit 1 }
Write-Host "[OK] b982 udt nd array copy"
exit 0
