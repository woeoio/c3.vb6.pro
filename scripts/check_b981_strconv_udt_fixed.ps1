# check_b981_strconv_udt_fixed.ps1 - static gate for b981 (StrConv on UDT fixed Byte arrays)
#
# Regression: CSInternetTools CIpHelper does StrConv(.bDescr, vbUnicode) and
# StrConv(.wszName, vbUnicode) where the fields are fixed Byte arrays inside a UDT
# (C type uint8_t[N], not vb6_SafeArray1D*). Passing the raw array address to the
# BSTR-taking vb6_StrConv made it read 4 bytes before the array as a length and
# crash in MultiByteToWideChar with 0xC0000005.
#
# Assert:
#   (1) tests\b981_strconv_udt_fixed.vbp compiles x86
#   (2) generated C routes direct member and With-member fixed Byte arrays to
#       vb6_StrConvFromFixedBytes(ptr, sizeof(field), conv, locale)
#   (3) no raw vb6_StrConv(...buffer...) or vb6_CStrByte(...buffer...) remains
#   (4) RTL declares/defines vb6_StrConvFromFixedBytes
param([string]$Root = "")
$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrEmpty($Root)) { $Root = Split-Path -Parent $PSScriptRoot }
$c3 = Join-Path $Root ".build\C3.exe"
$vbp = Join-Path $Root "tests\b981_strconv_udt_fixed.vbp"
$outDir = Join-Path $Root "output\b981_strconv_udt_fixed"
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
$genC = Join-Path $genDir "B981StrConvUdtFixed.c"
if (-not (Test-Path -LiteralPath $genC)) { Write-Host "[FAIL] no B981StrConvUdtFixed.c under $genDir"; exit 1 }
$genText = [IO.File]::ReadAllText($genC)
$fail = 0
function Check([string]$what, [bool]$ok, [string]$needle) {
    if ($ok) { Write-Host ("  ok   " + $what) }
    else { Write-Host ("  FAIL " + $what + "  <- " + $needle); $script:fail++ }
}
Check "fixture emits B981StrConvUdtFixed.exe" (Test-Path -LiteralPath (Join-Path $outDir "B981StrConvUdtFixed.exe")) "B981StrConvUdtFixed.exe"
$nDirect = 'vb6_StrConvFromFixedBytes((const uint8_t*)(t.buf), (int32_t)sizeof(t.buf), 64, 0)'
Check "direct fixed Byte member uses vb6_StrConvFromFixedBytes + sizeof" ($genText.IndexOf($nDirect) -ge 0) $nDirect
$nWith = 'vb6_StrConvFromFixedBytes((const uint8_t*)(_vb6_with_0->buf), (int32_t)sizeof(_vb6_with_0->buf), 64, 0)'
Check "With-member fixed Byte field uses vb6_StrConvFromFixedBytes + sizeof" ($genText.IndexOf($nWith) -ge 0) $nWith
Check "no raw vb6_StrConv(t.buf) BSTR call" ($genText.IndexOf('vb6_StrConv(t.buf') -lt 0) "vb6_StrConv(t.buf"
Check "no raw vb6_StrConv(_vb6_with_0->buf) BSTR call" ($genText.IndexOf('vb6_StrConv(_vb6_with_0->buf') -lt 0) "vb6_StrConv(_vb6_with_0->buf"
Check "no scalar vb6_CStrByte(t.buf) wrapper" ($genText.IndexOf('vb6_CStrByte(t.buf') -lt 0) "vb6_CStrByte(t.buf"
$hdrPath = Join-Path $Root "src\rtl\core\vb6rtl\vb6rtl_builtin.h"
$rtlPath = Join-Path $Root "src\rtl\core\vb6rtl\vb6rtl_compat.c"
$hdrText = [IO.File]::ReadAllText($hdrPath)
$rtlText = [IO.File]::ReadAllText($rtlPath)
Check "vb6rtl_builtin.h declares vb6_StrConvFromFixedBytes" ($hdrText.IndexOf("vb6_StrConvFromFixedBytes") -ge 0) "vb6_StrConvFromFixedBytes"
Check "vb6rtl_compat.c defines vb6_StrConvFromFixedBytes" ($rtlText.IndexOf("BSTR vb6_StrConvFromFixedBytes") -ge 0) "vb6_StrConvFromFixedBytes"
if ($fail -ne 0) { Write-Host ("[FAIL] b981 strconv udt fixed: " + $fail + " assertion(s)"); exit 1 }
Write-Host "[OK] b981 strconv udt fixed"
exit 0
