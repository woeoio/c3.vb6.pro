# check_b823_argtemp_bstr.ps1 - 内建调用抬升实参临时量的类型跟值走 (账 #b823)
#
# 病因 (BSNOWCALC 簇 C 闸 ii): frmCalculator `Clipboard.SetText Val(lbL.Caption)` 生成
#   `double _ag4 = 0; ... _ag4 = vb6_CStrDbl(vb6_Val(...))` → C2440 BSTR→double 赋值 + 传参。
#   抬升临时量的类型走了原始实参推断 (Val→double), 但 argVal 已按 String 形参串化成 BSTR。
# 修法: argVal 是 BSTR 返回式 (vb6_CStrDbl/vb6_CStr/vb6_BSTR_/vb6_VariantToString) 且算出的
#   gtyp 是数值 → BSTR。非数值/已对的一律不动 → 既有工程零漂移。
#
# 判据 (回退防护):
#   R1 arg_variant.inc 里 gtyp102 决策后有 valIsBstr102 覆写块 (VB6 内建调用临时量跟值走)。
#   R2 夹具 B823.vbp 在位 + run_tests 登记 + 正针 BSTR _ag 与 = vb6_CStrDbl(vb6_Val。
#
# 用法: powershell -File scripts\check_b823_argtemp_bstr.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$argv   = Join-Path $root 'src\backend\detail\expr\cgen_expr_call_arg_variant.inc'
$runner = Join-Path $root 'tests\run_tests.ps1'
$vbp    = Join-Path $root 'tests\b823_argtemp_bstr\B823.vbp'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$at = Read-Text $argv
Has "R1 argVal BSTR 识别" ($at.Contains('valIsBstr102'))
Has "R1 数值 gtyp 覆写为 BSTR" ($at.Contains('if (valIsBstr102 && gtypNum102) gtyp102 = "BSTR";'))
Has "R2 B823.vbp 在位" (Test-Path -LiteralPath $vbp)
$rt = Read-Text $runner
Has "R2 run_tests 登记夹具" ($rt.Contains('b823_argtemp_bstr\B823.vbp'))
Has "R2 run_tests 正针 BSTR _ag" ($rt.Contains('BSTR _ag'))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b823 抬升临时量跟值走 BSTR 判据 + 夹具/登记在位" -ForegroundColor Green
exit 0
