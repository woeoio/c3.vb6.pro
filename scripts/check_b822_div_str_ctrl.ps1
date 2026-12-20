# check_b822_div_str_ctrl.ps1 - 除法操作数的「裸控件=String默认成员」识别 (账 #b822)
#
# 病因 (BSNOWCALC 簇 C 闸 i): frmCalculator `lbL = lbL / 100` 生成 (double)(vb6_GetControlText)
#   → C2440 wchar_t*→double。divOperand 已有 inferExprType==String→vb6_NumVal, 但裸控件名
#   inferExprType 不答 String (全仓已知)。修法: divOperand 追加 ctrlDefaultPropOf().valueType
#   ==String 的窄判据, 仅当前 C2440 的字符串控制操作数新增 NumVal → 既有工程逐字节不变。
#
# 判据 (回退防护):
#   R1 divOperand 仍引用 ctrlDefaultPropOf + isString(valueType) + vb6_NumVal。
#   R2 夹具 B822.vbp 在位 + run_tests 登记 + 正针 vb6_NumVal(vb6_GetControlText(。
#
# 用法: powershell -File scripts\check_b822_div_str_ctrl.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$bin    = Join-Path $root 'src\backend\expr\cgen_expr_binary.cpp'
$runner = Join-Path $root 'tests\run_tests.ps1'
$vbp    = Join-Path $root 'tests\b822_str_num_ctx\B822.vbp'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$bt = Read-Text $bin
Has "R1 divOperand 用 ctrlDefaultPropOf" ($bt.Contains('ctrlDefaultPropOf(Symbol::toLower(idOp.name))'))
Has "R1 divOperand 判 isString(valueType)" ($bt.Contains('TypeSystem::isString(cdpOp.valueType)'))
Has "R1 divOperand 包 vb6_NumVal" ($bt.Contains('vb6_NumVal(" + cExpr + ")'))
Has "R2 B822.vbp 在位" (Test-Path -LiteralPath $vbp)
$rt = Read-Text $runner
Has "R2 run_tests 登记夹具" ($rt.Contains('b822_str_num_ctx\B822.vbp'))
Has "R2 run_tests 正针" ($rt.Contains('vb6_NumVal(vb6_GetControlText('))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b822 除法字符串控制操作数判据 + 夹具/登记在位" -ForegroundColor Green
exit 0
