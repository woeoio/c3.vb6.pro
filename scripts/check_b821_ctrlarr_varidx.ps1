# check_b821_ctrlarr_varidx.ps1 - 控件数组 Variant 下标必须经 ctrlIndexIntArg 装箱 (账 #b821)
#
# 病因 (BSNOWCALC 簇 A 落地): 控件数组元素 vb6_CtrlArr_GetAt(&vb6_arr_X, idx) 的 idx 直传
#   int 形参; 当下标是隐式 Variant 循环变量 (For i ... cmd(i)...) → C2440 VARIANT->int。
# 修法: 复用既有 blessed helper CCodeGen::ctrlIndexIntArg(Expr&) (账 #305 第381刀) —— 确为
#   Variant 标量才包 vb6_VariantToLong, 真 int / 字面量原样交 → 既有工程 emit 逐字节不变 (零漂移)。
#
# 判据 (回退防护, 源码级 —— 删掉某站装箱调用即红):
#   R1  helper 声明 1 (cgen_helpers.inc) + 定义 1 (cgen_util_ctrl.cpp)。
#   R2  调用形态下标: cgen_expr_call.cpp 的裸名 / 限定名 atCA 两处都用 ctrlIndexIntArg。
#   R3  成员访问接收者下标: cgen_expr_member_precheck.inc 的 idxArg 用 ctrlIndexIntArg。
#   R4  属性写 (setlet) 下标: cgen_setlet.cpp 的 idxArg 用 ctrlIndexIntArg。
#   R5  默认/具名属性写 下标: cgen_assign_stmt_special.inc 至少 2 处 ctrlIndexIntArg。
#   R6  夹具在位: tests\b821_ctrlarr_varidx\B821.vbp + FormB821.frm。
#   R7  登记在位: run_tests.ps1 含夹具字面路径 + 正针 vb6_CtrlArr_GetAt(&vb6_arr_cmd, vb6_VariantToLong(。
#
# 用法: powershell -File scripts\check_b821_ctrlarr_varidx.ps1
# 退出码: 0 = 全绿; 1 = 有红

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$decl    = Join-Path $root 'src\backend\detail\util\cgen_helpers.inc'
$defn    = Join-Path $root 'src\backend\cgen_util_ctrl.cpp'
$callcpp = Join-Path $root 'src\backend\expr\cgen_expr_call.cpp'
$memprc  = Join-Path $root 'src\backend\detail\expr\cgen_expr_member_precheck.inc'
$setlet  = Join-Path $root 'src\backend\stmt\cgen_setlet.cpp'
$assign  = Join-Path $root 'src\backend\detail\stmt\cgen_assign_stmt_special.inc'
$runner  = Join-Path $root 'tests\run_tests.ps1'
$vbp     = Join-Path $root 'tests\b821_ctrlarr_varidx\B821.vbp'
$frm     = Join-Path $root 'tests\b821_ctrlarr_varidx\FormB821.frm'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Count-Pat($text, $pattern) { return ([regex]::Matches($text, $pattern)).Count }
function Expect($what, $got, $want) {
    if ($got -ne $want) {
        Write-Host ("  RED  " + $what + " : got " + $got + ", want " + $want) -ForegroundColor Red
        $script:red++
    } else {
        Write-Host ("  ok   " + $what + " = " + $got) -ForegroundColor Green
    }
}
function ExpectAtLeast($what, $got, $min) {
    if ($got -lt $min) {
        Write-Host ("  RED  " + $what + " : got " + $got + ", want >= " + $min) -ForegroundColor Red
        $script:red++
    } else {
        Write-Host ("  ok   " + $what + " = " + $got) -ForegroundColor Green
    }
}

# R1
Expect "R1 ctrlIndexIntArg 声明数" (Count-Pat (Read-Text $decl) 'ctrlIndexIntArg\(Expr&') 1
Expect "R1 ctrlIndexIntArg 定义数" (Count-Pat (Read-Text $defn) 'CCodeGen::ctrlIndexIntArg\(') 1
# R2..R4
Expect "R2 cgen_expr_call atCA 装箱" (Count-Pat (Read-Text $callcpp) 'idxCA = ctrlIndexIntArg\(') 2
Expect "R3 member_precheck idxArg 装箱" (Count-Pat (Read-Text $memprc) 'idxArg = ctrlIndexIntArg\(') 1
Expect "R4 setlet idxArg 装箱" (Count-Pat (Read-Text $setlet) 'idxArg = ctrlIndexIntArg\(') 1
# R5
ExpectAtLeast "R5 assign_special 装箱数" (Count-Pat (Read-Text $assign) 'ctrlIndexIntArg\(') 2
# R6
if (-not (Test-Path -LiteralPath $vbp)) { Write-Host "  RED  R6 夹具缺失: $vbp" -ForegroundColor Red; $script:red++ } else { Write-Host "  ok   R6 B821.vbp 在位" -ForegroundColor Green }
if (-not (Test-Path -LiteralPath $frm)) { Write-Host "  RED  R6 夹具缺失: $frm" -ForegroundColor Red; $script:red++ } else { Write-Host "  ok   R6 FormB821.frm 在位" -ForegroundColor Green }
# R7
$rt = Read-Text $runner
Expect "R7 run_tests 登记夹具路径" ([int]($rt.Contains('b821_ctrlarr_varidx\B821.vbp'))) 1
Expect "R7 run_tests 正针" ([int]($rt.Contains('vb6_CtrlArr_GetAt(&vb6_arr_cmd, vb6_VariantToLong('))) 1

if ($script:red -gt 0) {
    Write-Host ("FAILED (" + $script:red + " 项)" ) -ForegroundColor Red
    exit 1
}
Write-Host "PASS: 控件数组 Variant 下标装箱在 5 站齐备 + 夹具/登记在位" -ForegroundColor Green
exit 0
