# check_crossmod_declare_ansi.ps1 - 跨模块 Declare 的 `ByVal As String` → LPSTR ANSI 编组
#   (账 #624 b820, libxl 等第三方 DLL: 声明在模块 A、调用在模块 B)
#
# 起因: knownDeclareAnsi_ 是 per-CCodeGen 成员, 原先只在「声明所在模块」发码时填。libxl 的
#   Declare 在 xlDeclaration.bas、调用在 Form1.frm → Form1 的 CCodeGen 查不到 → isDeclareAnsiCall
#   =false → ByVal String 裸传 BSTR(UTF-16) 给 ANSI 函数(xlBookSaveA 等) → 存盘失败/表名乱码
#   (实测 Desktop\vb6: SheetCount 2 而非 3, example.xls 不生成)。同模块声明 (Charts2020 那种) 没事。
# 修法: Driver::collectDeclareAnsiNames() 预扫全部模块的非-wide Declare 名, 经 CCodeGen::
#   setDeclareAnsiNames() seed 进每个 cgen (module_loop / dll_typelib / dll_entry 三站),
#   使 isDeclareAnsiCall 在跨模块调用也命中 → 既有 vb6_BSTR_ToANSI_cap 编组随之生效。
#
# 判据 (改坏了会红):
#   R1  建造者: collectDeclareAnsiNames 定义 1 (driver_semantics.cpp) + 声明 1 (driver.hpp)。
#   R2  seed 口: setDeclareAnsiNames 定义 1 (cgen_api.inc), 且三站各 seed 1 (合计 3) —— 少一站 = 那条路仍漏。
#   R3  消费侧: callee_params 以 knownDeclareAnsi_.count(funcLower) 定 isDeclareAnsiCall (2: 裸名 + b851 库限定 typelib 的 MemberAccess 分支)。
#   R4  非-wide 语义: 建造者跳过 dd.isWide (ai/024: DeclareWide 不做 ANSI 转换) 至少出现一次。
#   R5  夹具与登记在位: 两份 .bas 夹具存在 + run_tests.ps1 里有 Test-EmitcShape "b820_crossmod_declare_ansi_shape" 登记 (发码回归的正针)。
#
# 用法: powershell -File scripts\check_crossmod_declare_ansi.ps1
# 退出码: 0 = 全绿; 1 = 红

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$sem     = Join-Path $root 'src\driver\driver_semantics.cpp'
$dhpp    = Join-Path $root 'src\driver\driver.hpp'
$api     = Join-Path $root 'src\backend\detail\util\cgen_api.inc'
$loop    = Join-Path $root 'src\driver\detail\driver_codegen_module_loop.inc'
$dlltl   = Join-Path $root 'src\driver\detail\driver_codegen_dll_typelib.inc'
$dllen   = Join-Path $root 'src\driver\detail\driver_codegen_dll_entry.inc'
$callee  = Join-Path $root 'src\backend\detail\expr\cgen_expr_call_callee_params.inc'
$runner  = Join-Path $root 'tests\run_tests.ps1'
$fxA     = Join-Path $root 'tests\test_crossmod_declare_ansi_a.bas'
$fxB     = Join-Path $root 'tests\test_crossmod_declare_ansi_b.bas'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Count-Pat($text, $pattern) { return ([regex]::Matches($text, $pattern)).Count }
function Expect($what, $got, $want) {
    if ($got -eq $want) { Write-Host ("  ok   " + $what + " = " + $want); return }
    Write-Host ("  RED  " + $what + " = " + $got + "  (期望 " + $want + ")") -ForegroundColor Red
    $script:red++
}

$semTxt = Read-Text $sem
$dhpTxt = Read-Text $dhpp
$apiTxt = Read-Text $api
$loopTxt = Read-Text $loop
$dllTxt = Read-Text $dlltl
$dllETxt = Read-Text $dllen
$calleeTxt = Read-Text $callee
$runTxt = Read-Text $runner

Write-Host 'R1 建造者 (定义 + 声明)'
Expect 'R1 collectDeclareAnsiNames 定义 (driver_semantics.cpp)' (Count-Pat $semTxt 'std::unordered_set<std::string> Driver::collectDeclareAnsiNames') 1
Expect 'R1 collectDeclareAnsiNames 声明 (driver.hpp)' (Count-Pat $dhpTxt 'collectDeclareAnsiNames\(\)') 1

Write-Host 'R2 seed 口 (定义 + 三站)'
Expect 'R2 setDeclareAnsiNames 定义 (cgen_api.inc)' (Count-Pat $apiTxt 'void setDeclareAnsiNames') 1
$seedCount = (Count-Pat $loopTxt 'setDeclareAnsiNames\(declareAnsiNames\)') +
             (Count-Pat $dllTxt 'setDeclareAnsiNames\(declareAnsiNames\)') +
             (Count-Pat $dllETxt 'setDeclareAnsiNames\(declareAnsiNames\)')
Expect 'R2 三站各 seed 1 (module_loop + dll_typelib + dll_entry)' $seedCount 3
Expect 'R2 declareAnsiNames 计算 (typedfield_scan)' (Count-Pat (Read-Text (Join-Path $root 'src\driver\detail\driver_codegen_typedfield_scan.inc')) 'declareAnsiNames = collectDeclareAnsiNames') 1

Write-Host 'R3 消费侧仍以 knownDeclareAnsi_ 定 isDeclareAnsiCall'
Expect 'R3 callee_params knownDeclareAnsi_.count 判据 (裸名 + b851 typelib 限定)' (Count-Pat $calleeTxt 'knownDeclareAnsi_\.count\(funcLower\)') 2

Write-Host 'R4 非-wide 语义 (跳过 DeclareWide)'
Expect 'R4 建造者跳过 dd.isWide' (Count-Pat $semTxt 'dd.isWide') 1

Write-Host 'R5 夹具与发码正针登记在位'
if (-not (Test-Path -LiteralPath $fxA) -or -not (Test-Path -LiteralPath $fxB)) {
    Write-Host '  RED  R5 跨模块 Declare 夹具 .bas 不在盘上' -ForegroundColor Red
    $script:red++
} else {
    Write-Host '  ok   R5 两份 .bas 夹具在盘上'
}
Expect 'R5 Test-EmitcShape 正针登记 (run_tests.ps1)' (Count-Pat $runTxt 'Test-EmitcShape "b820_crossmod_declare_ansi_shape"') 1

if ($script:red -gt 0) {
    Write-Host ('FAILED: ' + $script:red + ' 条红') -ForegroundColor Red
    exit 1
}
Write-Host 'ALL PASS'
exit 0
