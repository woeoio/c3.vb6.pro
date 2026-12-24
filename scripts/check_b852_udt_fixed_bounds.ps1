# check_b852_udt_fixed_bounds.ps1 - UDT 内联定长数组 UBound/LBound 常量折叠 (账 #b852)
#
# 病因 (KafraDesk 首次试跑 error 9):
#   Type tCode: Buf(ARRAY_LB To 272) As Byte 在 UDT 中展开为内联 uint8_t Buf[273],
#   但 `For i = ARRAY_LB To UBound(.Buf)` 仍发成 vb6_UBound(_vb6_with_0->Buf, 1) ——
#   把内联数组当 SafeArray 读 ⇒ 运行期错误 9。且上下界可能引用模块级 Private Const,
#   语义层 Type 预扫描早于该 Const 注册, 必须在 registerDecl 之后再折。
#
# 判据:
#   R1 AST/解析/克隆/符号表保留 arrayLower 与固定上下界;
#   R2 语义层 fillTypeMemberFixedBounds 在 registerDecl 之后折 (含 Const 求值);
#   R3 cgen 的 UBound/LBound 分支折叠 With 成员与显式成员, 动态/越界维号走旧路;
#   R4 夹具 b852_udt_fixed_bounds 在位且 run_tests.ps1 已登记静态门与 emit 正/反针。
#
# 用法: powershell -File scripts\check_b852_udt_fixed_bounds.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$astDecl  = Join-Path $root 'src\ast\detail\ast_decl.hpp'
$parser   = Join-Path $root 'src\parser\parser_decl.cpp'
$clone    = Join-Path $root 'src\ast\ast_clone.cpp'
$symHpp   = Join-Path $root 'src\semantics\symbol_table.hpp'
$semType  = Join-Path $root 'src\semantics\semantic_analyzer_decl_type.cpp'
$semCpp   = Join-Path $root 'src\semantics\semantic_analyzer.cpp'
$semHpp   = Join-Path $root 'src\semantics\semantic_analyzer.hpp'
$fixup    = Join-Path $root 'src\backend\detail\expr\cgen_expr_call_builtin_fixup.inc'
$runner   = Join-Path $root 'tests\run_tests.ps1'
$vbp      = Join-Path $root 'tests\b852_udt_fixed_bounds\B852.vbp'
$bas      = Join-Path $root 'tests\b852_udt_fixed_bounds\b852.bas'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$ad = Read-Text $astDecl
Has "R1 TypeMember 记 arrayLower" ($ad.Contains('arrayLower'))
$pd = Read-Text $parser
Has "R1 parser 保存数组下界 (1 To 272)" ($pd.Contains('arrayLower'))
$cl = Read-Text $clone
Has "R1 ast_clone 克隆 arrayLower" ($cl.Contains('arrayLower'))
$sh = Read-Text $symHpp
Has "R1 UdtMemberInfo 带 fixedLBounds/fixedUBounds" ($sh.Contains('fixedLBounds') -and $sh.Contains('fixedUBounds'))

$st = Read-Text $semType
Has "R2 fillTypeMemberFixedBounds 定义 (按 UdtMemberInfo 折上下界)" (
    $st.Contains('fillTypeMemberFixedBounds') -and $st.Contains('fixedLBounds') -and $st.Contains('fixedUBounds'))
$sc = Read-Text $semCpp
Has "R2 registerDecl 后调用 fillTypeMemberFixedBounds" ($sc.Contains('fillTypeMemberFixedBounds(static_cast<TypeDecl&>(*decl));'))
$sx = Read-Text $semHpp
Has "R2 analyzer 声明 fillTypeMemberFixedBounds" ($sx.Contains('fillTypeMemberFixedBounds'))

$fx = Read-Text $fixup
Has "R3 cgen UBound/LBound 折叠 UDT 内联定长数组" (
    $fx.Contains('udt fixed array UBound') -and $fx.Contains('udt fixed array LBound') -and
    $fx.Contains('fixedUBounds') -and $fx.Contains('fixedLBounds'))
Has "R3 折叠按维号取值且越界/动态回退旧路" (
    $fx.Contains('fixedLBounds') -and $fx.Contains('fixedUBounds') -and $fx.Contains('vb6_UBound'))

Has "R4 B852.vbp 在位" (Test-Path -LiteralPath $vbp)
Has "R4 b852.bas 在位" (Test-Path -LiteralPath $bas)
$rt = Read-Text $runner
Has "R4 run_tests 登记静态门" ($rt.Contains('check_b852_udt_fixed_bounds.ps1'))
Has "R4 run_tests 登记夹具" ($rt.Contains('b852_udt_fixed_bounds\B852.vbp'))
Has "R4 run_tests 正针 UDT 固定界折叠" (
    $rt.Contains('i = 272  /* udt fixed array UBound */;') -and
    $rt.Contains('j = 1  /* udt fixed array LBound */;') -and
    $rt.Contains('5  /* udt fixed array UBound */'))
Has "R4 run_tests 反针 (无 vb6_UBound(_vb6_with_)" ($rt.Contains('vb6_UBound(_vb6_with_'))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b852 UDT 内联定长数组 UBound/LBound 折叠 + 夹具/登记在位" -ForegroundColor Green
exit 0