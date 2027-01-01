# check_b850_tlb_enumqual.ps1 - typelib 三段限定枚举成员需折值 (账 #b850)
#
# 病因 (KafraDesk 簇 A1 续): `WinSubHook.eWindowClass.PREDEFINED_BUTTON` 走 m22 时,
#   中间层 `WinSubHook.eWindowClass` 命中 EnumType(非 const), b848 的 2 段闸不折;
#   发成 `vb6_WinSubHook_eWindowClass.PREDEFINED_BUTTON` → C2224 (10 条)。
# 修法: cgen_expr_member.cpp visit(MemberAccessExpr&) 入口新增链顶闸: 仅 node.object 是成员访问
#   (3+段) + 链根标识符 ∈ knownTypelibLibNames_ + 叶成员裸查为带值 EnumMember/Constant → 内联。
#
# 判据 (回退防护):
#   R1 visit(MemberAccessExpr) 有 b850 链顶闸 (node.object 是 MemberAccess + 链根 typelib + 叶折值)。
#   R2 夹具 B850.vbp 在位 (3 段限定) + 正针 (b = 1; c = 2;) + 反针 (vb6_WinSubHook_eWindowClass)。
#
# 用法: powershell -File scripts\check_b850_tlb_enumqual.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$mem    = Join-Path $root 'src\backend\expr\cgen_expr_member.cpp'
$runner = Join-Path $root 'tests\run_tests.ps1'
$vbp    = Join-Path $root 'tests\b850_tlb_enumqual\B850.vbp'
$tlb    = Join-Path $root 'tests\b850_tlb_enumqual\WinSubHook.tlb'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$mt = Read-Text $mem
Has "R1 3+段门 (node.object 是 MemberAccess)" ($mt.Contains('node.object && node.object->kind == ASTNodeKind::MemberAccessExpr'))
Has "R1 typelib 链根判定" ($mt.Contains('knownTypelibLibNames_.count(rootLower850)'))
Has "R1 叶折值 return" ($mt.Contains('lastExpr_ = intConstLiteral(leaf850->constIntValue);'))
Has "R2 B850.vbp 在位" (Test-Path -LiteralPath $vbp)
Has "R2 vendored tlb 在位" (Test-Path -LiteralPath $tlb)
$rt = Read-Text $runner
Has "R2 run_tests 登记夹具" ($rt.Contains('b850_tlb_enumqual\B850.vbp'))
Has "R2 run_tests 正针 b=1" ($rt.Contains('b = 1;'))
Has "R2 run_tests 正针 c=2" ($rt.Contains('c = 2;'))
Has "R2 run_tests 反针" ($rt.Contains('vb6_WinSubHook_eWindowClass'))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b850 typelib 3 段限定枚举成员折值 + 夹具/登记在位" -ForegroundColor Green
exit 0
