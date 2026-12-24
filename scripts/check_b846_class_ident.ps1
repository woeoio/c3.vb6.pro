# check_b846_class_ident.ps1 - `Class` 作标识符需是软关键字 (账 #b846)
#
# 病因 (KafraDesk cWindow.cls): VB6 允许 `Class` 作成员/参数/变量名
#   (`Public Property Get Class()`, `Optional Class As ...`, `Select Case Class`)。
#   C3 把 class 词法成 TokenKind::Class, 但 isSoftKeyword 未含它 → canBeName=false →
#   expectName("Property name") 拒收 → 整段级联 VB2002/2003/2005。
# 修法: Parser::isSoftKeyword 增 `case TokenKind::Class:`。VB6 无 Class 语句关键字; C3
#   仅有的 Class 消费点 (泛型 `Class Name(Of T)` / `End Class`) 走显式 kind==Class/match(Class),
#   不经 canBeName, 故放行安全 (与 CoClass 同法)。
#
# 判据 (回退防护):
#   R1 parser_helpers.cpp isSoftKeyword 含 `case TokenKind::Class:`。
#   R2 夹具 B846.vbp 在位 + run_tests 登记 + 正针 vb6_Class1_prop_get_Class。
#
# 用法: powershell -File scripts\check_b846_class_ident.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$helpers = Join-Path $root 'src\parser\parser_helpers.cpp'
$runner  = Join-Path $root 'tests\run_tests.ps1'
$vbp     = Join-Path $root 'tests\b846_class_ident\B846.vbp'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

# R1: isSoftKeyword body must include the Class case. Scope to the function region.
$ht = Read-Text $helpers
$m = [regex]::Match($ht, 'bool Parser::isSoftKeyword[\s\S]*?\r?\n\}')
Has "R1 isSoftKeyword 含 case TokenKind::Class" ($m.Success -and $m.Value.Contains('case TokenKind::Class:'))
# 确保没把 Class 从别处误删 (canBeName 仍委托 isSoftKeyword)
Has "R1 canBeName 仍走 isSoftKeyword" ($ht.Contains('return kind == TokenKind::Identifier || isSoftKeyword(kind);'))
# R2
Has "R2 B846.vbp 在位" (Test-Path -LiteralPath $vbp)
$rt = Read-Text $runner
Has "R2 run_tests 登记夹具" ($rt.Contains('b846_class_ident\B846.vbp'))
Has "R2 run_tests 正针" ($rt.Contains('vb6_Class1_prop_get_Class'))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b846 Class 软关键字放行 + 夹具/登记在位" -ForegroundColor Green
exit 0
