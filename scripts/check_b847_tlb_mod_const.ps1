# check_b847_tlb_mod_const.ps1 - typelib 模块级常量需捕获值并裸登记 (账 #b847)
#
# 病因 (KafraDesk 簇 B): WinSubHook.tlb 的 TKIND_MODULE Public Const (COL_SYS_MASK 等) 被
#   parseModule 抽进 mod->constants, 但 (1) parseVarDesc 没读 VAR_CONST 值 (2) driver_semantics
#   只登记 mod->functions 不登记 mod->constants → 裸用 COL_SYS_MASK C2065。
# 修法: ComMemberInfo 加 hasConstValue/constIntValue; parseVarDesc 读 VAR_CONST 整型值;
#   driver_semantics 模块循环把 mod->constants 按裸 EnumMember (带值) 登记 (镜像 b818 枚举)。
#
# 判据 (回退防护):
#   R1 ComMemberInfo 有 hasConstValue + constIntValue 字段。
#   R2 parseVarDesc 读 VAR_CONST → hasConstValue/constIntValue。
#   R3 driver_semantics 模块循环遍历 mod->constants 登记裸常量。
#   R4 夹具 B847.vbp 在位 (含 vendored WinSubHook.tlb) + run_tests 登记
#      + 正针 v = (-2147483647 - 1); (b987: INT32_MIN 的安全 C 字面量)。
#
# 用法: powershell -File scripts\check_b847_tlb_mod_const.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$hdr    = Join-Path $root 'src\com\typelib_parser.hpp'
$desc   = Join-Path $root 'src\com\typelib_parser_desc.cpp'
$sem    = Join-Path $root 'src\driver\driver_semantics.cpp'
$runner = Join-Path $root 'tests\run_tests.ps1'
$vbp    = Join-Path $root 'tests\b847_tlb_mod_const\B847.vbp'
$tlb    = Join-Path $root 'tests\b847_tlb_mod_const\WinSubHook.tlb'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

Has "R1 ComMemberInfo.hasConstValue" ((Read-Text $hdr).Contains('bool hasConstValue = false;'))
Has "R1 ComMemberInfo.constIntValue" ((Read-Text $hdr).Contains('int64_t constIntValue = 0;'))
Has "R2 parseVarDesc 读 VAR_CONST" ((Read-Text $desc).Contains('pVD->varkind == VAR_CONST && pVD->lpvarValue'))
Has "R2 parseVarDesc 置 hasConstValue" ((Read-Text $desc).Contains('member.hasConstValue = true'))
$st = Read-Text $sem
Has "R3 driver_semantics 遍历 mod->constants" ($st.Contains('for (auto& c : mod->constants)'))
Has "R3 登记裸常量 (EnumMember+c.name)" ($st.Contains('SymbolKind::EnumMember, c.name, Vb6Type::Long'))
Has "R4 B847.vbp 在位" (Test-Path -LiteralPath $vbp)
Has "R4 vendored WinSubHook.tlb 在位" (Test-Path -LiteralPath $tlb)
$rt = Read-Text $runner
Has "R4 run_tests 登记夹具" ($rt.Contains('b847_tlb_mod_const\B847.vbp'))
Has "R4 run_tests 正针" ($rt.Contains('v = (-2147483647 - 1);'))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b847 typelib 模块常量值捕获+裸登记 + 夹具/tlb/登记在位" -ForegroundColor Green
exit 0
