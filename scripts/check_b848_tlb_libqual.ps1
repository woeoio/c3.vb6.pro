# check_b848_tlb_libqual.ps1 - typelib 库限定常量需剥库名折值 (账 #b848)
#
# 病因 (KafraDesk 簇 A1): `WinSubHook.MSG_BEFORE` 走 m22 模块限定兜底, qSym 只认 isExternal+
#   sourceModule==mod (typelib 枚举成员登记时未设) → 命中不到 → 发未声明 `vb6_WinSubHook_MSG_BEFORE` C2065。
# 修法: driver 下发 knownTypelibLibNames_ (库名/工程名/模块名/tlb stem, 小写) 给每台 cgen;
#   m22 兜底前加窄闸: modLower 命中该集合 且 裸成员有 hasConstValue 的 EnumMember/Constant → 内联值。
#
# 判据 (回退防护):
#   R1 cgen 成员 knownTypelibLibNames_ + setter setTypelibLibNames。
#   R2 driver collectTypelibLibNames + 三处注入 (module_loop/dll_typelib/dll_entry)。
#   R3 m22 兜底有 typelib-lib 折值闸 (knownTypelibLibNames_.count(modLower2) + 裸符号折值)。
#   R4 夹具 b848 在位 (vendored tlb 相对引用) + 正针 v = 1; + 反针 vb6_WinSubHook_MSG_BEFORE。
#
# 用法: powershell -File scripts\check_b848_tlb_libqual.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$helpers = Join-Path $root 'src\backend\detail\util\cgen_helpers.inc'
$api     = Join-Path $root 'src\backend\detail\util\cgen_api.inc'
$sem     = Join-Path $root 'src\driver\driver_semantics.cpp'
$m22     = Join-Path $root 'src\backend\detail\expr\cgen_expr_member_m22_module.inc'
$ml      = Join-Path $root 'src\driver\detail\driver_codegen_module_loop.inc'
$dt      = Join-Path $root 'src\driver\detail\driver_codegen_dll_typelib.inc'
$de      = Join-Path $root 'src\driver\detail\driver_codegen_dll_entry.inc'
$runner  = Join-Path $root 'tests\run_tests.ps1'
$vbp     = Join-Path $root 'tests\b848_tlb_libqual\B848.vbp'
$tlb     = Join-Path $root 'tests\b848_tlb_libqual\WinSubHook.tlb'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

Has "R1 成员 knownTypelibLibNames_" ((Read-Text $helpers).Contains('std::unordered_set<std::string> knownTypelibLibNames_;'))
Has "R1 setter setTypelibLibNames" ((Read-Text $api).Contains('void setTypelibLibNames'))
$semt = Read-Text $sem
Has "R2 collectTypelibLibNames 定义" ($semt.Contains('Driver::collectTypelibLibNames()'))
Has "R2 module_loop 注入" ((Read-Text $ml).Contains('cgen.setTypelibLibNames(typelibLibNames)'))
Has "R2 dll_typelib 注入" ((Read-Text $dt).Contains('dllCgen.setTypelibLibNames(typelibLibNames)'))
Has "R2 dll_entry 注入" ((Read-Text $de).Contains('comEntryCgen.setTypelibLibNames(typelibLibNames)'))
Has "R3 m22 typelib-lib 折值闸" ((Read-Text $m22).Contains('!knownTypelibLibNames_.empty() && knownTypelibLibNames_.count(modLower2)'))
Has "R4 B848.vbp 在位" (Test-Path -LiteralPath $vbp)
Has "R4 vendored tlb 在位" (Test-Path -LiteralPath $tlb)
$rt = Read-Text $runner
Has "R4 run_tests 登记夹具" ($rt.Contains('b848_tlb_libqual\B848.vbp'))
Has "R4 run_tests 正针" ($rt.Contains('v = 1;'))
Has "R4 run_tests 反针" ($rt.Contains('vb6_WinSubHook_MSG_BEFORE'))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b848 typelib 库限定折值通道 + m22 闸 + 夹具/登记在位" -ForegroundColor Green
exit 0
