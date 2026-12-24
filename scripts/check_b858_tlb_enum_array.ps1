# check_b858_tlb_enum_array.ps1 - typelib 限定枚举类型数组 (账 #b858)
#
# 病因 (KafraDesk cSubclass.aMsgTblB() As WinSubHook.eMsg):
#   - driver 按裸名把 WinSubHook.tlb 的 TKIND_ENUM 登记为 EnumType(Long);
#   - resolveArrayElemType 只拿整串 "WinSubHook.eMsg" 查符号 -> miss -> 数组元素退成
#     Object/Variant ⇒ 字段发成 vb6_sa_ptr, aMsgTbl(n) 读出走 vb6_ObjectScalarDouble;
#   - 数组里存的是消息号整数 (如 0x202), 非空指针被当活对象 → 运行期 error 450,
#     右键菜单「关闭」触发 Unload frmMain -> cSubclass.DelMsg 时炸。
#
# 判据:
#   R1 cgen_expr_array.cpp resolveArrayElemType: 点号前缀 ∈ knownTypelibLibNames_ 且裸名类型
#      符号为 EnumType -> 返回 Vb6Type::Long (窄门控, 仅此一档);
#   R2 夹具 b858_tlb_enum_array (类字段数组 As WinSubHook.eMsg + 形参数组 As WinSubHook.eMsg);
#   R3 run_tests 静态门 / 夹具 / emit 正反针登记在位。
#
# 用法: powershell -File scripts\check_b858_tlb_enum_array.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$arrC = Join-Path $root 'src\backend\expr\cgen_expr_array.cpp'
$runner = Join-Path $root 'tests\run_tests.ps1'
$dir = Join-Path $root 'tests\b858_tlb_enum_array'
$vbp = Join-Path $dir 'B858.vbp'
$cls = Join-Path $dir 'C858.cls'
$mod = Join-Path $dir 'Mod858.bas'
$tlb = Join-Path $dir 'WinSubHook.tlb'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$ac = Read-Text $arrC
Has "R1 resolveArrayElemType 标记 b858" ($ac.Contains('b858:') -and $ac.Contains('resolveArrayElemType'))
Has "R1 按 knownTypelibLibNames_ 剥库前缀查裸 EnumType" (
    $ac.Contains('const size_t dot858 = simple.name.rfind(''.'');') -and
    $ac.Contains('knownTypelibLibNames_.count(lib858)') -and
    $ac.Contains('lookupTypeSymbol(simple.name.substr(dot858 + 1))') -and
    $ac.Contains('enum858->kind == SymbolKind::EnumType') -and
    $ac.Contains('return Vb6Type::Long;'))

Has "R2 B858.vbp / C858.cls / Mod858.bas 在位" (
    (Test-Path -LiteralPath $vbp) -and (Test-Path -LiteralPath $cls) -and (Test-Path -LiteralPath $mod))
Has "R2 vendored WinSubHook.tlb 在位" (Test-Path -LiteralPath $tlb)
Has "R2 夹具覆盖类字段数组与形参数组" (
    (Read-Text $cls).Contains('Private aTbl() As WinSubHook.eMsg') -and
    (Read-Text $cls).Contains('Public Sub PutInto(aArg() As WinSubHook.eMsg'))

$rt = Read-Text $runner
Has "R3 run_tests 登记静态门" ($rt.Contains('check_b858_tlb_enum_array.ps1'))
Has "R3 run_tests 登记夹具" ($rt.Contains('b858_tlb_enum_array\B858.vbp'))
Has "R3 run_tests 正针 (Long 数组 + int32 元素读写)" (
    $rt.Contains('vb6_SafeArray1D* aTbl; /* Long array */') -and
    $rt.Contains('me->aTbl = vb6_SafeArrayReDim1D(vb6_sa_long, 1, 1);') -and
    $rt.Contains('VB6_SA_AT(int32_t, (*aArg), 1) = uMsg;'))
Has "R3 run_tests 反针 (无 Object 数组 / 对象标量转换)" (
    $rt.Contains('vb6_ObjectScalarDouble') -and $rt.Contains('VB6_SA_AT(void*, (*aArg)'))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b858 typelib 限定枚举数组类型 + 夹具/登记在位" -ForegroundColor Green
exit 0