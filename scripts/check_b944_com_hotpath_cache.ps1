# check_b944_com_hotpath_cache.ps1 — b944 晚绑定/宿主身份热路径缓存哨兵
#
# 由来: APIBible「未分类」列表 5935 行逐条 Fields/EOF/MoveNext/AddItem 实测 4.3–6.0s;
# b944 给 Host_IsHostObject / UnwrapHost / IsFont / IsDispatchable / FlagsFor /
# HasDefaultMemid / 环境变量开关加了结果缓存, 把加载压到 ~0.7s。
# 缓存一旦被后续改动折断或失配失效 (指针地址复用后仍答旧结论), 现场表现就是
# 偶发崩溃或默认属性读错。本哨兵钉住「缓存仍在 + 失效代际仍有全部 bump 点 + 快速
# 路径没有退回每次 GetEnvironmentVariableW」。
#
# 规则:
#   R1 代际变量 vb6_ucIdentityRev 定义/自增只住在 uc_host.c 各一次, 头文件声明在册。
#   R2 所有登记/回收宿主对象/UC/包装器/字体的位置都带 vb6_ucIdentityBump;
#      集合 (Collection) 的 New/Release 也各一次 (Host_IsHostObject 会缓存集合为真)。
#   R3 Host_IsHostObject / UnwrapHost / UC_IsFont 三处缓存都按 (指针, rev) 命中并整体失效;
#      host 调用/取/设属性与 Host_IsHostObject 内不再直呼未缓存的 vb6_uc_isFont。
#   R4 vb6_ComIsDispatchable 的 vtable 缓存只收 MEM_IMAGE 映像内 vtable (手写堆 vtable 不缓存)。
#   R5 vb6_ComFlagsFor / vb6_ComHasDefaultMemid 缓存命中键分别含 (ti, dispid) / ti。
#   R6 环境变量开关统一走 vb6_ComEnvOn 静态缓存, vb6com_invoke.c 内 GetEnvironmentVariableW/getenv 各 1 次。
#   R7 b944 夹具与 run_tests 登记在册 (本哨兵自身也要被 run_tests 引用)。
#
# 用法: powershell -File scripts\check_b944_com_hotpath_cache.ps1 [-Root <目录>]   (PASS = exit 0)
param([string]$Root = "")
$ErrorActionPreference = 'Stop'
if ($Root -eq "") { $Root = Split-Path -Parent $PSScriptRoot }
$fail = @()

function Read-Root([string]$rel) {
    $p = Join-Path $Root $rel
    if (-not (Test-Path -LiteralPath $p)) { $script:fail += ("missing " + $rel); return "" }
    return [System.IO.File]::ReadAllText($p)
}
function Count-Of([string]$t, [string]$lit) {
    if ($t.Length -eq 0) { return 0 }
    return ([regex]::Matches($t, [regex]::Escape($lit))).Count
}
function Need-AtLeast([string]$what, [string]$t, [string]$lit, [int]$n) {
    $c = Count-Of $t $lit
    if ($c -lt $n) { $script:fail += ("$what expected >=$n occurrences of [$lit], got $c") }
}
function Need-Exactly([string]$what, [string]$t, [string]$lit, [int]$n) {
    $c = Count-Of $t $lit
    if ($c -ne $n) { $script:fail += ("$what expected $n occurrences of [$lit], got $c") }
}

$internalH = Read-Root 'src\rtl\core\vb6forms\vb6forms_uc_internal.h'
$hostC     = Read-Root 'src\rtl\core\vb6forms\uc\uc_host.c'
$hostmodel = Read-Root 'src\rtl\core\vb6forms\uc\uc_hostmodel.c'
$controls  = Read-Root 'src\rtl\core\vb6forms\uc\uc_controls.c'
$createInc = Read-Root 'src\rtl\core\vb6forms\uc\detail\uc_host_create.inc'
$collInc   = Read-Root 'src\rtl\core\vb6forms\uc\detail\uc_collection_api.inc'
$callInc   = Read-Root 'src\rtl\core\vb6forms\uc\detail\uc_hostmodel_call.inc'
$getInc    = Read-Root 'src\rtl\core\vb6forms\uc\detail\uc_hostmodel_getprop.inc'
$setInc    = Read-Root 'src\rtl\core\vb6forms\uc\detail\uc_hostmodel_setprop.inc'
$invokeC   = Read-Root 'src\rtl\core\vb6com\vb6com_invoke.c'
$rtlComC   = Read-Root 'src\rtl\core\vb6rtl\vb6rtl_com.c'
$harness   = Read-Root 'tests\run_tests.ps1'

# R1
Need-Exactly 'R1 header extern rev' $internalH 'extern uint32_t vb6_ucIdentityRev;' 1
Need-Exactly 'R1 header bump decl' $internalH 'void vb6_ucIdentityBump(void);' 1
Need-Exactly 'R1 header UC_IsFont decl' $internalH 'int32_t vb6_UC_IsFont(const void* p);' 1
Need-Exactly 'R1 uc_host.c rev init' $hostC 'uint32_t vb6_ucIdentityRev = 1;' 1
Need-Exactly 'R1 uc_host.c rev increment' $hostC 'vb6_ucIdentityRev++' 1
Need-Exactly 'R1 uc_host.c bump def' $hostC 'void vb6_ucIdentityBump(void)' 1
foreach ($pair in @(
        @('hostmodel', $hostmodel), @('uc_controls', $controls), @('uc_host_create', $createInc),
        @('uc_collection_api', $collInc), @('uc_hostmodel_call', $callInc),
        @('uc_hostmodel_getprop', $getInc), @('uc_hostmodel_setprop', $setInc))) {
    Need-Exactly ("R1 no rev write in " + $pair[0]) $pair[1] 'vb6_ucIdentityRev++' 0
    Need-Exactly ("R1 no rev assign in " + $pair[0]) $pair[1] 'vb6_ucIdentityRev =' 0
}

# R2
Need-AtLeast 'R2 hostmodel bumps' $hostmodel 'vb6_ucIdentityBump();' 4
Need-AtLeast 'R2 uc_controls bumps' $controls 'vb6_ucIdentityBump();' 4
Need-AtLeast 'R2 uc_host_create bumps' $createInc 'vb6_ucIdentityBump();' 5
Need-Exactly 'R2 collection lifecycle bumps' $collInc 'vb6_ucIdentityBump();' 2
Need-AtLeast 'R2 collection New present' $collInc 'void* vb6_Collection_New(void)' 1
Need-AtLeast 'R2 collection Release present' $collInc 'int32_t vb6_Collection_Release(void* p)' 1

# R3
Need-Exactly 'R3 hostmodel uses cached UC_IsFont' $hostmodel 'vb6_uc_isFont(' 0
Need-AtLeast 'R3 hostmodel UC_IsFont calls' $hostmodel 'vb6_UC_IsFont(' 2
Need-AtLeast 'R3 hostmodel rev-gated caches' $hostmodel 'if (seenRev != vb6_ucIdentityRev)' 2
Need-AtLeast 'R3 host cache hit key' $hostmodel 'cache[slot].obj == obj && cache[slot].rev == vb6_ucIdentityRev' 1
Need-AtLeast 'R3 wrap cache hit key' $hostmodel 'cache[slot].valid && cache[slot].obj == obj && cache[slot].rev == vb6_ucIdentityRev' 1
foreach ($pair in @(@('call', $callInc), @('getprop', $getInc), @('setprop', $setInc))) {
    Need-Exactly ("R3 " + $pair[0] + ' no raw IsFont') $pair[1] 'vb6_uc_isFont(' 0
    Need-AtLeast ("R3 " + $pair[0] + ' cached IsFont') $pair[1] 'vb6_UC_IsFont(' 1
}
Need-Exactly 'R3 UC_IsFont def' $controls 'int32_t vb6_UC_IsFont(const void* p)' 1
Need-AtLeast 'R3 UC_IsFont rev gate' $controls 'if (seenRev != vb6_ucIdentityRev)' 1
Need-AtLeast 'R3 UC_IsFont hit key' $controls 'cache[slot].p == p && cache[slot].rev == vb6_ucIdentityRev' 1

# R4
Need-AtLeast 'R4 dispatchable vtbl cache lookup' $invokeC 'vb6_ComDispVtblKnown(vtbl)' 2
Need-AtLeast 'R4 dispatchable vtbl cache remember' $invokeC 'vb6_ComDispVtblRemember(vtbl)' 1
Need-AtLeast 'R4 cache only MEM_IMAGE vtables' $invokeC 'mbi.Type != MEM_IMAGE' 1
Need-AtLeast 'R4 readable region fast path' $invokeC 'mbi.RegionSize' 1

# R5
foreach ($lit in @(
        'vb6_ComFlagsCache[fslot].valid',
        'vb6_ComFlagsCache[fslot].ti == ti',
        'vb6_ComFlagsCache[fslot].dispid == dispid',
        'vb6_ComFlagsCache[fslot].flags = answer;')) {
    Need-AtLeast 'R5 flags cache shape' $invokeC $lit 1
}
foreach ($lit in @('vb6_ComDfltCache[dslot].valid', 'vb6_ComDfltCache[dslot].ti == ti', 'vb6_ComDfltCache[dslot].has = has;')) {
    Need-AtLeast 'R5 default-memid cache shape' $invokeC $lit 1
}

# R6
Need-Exactly 'R6 GetEnvironmentVariableW only in env cache' $invokeC 'GetEnvironmentVariableW(' 1
Need-Exactly 'R6 getenv only in env cache' $invokeC 'getenv(' 1
Need-AtLeast 'R6 ComEnvOn definition + 4 wrappers' $invokeC 'vb6_ComEnvOn(' 5
Need-AtLeast 'R6 slot trace getenv cached' $rtlComC 'static int slotTrace = -1;' 1
Need-AtLeast 'R6 slot trace2 getenv cached' $rtlComC 'static int slotTrace2 = -1;' 1

# R7
foreach ($rel in @('tests\b944_com_hotpath_cache\B944.vbp', 'tests\b944_com_hotpath_cache\Mod944.bas')) {
    if (-not (Test-Path -LiteralPath (Join-Path $Root $rel))) { $fail += ('R7 missing fixture ' + $rel) }
}
Need-AtLeast 'R7 fixture registered in run_tests' $harness 'b944_com_hotpath_cache\B944.vbp' 1
Need-AtLeast 'R7 sentinel registered in run_tests' $harness 'check_b944_com_hotpath_cache.ps1' 1

if ($fail.Count -gt 0) {
    $fail | ForEach-Object { Write-Host ("FAIL " + $_) }
    exit 1
}
Write-Host "PASS b944_com_hotpath_cache: identity-rev bumps + caches + MEM_IMAGE guard + fixture registration"
exit 0