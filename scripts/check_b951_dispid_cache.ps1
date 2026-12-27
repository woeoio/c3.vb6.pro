# check_b951_dispid_cache.ps1 — b951 DISPID 缓存键 (obj, vtbl) + 宿主包装器释放清缓存哨兵
#
# 规则:
#   R1 缓存条目同时存 obj 与 vtbl 键字段。
#   R2 查缓存必须同时比对 obj 与 vtbl。
#   R3 两处写缓存都必须同时写 obj 与 vtbl。
#   R4 vb6_DispidCacheDropObject 定义在册, HW_Release 在 free(w) 前调用它。
#   R5 tests/b951_dispid_cache_vtbl 夹具与 run_tests 登记在册。
#
# 用法: powershell -File scripts\check_b951_dispid_cache.ps1 [-Root <目录>]   (PASS = exit 0)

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

$invokeC = Read-Root 'src\rtl\core\vb6com\vb6com_invoke.c'
$hostmodel = Read-Root 'src\rtl\core\vb6forms\uc\uc_hostmodel.c'
$fixture = Read-Root 'tests\b951_dispid_cache_vtbl\Mod951.bas'
$harness = Read-Root 'tests\run_tests.ps1'

# R1: DISPID cache key must contain both object pointer and vtable pointer.
Need-AtLeast 'R1 entry obj field' $invokeC 'void*   obj;' 1
Need-AtLeast 'R1 entry vtbl field' $invokeC 'void*   vtbl;' 1
# R2: cache lookup must compare both obj and vtbl.
Need-Exactly 'R2 lookup obj compare' $invokeC 'vb6_dispid_cache[i].obj == (void*)pDisp &&' 1
Need-Exactly 'R2 lookup vtbl compare' $invokeC 'vb6_dispid_cache[i].vtbl == cacheVtbl &&' 1
# R3: both cache write sites must store obj and vtbl.
Need-Exactly 'R3 write obj' $invokeC '.obj = (void*)pDisp;' 2
Need-Exactly 'R3 write vtbl' $invokeC '.vtbl = cacheVtbl;' 2
# R4: shared-vtable host wrappers must drop cached DISPIDs before free.
Need-Exactly 'R4 drop definition' $invokeC 'void vb6_DispidCacheDropObject(void* obj) {' 1
Need-Exactly 'R4 drop call' $hostmodel 'vb6_DispidCacheDropObject(w);' 1
$iCall = $hostmodel.IndexOf('vb6_DispidCacheDropObject(w);')
$iFree = $hostmodel.IndexOf('vb6_UC_DropWrapPair(w); free(w);')
if ($iCall -lt 0 -or $iFree -lt 0 -or $iCall -gt $iFree) {
    $script:fail += 'R4 drop call must precede wrapper free'
}
# R5: runtime fixture + harness registration (old build reproduced 3704).
Need-AtLeast 'R5 fixture BAD output' $fixture 'B951-BAD=' 1
Need-AtLeast 'R5 fixture DONE output' $fixture 'B951-DONE' 1
Need-AtLeast 'R5 harness fixture' $harness "'b951_dispid_cache_vtbl'" 1
Need-AtLeast 'R5 harness needle' $harness "'B951-BAD=0'" 1

if ($fail.Count -gt 0) {
    $fail | ForEach-Object { Write-Host ("FAIL: " + $_) }
    exit 1
}
Write-Host "PASS check_b951_dispid_cache"
exit 0