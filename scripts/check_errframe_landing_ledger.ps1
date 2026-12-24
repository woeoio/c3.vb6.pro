# check_errframe_landing_ledger.ps1 — b731(第三十刀): 落点台账的**深度戳**与**自愈**的形状哨兵
#
# 这一刀改的是「错误帧台账」的两条不变式:
#
#   ① **落点深度戳** (结构法, b729 §六·次 / b730 §五 的定调):
#      装落点时记下**当刻台账深度** (与 vb6_error_jmp_ptr 平行), raise 时按它
#      **pop-to-depth** (弹到装帧那一层) —— 弹掉的正好是「这一跳跨过去的那几格」,
#      不再依赖「那枚死格恰好记着本次落点」这个**巧合**。
#
#   ② **台账自愈** (真正的行为修复):
#      台账里若留着一格「主人早已返回 / 被 native 展开越过」的**死格**, 位置弹栈会弹
#      **别人的**那一格 ⇒ 全局落点被还原成一枚**死落点** ⇒ 之后任何一次报错都
#      longjmp 进死帧 ⇒ MSVC CRT 抛 STATUS_LONGJUMP(0x80000026) ⇒ 内核包成 0xC000041D。
#      自愈按「压格时记下的栈指针 vs 当前 SP」把死格弹掉, 并把全局状态还原回去。
#
# 为什么要有这道哨兵: 形状门只哈希 --emit-c 的 stdout ⇒ **RTL 内部**改了什么它一个字
#   都不管; 而 ① 的「每一处装帧点都要打戳」一旦漏一处, 弹栈就会弹错层 ⇒ 症状落在
#   「看起来正常的代码」里 ⇒ 没有哨兵就只剩真 PD 才看得见。
#   判据全在源码形状上 (发码两处 + RTL 一处 + comserver 三处 = 六处装帧点), 逐字钉住。
#
# 用法: pwsh -File scripts\check_errframe_landing_ledger.ps1   (PASS = exit 0)
# 负控: 把 src/rtl 或 src/backend 的副本喂进来 (本脚本不写任何文件)。

param(
    [string]$Root = ""
)

$ErrorActionPreference = 'Stop'
if (-not $Root) { $Root = Split-Path -Parent $PSScriptRoot }
$root = $Root

function Read-Text([string]$rel) {
    $p = Join-Path $root $rel
    if (-not (Test-Path -LiteralPath $p)) { Write-Host ("FAIL missing: " + $rel); exit 1 }
    return [System.IO.File]::ReadAllText($p)
}

# 剥注释再数 (与 check_com_server_error_frame.ps1 同一条口径: 说明文字里提到某个形状,
# 不等于代码里有那个形状 —— 但**反过来**也要当心: 有人把注释改哑来迁就尺子。
# 所以这里只剥注释、不改源码, 且每条判据都点在**代码**上)。
function Strip-Code([string]$text) {
    $out = New-Object System.Text.StringBuilder
    $i = 0; $n = $text.Length
    $inBlock = $false; $inLine = $false; $inStr = $false
    while ($i -lt $n) {
        $c = $text[$i]
        $d = if ($i + 1 -lt $n) { $text[$i + 1] } else { [char]0 }
        if ($inLine) { if ($c -eq "`n") { $inLine = $false; [void]$out.Append($c) }; $i++; continue }
        if ($inBlock) { if ($c -eq "*" -and $d -eq "/") { $inBlock = $false; $i += 2; continue }
                        if ($c -eq "`n") { [void]$out.Append($c) }; $i++; continue }
        if ($inStr) { if ($c -eq "`"") { $inStr = $false }; [void]$out.Append($c); $i++; continue }
        if ($c -eq "/" -and $d -eq "*") { $inBlock = $true; $i += 2; continue }
        if ($c -eq "/" -and $d -eq "/") { $inLine = $true; $i += 2; continue }
        if ($c -eq "`"") { $inStr = $true }
        [void]$out.Append($c)
        $i++
    }
    return $out.ToString()
}

function Count-Code([string]$code, [string]$needle) {
    return ([regex]::Matches($code, [regex]::Escape($needle))).Count
}

$rtl  = Strip-Code (Read-Text 'src\rtl\core\vb6rtl\vb6rtl.c')
$hdr  = Strip-Code (Read-Text 'src\rtl\core\vb6rtl\vb6rtl_array.h')
$jmp  = Strip-Code (Read-Text 'src\backend\stmt\cgen_jumps.cpp')
$com  = Strip-Code (Read-Text 'src\rtl\core\vb6comserver\vb6comserver_obj.c')
$bad = @()

# ---- R1: 深度戳本体 (全局 + 头声明 + 台账那一格) ----
if (-not $rtl.Contains('int32_t vb6_error_jmp_depth = -1;')) {
    $bad += "R1 the depth stamp global (vb6_error_jmp_depth) is gone"
}
if (-not $hdr.Contains('extern int32_t vb6_error_jmp_depth;')) {
    $bad += "R1 the depth stamp is not declared in vb6rtl_array.h (the header the generated C includes)"
}
if (-not $rtl.Contains('int32_t jmp_depth;')) {
    $bad += "R1 the error frame does not carry the depth stamp (jmp_depth)"
}

# ---- R2: 深度戳与落点**成对**进出 (Save / Restore / GoToZero) ----
if (-not $rtl.Contains('vb6_err_stack[vb6_err_stack_top].jmp_depth = vb6_error_jmp_depth;')) {
    $bad += "R2 SaveErrState does not store the depth stamp into the frame"
}
if (-not $rtl.Contains('vb6_error_jmp_depth = vb6_err_stack[vb6_err_stack_top].jmp_depth;')) {
    $bad += "R2 RestoreErrState does not restore the depth stamp with the landing"
}
if (-not $rtl.Contains('vb6_error_jmp_depth = caller->jmp_depth;')) {
    $bad += "R2 ErrGoToZero does not hand the caller's depth stamp back with the caller's landing"
}

# ---- R3: **每一处装帧点都要打戳** (七处: 发码两处 + RTL 一处 + comserver 四处; b888 新增 vb6_ComObject_TryInvokeFast) ----
$sites = @(
    @{ name = 'cgen_jumps.cpp'; code = $jmp; expect = 2 },
    @{ name = 'vb6rtl.c';       code = $rtl; expect = 1 },
    @{ name = 'vb6comserver_obj.c'; code = $com; expect = 4 }
)
foreach ($s in $sites) {
    $nInstall = Count-Code $s.code 'vb6_error_jmp_ptr = &'
    $nStamp   = Count-Code $s.code 'vb6_err_landing_stamp();'
    if ($nInstall -ne $s.expect) {
        $bad += ("R3 " + $s.name + " has " + $nInstall + " landing install sites (want " + $s.expect + ")")
    }
    if ($nStamp -ne $nInstall) {
        $bad += ("R3 " + $s.name + " has " + $nStamp + " landing stamps for " + $nInstall +
                 " install sites - every install site must stamp the depth")
    }
}
if (-not $rtl.Contains('void vb6_err_landing_stamp(void) {')) {
    $bad += "R3 the stamp routine (vb6_err_landing_stamp) is gone"
}

# ---- R4: 自愈 (判据 + 挂在五处) ----
if ((Count-Code $rtl 'static void vb6_err_heal_dead_cells(ULONG_PTR cur_sp) {') -ne 1) {
    $bad += "R4 the ledger self-heal routine is missing (or its shape changed: it must take the current point's stack pointer)"
}
$nHeal = Count-Code $rtl 'vb6_err_heal_dead_cells((ULONG_PTR)_AddressOfReturnAddress() + (ULONG_PTR)sizeof(void*));'
if ($nHeal -lt 5) {
    $bad += ("R4 the self-heal is called at " + $nHeal + " places (want >= 5: SaveErrState, RestoreErrState, ErrGoToZero, and the two raise exits)")
}
# 判据必须用「压格时记下的栈指针」(fr->sp) 与**当前点**的栈指针比 —— 这是**台账自己
# 记下的事实**, 不是窥 jmp_buf 的字节 (b730 栽过的地方: 活 handler 常态 [esp]!=eip
# ⇒ 守卫误杀 13 个夹具)。基准必须由**调用者**传进来 (RTL 自己的帧比当前点更深,
# 拿它当基准会把「同深度」的死格漏掉 —— 实测踩过: 那样探针两档都崩)。
if (-not $rtl.Contains('if (fr->sp + (ULONG_PTR)sizeof(void*) >= cur_sp) break;')) {
    $bad += "R4 the self-heal no longer compares the recorded push SP against the current point's SP"
}

# ---- R5: 弹栈按深度 (pop-to-depth), 值匹配只当兜底 ----
if (-not $rtl.Contains('int32_t depth = vb6_error_jmp_depth;')) {
    $bad += "R5 the drop no longer reads the depth stamp (pop-to-depth is gone)"
}
if (-not $rtl.Contains('while (vb6_err_stack_top > depth) {')) {
    $bad += "R5 the drop does not truncate the ledger to the recorded depth"
}
if (-not $rtl.Contains('vb6_err_stack[vb6_err_stack_top - 1].jmp_ptr == target')) {
    $bad += "R5 the value-matching fallback is gone (it must stay as the fallback for landings without a stamp)"
}

# ---- R6: 两个 raise 出口都要自愈 (PD 实测那次走的是 vb6_RaiseError) ----
$nRaiseHeal = 0
foreach ($m in [regex]::Matches($rtl, '(?s)void vb6_(ErrRaise|RaiseError)\(.*?\n\}')) {
    if ($m.Value.Contains('vb6_err_heal_dead_cells(')) { $nRaiseHeal++ }
}
if ($nRaiseHeal -ne 2) {
    $bad += ("R6 only " + $nRaiseHeal + " of the 2 raise exits call the self-heal (both must)")
}

if ($bad.Count -gt 0) {
    Write-Host "FAIL errframe_landing_ledger" -ForegroundColor Red
    $bad | ForEach-Object { Write-Host ("  " + $_) -ForegroundColor Red }
    exit 1
}
Write-Host "PASS errframe_landing_ledger" -ForegroundColor Green
exit 0
