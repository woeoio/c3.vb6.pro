# check_host_err_landing.ps1 — b732(第三十一刀): 「未处理错误交回宿主」这条形状的哨兵
#
# 这一刀改的是「未处理错误」的两条不变式:
#
#   ① **两个 raise 尾巴不再直接打死宿主**: 没人接住的错误先报完 (stderr / 对话框),
#      再 longjmp 回**宿主装的那枚落点** (消息泵那一层), 由宿主决定「继续还是结束」。
#      宿主没装落点 ⇒ 照旧 ExitProcess / exit (口径一个字不变)。
#
#   ② **落点带线程归属 + 台账深度**: 别的线程报错不许跳进本线程的栈帧; 接住之后
#      VB 错误台账要回退到装落点那一刻的深度 (被 longjmp 跨过去的那些格子的主人已经
#      死了, 留着它们下一次报错就会 longjmp 进死帧 —— 与 b731 那条死格链同一条病根)。
#
# 为什么要有这道哨兵: 这一刀的形状全在 **RTL 内部** ⇒ 形状门 (只哈希 --emit-c 的
#   stdout) 一个字都看不见; 而漏掉任何一条 (比如某个泵没装落点、某个尾巴没交回宿主、
#   某个跨 longjmp 的局部量忘了 volatile) 的症状都落在「看起来正常的代码」里 ——
#   实测就踩过两条: Timer 的防重入守卫被 longjmp 跨过去之后**计时器再也不响**
#   (进程活着但什么都不发生), 以及开关判据用了 `GetEnvironmentVariable(name,NULL,0)>0`
#   把「存在但为空」的环境变量判成「已设」⇒ 口径被静默切回 VB6。
#
# 判据全在源码形状上, 逐字钉住; 用法:
#   pwsh -File scripts\check_host_err_landing.ps1            (PASS = exit 0)
#   pwsh -File scripts\check_host_err_landing.ps1 -Root <副本目录>   (负控)
#   powershell -File scripts\check_host_err_landing.ps1      (PS 5.1 口径也要能跑)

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

# 剥注释再数 (与 check_errframe_landing_ledger.ps1 同一条口径: 说明文字里提到某个形状,
# 不等于代码里有那个形状 —— 但反过来也要当心: 有人把注释改哑来迁就尺子。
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

$rtl   = Strip-Code (Read-Text 'src\rtl\core\vb6rtl\vb6rtl.c')
$hdr   = Strip-Code (Read-Text 'src\rtl\core\vb6rtl\vb6rtl_array.h')
$forms = Strip-Code (Read-Text 'src\rtl\core\vb6forms\vb6forms.c')
$bad = @()

# ---- R1: 落点台账本体 (上限 + 深度 + 线程归属) ----
if (-not $rtl.Contains('#define VB6_HOST_ERR_LANDING_MAX')) {
    $bad += "R1 the host landing table has no bound (VB6_HOST_ERR_LANDING_MAX)"
}
if (-not $rtl.Contains('vb6_host_err_stack[VB6_HOST_ERR_LANDING_MAX]')) {
    $bad += "R1 the host landing table itself is gone (vb6_host_err_stack)"
}
if (-not $rtl.Contains('uint32_t tid;')) {
    $bad += "R1 a landing entry no longer carries its thread id (tid)"
}
if (-not $rtl.Contains('int32_t  err_depth;')) {
    $bad += "R1 a landing entry no longer carries the ledger depth (err_depth)"
}

# ---- R2: 五个入口都要在头文件里声明 (生成的 C 也要看得见) ----
foreach ($fn in @('jmp_buf* vb6_host_err_begin(void);',
                  'void    vb6_host_err_end(void);',
                  'int     vb6_host_err_ready(void);',
                  'int     vb6_host_err_jump(int32_t errNum);',
                  'int     vb6_host_err_take(int32_t errNum);')) {
    if (-not $hdr.Contains($fn)) {
        $bad += ("R2 vb6rtl_array.h does not declare: " + $fn)
    }
}

# ---- R3: 线程归属: 装的时候记, 跳的时候比 ----
if (-not $rtl.Contains('slot->tid = (uint32_t)GetCurrentThreadId();')) {
    $bad += "R3 the landing does not record the installing thread id"
}
if (-not $rtl.Contains('if (slot->tid != (uint32_t)GetCurrentThreadId()) return 0;')) {
    $bad += "R3 the jump does not refuse to cross threads (a longjmp into another thread's frame is undefined)"
}

# ---- R4: 两个 raise 尾巴都要在结束进程**之前**交回宿主 ----
$raiseFns = @{}
foreach ($m in [regex]::Matches($rtl, '(?s)void\s+vb6_(ErrRaise|RaiseError)\s*\([^)]*\)\s*\{.*?\n\}')) {
    $raiseFns[$m.Groups[1].Value] = $m.Value
}
if (-not $raiseFns.ContainsKey('ErrRaise'))   { $bad += "R4 vb6_ErrRaise is gone (cannot find its body)" }
if (-not $raiseFns.ContainsKey('RaiseError')) { $bad += "R4 vb6_RaiseError is gone (cannot find its body)" }
if ($raiseFns.ContainsKey('ErrRaise')) {
    $b = $raiseFns['ErrRaise']
    $iJump = $b.IndexOf('vb6_host_err_jump(errNum)')
    $iExit = $b.IndexOf('ExitProcess(errNum)')
    if ($iJump -lt 0) { $bad += "R4 vb6_ErrRaise never hands the unhandled error back to the host" }
    elseif ($iExit -lt 0) { $bad += "R4 vb6_ErrRaise no longer exits the process (the VB6 fallback is gone)" }
    elseif ($iJump -gt $iExit) { $bad += "R4 vb6_ErrRaise exits the process BEFORE handing the error back to the host" }
}
if ($raiseFns.ContainsKey('RaiseError')) {
    $b = $raiseFns['RaiseError']
    $iJump = $b.IndexOf('vb6_host_err_jump(errNum)')
    $iExit = $b.IndexOf('exit(errNum)')
    if ($iJump -lt 0) { $bad += "R4 vb6_RaiseError never hands the unhandled error back to the host" }
    elseif ($iExit -lt 0) { $bad += "R4 vb6_RaiseError no longer exits the process (the VB6 fallback is gone)" }
    elseif ($iJump -gt $iExit) { $bad += "R4 vb6_RaiseError exits the process BEFORE handing the error back to the host" }
}

# ---- R5: 跳之前先把 VB 错误台账回退到装落点那一刻的深度 ----
if (-not $rtl.Contains('vb6_err_unwind_to_depth(slot->err_depth);')) {
    $bad += "R5 the jump does not unwind the VB error ledger back to the recorded depth"
}
if (-not $rtl.Contains('while (vb6_err_stack_top > depth) {')) {
    $bad += "R5 the unwind no longer truncates the ledger to the recorded depth"
}
if (-not $rtl.Contains('static void vb6_err_unwind_to_depth(int32_t depth) {')) {
    $bad += "R5 the ledger unwind routine is gone (or its shape changed)"
}

# ---- R6: 宿主模型 (主泵 + 模态泵) 都要装落点 ----
if ((Count-Code $forms 'vb6_host_err_begin()') -lt 2) {
    $bad += "R6 the host model installs fewer than 2 landings (main pump + modal pump expected)"
}
if (-not $forms.Contains('setjmp(*hostLanding)')) {
    $bad += "R6 the main pump does not setjmp into its landing"
}
if (-not $forms.Contains('setjmp(*modalLanding)')) {
    $bad += "R6 the modal pump does not setjmp into its landing"
}
if ((Count-Code $forms 'vb6_host_err_end();') -lt 2) {
    $bad += "R6 the host model does not pop its landings (begin/end must be paired)"
}

# ---- R7: 跨 longjmp 存活的局部量必须 volatile (C 标准 7.13.2.1) ----
foreach ($v in @('jmp_buf* volatile hostLanding',
                 'jmp_buf* volatile modalLanding',
                 'volatile int seenVisible721',
                 'volatile int msgCount',
                 'volatile int oleFired44')) {
    if (-not $forms.Contains($v)) {
        $bad += ("R7 a local that survives the longjmp is not volatile: " + $v)
    }
}

# ---- R8: 被 longjmp 跨过去的**收尾状态**必须擦干净 ----
#   (实测: Timer 的 inCallback 复位那行被跨过去 ⇒ 之后每一拍都被丢弃 ⇒ 计时器再也不响)
if ((Count-Code $forms 'static void vb6_ResetDispatchGuards(void) {') -ne 1) {
    $bad += "R8 the dispatch guard reset routine is missing (or its shape changed)"
}
if ((Count-Code $forms 'vb6_ResetDispatchGuards();') -lt 3) {
    $bad += "R8 the dispatch guards are not reset at every catch site (main pump x2 + modal pump expected)"
}
if (-not $forms.Contains('for (int i = 0; i < g_timerCount; i++) g_timerTable[i].inCallback = 0;')) {
    $bad += "R8 the dispatch guard reset no longer clears the timer re-entrancy flag (inCallback) - the whole clearing loop must be there (a mere `inCallback = 0;` also exists in vb6_DispatchTimer, so the flag alone is not evidence)"
}

# ---- R9: 口径开关: C3_HOST_ERR_VB6 (恢复 VB6 口径) 的判据必须严格 ----
if (-not $rtl.Contains('C3_HOST_ERR_VB6')) {
    $bad += "R9 the VB6-mode switch (C3_HOST_ERR_VB6) is gone"
}
if (-not $rtl.Contains('GetEnvironmentVariableA("C3_HOST_ERR_VB6", buf,')) {
    $bad += "R9 the switch no longer reads its value (an empty value must mean OFF)"
}
if ($rtl.Contains('GetEnvironmentVariableA("C3_HOST_ERR_VB6", NULL, 0)')) {
    $bad += "R9 the switch uses the size-query idiom: for an EXISTING BUT EMPTY variable it returns 1 => an empty value would switch the mode ON (measured: the whole mode silently flipped to VB6)"
}

if ($bad.Count -gt 0) {
    Write-Host "FAIL host_err_landing" -ForegroundColor Red
    $bad | ForEach-Object { Write-Host ("  " + $_) -ForegroundColor Red }
    exit 1
}
Write-Host "PASS host_err_landing" -ForegroundColor Green
exit 0
