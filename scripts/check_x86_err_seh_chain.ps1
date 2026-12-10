# check_x86_err_seh_chain.ps1 - 守成: b745 的 x86 fs:[0] SEH 注册链读数不得静默消失 (账 b745)
#
# 起因: b745 在 vb6_err_trace_raise 末尾补了一段 #if defined(_M_IX86) 的 NtTib.ExceptionList
# (fs:[0]) 链走查, 补 b724/b738 欠的「x86 SEH 链读数」。它是内嵌 RTL 源码 —— 建 C3.exe 时不
# 编译它(只在夹具编译内嵌 RTL 时才编), 所以一个「编译期看不见」的回归(后续刀误删/改错这段)
# 不会让 C3.exe 变红, 也会被双架 CI 之外的路径放过。本道把「这段还在、仍 x86 门控、仍在
# C3_ERR_TRACE 早退守卫之后、仍读 fs:[0]、仍留在 trace_raise 体内」钉成一句可判红的话。
#
# 规则(改坏了会红, 不是装饰):
#   R1 trace_raise 体内确有 __readfsdword(0) 的 SEH 链读数 + seh_chain_len 输出锚点。
#   R2 读数被 #if defined(_M_IX86) ... #endif 包住 (x64 表式 SEH 无运行期链 => 只许 x86 编)。
#   R3 读数位于 C3_ERR_TRACE 的 "<=0) return" 早退守卫之后 => env 关时一行不出(可证 no-op)。
#   R4 整段留在 vb6_err_trace_raise 函数体内(函数首行与列零收尾 } 之间), 没跑到别处。
# 用法: powershell -File scripts\check_x86_err_seh_chain.ps1   (PASS = exit 0)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$rtl = Join-Path $root "src\rtl\core\vb6rtl\vb6rtl.c"
if (-not (Test-Path -LiteralPath $rtl)) { Write-Host "FAIL x86_err_seh_chain: vb6rtl.c not found"; exit 1 }
$lines = @(Get-Content -LiteralPath $rtl)
$bad = @()

function Find-First($arr, $pat, $from, $to) {
    $lo = [Math]::Max(0, $from); $hi = [Math]::Min($to, $arr.Count - 1)
    for ($i = $lo; $i -le $hi; $i++) { if ($arr[$i] -match $pat) { return $i } }
    return -1
}

$trOpen = Find-First $lines 'static\s+void\s+vb6_err_trace_raise\s*\(' 0 ($lines.Count - 1)
if ($trOpen -lt 0) { Write-Host "FAIL x86_err_seh_chain: R0 vb6_err_trace_raise not found"; exit 1 }
$trEnd = Find-First $lines '^\}' ($trOpen + 1) ($lines.Count - 1)
if ($trEnd -lt 0) { Write-Host "FAIL x86_err_seh_chain: R0 trace_raise closing brace not found"; exit 1 }
$a = $trOpen; $b = $trEnd

$guard = Find-First $lines 'C3_ERR_TRACE",\s*NULL,\s*0\)\s*<=\s*0\)\s*return' $a $b
$rd    = Find-First $lines '__readfsdword\(\s*0\s*\)' $a $b
$chain = Find-First $lines 'seh_chain_len' $a $b

$gx = -1
if ($rd -ge 0) { for ($i = $rd; $i -ge $a; $i--) { if ($lines[$i] -match '^\s*#\s*(if\s+defined\s*\(\s*_M_IX86|ifdef\s+_M_IX86)') { $gx = $i; break } } }
$ex = -1
if ($rd -ge 0) { for ($i = $rd; $i -le $b; $i++) { if ($lines[$i] -match '^\s*#\s*endif') { $ex = $i; break } } }

if ($rd -lt 0) { $bad += "R1 __readfsdword(0) SEH-chain readout missing in vb6_err_trace_raise (b745 anchor gone?)" }
if ($chain -lt 0) { $bad += "R1 seh_chain_len output missing in vb6_err_trace_raise (b745 anchor gone?)" }
if ($guard -lt 0) { $bad += "R3 C3_ERR_TRACE <=0) return early guard not found in trace_raise (env-off no-op guarantee lost?)" }
if ($rd -ge 0 -and ($gx -lt 0 -or $gx -ge $rd)) { $bad += "R2 the __readfsdword(0) readout is not inside a #if defined(_M_IX86) block (must be x86-only; x64 has no runtime SEH chain)" }
if ($rd -ge 0 -and ($ex -le $rd)) { $bad += "R2 the x86 #if block wrapping the readout has no #endif after it" }
if ($rd -ge 0 -and $guard -ge 0 -and $rd -lt $guard) { $bad += "R3 SEH readout appears BEFORE the env guard return (it would emit even when C3_ERR_TRACE is unset)" }

if ($bad.Count -gt 0) {
    Write-Host "FAIL x86_err_seh_chain"
    foreach ($m in $bad) { Write-Host ("  " + $m) }
    exit 1
}
Write-Host ("OK x86_err_seh_chain: b745 x86 fs:[0] SEH-chain readout present in trace_raise (body {0}..{1}; guard@{2} < rd@{3} < endif@{4}; ix86#at {5}; chain@{6})" -f $a, $b, ($guard-$a), ($rd-$a), ($ex-$a), ($gx-$a), ($chain-$a))
exit 0