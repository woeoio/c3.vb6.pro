# check_q1_alias_narrowing.ps1 - 账 #305 第53刀 (blade-453) 的结构哨兵。
#
# 为什么要这一道 (ProcessMonitor 实证):
#   WebView2Loader.CreateCoreWebView2EnvironmentWithOptions 在 C3 进程里扫**错**的
#   EdgeUpdate 发布通道 GUID ({0D50BFEC}=Dev, 而非已装的 {F3017226}=Stable/Evergreen),
#   同步返回 ERROR_FILE_NOT_FOUND (0x80070002)。对照实验: 纯 C++ caller (真 handler +
#   NULL options) 走同一个 loader/同一台机 → Create 扫 {F3017226} SUCCESS。分叉唯一来自
#   C3 薄 options 对象。根因: 薄对象把原始 MS options 接口 IID 也一并应答了 —— 账 #50 的
#   Q1 别名表给 IVBWebView2EnvironmentOptions 挂了 {0EA2394C}(此 SDK 根本没有)/
#   {C48D539F}(=Options7, 比基础 Options 多 10+ 槽), 却用同一枚 8 槽基础 vtable 应答 ⇒
#   loader QI "成功"后按 richer 接口越界读脏槽 → 误判发布通道 → FILE_NOT_FOUND。
#   IVBWebView2EnvironmentOptions 的 tlb IID {2FDE08A8} 本就 == 真 ICoreWebView2EnvironmentOptions,
#   正常 IID 查询天然命中, 无需别名。
#
# 这一道钉住的不变量 (改坏了会红):
#   Q1 kQ1AliasTab 初始化块必须存在 (哨兵不空转)。
#   Q2 块内**不得**再给 options 挂别名: 既无 "ivbwebview2environmentoptions" 键, 也无
#      {0EA2394C} / {C48D539F} —— 重新引入 = 回到 80070002。
#   Q3 块内**必须**保留 env 完成回调 handler 的别名 {4E8A3389} + 其键
#      (handler 的 TLB IID / MS ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler;
#       blade-451/458 实证 handler 薄指针靠这条别名被 WebView2 按真 IID QI 命中;
#       旧值 {B96D755E} 是 ICoreWebView2Environment 的 IID, 不是 handler, 不得回归)
#
# 用法: powershell -File scripts/check_q1_alias_narrowing.ps1 [-Root <检出根>]   (PASS => exit 0)

param([string]$Root = "")
$ErrorActionPreference = 'Stop'
$root = if ($Root) { (Resolve-Path $Root).Path } else { Split-Path -Parent $PSScriptRoot }
$srcPath = Join-Path $root 'src\driver\driver_frontend.cpp'
if (-not (Test-Path -LiteralPath $srcPath)) { Write-Host ('FAIL missing ' + $srcPath); exit 1 }
$text = [System.IO.File]::ReadAllText($srcPath)

$fails = @()

# ---- Q1: 切出 kQ1AliasTab 的初始化块 ----
$startTag = 'kQ1AliasTab[] ='
$si = $text.IndexOf($startTag)
if ($si -lt 0) { Write-Host 'FAIL Q1: 找不到 kQ1AliasTab 初始化 (改名/搬走 = 哨兵空转)'; exit 1 }
$braceOpen = $text.IndexOf('{', $si)
if ($braceOpen -lt 0) { Write-Host 'FAIL Q1: kQ1AliasTab 没有 { 起始'; exit 1 }
# 匹配大括号深度, 取出整个 { ... } 块
$depth = 0; $end = -1
for ($i = $braceOpen; $i -lt $text.Length; $i++) {
    $c = $text[$i]
    if ($c -eq '{') { $depth++ }
    elseif ($c -eq '}') { $depth--; if ($depth -eq 0) { $end = $i; break } }
}
if ($end -lt 0) { Write-Host 'FAIL Q1: kQ1AliasTab 大括号未闭合'; exit 1 }
$block = $text.Substring($braceOpen, $end - $braceOpen + 1)

# ---- Q2: options 不得再被别名为 richer MS IIDs ----
if ($block -match 'ivbwebview2environmentoptions') {
    $fails += 'Q2: kQ1AliasTab 里仍有 "ivbwebview2environmentoptions" 键 (options 不该挂 raw 别名)'
}
foreach ($bad in @('0EA2394C', 'C48D539F')) {
    if ($block -imatch $bad) { $fails += ('Q2: kQ1AliasTab 里仍出现 {0x}' + $bad + ' (越界 richer-Options 别名, 回归 80070002)') }
}

# ---- Q3: handler 别名必须保留 (env 完成回调靠它) ----
if ($block -imatch '4E8A3389') { $q3okH = $true } else { $q3okH = $false; $fails += 'Q3: kQ1AliasTab 丢了 handler 别名 {4E8A3389} (env 完成回调 QI 会回归)' }
if ($block -imatch 'B96D755E') { $fails += 'Q3: kQ1AliasTab 仍出现 env IID {B96D755E} (不是 handler IID, 会错答 QI)' }
if ($block -match 'ivbwebview2createenvironmentcompletedhandler') { $q3okK = $true } else { $q3okK = $false; $fails += 'Q3: kQ1AliasTab 丢了 handler 键 (create environment completed handler)' }

if ($fails.Count -gt 0) {
    Write-Host 'FAIL: Q1 alias 收窄不变量被破坏:'
    foreach ($f in $fails) { Write-Host ('  ' + $f) }
    exit 1
}

$keys = ([regex]::Matches($block, '"([a-z0-9]+)"\s*,')).Count
Write-Host ('OK check_q1_alias_narrowing: Q1 块在; Q2 options 无 raw 别名 (无 ivbwebview2environmentoptions / 0EA2394C / C48D539F); Q3 handler {4E8A3389}+键保留; 表内键数~' + $keys)
exit 0
