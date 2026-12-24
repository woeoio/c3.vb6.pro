# check_q1_alias_narrowing.ps1 - 账 #305 第53刀 (blade-453) 的结构哨兵。
#
# 背景: 早期版本在 driver_frontend.cpp 里维护了一张按产品名硬编码的
#   kQ1AliasTab，把 WebView2 的完成回调 handler 挂到原生 MS IID 上。
#   后来引入通用 TypeLib 元数据驱动后，sink/handler 的 IID 直接来自
#   声明 TypeLib，不再需要（也不允许）在编译器里按产品名写别名表；
#   当年 options 的 {0EA2394C}/{C48D539F} 越界别名会触发 80070002，也要防止回归。
#
# 这一道钉住的不变量 (改坏了会红):
#   Q1 driver_frontend.cpp 必须仍能被读取，且**不得**再出现 kQ1AliasTab 硬编码别名表。
#   Q2 源文件里不得出现 options/handler 产品名键或已证伪的 MS IID
#      (0EA2394C / C48D539F / B96D755E / 4E8A3389)，IID 一律来自 TypeLib。
#
# 用法: powershell -File scripts/check_q1_alias_narrowing.ps1 [-Root <检出根>]   (PASS => exit 0)

param([string]$Root = "")
$ErrorActionPreference = 'Stop'
$root = if ($Root) { (Resolve-Path $Root).Path } else { Split-Path -Parent $PSScriptRoot }
$srcPath = Join-Path $root 'src\driver\driver_frontend.cpp'
if (-not (Test-Path -LiteralPath $srcPath)) { Write-Host ('FAIL missing ' + $srcPath); exit 1 }
$text = [System.IO.File]::ReadAllText($srcPath)
# 只看代码，不把解释历史教训的注释当硬编码。
$code = [regex]::Replace($text, '/\*[\s\S]*?\*/', '')
$code = [regex]::Replace($code, '//[^\r\n]*', '')

$fails = @()
if ($code -match 'kQ1AliasTab') {
    $fails += 'Q1: driver_frontend.cpp 又出现 kQ1AliasTab 硬编码产品别名表 (应改由 TypeLib 提供 IID)'
}
foreach ($bad in @('ivbwebview2environmentoptions', 'ivbwebview2createenvironmentcompletedhandler',
                   '0EA2394C', 'C48D539F', 'B96D755E', '4E8A3389')) {
    if ($code -imatch $bad) {
        $fails += ('Q2: driver_frontend.cpp 仍出现产品名/IID 硬编码 "' + $bad + '" (TypeLib 元数据驱动禁止按库特判)')
    }
}

if ($fails.Count -gt 0) {
    Write-Host 'FAIL: Q1 alias 收窄/通用化不变量被破坏:'
    foreach ($f in $fails) { Write-Host ('  ' + $f) }
    exit 1
}

Write-Host 'OK check_q1_alias_narrowing: 无 kQ1AliasTab 硬编码别名表; 无 WebView2 产品名/已证伪 IID 特判 (IID 全部来自 TypeLib)'
exit 0