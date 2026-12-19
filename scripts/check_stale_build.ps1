# check_stale_build.ps1 - 本地增量构建「改了没生效」诊断 / 兜底工具（账 #305 第64刀 附带的构建坑）
#
# 背景（为什么需要它）:
#   本机 MSVC 只有 2052(中文) 语言资源、无 1033(英文) MUI。CMake+Ninja 用 `deps = msvc`
#   解析 cl 的 /showIncludes 横幅来记录头依赖, 而 ninja 只认英文 "Note: including file:"
#   (1.10.2, 且非英文支持至今未落地)。中文横幅 "注意: 包含文件:" 匹配不到 ⇒ 每个 obj 的
#   头依赖被记成 0 (`ninja -t deps <obj>` 显示 `#deps 0`)。后果: 改任何共享头 / PCH 类头
#   (cgen.hpp → cgen_helpers.inc) / `.inc` 片段, ninja 都不重编引用它的 .cpp → 用了陈旧
#   obj/二进制, 改动看似无效 (本会话反复中招)。VSLANG=1033 需英文语言包, 本机装了才有效。
#   CI(英文 MSVC)与全量构建不受影响。
#
# 这个脚本只做两件事, 且是 opt-in 兜底 —— 不改 build.bat / CI:
#   1) 诊断: 探关键 obj 的 #deps 是否恒为 0, 判定本机增量是否可信。健康(英文/正常)则 no-op。
#   2) 兜底(-Fix): 触发一次"一定正确"的重编 —— touch 全部 .cpp 源 + 各 target 的 cmake_pch.hxx
#      (只改 mtime, 不删任何文件), 让下次 ninja 重编 PCH 与所有 C++ obj ⇒ 头/片段改动必生效。
#      加 -Build 直接顺带跑 build.bat。
#
# 用法:
#   pwsh -File scripts\check_stale_build.ps1              # 只诊断 (健康 exit 0 / 失效 exit 1)
#   pwsh -File scripts\check_stale_build.ps1 -Fix         # 诊断+失效则 touch 强制下次重编正确
#   pwsh -File scripts\check_stale_build.ps1 -Fix -Build  # 上者之后再跑一次 build.bat
# 兼容: Windows PowerShell 5.1 与 pwsh 7 均可运行 (ASCII 正文 + UTF-8 BOM + CRLF)。
# 退出码: 0=增量可信(或已修好) / 1=检测到依赖失效(未给 -Fix) / 2=前置条件不满足(无 build 目录等)

param(
    [string]$Root = "",
    [switch]$Fix,
    [switch]$Build
)

$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrEmpty($Root)) {
    $Root = Split-Path -Parent $PSScriptRoot
}
$buildDir = Join-Path $Root '.build'
$buildNinja = Join-Path $buildDir 'build.ninja'

if (-not (Test-Path -LiteralPath $buildNinja)) {
    Write-Host "check_stale_build: 找不到 $buildNinja —— 工程尚未配置/构建, 无需检查。" -ForegroundColor Yellow
    exit 2
}

# --- 定位 ninja: 先 C3_VS_INSTALL, 再 vswhere, 再常见 VS 根, 最后 PATH ---
function Find-Ninja {
    $cand = @()
    if ($env:C3_VS_INSTALL -and $env:C3_VS_INSTALL -ne '') {
        $cand += (Join-Path $env:C3_VS_INSTALL 'Common7\IDE\CommonExtensions\Microsoft\CMake\Ninja\ninja.exe')
    }
    $vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
    if (Test-Path -LiteralPath $vswhere) {
        try {
            $vsPath = & $vswhere -latest -property installationPath 2>$null | Select-Object -First 1
            if ($vsPath) {
                $cand += (Join-Path $vsPath 'Common7\IDE\CommonExtensions\Microsoft\CMake\Ninja\ninja.exe')
            }
        } catch { }
    }
    $roots = @(
        "${env:ProgramFiles}\Microsoft Visual Studio\2022",
        "${env:ProgramFiles}\Microsoft Visual Studio\2019",
        "${env:ProgramFiles(x86)}\Microsoft Visual Studio\2019",
        "D:\Program Files (x86)\Microsoft Visual Studio\2019",
        "D:\Program Files\Microsoft Visual Studio\2022"
    )
    foreach ($r in $roots) {
        if ($r -and (Test-Path -LiteralPath $r)) {
            $found = Get-ChildItem $r -Recurse -Filter ninja.exe -EA SilentlyContinue |
                     Where-Object { $_.FullName -match 'CommonExtensions\\Microsoft\\CMake\\Ninja' } |
                     Select-Object -First 1
            if ($found) { $cand += $found.FullName }
        }
    }
    foreach ($c in $cand) {
        if ($c -and (Test-Path -LiteralPath $c)) { return $c }
    }
    $onPath = Get-Command ninja -EA SilentlyContinue
    if ($onPath) { return $onPath.Source }
    return ''
}

$ninja = Find-Ninja
if ($ninja -eq '') {
    Write-Host "check_stale_build: 找不到 ninja.exe (设 C3_VS_INSTALL 或装 vswhere) —— 跳过。" -ForegroundColor Yellow
    exit 2
}

# --- 采样几个代表性 obj (C++ 编译单元 + PCH 宿主), 跑 ninja -t deps 读 #deps ---
$objDirRoot = Join-Path $buildDir 'CMakeFiles'
$objs = @(Get-ChildItem $objDirRoot -Recurse -Filter *.obj -EA SilentlyContinue | ForEach-Object { $_.FullName })
if ($objs.Count -eq 0) {
    Write-Host "check_stale_build: build 目录里还没有 .obj —— 先跑一次 build.bat/build.sh 再来看。" -ForegroundColor Yellow
    exit 2
}
# 优先取 cgen/core 的 .cpp.obj 与 cmake_pch.cxx.obj, 保证有代表性
$preferred = @()
foreach ($o in $objs) {
    if ($o -match 'cmake_pch\.cxx\.obj$' -or $o -match '\\(cgen_assign|cgen_expr_call|cgen_base|driver_[a-z]+)\.cpp\.obj$') {
        $preferred += $o
    }
}
$sample = @()
if ($preferred.Count -gt 0) { $sample = $preferred } else { $sample = $objs | Select-Object -First 4 }

function Get-DepsCount {
    param([string]$ObjPath)
    $rel = $ObjPath.Substring($buildDir.Length).TrimStart('\','/')
    $out = & cmd /c "`"$ninja`" -C `"$buildDir`" -t deps `"$rel`"" 2>&1
    $txt = ($out | Out-String)
    $m = [regex]::Match($txt, '#deps\s+(\d+)')
    if ($m.Success) { return [int]$m.Groups[1].Value }
    return -1
}

$totalZero = 0
$totalKnown = 0
$report = @()
$cppZero = 0        # .cpp.obj 里 #deps=0 的个数 (PCH 类头 .cpp 正常不可能为 0 → 是失效铁证)
$cppKnown = 0
$cppDepsMax = 0
foreach ($o in $sample) {
    $n = Get-DepsCount $o
    $leaf = Split-Path -Leaf $o
    if ($n -ge 0) {
        $totalKnown += 1
        if ($n -eq 0) { $totalZero += 1 }
        if ($leaf -match '\.cpp\.obj$') {
            $cppKnown += 1
            if ($n -eq 0) { $cppZero += 1 }
            if ($n -gt $cppDepsMax) { $cppDepsMax = $n }
        }
        $report += ("    {0} : #deps={1}" -f $leaf, $n)
    } else {
        $report += ("    {0} : 未能解析" -f $leaf)
    }
}

Write-Host "check_stale_build: ninja = $ninja"
Write-Host "采样 obj 头依赖记录 (#deps):"
$report | ForEach-Object { Write-Host $_ }

# 判据: 每个真实 .cpp.obj 都 #include 了会拉入成百头文件的 PCH 类头 (cgen.hpp 等) ——
#   正常机器 #deps 应是几十~几百。出现 .cpp.obj #deps=0 (cgen 那一族的本机全 0) 即头追踪失效;
#   或 .cpp.obj #deps 普遍低到 <20 (只漏记了极少), 同样不可信。健康 = 所有 .cpp.obj 都 >=20。
$broken = ($cppZero -gt 0) -or ($cppKnown -gt 0 -and $cppDepsMax -lt 20)
$healthy = ($cppKnown -gt 0 -and $cppZero -eq 0 -and $cppDepsMax -ge 20)

if ($healthy) {
    Write-Host ""
    Write-Host "结论: 增量头依赖追踪正常 (#deps>0) —— 本机改 .hpp/.inc/PCH 会正确触发重编, 无需处理。" -ForegroundColor Green
    exit 0
}

if (-not $broken) {
    Write-Host ""
    Write-Host "结论: 采样无法判定 (#deps 未解析) —— 可能 ninja 版本过旧或 build 目录异常。" -ForegroundColor Yellow
    exit 1
}

Write-Host ""
Write-Host "诊断: 头依赖追踪【失效】 —— 所有采样 obj #deps=0。改共享头 / PCH 类头(cgen.hpp→cgen_helpers.inc) /" -ForegroundColor Red
Write-Host "      `.inc` 片段都不会自动触发依赖它的 .cpp 重编 → 会用到陈旧 obj/二进制, 改动看似无效。" -ForegroundColor Red
Write-Host "根因: 本机 MSVC 仅 2052(中文)、无 1033(英文) 语言包; ninja deps=msvc 只认英文 'Note: including file:'。"
Write-Host "彻底修: 给 VS2019 装英文语言包后, 在构建环境 set VSLANG=1033 (届时增量自愈, 无需本兜底)。"
Write-Host "临时修: 跑本脚本 -Fix 强制正确重建 (只 touch mtime, 不删文件)。"

if (-not $Fix) {
    Write-Host ""
    Write-Host "未给 -Fix —— 仅诊断。要强制下次构建一定吃到改动, 加 -Fix (可再配 -Build)。" -ForegroundColor Yellow
    exit 1
}

# --- -Fix: touch 全部 .cpp 源 + 各 target 的 cmake_pch.hxx (只改时间戳, 不删) ---
$now = Get-Date
$touchedCpp = 0
$cppFiles = @(Get-ChildItem (Join-Path $Root 'src') -Recurse -Filter *.cpp -EA SilentlyContinue)
foreach ($f in $cppFiles) {
    try { $f.LastWriteTime = $now; $touchedCpp += 1 } catch { }
}
$touchedPch = 0
$pchHdr = @(Get-ChildItem $objDirRoot -Recurse -Filter cmake_pch.hxx -EA SilentlyContinue)
foreach ($f in $pchHdr) {
    try { $f.LastWriteTime = $now; $touchedPch += 1 } catch { }
}
Write-Host ""
Write-Host ("-Fix: 已 touch {0} 个 .cpp 源 + {1} 个 cmake_pch.hxx (mtime 前移) → 下次 ninja 会重编 PCH 与全部 C++ obj。" -f $touchedCpp, $touchedPch) -ForegroundColor Green

if ($Build) {
    $bat = Join-Path $Root 'build.bat'
    if (-not (Test-Path -LiteralPath $bat)) {
        Write-Host "check_stale_build: 找不到 build.bat —— 请手动跑构建。" -ForegroundColor Yellow
        exit 1
    }
    Write-Host "开始跑 build.bat ..."
    & cmd /c "`"$bat`""
    Write-Host ("build.bat 退出码 = {0}" -f $LASTEXITCODE)
    if ($LASTEXITCODE -ne 0) { exit 1 }
    # 复验: 重编后抽样 obj 仍 #deps=0 是预期 (依赖追踪仍坏), 但产物已是最新。
    Write-Host "-Fix -Build 完成: 产物已强制重编, 改动现已生效。" -ForegroundColor Green
} else {
    Write-Host "现在跑一次 build.bat (或 build.sh) 即可吃到全部头/片段改动。"
}
exit 0
