# run_vbman_demo_matrix.ps1 - 编译 gitcode vbman-demo 仓库里的全部 demo 工程
#
# 用途: CI 每日覆盖 vbman-demo/demos 下所有 .vbp, 也用于本机采集基线。
# 只做「编译 + 产物存在性」验证: demo 大多是 GUI 工程, 无头运行没有语义,
# 运行期断言仍由 ci_vbman.yml 里的 Helloworld HTTP 环回那一步负责。
#
# 输出:
#   - <OutRoot>/<slug>/            每个 demo 的产物与 c3-error.log
#   - <ResultJsonPath>             机器可读结果 (供基线比对)
#   - <SummaryPath>                Markdown 汇总 (可直接进 GITHUB_STEP_SUMMARY)
#
# 基线口径:
#   BaselinePath 指向 JSON: { "knownFailures": ["demos/xxx/A.vbp", ...],
#                             "exclude": ["demos/xxx/B.vbp", ...] }
#   - 不在基线里的 demo 编译失败   -> 退出码 1 (回归)
#   - 基线里的 demo 仍然失败       -> 只记录, 不算回归
#   - 基线里的 demo 已经不存在      -> 退出码 1 (基线过期, 需收缩基线)
#   - 基线里的 demo 已经通过        -> 只记录 (可收缩基线), 不算失败
#   - exclude 里的 demo 根本不编译  -> 不计入结果, 不报过期 (上游工程本身不可编译时用)
#
# 注意: demo 的 Reference 路径相对深度不一致 (3 级/4 级都有), 调用方需保证
#       <DemoRoot>\..\vbman\dist\DLL\VBMAN.dll 与 <DemoRoot>\vbman\dist\DLL\VBMAN.dll
#       两条路径都能解析到同一个 DLL (CI 里用目录联接), 且该 DLL 已注册类型库。

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$C3Path,
    [Parameter(Mandatory = $true)][string]$DemoRoot,
    [Parameter(Mandatory = $true)][string]$OutRoot,
    [string]$SummaryPath = "",
    [string]$ResultJsonPath = "",
    [string]$BaselinePath = "",
    [int]$TimeoutSeconds = 300,
    [switch]$Arch64,
    # 分片: 只编译本片 (ShardIndex in 1..ShardCount); 本片不做基线判定, 判定交给汇总 job
    [int]$ShardIndex = 1,
    [int]$ShardCount = 1,
    # 汇总: 读各分片交回的 JSON, 合并后统一做基线判定 (此时不编译)
    [string]$AggregateFrom = ""
)

$ErrorActionPreference = 'Stop'

function Resolve-FullPath([string]$p) {
    return [System.IO.Path]::GetFullPath($p)
}

$c3 = Resolve-FullPath $C3Path
if (-not (Test-Path $c3)) { throw "C3.exe 不存在: $c3" }
$demoRootFull = Resolve-FullPath $DemoRoot
if (-not (Test-Path $demoRootFull)) { throw "DemoRoot 不存在: $demoRootFull" }
$outFull = Resolve-FullPath $OutRoot
New-Item -ItemType Directory -Force -Path $outFull | Out-Null
$arch = if ($Arch64) { 'x64' } else { 'x86' }

# 大小写不敏感地找 .vbp (仓库里 Exe/OleExe 都有, 扩展名大小写不统一)
$vbps = Get-ChildItem -Path $demoRootFull -Recurse -File |
    Where-Object { $_.Extension -ieq '.vbp' } |
    Sort-Object FullName

if (-not $vbps -or $vbps.Count -eq 0) { throw "在 $demoRootFull 下没找到任何 .vbp" }

# 分片: 按**稳定序** (FullName 排序后的下标) 取模, 同一份清单在 N 片里不重不漏。
if ($ShardCount -lt 1) { throw "ShardCount 必须 >= 1" }
if ($ShardIndex -lt 1 -or $ShardIndex -gt $ShardCount) { throw "ShardIndex 必须在 1..ShardCount" }
if ($ShardCount -gt 1) {
    $allVbps = @($vbps)
    $picked = @(for ($i = 0; $i -lt $allVbps.Count; $i++) {
            if (($i % $ShardCount) -eq ($ShardIndex - 1)) { $allVbps[$i] }
        })
    $vbps = @($picked)
    Write-Host ("分片 {0}/{1}: {2}/{3} 个工程" -f $ShardIndex, $ShardCount, $vbps.Count, $allVbps.Count)
    if ($vbps.Count -eq 0) { throw "本片没有任何工程 (ShardCount 过大?)" }
}

$baseline = $null
if ($BaselinePath -ne "" -and (Test-Path $BaselinePath)) {
    $baseline = Get-Content -Raw -Encoding UTF8 $BaselinePath | ConvertFrom-Json
}
$knownFailures = @{}
if ($baseline -and $baseline.knownFailures) {
    foreach ($k in $baseline.knownFailures) {
        # 基线用正斜杠写（跨平台可读），脚本内部 rel 是反斜杠 —— 这里归一，
        # 否则 ContainsKey 恒假、基线全部被当成“已消失”。
        $knownFailures[([string]$k -replace '/', '\')] = $true
    }
}
$excluded = @{}
if ($baseline -and $baseline.exclude) {
    foreach ($k in $baseline.exclude) {
        $excluded[([string]$k -replace '/', '\')] = $true
    }
}

if ($excluded.Count -gt 0) {
    $before = @($vbps).Count
    $vbps = @($vbps | Where-Object {
            $rel = $_.FullName.Substring($demoRootFull.Length).TrimStart('\', '/') -replace '/', '\'
            -not $excluded.ContainsKey($rel)
        })
    Write-Host ("排除 {0}/{1} 个不参与验证的工程: {2}" -f ($before - $vbps.Count), $before, (($excluded.Keys | Sort-Object) -join ', '))
    if ($vbps.Count -eq 0) { throw "排除后没有剩余工程 (baseline.exclude 过大?)" }
}

$results = New-Object System.Collections.Generic.List[object]
if ($AggregateFrom -ne "") {
    # 汇总模式: 只读各分片的 ResultJson, 不再编译。重复 demo 直接判错 (说明分片清单漂了)。
    $aggRoot = Resolve-FullPath $AggregateFrom
    if (-not (Test-Path $aggRoot)) { throw "AggregateFrom 不存在: $aggRoot" }
    $parts = @(Get-ChildItem -Path $aggRoot -Recurse -Filter '*.json' -File | Sort-Object FullName)
    if ($parts.Count -eq 0) { throw "AggregateFrom 下没有分片 JSON: $aggRoot" }
    $seenDemo = @{}
    foreach ($p in $parts) {
        $j = Get-Content -Raw -Encoding UTF8 $p.FullName | ConvertFrom-Json
        foreach ($r in @($j.results)) {
            if ($null -eq $r) { continue }
            $dn = [string]$r.demo
            if ($seenDemo.ContainsKey($dn)) { throw ("分片之间重复的 demo: " + $dn) }
            $seenDemo[$dn] = $true
            # 基线判据以汇总侧的 baseline 为准：分片可能没收到 -BaselinePath，
            # 它交回的 baseline 字段不可信（实测 7 条已知失败全被当成回归）。
            $results.Add([pscustomobject]@{
                    Demo     = $dn
                    Passed   = [bool]$r.passed
                    Exit     = [int]$r.exit
                    Timeout  = [bool]$r.timeout
                    Seconds  = [double]$r.seconds
                    Exe      = [bool]$r.exe
                    Baseline = $knownFailures.ContainsKey($dn)
                    Error    = [string]$r.error
                }) | Out-Null
        }
    }
    Write-Host ("汇总 {0} 份分片 -> {1} 个工程" -f $parts.Count, $results.Count)
}
$index = 0
foreach ($vbp in $vbps) {
    if ($AggregateFrom -ne "") { break }
    $index++
    $rel = $vbp.FullName.Substring($demoRootFull.Length).TrimStart('\', '/')
    $rel = $rel -replace '/', '\'
    $slug = ($rel -replace '[\\/:*?"<>| ]', '_') -replace '\.vbp$', ''
    $demoOut = Join-Path $outFull $slug
    New-Item -ItemType Directory -Force -Path $demoOut | Out-Null
    $logPath = Join-Path $demoOut 'compile.log'
    $exeName = [System.IO.Path]::GetFileNameWithoutExtension($vbp.Name) + '.exe'
    # VBP 的 Name= 决定产物名 (Project1.vbp 可能产出 TcpClient.exe)，不以文件名猜。
    $vbpName = (Select-String -Path $vbp.FullName -Pattern '^Name="?([^"\r\n]+)"?' | Select-Object -First 1)
    if ($vbpName) { $exeName = $vbpName.Matches[0].Groups[1].Value.Trim() + '.exe' }

    Write-Host ("[{0}/{1}] {2}" -f $index, $vbps.Count, $rel)
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $timedOut = $false
    $exitCode = -1
    try {
        $proc = Start-Process -FilePath $c3 `
            -ArgumentList @('"' + $vbp.FullName + '"', '--arch', $arch, '--output-dir', '"' + $demoOut + '"') `
            -RedirectStandardOutput $logPath -RedirectStandardError ($logPath + '.err') `
            -NoNewWindow -PassThru
        if (-not $proc.WaitForExit($TimeoutSeconds * 1000)) {
            $timedOut = $true
            try { $proc.Kill() } catch { }
            $proc.WaitForExit(10000) | Out-Null
        }
        $exitCode = $proc.ExitCode
    } catch {
        $exitCode = -1
        "启动失败: $($_.Exception.Message)" | Set-Content -Encoding UTF8 $logPath
    }
    $sw.Stop()

    if (Test-Path ($logPath + '.err')) {
        Get-Content ($logPath + '.err') -ErrorAction SilentlyContinue | Add-Content -Encoding UTF8 $logPath
        Remove-Item ($logPath + '.err') -Force -ErrorAction SilentlyContinue
    }

    $exePath = Join-Path $demoOut $exeName
    $hasExe = Test-Path $exePath
    if (-not $hasExe) {
        # 兜底: Name= 缺失/拼写不一致时，只要产物目录里有 exe 就算有时产物
        $hasExe = @(Get-ChildItem $demoOut -Filter *.exe -File -ErrorAction SilentlyContinue).Count -gt 0
    }
    $passed = (-not $timedOut) -and ($exitCode -eq 0) -and $hasExe
    $firstError = ''
    $errLog = Join-Path $demoOut 'c3-error.log'
    if (-not $passed -and (Test-Path $errLog)) {
        $hit = Select-String -Path $errLog -Pattern 'error\s+[A-Z]+\d+|error:|fatal error' -ErrorAction SilentlyContinue |
            Select-Object -First 1
        if ($hit) { $firstError = $hit.Line.Trim() }
    }

    $inBaseline = $knownFailures.ContainsKey($rel)
    $results.Add([pscustomobject]@{
            Demo    = $rel
            Passed  = $passed
            Exit    = $exitCode
            Timeout = $timedOut
            Seconds = [math]::Round($sw.Elapsed.TotalSeconds, 1)
            Exe     = $hasExe
            Baseline = $inBaseline
            Error   = $firstError
        }) | Out-Null
}

# ---- 汇总 ----
$passedCount = @($results | Where-Object { $_.Passed }).Count
$failed = @($results | Where-Object { -not $_.Passed })
$regressions = @($failed | Where-Object { -not $_.Baseline })
$staleBaseline = @()
if ($knownFailures.Count -gt 0) {
    $seen = @{}
    foreach ($r in $results) { $seen[$r.Demo] = $true }
    foreach ($k in $knownFailures.Keys) {
        if (-not $seen.ContainsKey($k) -and -not $excluded.ContainsKey($k)) { $staleBaseline += $k }
    }
}

$lines = New-Object System.Collections.Generic.List[string]
$lines.Add("# vbman-demo 编译矩阵")
$lines.Add("")
$lines.Add(("- 架构: {0};工程数: {1};通过: {2};失败: {3};回归: {4}" -f $arch, $results.Count, $passedCount, $failed.Count, $regressions.Count))
if ($excluded.Count -gt 0) {
    $lines.Add("- 已排除（不参与验证）: " + (($excluded.Keys | Sort-Object) -join ', '))
}
$lines.Add("")
$lines.Add("| demo | 结果 | 耗时(s) | 说明 |")
$lines.Add("|---|---|---|---|")
foreach ($r in $results) {
    $state = if ($r.Passed) { 'PASS' } elseif ($r.Baseline) { 'KNOWN-FAIL' } else { 'FAIL' }
    $note = ''
    if ($r.Timeout) { $note = '超时' }
    elseif (-not $r.Passed) {
        if (-not $r.Exe) { $note = '无 exe 产物' }
        if ($r.Error -ne '') {
            $e = $r.Error -replace '\|', '\|'
            if ($e.Length -gt 140) { $e = $e.Substring(0, 140) + '…' }
            $note = (($note + ' ' + $e).Trim())
        }
    }
    $lines.Add(("| {0} | {1} | {2} | {3} |" -f $r.Demo, $state, $r.Seconds, $note))
}
if ($staleBaseline.Count -gt 0) {
    $lines.Add("")
    $lines.Add("基线里已不存在的工程:")
    foreach ($s in $staleBaseline) { $lines.Add("- $s") }
}
$summary = $lines -join "`r`n"

if ($SummaryPath -ne "") {
    $sp = Resolve-FullPath $SummaryPath
    New-Item -ItemType Directory -Force -Path ([System.IO.Path]::GetDirectoryName($sp)) | Out-Null
    Set-Content -Path $sp -Value $summary -Encoding UTF8
}
Write-Host $summary

if ($ResultJsonPath -ne "") {
    $rp = Resolve-FullPath $ResultJsonPath
    New-Item -ItemType Directory -Force -Path ([System.IO.Path]::GetDirectoryName($rp)) | Out-Null
    $payload = [pscustomobject]@{
        arch          = $arch
        generatedAt   = (Get-Date).ToString('o')
        total         = $results.Count
        passed        = $passedCount
        failed        = $failed.Count
        regressions   = @($regressions | ForEach-Object { $_.Demo })
        staleBaseline = $staleBaseline
        results       = @($results | ForEach-Object {
                [pscustomobject]@{
                    demo = $_.Demo; passed = $_.Passed; exit = $_.Exit; timeout = $_.Timeout
                    seconds = $_.Seconds; exe = $_.Exe; baseline = $_.Baseline; error = $_.Error
                }
            })
    }
    $payload | ConvertTo-Json -Depth 6 | Set-Content -Encoding UTF8 $rp
}

Write-Host ("`n通过 {0}/{1}; 失败 {2}; 回归 {3}" -f $passedCount, $results.Count, $failed.Count, $regressions.Count)

# 分片 job 只负责编译与交回读数; 基线判定 (回归/过期) 只在汇总 job 做。
if ($ShardCount -gt 1) {
    Write-Host "分片模式: 本片不做基线判定"
    exit 0
}

if ($regressions.Count -gt 0) {
    Write-Host "回归 demo:"
    foreach ($r in $regressions) { Write-Host ("  - {0} (exit={1}, exe={2})" -f $r.Demo, $r.Exit, $r.Exe) }
    exit 1
}
if ($staleBaseline.Count -gt 0) {
    Write-Host "基线过期: 下列工程已不存在, 请从 baseline 里删除"
    foreach ($s in $staleBaseline) { Write-Host "  - $s" }
    exit 1
}
exit 0
