# tests_github/run_examples.ps1 - scheduled real-world example regression (GitHub CI only)
#
# Trigger: .github/workflows/ci_t0.yml job "examples" (tag github-test-* / nightly cron /
# workflow_dispatch).  It runs after t0 and in parallel with the t1/t2 test matrix, so it
# adds regression coverage without extending the critical path of GitHub Tests T0+T1+T2.
#
# Cases (all x86, compile + 3s GUI startup survival check, same GUI policy as run_t2.ps1):
#   1. CompositionNodes  example_cases\CompositionNodes\applicationNode.vbp -> processing.exe
#   2. MacXScroll        example_cases\MacXScroll\Project1.vbp              -> Project1.exe
#   3. LaunchMe          example_cases\LaunchMe\Source\Test.vbp             -> Projet1.exe
#      (LaunchMe's LAUNCH ME !!.vbg names Source\Test.vbp as StartupProject;
#       C3 compiles the .vbp entry directly.)
#   4. APIBible          example_cases\APIBible\API_Bible.vbp               -> API_Bible.exe
#      (real-world ADO/Jet Access user controls; runtime copies APIDatabase.mdb,
#       INI files and 资源\ next to the exe so startup opens the database.)
#   5. RMListView        example_cases\RMListView\test\Projekt1.vbp         -> Projekt2.exe
#      (real-world ListView UserControl demo; runtime copies test\icons next to
#       the exe for the Grosse Icons view.)
#
# Extra group (-Group extra, separate "examples-extra" job):
#   1. EPMsystem         example_cases\EPMsystem\企业人事管理系统.vbp -> 企业人事管理系统.exe
#      (copies data/xlt/bg/photos/help.chm runtime; data\data.mdb required)
#   2. ComBoxGrid        example_cases\ComBoxGrid\grpTestDGC.vbg      -> prjTestDGC.exe
#   3. CSInternetTools   example_cases\CSInternetTools\CS_Internet_Tools_2.vbp -> CS_Internet_Tools_2.exe
#      (copies Settings.inf/ViewSettings.inf/List.ini runtime; compile + 3s alive smoke only)
#   4. Hyperion          example_cases\Hyperion\Hyperion.vbg -> Hyperion.exe
#      (VBG group source folding: Engine\prjEngine.vbp sources folded into single EXE, no HyperEngine.dll)
#
# Interactive GUI behavior is not automated here: compile + 3s alive smoke is the repository
# convention for interactive GUI projects.  Runtime files needed next to the compiled exe
# (CompositionNodes example*.node; APIBible mdb/INI/资源; RMListView icons) are copied into
# the per-case output directory; APIBible's required runtime entries are checked before compiling.
#
# Usage: pwsh -File tests_github\run_examples.ps1 [-C3Path .build\C3.exe] [-Verbose] [-Incremental] [-Group core|extra]

param(
    [string]$C3Path = "",
    [switch]$Verbose,
    [switch]$Incremental,
    [ValidateSet("core", "extra")]
    [string]$Group = "core"
)

$ErrorActionPreference = "SilentlyContinue"
if ($Incremental) { $IncArg = @('--incremental') } else { $IncArg = @() }

$Root = Split-Path -Parent $PSScriptRoot
if (-not $C3Path) { $C3Path = Join-Path $Root ".build\C3.exe" }
$CasesDir = Join-Path $PSScriptRoot "example_cases"
if ($Group -eq "extra") {
    $OutRoot = Join-Path $Root "output\examples-extra"
} else {
    $OutRoot = Join-Path $Root "output\examples"
}

if (-not (Test-Path -LiteralPath $C3Path)) {
    Write-Host "[ERROR] C3.exe not found: $C3Path (build first or pass -C3Path)" -ForegroundColor Red
    exit 1
}
if (-not (Test-Path -LiteralPath $CasesDir)) {
    Write-Host "[ERROR] example cases directory not found: $CasesDir" -ForegroundColor Red
    exit 1
}
if (-not (Test-Path -LiteralPath $OutRoot)) {
    New-Item -ItemType Directory -Force -Path $OutRoot | Out-Null
}

# === MSVC environment (same discovery / injection as run_t2.ps1) ===
$vswhere = Join-Path ${env:ProgramFiles(x86)} "Microsoft Visual Studio\Installer\vswhere.exe"
$VcVars = $env:C3_VCVARSALL
if (-not $VcVars -and (Test-Path $vswhere)) {
    $vsPath = & $vswhere -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath 2>$null
    if ($vsPath) {
        $candidate = Join-Path $vsPath "VC\Auxiliary\Build\vcvarsall.bat"
        if (Test-Path $candidate) { $VcVars = $candidate }
    }
}
if (-not $VcVars) {
    Write-Host "[ERROR] vcvarsall.bat not found (example projects require MSVC)" -ForegroundColor Red
    exit 1
}
$envLines = cmd /c "call `"$VcVars`" x64 >nul 2>&1 && set" 2>$null
foreach ($line in $envLines) {
    if ($line -match '^([^=]+)=(.*)$') {
        [Environment]::SetEnvironmentVariable($matches[1], $matches[2], "Process")
    }
}
Write-Host "MSVC env: $VcVars"

$script:pass = 0
$script:fail = 0

$examples = if ($Group -eq "extra") {
    @(
        @{
            Name            = "EPMsystem"
            Project         = "EPMsystem\企业人事管理系统.vbp"
            Exe             = "企业人事管理系统.exe"
            Runtime         = @("data", "xlt", "bg", "photos", "help.chm")
            RuntimeRequired = @("data\data.mdb")
        },
        @{
            Name    = "ComBoxGrid"
            Project = "ComBoxGrid\grpTestDGC.vbg"
            Exe     = "prjTestDGC.exe"
            Runtime = @()
        },
        @{
            Name            = "CSInternetTools"
            Project         = "CSInternetTools\CS_Internet_Tools_2.vbp"
            Exe             = "CS_Internet_Tools_2.exe"
            Runtime         = @("Settings.inf", "ViewSettings.inf", "List.ini")
            RuntimeRequired = @()
        },
        @{
            Name    = "Hyperion"
            Project = "Hyperion\Hyperion.vbg"
            Exe     = "Hyperion.exe"
            Runtime = @()
        }
    )
} else {
    @(
        @{
            Name    = "CompositionNodes"
            Project = "CompositionNodes\applicationNode.vbp"
            Exe     = "processing.exe"
            Runtime = @("example*.node")
        },
    @{
        Name    = "MacXScroll"
        Project = "MacXScroll\Project1.vbp"
        Exe     = "Project1.exe"
        Runtime = @()
    },
    @{
        Name            = "LaunchMe"
        Project         = "LaunchMe\Source\Test.vbp"
        Exe             = "Projet1.exe"
        Runtime         = @()
        RuntimeRequired = @()
    },
    @{
        Name            = "APIBible"
        Project         = "APIBible\API_Bible.vbp"
        Exe             = "API_Bible.exe"
        Runtime         = @(
            "APIDatabase.mdb",
            "API_Bible.INI",
            "超级API函数浏览器.INI",
            "资源",
            "使用说明.txt",
            "关于.txt",
            "鸣谢.txt",
            "更新.txt",
            "你能做些什么.txt",
            "注意事项.txt",
            "给 枕善居 发邮件.url",
            "枕善居VB.NET源码博客.url",
            "枕善居VB源码博客.url"
        )
        RuntimeRequired = @("APIDatabase.mdb", "API_Bible.INI", "超级API函数浏览器.INI", "资源")
    },
    @{
        Name            = "RMListView"
        Project         = "RMListView\test\Projekt1.vbp"
        Exe             = "Projekt2.exe"
        Runtime         = @("icons")
        RuntimeRequired = @("icons\OKShield.ico", "icons\Search.ico")
    }
    )
}

$expectedCount = if ($Group -eq "extra") { 4 } else { 5 }
if ($examples.Count -ne $expectedCount) {
    Write-Host "[ERROR] example list count mismatch: $($examples.Count) (expected $expectedCount, group=$Group)" -ForegroundColor Red
    exit 1
}
foreach ($ex in $examples) {
    $projPath = Join-Path $CasesDir $ex.Project
    if (-not (Test-Path -LiteralPath $projPath)) {
        Write-Host "[ERROR] example project missing: $projPath" -ForegroundColor Red
        exit 1
    }
    $reqList = @($ex.RuntimeRequired)
    if ($reqList.Count -eq 0) {
        $reqList = @($ex.Runtime | Where-Object { $_ -notmatch '[*?]' })
    }
    foreach ($req in $reqList) {
        $reqPath = Join-Path (Split-Path -Parent $projPath) $req
        if (-not (Test-Path -LiteralPath $reqPath)) {
            Write-Host "[ERROR] example runtime asset missing: $reqPath" -ForegroundColor Red
            exit 1
        }
    }
}

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  Real-World Example Regression (tests_github)" -ForegroundColor Cyan
Write-Host "  $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

foreach ($ex in $examples) {
    $name = $ex.Name
    $projPath = Join-Path $CasesDir $ex.Project
    $projDir = Split-Path -Parent $projPath
    $workDir = Join-Path $OutRoot $name
    if (Test-Path -LiteralPath $workDir) { Remove-Item -LiteralPath $workDir -Recurse -Force }
    New-Item -ItemType Directory -Force -Path $workDir | Out-Null

    Write-Host -NoNewline "  [EXAMPLE-COMPILE] $name ... "
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $result = & $C3Path $projPath --arch x86 --output-dir $workDir @IncArg 2>&1
    $code = $LASTEXITCODE
    $sw.Stop()
    $compileText = (@($result | ForEach-Object { "$_" }) -join "`r`n")
    [IO.File]::WriteAllText((Join-Path $workDir "compile.txt"), $compileText, [Text.Encoding]::UTF8)

    if ($code -ne 0) {
        $script:fail++
        Write-Host "FAIL (compile, exit=$code, $([int]$sw.Elapsed.TotalSeconds)s)" -ForegroundColor Red
        $errPat = 'error\s+[CDL][0-9]+|fatal\s+error|unresolved\s+external|Permission\s+denied|cannot\s+open|C[0-9]{4}\s*:'
        $errLines = @($result | ForEach-Object { "$_" } | Where-Object { $_ -match $errPat } | Select-Object -First 15)
        if ($errLines.Count -gt 0) {
            Write-Host "  --- error-pattern matches (stdout+stderr) ---"
            $errLines | ForEach-Object { Write-Host "  $_" }
        }
        $result | Select-Object -Last 25 | ForEach-Object { Write-Host "  $_" }
        $c3err = Join-Path $workDir "c3-error.log"
        if (Test-Path -LiteralPath $c3err) {
            Write-Host "  --- c3-error.log tail 40 ---"
            Get-Content -LiteralPath $c3err -Tail 40 | ForEach-Object { Write-Host "  $_" }
        }
        continue
    }

    $exePath = Join-Path $workDir $ex.Exe
    if (-not (Test-Path -LiteralPath $exePath)) {
        $script:fail++
        Write-Host "FAIL (expected exe not found: $($ex.Exe))" -ForegroundColor Red
        $result | Select-Object -Last 15 | ForEach-Object { Write-Host "  $_" }
        continue
    }
    Write-Host "PASS ($([int]$sw.Elapsed.TotalSeconds)s)" -ForegroundColor Green

    # Copy runtime data files/directories (CompositionNodes example*.node; APIBible mdb/INI/资源/help; RMListView icons).
    foreach ($pat in $ex.Runtime) {
        Copy-Item -Path (Join-Path $projDir $pat) -Destination $workDir -Recurse -Force -ErrorAction SilentlyContinue
    }

    Write-Host -NoNewline "  [EXAMPLE-RUN3S] $name ... "
    $alive = $false
    $detail = ""
    try {
        $proc = Start-Process -FilePath $exePath -WorkingDirectory $workDir -PassThru -ErrorAction Stop
        $exited = $proc.WaitForExit(3000)
        if ($exited) {
            $detail = "exited early, code=$($proc.ExitCode)"
        } else {
            $alive = $true
            try { Stop-Process -Id $proc.Id -Force -ErrorAction Stop } catch { }
            try { [void]$proc.WaitForExit(5000) } catch { }
            $detail = "alive 3s, killed"
        }
    } catch {
        $detail = "launch error: $($_.Exception.Message)"
    }
    [IO.File]::WriteAllText((Join-Path $workDir "smoke.txt"), $detail, [Text.Encoding]::UTF8)
    if ($alive) {
        $script:pass++
        Write-Host "PASS ($detail)" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL ($detail)" -ForegroundColor Red
    }
}
Write-Host ""

$total = $script:pass + $script:fail
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  Examples Results: PASS=$($script:pass) FAIL=$($script:fail) TOTAL=$total" -ForegroundColor $(if ($script:fail -gt 0) { "Red" } else { "Green" })
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

if ($script:fail -gt 0) { exit 1 } else { exit 0 }