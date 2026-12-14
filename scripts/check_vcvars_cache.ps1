# check_vcvars_cache.ps1 - guard the vcvars env snapshot cache (ai/030, cross-process reuse).
# Spawns C3.exe twice into an isolated LOCALAPPDATA with VCINSTALLDIR cleared (so the capture
# path is actually exercised): run1 must capture + write a .env cache; run2 must report
# "vcvars-cache HIT" and still build a working exe; with C3_NO_VCVARS_CACHE=1 it must NOT hit.
# Pure env-timing guard; no product/codegen involved. PASS => exit 0. Skips if C3.exe absent.
# ASCII-only body (PS 5.1 + pwsh 7 must parse identically).
param([string]$Root = "")
Continue = 'Stop'
$root = if ($Root) { (Resolve-Path $Root).Path } else { Split-Path -Parent $PSScriptRoot }
$exe = Join-Path $root ".build\C3.exe"
if (-not (Test-Path -LiteralPath $exe)) { Write-Host "check_vcvars_cache SKIP (no C3.exe; build first)"; exit 0 }
$src = Join-Path $root "tests\hello.bas"
if (-not (Test-Path -LiteralPath $src)) { Write-Host "check_vcvars_cache SKIP (no hello.bas)"; exit 0 }
$lad = Join-Path $env:TEMP ("c3_vcv_" + [Guid]::NewGuid().ToString("N").Substring(0, 8))
New-Item -ItemType Directory -Force -Path $lad | Out-Null
$prevLad = $env:LOCALAPPDATA; $prevNo = $env:C3_NO_VCVARS_CACHE
$prevVc = $env:VCINSTALLDIR; $prevTgt = $env:VSCMD_ARG_TGT_ARCH
$fail = @()
try {
    $env:LOCALAPPDATA = $lad
    Remove-Item Env:\VCINSTALLDIR -ErrorAction SilentlyContinue
    Remove-Item Env:\VSCMD_ARG_TGT_ARCH -ErrorAction SilentlyContinue
    $env:C3_TIMING = "1"
    $o1 = Join-Path $lad "o1"; New-Item -ItemType Directory -Force -Path $o1 | Out-Null
    $l1 = (& $exe $src --output-dir $o1 --incremental 2>&1) | Out-String
    if ($LASTEXITCODE -ne 0) { $fail += ("run1 rc=" + $LASTEXITCODE) }
    if ($l1 -notmatch "vcvars-inject") { $fail += "run1 did not capture" }
    $cd = Join-Path $lad "C3\vcvars"
    if (-not (Test-Path -LiteralPath $cd)) { $fail += "no cache dir" }
    elseif ((Get-ChildItem $cd -Filter "*.env" | Measure-Object).Count -lt 1) { $fail += "no .env written" }
    $o2 = Join-Path $lad "o2"; New-Item -ItemType Directory -Force -Path $o2 | Out-Null
    $l2 = (& $exe $src --output-dir $o2 --incremental 2>&1) | Out-String
    if ($LASTEXITCODE -ne 0) { $fail += ("run2 rc=" + $LASTEXITCODE) }
    if ($l2 -notmatch "vcvars-cache HIT") { $fail += "run2 not cache HIT" }
    if (-not (Test-Path (Join-Path $o2 "hello.exe"))) { $fail += "run2 no exe" }
    $env:C3_NO_VCVARS_CACHE = "1"
    $o3 = Join-Path $lad "o3"; New-Item -ItemType Directory -Force -Path $o3 | Out-Null
    $l3 = (& $exe $src --output-dir $o3 --incremental 2>&1) | Out-String
    if ($LASTEXITCODE -ne 0) { $fail += ("run3 rc=" + $LASTEXITCODE) }
    if ($l3 -match "vcvars-cache HIT") { $fail += "hatch still HIT (cache not disabled)" }
} finally {
    $env:C3_TIMING = $null
    $env:LOCALAPPDATA = $prevLad
    if ($prevNo) { $env:C3_NO_VCVARS_CACHE = $prevNo } else { Remove-Item Env:\C3_NO_VCVARS_CACHE -ErrorAction SilentlyContinue }
    if ($prevVc) { $env:VCINSTALLDIR = $prevVc }
    if ($prevTgt) { $env:VSCMD_ARG_TGT_ARCH = $prevTgt }
    Remove-Item -Recurse -Force $lad -ErrorAction SilentlyContinue
}
if ($fail.Count -eq 0) { Write-Host "check_vcvars_cache OK (capture + cross-process HIT + hatch MISS)"; exit 0 }
foreach ($f in $fail) { Write-Host ("FAIL: " + $f) }
exit 1
