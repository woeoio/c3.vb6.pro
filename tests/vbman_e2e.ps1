# vbman_e2e.ps1 - end-to-end gate for the C3-built ActiveX DLL:
#   build (optional) -> regsvr32 -> external 32-bit cscript call -> unregister.
# The caller is cscript.exe, NOT a C3-built binary, so it proves the DLL is a real
# COM server (ProgID/CLSID/TypeLib/InprocServer32) that an outside program can use.
#
# Usage:
#   powershell -File tests\vbman_e2e.ps1                 # build VBMAN x86, then verify
#   powershell -File tests\vbman_e2e.ps1 -DllPath <dll>  # reuse an existing build
param(
    [string]$Arch = "x86",
    [string]$DllPath = "",
    [string]$ProgId = "VBMANLIB.cVBMAN",
    [switch]$KeepRegistered
)
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $PSScriptRoot

if (-not $env:C3_VBMAN_LIB_VBP) {
    $env:C3_VBMAN_LIB_VBP = Join-Path $Root 'archive\vbman\src\VBMAN.vbp'
}

if (-not $DllPath) {
    Write-Host "[e2e] building VBMAN ($Arch) via tests\run_vbman_test.ps1 ..."
    $log = Join-Path $env:TEMP ("vbman_e2e_build_{0}.log" -f $PID)
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'run_vbman_test.ps1') `
        -Arch $Arch -NoElevate -KeepWork *>&1 | Tee-Object -FilePath $log | Out-Null
    $rc = $LASTEXITCODE
    if ($rc -ne 0) { throw "run_vbman_test failed rc=$rc (log: $log)" }
    # Do not parse the localized "work dir" line: pick the newest run directory.
    $runRoot = Join-Path $PSScriptRoot '_vb6ref_run'
    $newest = Get-ChildItem $runRoot -Directory -ErrorAction Stop |
        Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if (-not $newest) { throw "no run directory under $runRoot" }
    $DllPath = Join-Path $newest.FullName "$Arch\lib.c3\VBMAN.dll"
}
if (-not (Test-Path $DllPath)) { throw "DLL not found: $DllPath" }
$dll = (Resolve-Path $DllPath).Path
Write-Host ("[e2e] dll = {0} ({1} bytes)" -f $dll, (Get-Item $dll).Length)

$regsvr = Join-Path $env:windir 'SysWOW64\regsvr32.exe'
$cscript = Join-Path $env:windir 'SysWOW64\cscript.exe'
if (-not (Test-Path $regsvr)) { throw "missing $regsvr (need 64-bit Windows)" }

$vbs = Join-Path $env:TEMP ("vbman_e2e_{0}.vbs" -f $PID)
@"
Option Explicit
Dim vm, b64, v
Set vm = CreateObject("$ProgId")
WScript.Echo "e2e:create=" & (Not (vm Is Nothing))
Set b64 = vm.ToolsBase64
WScript.Echo "e2e:b64=" & b64.Encode("abc")
WScript.Echo "e2e:rt=" & b64.Decode("aGVsbG8=")
WScript.Echo "e2e:version=" & (Len(vm.Version()) > 0)
WScript.Echo "e2e:done"
"@ | Set-Content -Path $vbs -Encoding ASCII

$registered = $false
try {
    $p = Start-Process -FilePath $regsvr -ArgumentList '/s', "`"$dll`"" -Wait -PassThru
    Write-Host "[e2e] regsvr32 rc=$($p.ExitCode)"
    if ($p.ExitCode -ne 0) { throw "regsvr32 failed rc=$($p.ExitCode)" }
    $registered = $true

    $out = & $cscript //nologo $vbs 2>&1
    $text = ($out | Out-String)
    Write-Host $text.Trim()
    $want = @(
        'e2e:create=True',
        'e2e:b64=YWJj',
        'e2e:rt=hello',
        'e2e:version=True',
        'e2e:done'
    )
    $missing = @($want | Where-Object { -not $text.Contains($_) })
    if ($missing.Count -gt 0) { throw ("external call missing: " + ($missing -join ', ')) }
    Write-Host "[e2e] PASS (registered + called by external cscript)" -ForegroundColor Green
} finally {
    if ($registered -and -not $KeepRegistered) {
        $p = Start-Process -FilePath $regsvr -ArgumentList '/u', '/s', "`"$dll`"" -Wait -PassThru
        Write-Host "[e2e] unreg rc=$($p.ExitCode)"
    }
    Remove-Item -LiteralPath $vbs -Force -ErrorAction SilentlyContinue
}
