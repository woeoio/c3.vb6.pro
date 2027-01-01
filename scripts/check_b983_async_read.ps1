# check_b983_async_read.ps1 - static gate for b983
#
# Regression: UserControl.AsyncRead was a no-op in C3, so aniGIFuc's
# "Load GIF from URL (Example)" never raised UserControl_AsyncReadProgress /
# AsyncReadComplete. When the remote fetch failed, the app neither showed the
# second failure MsgBox nor reached `Command2.Enabled = False`.
#
# Fix: cgen emits the two AsyncRead callback slots into vb6_UserControlDesc;
# uc_host.c runs the fetch on a worker thread (WinHTTP or local file), reports
# AsyncProperty (BytesRead/BytesMax/StatusCode/Status/PropertyName/Value) and
# dispatches Progress/Complete on the UI thread via SetTimer(NULL,...).
# CancelAsyncRead marks the request canceled so a failed request raises only
# Progress(Error) and does not follow with AsyncReadComplete.
#
# Assert:
#   (1) tests\b983_async_read\B983.vbp compiles x86 and emits B983AsyncRead.exe
#   (2) generated UcAsyncProbe.c hooks Progress/Complete into ucHostDesc and
#       calls vb6_UserControl_AsyncRead / CancelAsyncRead
#   (3) RTL vb6_UserControl_AsyncRead forwards to vb6_UC_AsyncReadStart (not no-op)
#   (4) uc_host.c implements worker fetch + AsyncProperty IDispatch + UI timer
#       dispatch + canceled suppression + HTTP error mapping
param([string]$Root = "")
$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrEmpty($Root)) { $Root = Split-Path -Parent $PSScriptRoot }
$c3 = Join-Path $Root ".build\C3.exe"
$vbp = Join-Path $Root "tests\b983_async_read\B983.vbp"
$outDir = Join-Path $Root "output\b983_async_read"
if (-not (Test-Path -LiteralPath $c3)) { Write-Host "[FAIL] no C3.exe at $c3"; exit 1 }
if (-not (Test-Path -LiteralPath $vbp)) { Write-Host "[FAIL] no fixture at $vbp"; exit 1 }
if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
$prevEap = $ErrorActionPreference
$ErrorActionPreference = 'Continue'
$out = & $c3 $vbp --arch x86 --output-dir $outDir --keep-for-debug 2>&1
$ErrorActionPreference = $prevEap
if ($LASTEXITCODE -ne 0) {
    Write-Host ("[FAIL] fixture build exit=" + $LASTEXITCODE)
    $out | Select-Object -Last 15 | ForEach-Object { Write-Host $_ }
    exit 1
}
$genDir = $null
foreach ($line in $out) {
    $t = "$line"
    $at = $t.IndexOf("intermediates kept at: ")
    if ($at -ge 0) { $genDir = $t.Substring($at + 23).Trim(); break }
}
if (-not $genDir) { Write-Host "[FAIL] no intermediates dir in output"; exit 1 }
$ucC = Join-Path $genDir "UcAsyncProbe.c"
if (-not (Test-Path -LiteralPath $ucC)) { Write-Host "[FAIL] no UcAsyncProbe.c under $genDir"; exit 1 }
$ucText = [IO.File]::ReadAllText($ucC)
$fail = 0
function Check([string]$what, [bool]$ok, [string]$needle) {
    if ($ok) { Write-Host ("  ok   " + $what) }
    else { Write-Host ("  FAIL " + $what + "  <- " + $needle); $script:fail++ }
}
$exe = Join-Path $outDir "B983AsyncRead.exe"
Check "build emits B983AsyncRead.exe" (Test-Path -LiteralPath $exe) "B983AsyncRead.exe"
Check "generated UC calls vb6_UserControl_AsyncRead" ($ucText.IndexOf('vb6_UserControl_AsyncRead(') -ge 0) "vb6_UserControl_AsyncRead("
Check "generated UC calls vb6_UserControl_CancelAsyncRead" ($ucText.IndexOf('vb6_UserControl_CancelAsyncRead(') -ge 0) "vb6_UserControl_CancelAsyncRead("
Check "generated UC wires AsyncReadProgress wrapper" ($ucText.IndexOf('vb6_UcAsyncProbe_ucHostAsyncReadProgress') -ge 0) "vb6_UcAsyncProbe_ucHostAsyncReadProgress"
Check "generated UC wires AsyncReadComplete wrapper" ($ucText.IndexOf('vb6_UcAsyncProbe_ucHostAsyncReadComplete') -ge 0) "vb6_UcAsyncProbe_ucHostAsyncReadComplete"
Check "ucHostDesc registers Progress/Complete callback slots" ($ucText.IndexOf('vb6_UcAsyncProbe_ucHostAsyncReadProgress, vb6_UcAsyncProbe_ucHostAsyncReadComplete') -ge 0) "desc async slots"
$comText = [IO.File]::ReadAllText((Join-Path $Root "src\rtl\core\vb6rtl\vb6rtl_com.c"))
Check "vb6_UserControl_AsyncRead forwards to host async reader" ($comText.IndexOf('vb6_UC_AsyncReadStart((const wchar_t*)url') -ge 0) "vb6_UC_AsyncReadStart"
Check "CancelAsyncRead forwards to host cancel" ($comText.IndexOf('vb6_UC_AsyncReadCancel((const wchar_t*)propName)') -ge 0) "vb6_UC_AsyncReadCancel"
$hostText = [IO.File]::ReadAllText((Join-Path $Root "src\rtl\core\vb6forms\uc\uc_host.c"))
Check "uc_host.c defines vb6_UC_AsyncReadStart" ($hostText.IndexOf('void vb6_UC_AsyncReadStart(') -ge 0) "vb6_UC_AsyncReadStart"
Check "uc_host.c defines vb6_UC_AsyncReadCancel" ($hostText.IndexOf('void vb6_UC_AsyncReadCancel(') -ge 0) "vb6_UC_AsyncReadCancel"
Check "uc_host.c uses worker thread" ($hostText.IndexOf('CreateThread(NULL, 0, vb6_ar_worker, r, 0, NULL)') -ge 0) "CreateThread worker"
Check "uc_host.c pumps results via UI-thread timer" ($hostText.IndexOf('SetTimer(NULL, 0, 15, vb6_ar_timer_proc)') -ge 0) "SetTimer(NULL, 0, 15, vb6_ar_timer_proc)"
Check "uc_host.c exposes AsyncProperty StatusCode/Value IDispatch" ($hostText.IndexOf('case VB6_AR_DISP_STATUS_CODE:') -ge 0 -and $hostText.IndexOf('SafeArrayCreateVector(VT_UI1, 0, (ULONG)p->dataLen)') -ge 0) "AsyncProperty IDispatch"
Check "uc_host.c treats HTTP >=400 as async error" ($hostText.IndexOf('if (status < 200 || status >= 400) goto done;') -ge 0) "HTTP status error"
Check "uc_host.c suppresses Complete after cancel" ($hostText.IndexOf('InterlockedCompareExchange(&r->canceled, 1, 1) != 1 && desc->asyncReadComplete') -ge 0) "canceled Complete guard"
if ($fail -ne 0) { Write-Host ("[FAIL] b983 async read: " + $fail + " assertion(s)"); exit 1 }
Write-Host "[OK] b983 async read"
exit 0