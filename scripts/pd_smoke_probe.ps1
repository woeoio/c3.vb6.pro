# PhotoDemon runtime smoke probe (x86 build produced by pd_smoke.yml)
# Launch PhotoDemon.exe for 30s, capture: liveness, exit code, top-level windows,
# dialog (#32770) child texts (VB runtime error truth), stderr tail, crash logs.
$ErrorActionPreference = 'Stop'

$meta = '.build\pd_smoke.meta'
function M([string]$s) { $s | Add-Content -Path $meta -Encoding utf8 }
Remove-Item $meta -ErrorAction SilentlyContinue

$exe = Join-Path (Get-Location).Path '.build\pd_full\PhotoDemon.exe'
if (-not (Test-Path $exe)) { M 'SMOKE_SKIPPED=no exe'; return }

Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Runtime.InteropServices;
public class W {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr h, EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowTextW(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassNameW(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  public static string Txt(IntPtr h) { var sb = new StringBuilder(1024); GetWindowTextW(h, sb, 1024); return sb.ToString(); }
  public static string Cls(IntPtr h) { var sb = new StringBuilder(256); GetClassNameW(h, sb, 256); return sb.ToString(); }
}
'@

$env:C3_CRASH_TRACE = '1'
$env:C3_ERR_TRACE = '1'   # [TEMP 诊断] vb6_ErrRaise(5) 现场栈 → stderr
# C3_UC_TRACE 是**文件路径**（RTL 侧 fopen 追加写），不是 "1"。
$ucTrace = Join-Path (Get-Location).Path '.build\pd_uc_trace.log'
$env:C3_UC_TRACE = $ucTrace
$slotTrace = Join-Path (Get-Location).Path '.build\pd_slot_trace.log'
$env:C3_UC_SLOT_TRACE = $slotTrace
Remove-Item $slotTrace -ErrorAction SilentlyContinue
Remove-Item $ucTrace -ErrorAction SilentlyContinue
$out = '.build\pd_smoke.out'
$err = '.build\pd_smoke.err'
$p = Start-Process -FilePath $exe -WorkingDirectory (Split-Path $exe) `
      -RedirectStandardOutput $out -RedirectStandardError $err -PassThru -NoNewWindow
M ("SMOKE_PID=" + $p.Id)
Start-Sleep -Seconds 30
$alive = -not $p.HasExited
M ("ALIVE_AT_30S=" + $alive)

$wins = New-Object System.Collections.Generic.List[string]
$dlgs = New-Object System.Collections.Generic.List[string]
$pidTarget = [uint32]$p.Id
$cb = [W+EnumProc]{
  param($h, $l)
  $wpid = [uint32]0
  [void][W]::GetWindowThreadProcessId($h, [ref]$wpid)
  if ($wpid -eq $pidTarget) {
    $cls = [W]::Cls($h); $txt = [W]::Txt($h); $vis = [W]::IsWindowVisible($h)
    $wins.Add(("WIN cls={0} vis={1} text=[{2}]" -f $cls, $vis, $txt))
    if ($cls -eq '#32770') {
      $kids = New-Object System.Collections.Generic.List[string]
      $cb2 = [W+EnumProc]{ param($h2, $l2) $kids.Add(("  CHILD cls={0} text=[{1}]" -f [W]::Cls($h2), [W]::Txt($h2))); return $true }
      [void][W]::EnumChildWindows($h, $cb2, [IntPtr]::Zero)
      $dlgs.Add(("DIALOG[" + $txt + "] ") + ($kids -join ' | '))
    }
  }
  return $true
}
[void][W]::EnumWindows($cb, [IntPtr]::Zero)

M ("WINDOW_COUNT=" + $wins.Count)
foreach ($w in $wins) { M ("  " + $w) }
M ("DIALOG_COUNT=" + $dlgs.Count)
foreach ($d in $dlgs) { M ("  " + $d) }

if ($alive) { & taskkill /PID $p.Id /T /F 2>&1 | Out-Null; M 'KILLED=taskkill /T /F' }
else { M ("EXIT_CODE=" + $p.ExitCode) }

foreach ($f in @('c3_crash.txt', 'PhotoDemon.log')) {
  $fp = Join-Path (Split-Path $exe) $f
  if (Test-Path $fp) {
    M ("FOUND=" + $f + " bytes=" + (Get-Item $fp).Length)
    Get-Content $fp -Tail 40 | ForEach-Object { M ("  LOG " + $_) }
  }
}
if (Test-Path $err) {
  M ("STDERR_BYTES=" + (Get-Item $err).Length)
  Get-Content $err -Tail 40 | ForEach-Object { M ("  ERR " + $_) }
}
if (Test-Path $ucTrace) {
  $uc = Get-Content $ucTrace
  M ("UC_TRACE_LINES=" + $uc.Count)
  $uc | Select-String -Pattern 'pdLabel|pdStatusBar|pdCanvas|pdScrollBar' |
    Select-Object -Last 40 | ForEach-Object { M ("  UC " + $_.Line) }
}
if (Test-Path $slotTrace) {
  Get-Content $slotTrace | ForEach-Object { M ("  SLOT " + $_) }
}
Get-Content $meta

