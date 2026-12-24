param(
    [Parameter(Mandatory=$true)][string]$Exe,
    [string]$OutDir = "",
    [int]$Sec = 12
)
# Regression check (uc_ambient_default):
#   frmWhite (BackColor=white, has UcProbe) is created first so runtime ambient
#   global is polluted white. frmAmbient declares no BackColor; its UcBackdrop
#   runs: With UserControl: .BackColor = UserControl.Ambient.BackColor: .Cls.
#   Before fix uc_host_create fell back to stale global white -> host all white.
#   After fix default container background is system BTNFACE (240,240,240).
# PASS criteria (sampled central region of the UcBackdrop host):
#   gray240 pixels > 50% of sample AND pure-white pixels < 10% of sample.

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies 'System.Drawing' @"
using System; using System.Text; using System.Runtime.InteropServices; using System.Drawing; using System.Drawing.Imaging;
public class UCPX2 {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowTextW(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, int flags);
  [DllImport("user32.dll")] public static extern IntPtr GetDC(IntPtr h);
  [DllImport("user32.dll")] public static extern int ReleaseDC(IntPtr h, IntPtr dc);
  [DllImport("gdi32.dll")] public static extern IntPtr CreateCompatibleDC(IntPtr dc);
  [DllImport("gdi32.dll")] public static extern IntPtr CreateCompatibleBitmap(IntPtr dc, int w, int h);
  [DllImport("gdi32.dll")] public static extern IntPtr SelectObject(IntPtr dc, IntPtr o);
  [DllImport("gdi32.dll")] public static extern bool BitBlt(IntPtr d, int x, int y, int w, int h, IntPtr s, int sx, int sy, int rop);
  [DllImport("gdi32.dll")] public static extern bool DeleteDC(IntPtr dc);
  [DllImport("gdi32.dll")] public static extern bool DeleteObject(IntPtr o);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int l,t,r,b; }
  public static string Txt(IntPtr h) { var sb = new StringBuilder(1024); GetWindowTextW(h, sb, 1024); return sb.ToString(); }
  public static IntPtr FindTopExact(uint pid, string cap) {
    IntPtr found = IntPtr.Zero;
    EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p);
      if (p == pid && IsWindowVisible(h) && Txt(h) == cap) { found = h; return false; }
      return true; }, IntPtr.Zero);
    return found;
  }
  public static IntPtr FindLargestChildClass(IntPtr parent, string clsSub) {
    IntPtr found = IntPtr.Zero; int best = 0;
    EnumChildWindows(parent, (h, l) => {
      if (!IsWindowVisible(h)) return true;
      var cs = new StringBuilder(256); GetClassName(h, cs, 256);
      if (cs.ToString().IndexOf(clsSub, StringComparison.OrdinalIgnoreCase) < 0) return true;
      RECT r; GetWindowRect(h, out r);
      int area = (r.r - r.l) * (r.b - r.t);
      if (area > best) { best = area; found = h; }
      return true; }, IntPtr.Zero);
    return found;
  }
  public static RECT Rect(IntPtr h) { RECT r; GetWindowRect(h, out r); return r; }
  public static bool ScreenLive() {
    IntPtr sdc = GetDC(IntPtr.Zero);
    if (sdc == IntPtr.Zero) return false;
    IntPtr mdc = CreateCompatibleDC(sdc);
    IntPtr bmp = CreateCompatibleBitmap(sdc, 64, 64);
    IntPtr old = SelectObject(mdc, bmp);
    bool ok = BitBlt(mdc, 0, 0, 64, 64, sdc, 0, 0, 0x00CC0020);
    SelectObject(mdc, old);
    ReleaseDC(IntPtr.Zero, sdc);
    int nonblack = 0;
    using (var image = Image.FromHbitmap(bmp)) {
      for (int y = 0; y < 64; y += 4)
        for (int x = 0; x < 64; x += 4) { Color c = image.GetPixel(x, y); if (c.R != 0 || c.G != 0 || c.B != 0) nonblack++; }
    }
    DeleteObject(bmp); DeleteDC(mdc);
    return ok && nonblack > 0;
  }
  public static Bitmap Grab(IntPtr hwnd) {
    RECT rc; GetWindowRect(hwnd, out rc);
    int w = rc.r - rc.l, h = rc.b - rc.t;
    if (w <= 0 || h <= 0) return null;
    Bitmap bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb);
    using (Graphics g = Graphics.FromImage(bmp)) {
      IntPtr hdc = g.GetHdc();
      PrintWindow(hwnd, hdc, 2);
      g.ReleaseHdc(hdc);
    }
    return bmp;
  }
}
"@
[UCPX2]::SetProcessDPIAware() | Out-Null

$exePath = (Resolve-Path $Exe -ErrorAction SilentlyContinue)
if (-not $exePath) { Write-Output "FAIL missing exe ($Exe)"; exit 1 }
$exePath = $exePath.Path
$peBytes = [IO.File]::ReadAllBytes($exePath)
$peMachine = [BitConverter]::ToUInt16($peBytes, [BitConverter]::ToInt32($peBytes, 0x3C) + 4)
if ($peMachine -ne 0x014C) {
    Write-Output ("FAIL machine=0x{0:X4}, expected 0x014C x86" -f $peMachine); exit 1
}
$wd = Split-Path $exePath
if (-not $OutDir) { $OutDir = Join-Path $wd "uc_ambient_default_px" }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

if (-not [UCPX2]::ScreenLive()) {
    Write-Output "SKIP no interactive desktop (session 0)"
    exit 2
}

$logOut = Join-Path $OutDir "ucamb.out"
$logErr = Join-Path $OutDir "ucamb.err"
$env:C3_CRASH_TRACE = "1"
$proc = Start-Process -FilePath $exePath -WorkingDirectory $wd `
    -RedirectStandardOutput $logOut -RedirectStandardError $logErr -PassThru
if (-not $proc) { Write-Output "FAIL cannot start $exePath"; exit 1 }
try { $proc.WaitForInputIdle(8000) | Out-Null } catch { }
$pid32 = [uint32]$proc.Id

$main = [IntPtr]::Zero
$deadline = (Get-Date).AddSeconds($Sec)
while ((Get-Date) -lt $deadline -and $main -eq [IntPtr]::Zero) {
    Start-Sleep -Milliseconds 150
    if ($proc.HasExited) { break }
    $main = [UCPX2]::FindTopExact($pid32, "UC Ambient Default")
}
if ($main -eq [IntPtr]::Zero) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output ("FAIL target window not found (exit=$($proc.ExitCode))"); exit 1
}
Start-Sleep -Milliseconds 900

$uc = [UCPX2]::FindLargestChildClass($main, "VB6_UserControlHost")
if ($uc -eq [IntPtr]::Zero) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output "FAIL UcBackdrop VB6_UserControlHost child not found"; exit 1
}

$shot = [UCPX2]::Grab($main)
if ($null -eq $shot) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output "FAIL PrintWindow returned null"; exit 1
}
$pngPath = Join-Path $OutDir "ucambient_frame.png"
$shot.Save($pngPath, [System.Drawing.Imaging.ImageFormat]::Png)

$mr = [UCPX2]::Rect($main)
$ur = [UCPX2]::Rect($uc)
$ux = $ur.l - $mr.l; $uy = $ur.t - $mr.t
$uw = $ur.r - $ur.l; $uh = $ur.b - $ur.t
$sw = $shot.Width; $sh = $shot.Height
if ($uw -lt 100 -or $uh -lt 100 -or $ux -lt 0 -or $uy -lt 0 -or ($ux + $uw) -gt $sw -or ($uy + $uh) -gt $sh) {
    $shot.Dispose()
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output "FAIL bad host geometry uc=($ux,$uy,$($uw)x$($uh)) shot=$($sw)x$($sh)"; exit 1
}

$px0 = $ux + [int]($uw * 0.15); $px1 = $ux + [int]($uw * 0.85)
$py0 = $uy + [int]($uh * 0.15); $py1 = $uy + [int]($uh * 0.85)
$total = 0; $gray = 0; $white = 0
for ($y = $py0; $y -lt $py1; $y++) {
    for ($x = $px0; $x -lt $px1; $x++) {
        if ($x -lt 0 -or $x -ge $sw -or $y -lt 0 -or $y -ge $sh) { continue }
        $c = $shot.GetPixel($x, $y)
        $total++
        if ([Math]::Abs([int]$c.R - 240) -le 3 -and [Math]::Abs([int]$c.G - 240) -le 3 -and [Math]::Abs([int]$c.B - 240) -le 3) { $gray++ }
        if ($c.R -ge 250 -and $c.G -ge 250 -and $c.B -ge 250) { $white++ }
    }
}
$shot.Dispose()
try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }

$crashed = $false
if (Test-Path $logErr) { $crashed = [bool]((Get-Content $logErr -ErrorAction SilentlyContinue) | Where-Object { $_ -match "C3_CRASH|Unhandled VB6 Error" }) }
if ($crashed) { Write-Output "FAIL process reported crash/unhandled error"; exit 1 }

$grayPct = if ($total -gt 0) { [Math]::Round(100.0 * $gray / $total, 1) } else { 0 }
$whitePct = if ($total -gt 0) { [Math]::Round(100.0 * $white / $total, 1) } else { 0 }
Write-Output ("capture: $pngPath ($($sw)x$($sh)) uc=($ux,$uy,$($uw)x$($uh)) total=$total gray240=$gray ($grayPct%) white=$white ($whitePct%)")
if ($total -lt 5000 -or $gray -lt [int]($total * 0.50) -or $white -gt [int]($total * 0.10)) {
    Write-Output "FAIL ambient default background not BTNFACE gray (stale white leaked?)"
    exit 1
}
Write-Output "PASS ambient default BTNFACE background: gray=$gray white=$white total=$total"
exit 0