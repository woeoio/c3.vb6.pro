param(
    [Parameter(Mandatory=$true)][string]$Exe,
    [string]$OutDir = "",
    [int]$Sec = 12
)
# 回归判据 (uc_print_container): 容器型 UserControl 的 Print 落字 + ControlContainer 沉底。
#
# 夹具 frmUCPrint (按 UcBadge -> picPage -> tabs1 顺序声明):
#   · UcBadge 先声明, 提供“已有一个 UC 宿主”的前置条件 (对应 frmOption 的 mbnOK);
#   · picPage (标准 PictureBox, 红色 BackColor, BorderStyle=0) 随后声明, 与 UcTabs 重叠;
#   · tabs1 (工程内 UcTabs, ControlContainer=-1, AutoRedraw=-1) 最后声明, 其 tab 标题
#     只用 UserControl.Print 落到 AutoRedraw 表面。改前它会被 vb6_uc_fixZOrder 插到
#     picPage 之上盖住页面; 改后按 ControlContainer 沉底, picPage 红底可见。
#
# 两条判据 (同一次 PrintWindow 抓主窗):
#   1) tab 区 (UcTabs 宿主顶部 10% 高度) 暗像素 >= 30 且暗列分段 >= 4:
#      改前 vb6_UserControl_Print 是 no-op ⇒ 一条暗像素都没有 (0 / 0 段);
#      改后 4 个 "TAB1".."TAB4" 全部由 Print 画出。
#   2) 页面区 (UcTabs 宿主水平 25%..75%, 垂直 50%..85%) 纯红像素 >= 1000:
#      改前 UcTabs 宿主压在 picPage 上面 ⇒ 该区是 UcTabs 的白底, 红色 ~0;
#      改后 ControlContainer 宿主沉底 ⇒ 上方 picPage 红底完整可见。
#
# SKIP (rc=2): 无交互桌面 (session 0), 无法 PrintWindow 抓真实合成像素。

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies 'System.Drawing' @"
using System; using System.Text; using System.Runtime.InteropServices; using System.Drawing; using System.Drawing.Imaging; using System.Collections.Generic;
public class UCPX {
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
  [DllImport("user32.dll", SetLastError=true)] public static extern IntPtr GetDC(IntPtr h);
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
      PrintWindow(hwnd, hdc, 2);   // PW_RENDERFULLCONTENT
      g.ReleaseHdc(hdc);
    }
    return bmp;
  }
}
"@
[UCPX]::SetProcessDPIAware() | Out-Null

$exePath = (Resolve-Path $Exe -ErrorAction SilentlyContinue)
if (-not $exePath) { Write-Output "FAIL 缺产物 ($Exe 不存在)"; exit 1 }
$exePath = $exePath.Path
$peBytes = [IO.File]::ReadAllBytes($exePath)
$peMachine = [BitConverter]::ToUInt16($peBytes, [BitConverter]::ToInt32($peBytes, 0x3C) + 4)
if ($peMachine -ne 0x014C) {
    Write-Output ("FAIL 位宽不符 (machine=0x{0:X4}, 期望 0x014C x86)" -f $peMachine); exit 1
}
$wd = Split-Path $exePath
if (-not $OutDir) { $OutDir = Join-Path $wd "uc_print_container_px" }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

if (-not [UCPX]::ScreenLive()) {
    Write-Output "SKIP 无交互桌面 (session 0); 本判据需真桌面 PrintWindow 抓 UserControl.Print/容器 z 序像素"
    exit 2
}

$logOut = Join-Path $OutDir "ucpx.out"
$logErr = Join-Path $OutDir "ucpx.err"
$env:C3_CRASH_TRACE = "1"
$proc = Start-Process -FilePath $exePath -WorkingDirectory $wd `
    -RedirectStandardOutput $logOut -RedirectStandardError $logErr -PassThru
if (-not $proc) { Write-Output "FAIL 无法启动 $exePath"; exit 1 }
try { $proc.WaitForInputIdle(8000) | Out-Null } catch { }
$pid32 = [uint32]$proc.Id

$main = [IntPtr]::Zero
$deadline = (Get-Date).AddSeconds($Sec)
while ((Get-Date) -lt $deadline -and $main -eq [IntPtr]::Zero) {
    Start-Sleep -Milliseconds 150
    if ($proc.HasExited) { break }
    $main = [UCPX]::FindTopExact($pid32, "UC Print Container")
}
if ($main -eq [IntPtr]::Zero) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output ("FAIL 启动窗未出现 (exit=$($proc.ExitCode))"); exit 1
}
Start-Sleep -Milliseconds 900

$uc = [UCPX]::FindLargestChildClass($main, "VB6_UserControlHost")
if ($uc -eq [IntPtr]::Zero) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output "FAIL 未找到 UcTabs 的 VB6_UserControlHost 子窗"; exit 1
}

$shot = [UCPX]::Grab($main)
if ($null -eq $shot) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output "FAIL PrintWindow 抓主窗返回空"; exit 1
}
$pngPath = Join-Path $OutDir "ucprint_frame.png"
$shot.Save($pngPath, [System.Drawing.Imaging.ImageFormat]::Png)

$mr = [UCPX]::Rect($main)
$ur = [UCPX]::Rect($uc)
$ux = $ur.l - $mr.l; $uy = $ur.t - $mr.t
$uw = $ur.r - $ur.l; $uh = $ur.b - $ur.t
$sw = $shot.Width; $sh = $shot.Height

if ($uw -lt 100 -or $uh -lt 100 -or $ux -lt 0 -or $uy -lt 0 -or ($ux + $uw) -gt $sw -or ($uy + $uh) -gt $sh) {
    $shot.Dispose()
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output "FAIL UcTabs 宿主几何异常 uc=($ux,$uy,$($uw)x$($uh)) shot=$($sw)x$($sh)"; exit 1
}

# 1) tab 区暗像素 + 分段
$tabH = [Math]::Max(8, [int]($uh * 0.10))
$dark = 0
$colHas = New-Object bool[] ($uw - 8)
for ($y = 0; $y -lt $tabH; $y++) {
    $iy = $uy + $y
    for ($x = 4; $x -lt $uw - 4; $x++) {
        $ix = $ux + $x
        if ($ix -lt 0 -or $ix -ge $sw -or $iy -lt 0 -or $iy -ge $sh) { continue }
        $c = $shot.GetPixel($ix, $iy)
        if ($c.R -lt 110 -and $c.G -lt 110 -and $c.B -lt 110) {
            $dark++
            $colHas[$x - 4] = $true
        }
    }
}
$seg = 0; $prev = $false
for ($i = 0; $i -lt $colHas.Length; $i++) {
    if ($colHas[$i] -and -not $prev) { $seg++ }
    $prev = $colHas[$i]
}

# 2) 页面区纯红像素 (picPage 是否在 UcTabs 上面)
$px0 = $ux + [int]($uw * 0.25); $px1 = $ux + [int]($uw * 0.75)
$py0 = $uy + [int]($uh * 0.50); $py1 = $uy + [int]($uh * 0.85)
$red = 0
for ($y = $py0; $y -le $py1; $y++) {
    for ($x = $px0; $x -le $px1; $x++) {
        if ($x -lt 0 -or $x -ge $sw -or $y -lt 0 -or $y -ge $sh) { continue }
        $c = $shot.GetPixel($x, $y)
        if ($c.R -ge 200 -and $c.G -le 60 -and $c.B -le 60) { $red++ }
    }
}
$shot.Dispose()
try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }

$crashed = $false
if (Test-Path $logErr) { $crashed = [bool]((Get-Content $logErr -ErrorAction SilentlyContinue) | Where-Object { $_ -match "C3_CRASH|Unhandled VB6 Error" }) }
if ($crashed) { Write-Output "FAIL 抓图前进程报告崩溃/未处理错误"; exit 1 }

$DARK_MIN = 30
$SEG_MIN = 4
$RED_MIN = 1000
Write-Output ("抓图: $pngPath ($($sw)x$($sh)) uc=($ux,$uy,$($uw)x$($uh)) tabH=$tabH dark=$dark 段=$seg (阈值 >=$DARK_MIN / >=$SEG_MIN) red=$red (阈值 >=$RED_MIN)")
$fail = @()
if ($dark -lt $DARK_MIN) { $fail += "tab 区暗像素 $dark < $DARK_MIN (UserControl.Print 没落字)" }
if ($seg -lt $SEG_MIN) { $fail += "tab 区文字段 $seg < $SEG_MIN" }
if ($red -lt $RED_MIN) { $fail += "页面区红像素 $red < $RED_MIN (picPage 被容器型 UC 盖住)" }
if ($fail.Count -gt 0) { Write-Output ("FAIL " + ($fail -join ' | ')); exit 1 }
Write-Output ("PASS UserControl.Print/ControlContainer: dark=$dark 段=$seg red=$red")
exit 0
