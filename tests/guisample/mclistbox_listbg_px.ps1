param(
    [Parameter(Mandatory=$true)][string]$Exe,
    [string]$OutDir = "",
    [int]$Sec = 12
)
# 账 #305 第四百卅四刀 GA 判据: frmListBox 的 McListBox UC 列表**内部背景应为纯白**。
#
# VB6 参考 mclistbox_ref_vb.png: 左列表 (McListBox1 文件夹) 与中列表 (McListBox2/3) 的
#   列表区背景都是纯白 FFFFFF (McListBox.ctl `BackColor=&H00FFFFFF&`, UserControl.Cls 铺自身白)。
#
# 回归史 (blade-430 之前): `UserControl.BackColor = v` 只写死全局 vb6_UserControl_FillColor
#   类死变量没落 host 窗口, `UserControl.Cls` 走 vb6_uc_autoRedrawCls 填 r->ambientBack
#   (容器灰 F0F0F0) → 左/中列表底灰, 与参考白底不符。blade-430 修: FillColor/BackColor 落
#   host 窗口 + Cls 优先读 UC 自身 BackColor。本判据守住这条不回退。
#
# 判据 (与 folders_px 同启动/捕获口径, 本枚只看底色白/灰占比):
#   1) 起 exe → frmBrowser;
#   2) BM_CLICK Done → frmListBox 可见 + 落盘尺寸;
#   3) PrintWindow 抓 frmListBox 客户区;
#   4) 分别采样左列表 (x=18..205, y=125..395) 与中列表 (x=245..405, y=225..395) 内部:
#        white = R/G/B 全 >=250; gray = R/G/B 全在 [235,245] (F0F0F0 容器灰);
#      两区各要求 white >= 3*gray 且 white >= 60% 采样点 ⇒ PASS; 否则 FAIL (灰底回退)。
#
# SKIP (rc=2): 无交互桌面 (session 0 PrintWindow 全黑)。

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies 'System.Drawing' @"
using System; using System.Text; using System.Runtime.InteropServices; using System.Drawing; using System.Drawing.Imaging; using System.Collections.Generic;
public class MCLB {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowTextW(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern IntPtr SendMessageW(IntPtr h, int m, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, int flags);
  [DllImport("user32.dll")] public static extern int GetSystemMetrics(int i);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int l,t,r,b; }
  public static string Txt(IntPtr h) { var sb = new StringBuilder(1024); GetWindowTextW(h, sb, 1024); return sb.ToString(); }
  public static List<string> TopTitles(uint pid) {
    var r = new List<string>();
    EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p);
      if (p == pid && IsWindowVisible(h)) { string t = Txt(h); if (!string.IsNullOrEmpty(t)) r.Add(t); }
      return true; }, IntPtr.Zero);
    return r;
  }
  public static IntPtr FindTop(uint pid, string re) {
    IntPtr r = IntPtr.Zero;
    EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p);
      if (p == pid && IsWindowVisible(h) && (RegexLike(Txt(h), re))) { r = h; return false; }
      return true; }, IntPtr.Zero);
    return r;
  }
  static bool RegexLike(string s, string re) { try { return System.Text.RegularExpressions.Regex.IsMatch(s, re); } catch { return false; } }
  public static IntPtr FindChild(IntPtr parent, string cap) {
    IntPtr found = IntPtr.Zero;
    EnumChildWindows(parent, (h, l) => {
      var sb = new StringBuilder(1024); GetWindowTextW(h, sb, 1024);
      var cs = new StringBuilder(256); GetClassName(h, cs, 256);
      if (sb.ToString() == cap && cs.ToString().Contains("Button")) { found = h; return false; }
      return true; }, IntPtr.Zero);
    return found;
  }
  public static bool ScreenLive() {
    IntPtr sdc = GetDC(IntPtr.Zero);
    if (sdc == IntPtr.Zero) return false;
    IntPtr mdc = CreateCompatibleDC(sdc);
    IntPtr bmp = CreateCompatibleBitmap(sdc, 64, 64);
    IntPtr old = SelectObject(mdc, bmp);
    bool ok = BitBlt(mdc, 0, 0, 64, 64, sdc, 0, 0, 0x00CC0020);
    SelectObject(mdc, old); DeleteObject(bmp); DeleteDC(mdc); ReleaseDC(IntPtr.Zero, sdc);
    return ok;
  }
  [DllImport("user32.dll", SetLastError=true)] public static extern IntPtr GetDC(IntPtr h);
  [DllImport("user32.dll")] public static extern int ReleaseDC(IntPtr h, IntPtr dc);
  [DllImport("gdi32.dll")] public static extern IntPtr CreateCompatibleDC(IntPtr dc);
  [DllImport("gdi32.dll")] public static extern IntPtr CreateCompatibleBitmap(IntPtr dc, int w, int h);
  [DllImport("gdi32.dll")] public static extern IntPtr SelectObject(IntPtr dc, IntPtr o);
  [DllImport("gdi32.dll")] public static extern bool BitBlt(IntPtr d, int x, int y, int w, int h, IntPtr s, int sx, int sy, int rop);
  [DllImport("gdi32.dll")] public static extern bool DeleteDC(IntPtr dc);
  [DllImport("gdi32.dll")] public static extern bool DeleteObject(IntPtr o);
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
[MCLB]::SetProcessDPIAware() | Out-Null

$exePath = (Resolve-Path $Exe -ErrorAction SilentlyContinue)
if (-not $exePath) { Write-Output "FAIL 缺产物 ($Exe 不存在)"; exit 1 }
$exePath = $exePath.Path
$peBytes = [IO.File]::ReadAllBytes($exePath)
$peMachine = [BitConverter]::ToUInt16($peBytes, [BitConverter]::ToInt32($peBytes, 0x3C) + 4)
if ($peMachine -ne 0x014C) {
    Write-Output ("FAIL 位宽不符 (machine=0x{0:X4}, 期望 0x014C x86)" -f $peMachine); exit 1
}
$wd = Split-Path $exePath
if (-not $OutDir) { $OutDir = Join-Path $wd "mclistbox_listbg_px" }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

if (-not [MCLB]::ScreenLive()) {
    Write-Output "SKIP 无交互桌面 (session 0); 本判据需真桌面 PrintWindow 抓 UC 列表底色"
    exit 2
}

$logOut = Join-Path $OutDir "mclb.out"
$logErr = Join-Path $OutDir "mclb.err"
$env:C3_CRASH_TRACE = "1"
$proc = Start-Process -FilePath $exePath -WorkingDirectory $wd `
    -RedirectStandardOutput $logOut -RedirectStandardError $logErr -PassThru
if (-not $proc) { Write-Output "FAIL 无法启动 $exePath"; exit 1 }
try { $proc.WaitForInputIdle(8000) | Out-Null } catch { }
$pid32 = [uint32]$proc.Id

# 1) frmBrowser 起
$browser = [IntPtr]::Zero
$deadline = (Get-Date).AddSeconds($Sec)
while ((Get-Date) -lt $deadline -and $browser -eq [IntPtr]::Zero) {
    Start-Sleep -Milliseconds 200
    if ($proc.HasExited) { break }
    $browser = [MCLB]::FindTop($pid32, "McBrowser")
}
if ($browser -eq [IntPtr]::Zero) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output ("FAIL 未起 frmBrowser; 顶层窗口: " + ([MCLB]::TopTitles($pid32) -join ", "))
    exit 1
}
# 2) BM_CLICK Done
$done = [MCLB]::FindChild($browser, "Done")
if ($done -eq [IntPtr]::Zero) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output "FAIL 未找到 frmBrowser 上的 Done 按钮"
    exit 1
}
[void][MCLB]::SendMessageW($done, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)

# 3) 等 frmListBox
$lb = [IntPtr]::Zero
$deadline2 = (Get-Date).AddSeconds(5)
while ((Get-Date) -lt $deadline2 -and $lb -eq [IntPtr]::Zero) {
    Start-Sleep -Milliseconds 200
    if ($proc.HasExited) { break }
    $lb = [MCLB]::FindTop($pid32, "McListBox 2\.1")
}
if ($lb -eq [IntPtr]::Zero) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output ("FAIL 点 Done 后未出 frmListBox; 顶层窗口: " + ([MCLB]::TopTitles($pid32) -join ", "))
    exit 1
}
Start-Sleep -Milliseconds 800   # 等 UC ReadProperties + LoadPath + ReDrawList 跑完

# 4) 抓图 + 白/灰占比
$shot = [MCLB]::Grab($lb)
if ($null -eq $shot) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output "FAIL PrintWindow 抓 frmListBox 客户区失败"
    exit 1
}
$pngPath = Join-Path $OutDir "mclb_frame.png"
$shot.Save($pngPath, [System.Drawing.Imaging.ImageFormat]::Png)
$shotW = $shot.Width; $shotH = $shot.Height

function CountWhiteGray($bmp, $x0, $y0, $x1, $y1) {
    $white = 0; $gray = 0; $tot = 0
    for ($y = $y0; $y -lt $y1; $y += 2) {
        for ($x = $x0; $x -lt $x1; $x += 2) {
            $c = $bmp.GetPixel($x, $y); $tot++
            if ($c.R -ge 250 -and $c.G -ge 250 -and $c.B -ge 250) { $white++ }
            elseif ($c.R -ge 235 -and $c.R -le 245 -and $c.G -ge 235 -and $c.G -le 245 -and $c.B -ge 235 -and $c.B -le 245) { $gray++ }
        }
    }
    return @($white, $gray, $tot)
}

# 左列表 (McListBox1) 与中列表 (General 页空列表) 内部
$L = CountWhiteGray $shot 18 125 205 395
$M = CountWhiteGray $shot 245 225 405 395
$shot.Dispose()
try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }

$crashed = $false
if (Test-Path $logErr) { $crashed = [bool]((Get-Content $logErr -ErrorAction SilentlyContinue) | Where-Object { $_ -match "C3_CRASH" }) }
if ($crashed) { Write-Output "FAIL 抓图前进程已崩 (C3_CRASH 现 stderr)"; exit 1 }

Write-Output ("抓图: $pngPath (${shotW}x${shotH})  左列表 white=$($L[0]) gray=$($L[1]) / $($L[2])   中列表 white=$($M[0]) gray=$($M[1]) / $($M[2])")

$fails = @()
if ($L[1] -ge 1 -and $L[0] -lt 3 * $L[1]) { $fails += ("左列表白底不占优 (white=$($L[0]) < 3*gray=$($L[1]))") }
if ($L[0] * 100 -lt 60 * $L[2]) { $fails += ("左列表白色占比过低 ($($L[0])/$($L[2]) < 60%)") }
if ($M[1] -ge 1 -and $M[0] -lt 3 * $M[1]) { $fails += ("中列表白底不占优 (white=$($M[0]) < 3*gray=$($M[1]))") }
if ($M[0] * 100 -lt 60 * $M[2]) { $fails += ("中列表白色占比过低 ($($M[0])/$($M[2]) < 60%)") }

if ($fails.Count -gt 0) {
    Write-Output ("FAIL McListBox UC 列表底色非白 (疑回退到容器灰 F0F0F0): " + ($fails -join "; "))
    exit 1
}
Write-Output "PASS McListBox1 左列表 + General 中列表内部均为白底 (blade-430 UC BackColor 落 host 生效)"
exit 0
