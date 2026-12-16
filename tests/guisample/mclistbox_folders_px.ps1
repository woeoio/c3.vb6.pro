param(
    [Parameter(Mandatory=$true)][string]$Exe,
    [string]$OutDir = "",
    [int]$Sec = 12
)
# 账 #305 第四百十八刀 GA 判据: frmListBox 的 McListBox1 主列表**必须真列出条目**。
#
# VB6 参考: 点 Done 弹 frmListBox, 左侧 McListBox1 (Mode=2 FolderList, Path="c:\")
#   列出 C:\ 一级文件夹 (Program Files / Program Files (x86) / Temp / Users / Windows),
#   每行一枚黄色 folder 图标 + 文本。
#
# 改前 C3 空表根因 (账 #305 第四百十八刀): ScanPath 拿 FindFirstFile 的 mWFD.cFileName
#   → C3 的 `vb6_FixedStrToBSTR (→ FromANSIBuf)` 把内嵌 NUL **截断**, InStr 找不到 NUL
#   → Left$(x, -1) err=5 → ScanPath 早退 → m_Items.Count=0。
#   blade-424 把 vb6_FixedStrToBSTR 换成 vb6_BSTR_FromANSIBufFixed 保留 NUL。
#
# 判据 (与 mclistbox_done_px 互补, 那枚只看转场, 本枚看内容):
#   1) 起 exe, 等 frmBrowser;
#   2) BM_CLICK Done, 等 frmListBox 可见 + 进程存活;
#   3) PrintWindow 抓 frmListBox 客户区;
#   4) 在 McListBox1 区域 (图像 x=11..212, y=112..425 内) 数**黄色 folder** 像素:
#        R>=200 && G>=140 && B<=140 视为 folder 黄色像素;
#      非零 (>=25 个) = PASS; 少于阈值 = FAIL (列表空 / 图标没画)。
#
# SKIP (rc=2): 无交互桌面 (session 0 BitBlt 全黑)。

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies 'System.Drawing' @"
using System; using System.Text; using System.Runtime.InteropServices; using System.Drawing; using System.Drawing.Imaging; using System.Collections.Generic;
public class MCF {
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
  public static List<string> TopTitles(uint pid) {
    var r = new List<string>();
    EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p);
      if (p == pid && IsWindowVisible(h)) { string t = Txt(h); if (!string.IsNullOrEmpty(t)) r.Add(t); }
      return true; }, IntPtr.Zero);
    return r;
  }
  public static IntPtr FindTop(uint pid, string re) {
    IntPtr found = IntPtr.Zero;
    EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p);
      if (p == pid && IsWindowVisible(h) && System.Text.RegularExpressions.Regex.IsMatch(Txt(h), re)) { found = h; return false; }
      return true; }, IntPtr.Zero);
    return found;
  }
  public static IntPtr FindChild(IntPtr parent, string cap) {
    IntPtr found = IntPtr.Zero;
    EnumChildWindows(parent, (h, l) => { if (Txt(h) == cap) { found = h; return false; } return true; }, IntPtr.Zero);
    return found;
  }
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
  // PrintWindow + PW_RENDERFULLCONTENT 抓整窗 (含标题栏); 返回 Bitmap 由调用方 Dispose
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
[MCF]::SetProcessDPIAware() | Out-Null

$exePath = (Resolve-Path $Exe -ErrorAction SilentlyContinue)
if (-not $exePath) { Write-Output "FAIL 缺产物 ($Exe 不存在)"; exit 1 }
$exePath = $exePath.Path
$peBytes = [IO.File]::ReadAllBytes($exePath)
$peMachine = [BitConverter]::ToUInt16($peBytes, [BitConverter]::ToInt32($peBytes, 0x3C) + 4)
if ($peMachine -ne 0x014C) {
    Write-Output ("FAIL 位宽不符 (machine=0x{0:X4}, 期望 0x014C x86)" -f $peMachine); exit 1
}
$wd = Split-Path $exePath
if (-not $OutDir) { $OutDir = Join-Path $wd "mclistbox_folders_px" }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

if (-not [MCF]::ScreenLive()) {
    Write-Output "SKIP 无交互桌面 (session 0 屏幕 BitBlt 全黑); 本判据需真桌面 EnumWindows 投 BM_CLICK + PrintWindow 抓图"
    exit 2
}

$logOut = Join-Path $OutDir "mclf.out"
$logErr = Join-Path $OutDir "mclf.err"
$env:C3_CRASH_TRACE = "1"
$proc = Start-Process -FilePath $exePath -WorkingDirectory $wd `
    -RedirectStandardOutput $logOut -RedirectStandardError $logErr -PassThru
if (-not $proc) { Write-Output "FAIL 无法启动 $exePath"; exit 1 }
try { $proc.WaitForInputIdle(8000) | Out-Null } catch { }
$pid32 = [uint32]$proc.Id

# 1) 等 frmBrowser
$browser = [IntPtr]::Zero
$deadline = (Get-Date).AddSeconds($Sec)
while ((Get-Date) -lt $deadline -and $browser -eq [IntPtr]::Zero) {
    Start-Sleep -Milliseconds 150
    if ($proc.HasExited) { break }
    $browser = [MCF]::FindTop($pid32, "McBrowser")
}
if ($browser -eq [IntPtr]::Zero) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output ("FAIL 启动窗 frmBrowser (含 'McBrowser') ${Sec}s 内未出现 (exit=$($proc.ExitCode))")
    exit 1
}
Start-Sleep -Milliseconds 400

# 2) 点 Done
$done = [MCF]::FindChild($browser, "Done")
if ($done -eq [IntPtr]::Zero) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output "FAIL 未找到 frmBrowser 上的 Done 按钮"
    exit 1
}
[void][MCF]::SendMessageW($done, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)

# 3) 等 frmListBox
$lb = [IntPtr]::Zero
$deadline2 = (Get-Date).AddSeconds(5)
while ((Get-Date) -lt $deadline2 -and $lb -eq [IntPtr]::Zero) {
    Start-Sleep -Milliseconds 200
    if ($proc.HasExited) { break }
    $lb = [MCF]::FindTop($pid32, "McListBox 2\.1")
}
if ($lb -eq [IntPtr]::Zero) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output ("FAIL 点 Done 后未见 frmListBox ('McListBox 2.1' 标题窗口); 存活窗: " + ([MCF]::TopTitles($pid32) -join ", "))
    exit 1
}
Start-Sleep -Milliseconds 800   # 让 UC 走完 ReadProperties + LoadPath + ReDrawList 至少一轮

# 4) 抓图 + 数黄色像素
$shot = [MCF]::Grab($lb)
if ($null -eq $shot) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output "FAIL PrintWindow 抓 frmListBox 返回空"
    exit 1
}
$pngPath = Join-Path $OutDir "mclf_frame.png"
$shot.Save($pngPath, [System.Drawing.Imaging.ImageFormat]::Png)
$shotW = $shot.Width; $shotH = $shot.Height

# McListBox1 在 frmListBox 客户区 x=8..209, y=80..393 (ScaleMode=Pixel, ClientWidth=590, ClientHeight=408)
# 加窗口 border(1) + title bar(32) ⇒ 图像坐标 x=9..212, y=112..425。留 3px 内边距避开边框。
$x0 = [Math]::Max(0, 12)
$y0 = [Math]::Max(0, 118)
$x1 = [Math]::Min($shotW, 210)
$y1 = [Math]::Min($shotH, 420)
$yellow = 0
$textDark = 0
for ($y = $y0; $y -lt $y1; $y += 1) {
    for ($x = $x0; $x -lt $x1; $x += 1) {
        $c = $shot.GetPixel($x, $y)
        # VB6 黄色 folder: 亮黄 (R~255, G~200, B~60) 与暗棕 (R~200, G~150, B~50) 都算
        if ($c.R -ge 190 -and $c.G -ge 130 -and $c.B -le 140 -and ($c.R + $c.G - 2*$c.B) -ge 120) { $yellow++ }
        # 文本暗像素 (黑字)
        if ($c.R -le 90 -and $c.G -le 90 -and $c.B -le 90) { $textDark++ }
    }
}
$shot.Dispose()
try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }

# 崩溃取证
$crashed = $false
if (Test-Path $logErr) { $crashed = [bool]((Get-Content $logErr -ErrorAction SilentlyContinue) | Where-Object { $_ -match "C3_CRASH" }) }
if ($crashed) { Write-Output "FAIL 抓图前进程已崩 (C3_CRASH 落在 stderr)"; exit 1 }

Write-Output ("抓图: $pngPath (${shotW}x${shotH}) 主列表区 x=$x0..$x1 y=$y0..$y1 黄色=$yellow 暗像素=$textDark")
if ($yellow -lt 25) {
    Write-Output ("FAIL McListBox1 主列表区黄色 folder 图标像素太少 ($yellow<25), 视为空表 (改前回归特征)")
    exit 1
}
if ($textDark -lt 40) {
    Write-Output ("FAIL McListBox1 主列表区文本暗像素太少 ($textDark<40), 视为没画行文本")
    exit 1
}
Write-Output ("PASS McListBox1 主列表非空: 黄色 folder 像素 $yellow, 文本暗像素 $textDark (转场后 C:\ 一级文件夹已列出)")
exit 0
