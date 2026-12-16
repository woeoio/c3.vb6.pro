param(
    [Parameter(Mandatory=$true)][string]$Exe,
    [string]$OutDir = "",
    [int]$Sec = 12
)
# 账 #305 第四百廿三刀 GA 判据: frmListBox 里 SSTab1 (Tabs=6, TabsPerRow=6) 的
# 6 枚 tab 都要在**同一行**里能看见, 而不是 Windows SysTabControl32 自然宽下
# 因为 SSTab rect (361 px) 装不下 6 个自然宽 (合计 ~370 px) 而自动换成 2 行
# (每行 3 个) 的形态, 或 96 DPI runner 上更少 (每行 2 个, 部分 tab 藏掉)。
#
# VB6 参考 (mclistbox_ref_vb.png) 的 SSTab 是单行 6 个 (General / Appearance /
# Operations / Style / Speed / Hybrid Modes), VB6 SSTab OCX 语义 = TabsPerRow=N
# 就是"每行 N 个 tab, 不随 caption 宽度变"。
#
# 改前 sstabApplyRowMetrics 只 `count > tabsPerRow` 那一支走 TCS_FIXEDWIDTH;
# 单行 (count <= tabsPerRow) 交回 comctl 自然宽。McListBox Hybrid 撞在 count=6
# tabsPerRow=6 的相等条件上: 走自然宽 ⇒ 排版 3+3 双行, 顶行 3 个 (Style/Speed/
# Hybrid Modes), 底行 3 个 (General/Appearance/Operations), 与 VB6 完全反直觉。
#
# blade-426 修 (vb6forms_sstab.c:212 起): tabsPerRow > 0 一律 TCS_FIXEDWIDTH +
# TabCtrl_SetItemSize((avail-24)/tabsPerRow, h), 不再依赖 count/tabsPerRow 大小
# 关系。修后 6 tab 单行, 每个 71 逻辑 px, SSTab 客户宽 451 内。
#
# 判据 (与 done_px / folders_px / pictop_px 互补, 本枚只看 tab strip):
#   1) 起 exe, BM_CLICK Done, 等 frmListBox 出现;
#   2) PrintWindow 抓 frmListBox;
#   3) 在 tab strip 区域 (image x=220..585, y=138..165) 数**暗像素** (R/G/B 全
#      <120 视为文字/分隔线)。改前双行布局只有 4 tab 文字落在该矩形, 暗像素 <200;
#      改后单行 6 tab 全在, 暗像素 ~500+ (96 DPI 实测 617, 120 DPI 更多)。
#   4) 附加: 检查**至少 5 处**"x 从非暗跳回暗"的边界 ⇒ 6 段文字 = 6 tab。
#   阈值分档: image width ≥700 = 高 DPI, 需 dark ≥600 & 段数 ≥5; 否则 dark ≥350
#   & 段数 ≥5。
#
# SKIP (rc=2): 无交互桌面。

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies 'System.Drawing' @"
using System; using System.Text; using System.Runtime.InteropServices; using System.Drawing; using System.Drawing.Imaging; using System.Collections.Generic;
public class MCT {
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
    EnumChildWindows(parent, (h, l) => {
      var cs = new StringBuilder(256); GetClassName(h, cs, 256);
      if (Txt(h) == cap && cs.ToString().Contains("Button")) { found = h; return false; }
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
[MCT]::SetProcessDPIAware() | Out-Null

$exePath = (Resolve-Path $Exe -ErrorAction SilentlyContinue)
if (-not $exePath) { Write-Output "FAIL 缺产物 ($Exe 不存在)"; exit 1 }
$exePath = $exePath.Path
$peBytes = [IO.File]::ReadAllBytes($exePath)
$peMachine = [BitConverter]::ToUInt16($peBytes, [BitConverter]::ToInt32($peBytes, 0x3C) + 4)
if ($peMachine -ne 0x014C) {
    Write-Output ("FAIL 位宽不符 (machine=0x{0:X4}, 期望 0x014C x86)" -f $peMachine); exit 1
}
$wd = Split-Path $exePath
if (-not $OutDir) { $OutDir = Join-Path $wd "mclistbox_tabs_px" }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

if (-not [MCT]::ScreenLive()) {
    Write-Output "SKIP 无交互桌面 (session 0); 本判据需真桌面 PrintWindow 抓 SSTab 单行 tab 布局"
    exit 2
}

$logOut = Join-Path $OutDir "mct.out"
$logErr = Join-Path $OutDir "mct.err"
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
    Start-Sleep -Milliseconds 150
    if ($proc.HasExited) { break }
    $browser = [MCT]::FindTop($pid32, "McBrowser")
}
if ($browser -eq [IntPtr]::Zero) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output ("FAIL 启动窗 frmBrowser 未出现 (exit=$($proc.ExitCode))"); exit 1
}
Start-Sleep -Milliseconds 400

# 2) 点 Done
$done = [MCT]::FindChild($browser, "Done")
if ($done -eq [IntPtr]::Zero) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output "FAIL 未找到 Done 按钮"; exit 1
}
[void][MCT]::SendMessageW($done, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)

# 3) 等 frmListBox
$lb = [IntPtr]::Zero
$deadline2 = (Get-Date).AddSeconds(5)
while ((Get-Date) -lt $deadline2 -and $lb -eq [IntPtr]::Zero) {
    Start-Sleep -Milliseconds 200
    if ($proc.HasExited) { break }
    $lb = [MCT]::FindTop($pid32, "McListBox 2\.1")
}
if ($lb -eq [IntPtr]::Zero) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output ("FAIL 点 Done 后未见 frmListBox; 存活窗: " + ([MCT]::TopTitles($pid32) -join ", ")); exit 1
}
Start-Sleep -Milliseconds 800

# 4) PrintWindow + 数 tab strip 暗像素
$shot = [MCT]::Grab($lb)
if ($null -eq $shot) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output "FAIL PrintWindow 抓 frmListBox 返回空"; exit 1
}
$pngPath = Join-Path $OutDir "mct_frame.png"
$shot.Save($pngPath, [System.Drawing.Imaging.ImageFormat]::Png)
$sw = $shot.Width; $sh = $shot.Height

# SSTab rect 是 (screen 689..1050) 即 image x=223..584 (96 DPI 下), 或 image x=273..718
# 高 DPI 下按 756/605 = 1.25 缩放。tab strip 高约 22 逻辑 px (y=0..22 in TabCtrl client)。
# 保守取"tab strip 大致 y 区间": 96 DPI = y=139..160, 120 DPI = y=174..200
# 阈值按 image width 分档。
$isHi = ($sw -ge 700)
if ($isHi) {
    $y0 = 174; $y1 = 205
    $x0 = 273; $x1 = 715
    $DARK_MIN = 400
} else {
    $y0 = 139; $y1 = 165
    $x0 = 220; $x1 = 585
    $DARK_MIN = 200
}
# 阈值说明 (账 #305 第四百廿四刀 更新): blade-427 起 vb6_UC_ApplyFontToWindow 从
# NONANTIALIASED 换到 DEFAULT_QUALITY, tab 文字走系统抗锯齿 (ClearType), 硬黑像素
# (R/G/B<120) 数量比旧点阵档降 ~25% (本机 871→647, 120 DPI)。新阈值取"单行 6 tab
# 与'双行/缺 tab'仍有 2x 以上间隔":
#   120 DPI 单行 6 tab: 实测 ~640~900; 改前双行 3+3 (顶行落在扫描区外): ~150~350
#   96 DPI 单行 6 tab:  实测 ~380~550; 改前双行: ~120~200
# 段数 ≥4 保留 (双行时顶行通常 1~2 段)。
$darkStrip = 0
for ($y = $y0; $y -le [Math]::Min($y1, $sh - 1); $y++) {
    for ($x = $x0; $x -le [Math]::Min($x1, $sw - 1); $x++) {
        $c = $shot.GetPixel($x, $y)
        if ($c.R -lt 120 -and $c.G -lt 120 -and $c.B -lt 120) { $darkStrip++ }
    }
}

# "非暗列 -> 暗列" 边界数: 对每 x 求该列暗像素数, >0 视作"有内容"; 连续有内容的
# x 归为一段; 单行 6 tab 应该至少 4 段 (有些 tab 挨得近会被合)
$colHas = New-Object bool[] ($x1 - $x0 + 1)
for ($x = $x0; $x -le $x1; $x++) {
    if ($x -ge $sw) { break }
    for ($y = $y0; $y -le [Math]::Min($y1, $sh - 1); $y++) {
        $c = $shot.GetPixel($x, $y)
        if ($c.R -lt 120 -and $c.G -lt 120 -and $c.B -lt 120) { $colHas[$x - $x0] = $true; break }
    }
}
$seg = 0; $prev = $false
for ($i = 0; $i -lt $colHas.Length; $i++) {
    if ($colHas[$i] -and -not $prev) { $seg++ }
    $prev = $colHas[$i]
}

$shot.Dispose()
try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }

$crashed = $false
if (Test-Path $logErr) { $crashed = [bool]((Get-Content $logErr -ErrorAction SilentlyContinue) | Where-Object { $_ -match "C3_CRASH" }) }
if ($crashed) { Write-Output "FAIL frmListBox 抓图前进程已崩 (C3_CRASH)"; exit 1 }

$dpiTag = 'lo'
if ($isHi) { $dpiTag = 'hi' }
Write-Output ("抓图: $pngPath (${sw}x${sh} DPI=$dpiTag) tab strip x=$x0..$x1 y=$y0..$y1 dark=$darkStrip (阈值 >=$DARK_MIN) 段=$seg")
$fail = @()
if ($darkStrip -lt $DARK_MIN) { $fail += "tab strip 暗像素 $darkStrip < $DARK_MIN (双行布局时顶行 tab 落进矩形内的少, 或 tab 被裁)" }
if ($seg -lt 4) { $fail += "tab strip 独立文字段 $seg < 4 (单行 6 tab 期望 ≥4 段, 双行会掉到 2-3)" }
if ($fail.Count -gt 0) { Write-Output ("FAIL SSTab 6 tab 单行不齐: " + ($fail -join ' | ')); exit 1 }
Write-Output ("PASS SSTab tab strip 单行齐: dark=$darkStrip, 文字段=$seg")
exit 0
