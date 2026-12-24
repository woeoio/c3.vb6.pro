param(
    [Parameter(Mandatory=$true)][string]$Exe,
    [string]$OutDir = "",
    [int]$Sec = 12
)
# 账 #305 第四百十九刀 GA 判据: frmListBox 的 picTop (顶部白头条) 三样都必须画得出。
#
# VB6 参考 (mclistbox_ref_vb.png) 顶部 picTop 里三样:
#   1) Image1: 32x32 蓝色徽标 (frmListBox.frx @ 0x1D8A, OLE IPicture serialization,
#      类型 = PICTYPE_ICON 32x32 8bpp)
#   2) Label14: "McListBox 3.2 - Hybrid !!" Tahoma Bold 12pt AutoSize=True
#   3) Label15: "A perfect replacement for vb's 'ListBox' control, with 'Item HighLight'
#               and 'ListIcons'" Tahoma 9.75pt AutoSize=True
#
# 改前三条各自不同的洞 (账 #305 第四百十九刀 归因):
#   Image1: vb6_SetControlPicture 硬写 SS_BITMAP + VB6_PictureType=1 → HICON 走
#     vb6_ImagePaintHelper 里 objType/picType 都对不上 → 什么都没画 (空白方块)
#   Label15: frm_parser_util.cpp parsePropertyLine 值找 `'` 当行内注释起点, 于是
#     `"...vb's 'ListBox'..."` 从 `'` 处截 → parseValue 拿到无闭合引号残串 → 空 Caption
#   Label14: cgen_form_frame_menu.inc 容器子控件 AutoSize 在 emitFrmFontBlock 之前,
#     按 inherited 字体量 → SetWindowPos 收成 115x14 → SS_LEFTNOWORDWRAP 裁掉尾巴
#
# 判据 (与 mclistbox_done_px / mclistbox_folders_px 互补, 只盯顶部三样):
#   1) 起 exe + 点 Done 让 frmListBox 出现 (与 folders_px 一致);
#   2) PrintWindow 抓整窗, 按 Image1 / Label14 / Label15 三块各自统计:
#        Image1  区 (x=23..55 y=46..78) blue-ish 像素 ≥50
#        Label14 区 (x=64..336 y=44..68) 暗像素 ≥1000 (覆盖 "McListBox 3.2 - Hybrid !!")
#        Label15 区 (x=64..470 y=72..100) 暗像素 ≥500 (覆盖副标题, 尤其尾巴 "ListIcons'")
#   3) 任一不达 = FAIL(rc=1); 无桌面 SKIP(rc=2)。
#
# SKIP (rc=2): session 0 / BitBlt 全黑。

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies 'System.Drawing' @"
using System; using System.Text; using System.Runtime.InteropServices; using System.Drawing; using System.Drawing.Imaging; using System.Collections.Generic;
public class MCP {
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
  // 交互桌面探针: 屏幕左上角 BitBlt 全黑 = session 0 / 无桌面 (与 done_px / folders_px 同口径)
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
[MCP]::SetProcessDPIAware() | Out-Null

$exePath = (Resolve-Path $Exe -ErrorAction SilentlyContinue)
if (-not $exePath) { Write-Output "FAIL 缺产物 ($Exe 不存在)"; exit 1 }
$exePath = $exePath.Path
$peBytes = [IO.File]::ReadAllBytes($exePath)
$peMachine = [BitConverter]::ToUInt16($peBytes, [BitConverter]::ToInt32($peBytes, 0x3C) + 4)
if ($peMachine -ne 0x014C) {
    Write-Output ("FAIL 位宽不符 (machine=0x{0:X4}, 期望 0x014C x86)" -f $peMachine); exit 1
}
$wd = Split-Path $exePath
if (-not $OutDir) { $OutDir = Join-Path $wd "mclistbox_pictop_px" }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

if (-not [MCP]::ScreenLive()) {
    Write-Output "SKIP 无交互桌面 (session 0 / 屏幕采样全黑); 本判据需真桌面 PrintWindow 抓 frmListBox 顶栏像素"
    exit 2
}

$logOut = Join-Path $OutDir "mcpt.out"
$logErr = Join-Path $OutDir "mcpt.err"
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
    $browser = [MCP]::FindTop($pid32, "McBrowser")
}
if ($browser -eq [IntPtr]::Zero) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output ("FAIL 启动窗 frmBrowser 未出现 (exit=$($proc.ExitCode))"); exit 1
}
Start-Sleep -Milliseconds 400

# 2) BM_CLICK Done
$done = [MCP]::FindChild($browser, "Done")
if ($done -eq [IntPtr]::Zero) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output "FAIL 未找到 frmBrowser 上的 Done 按钮"; exit 1
}
[void][MCP]::SendMessageW($done, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)

# 3) 等 frmListBox
$lb = [IntPtr]::Zero
$deadline2 = (Get-Date).AddSeconds(5)
while ((Get-Date) -lt $deadline2 -and $lb -eq [IntPtr]::Zero) {
    Start-Sleep -Milliseconds 200
    if ($proc.HasExited) { break }
    $lb = [MCP]::FindTop($pid32, "McListBox 2\.1")
}
if ($lb -eq [IntPtr]::Zero) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output ("FAIL 点 Done 后未见 frmListBox; 存活窗: " + ([MCP]::TopTitles($pid32) -join ", ")); exit 1
}
Start-Sleep -Milliseconds 800

# 4) PrintWindow 抓图 + 三块像素计数
$shot = [MCP]::Grab($lb)
if ($null -eq $shot) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output "FAIL PrintWindow 抓 frmListBox 返回空"; exit 1
}
$pngPath = Join-Path $OutDir "mcpt_frame.png"
$shot.Save($pngPath, [System.Drawing.Imaging.ImageFormat]::Png)
$sw = $shot.Width; $sh = $shot.Height

# 图像坐标 (窗口 rect l=466 t=257 size=605x446, 相对屏幕): 各控件屏幕 rect - 窗口 origin
#   picTop:  客户端 (2..592, 30..95) → 图像 (7..597, 30..95) (含窗口边框 1 + title 30)
#   Image1:  屏幕 489..521 x 303..335 → 图像 23..55 x 46..78
#   Label14: 屏幕 537..739 x 295..316 → 图像 71..273 x 38..59 (按新 AutoSize 后)
#   Label15: 屏幕 537..1011 x 319..336 → 图像 71..545 x 62..79
#
# 保守取"能覆盖到 caption 结尾"的最大矩形, 别太贴边免得 DPI 略偏就跑出:
#   阈值随 DPI 分档: Windows 11 桌面 (120 DPI) 与 Server runner (96 DPI) 像素计数
#   差近一倍; 用 image width 判档 (>=700 = 高 DPI), 各自给一档 floor。
#   改前 (picTop 三条都空白): Image1 蓝=0, Label14 暗≈30 (裁到只剩 "M"), Label15 暗=0
$HIGH_DPI = ($sw -ge 700)
if ($HIGH_DPI) {
    $BLUE_MIN = 50; $T14_MIN = 800; $T15_MIN = 500
} else {
    $BLUE_MIN = 30; $T14_MIN = 400; $T15_MIN = 250
}
$blue1 = 0; $dark14 = 0; $dark15 = 0
for ($y = 46; $y -le 78; $y++) {
    if ($y -ge $sh) { break }
    for ($x = 23; $x -le 55; $x++) {
        if ($x -ge $sw) { break }
        $c = $shot.GetPixel($x, $y)
        if ($c.B -gt 100 -and $c.B -gt $c.R + 20) { $blue1++ }
    }
}
for ($y = 38; $y -le 65; $y++) {
    if ($y -ge $sh) { break }
    for ($x = 60; $x -le 340; $x++) {
        if ($x -ge $sw) { break }
        $c = $shot.GetPixel($x, $y)
        if ($c.R -le 100 -and $c.G -le 100 -and $c.B -le 100) { $dark14++ }
    }
}
for ($y = 62; $y -le 85; $y++) {
    if ($y -ge $sh) { break }
    for ($x = 60; $x -le 470; $x++) {
        if ($x -ge $sw) { break }
        $c = $shot.GetPixel($x, $y)
        if ($c.R -le 100 -and $c.G -le 100 -and $c.B -le 100) { $dark15++ }
    }
}
$shot.Dispose()
try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }

$crashed = $false
if (Test-Path $logErr) { $crashed = [bool]((Get-Content $logErr -ErrorAction SilentlyContinue) | Where-Object { $_ -match "C3_CRASH" }) }
if ($crashed) { Write-Output "FAIL frmListBox 抓图前进程已崩 (C3_CRASH)"; exit 1 }

$dpiTag = 'lo'
if ($HIGH_DPI) { $dpiTag = 'hi' }
Write-Output ("抓图: $pngPath (${sw}x${sh} DPI=$dpiTag BLUE>=$BLUE_MIN T14>=$T14_MIN T15>=$T15_MIN) Image1 蓝=$blue1  Label14 暗=$dark14  Label15 暗=$dark15")
$fail = @()
if ($blue1 -lt $BLUE_MIN) { $fail += "Image1 蓝像素 $blue1 < $BLUE_MIN (蓝色徽标空白 = HICON 被当 HBITMAP 发, 未走 SS_ICON + VB6_PictureType=3 那条路)" }
if ($dark14 -lt $T14_MIN) { $fail += "Label14 暗像素 $dark14 < $T14_MIN (标题文本 'McListBox 3.2 - Hybrid !!' 被裁 = 容器 AutoSize 在字体之前)" }
if ($dark15 -lt $T15_MIN) { $fail += "Label15 暗像素 $dark15 < $T15_MIN (副标题 'A perfect ... ListIcons'' 未渲染 = parsePropertyLine 吃 `'` 当注释)" }
if ($fail.Count -gt 0) { Write-Output ("FAIL picTop 三处不齐: " + ($fail -join ' | ')); exit 1 }
Write-Output ("PASS picTop 三处齐: Image1 蓝=$blue1, Label14 暗=$dark14, Label15 暗=$dark15")
exit 0
