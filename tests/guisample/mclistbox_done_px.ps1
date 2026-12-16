param(
    [Parameter(Mandatory=$true)][string]$Exe,
    [string]$OutDir = "",
    [int]$Sec = 10
)
# 账 #305 第四百三刀 GA 判据: McListBox Hybrid 的「窗体转场」行为断言。
#
# 夹具启动窗 = frmBrowser (标题 "Select file... McBrowser")。cmdDone_Click
# (frmBrowser.frm:79-81) 干两件事: `frmListBox.Show` 再 `Unload Me`。
# VB6 真实语义 = 「最后一个窗体卸载才退程序」: Show 之后还有一枚可见窗体,
# Unload Me 不该让进程收摊。C3 旧口径下 RequestQuit 无条件置退出 (且点 Done 时
# frmListBox 的 zSubclass_Proc 因 msgHook 把 ByRef 消息参当值传 → *uMsg 解引用
# WM_TIMER=0x113 直接 AV 0xC0000005), 于是点 Done 后要么进程消失、要么崩。
#
# 本判据实测 (与 run_tests.ps1 主用例的「编译+主窗+退出码0」互补, 专测交互转场):
#   1) 起 exe, 等 frmBrowser 主窗出现 (含 "McBrowser");
#   2) 枚举其子窗, 找 Caption="Done" 的按钮, 发 BM_CLICK (0x00F5);
#   3) 期望进程仍存活, 且出现可见窗标题含 "McListBox 2.1" (frmListBox);
#      同时原 frmBrowser 不再可见 (Unload Me 生效);
#   4) 任何一条不满足 = FAIL(rc=1), 进程崩溃/退出码非 0 同样 FAIL。
#
# SKIP 口径 (rc=2): 仅在取不到交互桌面时 (session 0: 屏幕 BitBlt 全黑) —— 环境不足,
# 不是用例失败。产物起不来/按钮点不动/转场不符一律 FAIL, 不放水。

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies 'System.Drawing' @"
using System; using System.Text; using System.Runtime.InteropServices; using System.Drawing; using System.Collections.Generic;
public class MCD {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowTextW(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern IntPtr SendMessageW(IntPtr h, int m, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern IntPtr GetDC(IntPtr h);
  [DllImport("user32.dll")] public static extern int ReleaseDC(IntPtr h, IntPtr dc);
  [DllImport("gdi32.dll")] public static extern bool BitBlt(IntPtr d, int x, int y, int w, int h, IntPtr s, int sx, int sy, int rop);
  [DllImport("gdi32.dll")] public static extern IntPtr CreateCompatibleDC(IntPtr dc);
  [DllImport("gdi32.dll")] public static extern IntPtr CreateCompatibleBitmap(IntPtr dc, int w, int h);
  [DllImport("gdi32.dll")] public static extern IntPtr SelectObject(IntPtr dc, IntPtr o);
  [DllImport("gdi32.dll")] public static extern bool DeleteObject(IntPtr o);
  [DllImport("gdi32.dll")] public static extern bool DeleteDC(IntPtr dc);
  public static string Txt(IntPtr h) { var sb = new StringBuilder(1024); GetWindowTextW(h, sb, 1024); return sb.ToString(); }
  public static string Cls(IntPtr h) { var sb = new StringBuilder(256); GetClassName(h, sb, 256); return sb.ToString(); }
  // pid 名下所有可见顶层窗标题
  public static List<string> TopTitles(uint pid) {
    var r = new List<string>();
    EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p);
      if (p == pid && IsWindowVisible(h)) { string t = Txt(h); if (!string.IsNullOrEmpty(t)) r.Add(t); }
      return true; }, IntPtr.Zero);
    return r;
  }
  // pid 名下、标题匹配 re 的第一枚可见顶层窗
  public static IntPtr FindTop(uint pid, string re) {
    IntPtr found = IntPtr.Zero;
    EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p);
      if (p == pid && IsWindowVisible(h) && System.Text.RegularExpressions.Regex.IsMatch(Txt(h), re)) { found = h; return false; }
      return true; }, IntPtr.Zero);
    return found;
  }
  // parent 子窗中 Caption 精确等于 cap 的第一枚
  public static IntPtr FindChild(IntPtr parent, string cap) {
    IntPtr found = IntPtr.Zero;
    EnumChildWindows(parent, (h, l) => { if (Txt(h) == cap) { found = h; return false; } return true; }, IntPtr.Zero);
    return found;
  }
  // 交互桌面探针: 屏幕左上角 BitBlt 全黑 = session 0 / 无桌面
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
}
"@
[MCD]::SetProcessDPIAware() | Out-Null

$exePath = (Resolve-Path $Exe -ErrorAction SilentlyContinue)
if (-not $exePath) { Write-Output "FAIL 缺产物 ($Exe 不存在)"; exit 1 }
$exePath = $exePath.Path
# 位宽: 本夹具按 --arch x86 编译, 与 VB6 参考产物同宽 (32 位 PE)。
$peBytes = [IO.File]::ReadAllBytes($exePath)
$peMachine = [BitConverter]::ToUInt16($peBytes, [BitConverter]::ToInt32($peBytes, 0x3C) + 4)
if ($peMachine -ne 0x014C) {
    Write-Output ("FAIL 位宽不符 (machine=0x{0:X4}, 期望 0x014C x86)" -f $peMachine); exit 1
}
$wd = Split-Path $exePath
if (-not $OutDir) { $OutDir = Join-Path $wd "mclistbox_done_px" }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

if (-not [MCD]::ScreenLive()) {
    Write-Output "SKIP 无交互桌面 (屏幕 BitBlt 全黑, session 0); 本判据需真桌面才能 EnumWindows 取窗并投递 BM_CLICK"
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

# 1) 等 frmBrowser 主窗
$browser = [IntPtr]::Zero
$deadline = (Get-Date).AddSeconds($Sec)
while ((Get-Date) -lt $deadline -and $browser -eq [IntPtr]::Zero) {
    Start-Sleep -Milliseconds 150
    if ($proc.HasExited) { break }
    $browser = [MCD]::FindTop($pid32, "McBrowser")
}
if ($browser -eq [IntPtr]::Zero) {
    $errTail = ""
    if (Test-Path $logErr) { $errTail = (@((Get-Content $logErr -ErrorAction SilentlyContinue) | Where-Object { $_ }) | Select-Object -Last 3) -join " | " }
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output ("FAIL 启动窗 frmBrowser (含 'McBrowser') ${Sec}s 内未出现 (exit=$($proc.ExitCode)) " + $errTail)
    exit 1
}
Start-Sleep -Milliseconds 600   # 让 UC/子类化计时器先跑一轮再点

# 2) 找 Done 按钮并点击
$done = [MCD]::FindChild($browser, "Done")
if ($done -eq [IntPtr]::Zero) {
    try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }
    Write-Output "FAIL 未找到 frmBrowser 上的 Done 按钮 (子窗枚举无 Caption='Done')"
    exit 1
}
[void][MCD]::SendMessageW($done, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)   # BM_CLICK

# 3) 等转场: frmListBox 可见 + 进程存活
$lbTitle = ""
$deadline2 = (Get-Date).AddSeconds(5)
while ((Get-Date) -lt $deadline2) {
    Start-Sleep -Milliseconds 150
    if ($proc.HasExited) { break }
    $hit = [MCD]::TopTitles($pid32) | Where-Object { $_ -match "McListBox 2\.1" } | Select-Object -First 1
    if ($hit) { $lbTitle = $hit; break }
}
$alive = -not $proc.HasExited

# 崩溃取证
$crashed = $false
if (Test-Path $logErr) { $crashed = [bool]((Get-Content $logErr -ErrorAction SilentlyContinue) | Where-Object { $_ -match "C3_CRASH" }) }

$beforeTitle = [MCD]::Txt($browser)
$liveAfter = ([MCD]::TopTitles($pid32) -join ", ")
$browserVisible = (-not $crashed) -and $alive -and ([MCD]::FindTop($pid32, "McBrowser") -ne [IntPtr]::Zero)

try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { }

$exit = "exit=$($proc.ExitCode)"
if ($crashed) { Write-Output ("FAIL 点 Done 后进程崩溃 (C3_CRASH) " + $exit); exit 1 }
if (-not $alive) { Write-Output ("FAIL 点 Done 后进程退出 (转场丢窗体) " + $exit); exit 1 }
if (-not $lbTitle) { Write-Output ("FAIL 点 Done 后未见 frmListBox ('McListBox 2.1' 标题窗口); 当前存活窗: " + $liveAfter); exit 1 }
if ($browserVisible) { Write-Output "FAIL 点 Done 后 frmBrowser 仍可见 (Unload Me 未生效)"; exit 1 }

Write-Output ("PASS 转场正确: frmBrowser '" + $beforeTitle + "' -> Done -> frmListBox '" + $lbTitle + "' 可见, frmBrowser 已卸载, 进程存活")
exit 0
