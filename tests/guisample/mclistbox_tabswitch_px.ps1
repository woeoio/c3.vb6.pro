param(
    [Parameter(Mandatory=$true)][string]$Exe,
    [string]$OutDir = "",
    [int]$Sec = 12
)
# 账 #305 第四百卅五刀 GA 判据: SSTab 切页时页内子控件按页显隐 (blade-431)。
#
# VB6 SSTab 语义: 点不同 tab 页, 该页登记的子控件显示、其它页隐藏 (C3 靠
#   vb6_SSTab_OnSelChange → sstabRefreshChildren, 由 TCN_SELCHANGE 触发)。
#   blade-431 之前: codegen 只在窗体写了 SSTab_Click 时才接 TCN_SELCHANGE → 无 Click 的
#   frmListBox 点 tab 页内控件纹丝不动 (永远停在初始页)。
#
# 判据 (需真桌面 + PostMessage 模拟点击, 故可能偶发 SKIP/脆):
#   1) 起 exe → BM_CLICK Done → frmListBox;
#   2) 找 frmListBox 里的 SysTabControl32 (SSTab1);
#   3) PostMessage WM_LBUTTONDOWN/UP 打到第 0 格 (General) → 抓内容区 A;
#      再打到第 3 格 (Style) → 抓内容区 B;
#   4) A vs B 内容区差异像素 >= 8% ⇒ 切页确实换了页内控件 ⇒ PASS; 否则 FAIL (切页死);
#      两次的 tab 选择也须真的变 (TabCtrl_GetCurSel 0 后 3), 否则视为点击没生效 → SKIP。
#
# SKIP (rc=2): 无交互桌面; 或 PostMessage 点 tab 后 curSel 没变 (CI 上 comctl 偶发不响应
#   合成鼠标 → 判为环境不支持, 不算回归)。

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies 'System.Drawing' @"
using System; using System.Text; using System.Runtime.InteropServices; using System.Drawing; using System.Drawing.Imaging; using System.Collections.Generic;
public class MCTS {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowTextW(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern IntPtr SendMessageW(IntPtr h, int m, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern IntPtr SendMessageTimeoutW(IntPtr h, int m, IntPtr w, IntPtr l, uint f, uint t, out IntPtr r);
  [DllImport("user32.dll")] public static extern bool PostMessageW(IntPtr h, int m, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, int flags);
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
      if (p == pid && IsWindowVisible(h) && RegexLike(Txt(h), re)) { r = h; return false; }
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
  public static IntPtr FindTabCtrl(uint pid) {
    IntPtr res = IntPtr.Zero;
    EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p); if (p != pid) return true;
      EnumChildWindows(h, (c, l2) => { var cs = new StringBuilder(256); GetClassName(c, cs, 256);
        if (cs.ToString() == "SysTabControl32") { res = c; return false; } return true; }, IntPtr.Zero);
      return res == IntPtr.Zero; }, IntPtr.Zero);
    return res;
  }
  // TCM_GETCURSEL = 0x1301
  public static int CurSel(IntPtr tab) {
    IntPtr r; SendMessageTimeoutW(tab, 0x1301, IntPtr.Zero, IntPtr.Zero, 0x0002, 2000, out r);
    return (int)r.ToInt64();
  }
  public static bool ScreenLive() {
    IntPtr sdc = GetDC(IntPtr.Zero); if (sdc == IntPtr.Zero) return false;
    IntPtr mdc = CreateCompatibleDC(sdc); IntPtr bmp = CreateCompatibleBitmap(sdc, 64, 64);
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
    int w = rc.r - rc.l, h = rc.b - rc.t; if (w <= 0 || h <= 0) return null;
    Bitmap bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb);
    using (Graphics g = Graphics.FromImage(bmp)) { IntPtr hdc = g.GetHdc(); PrintWindow(hwnd, hdc, 2); g.ReleaseHdc(hdc); }
    return bmp;
  }
}
"@
[MCTS]::SetProcessDPIAware() | Out-Null

$exePath = (Resolve-Path $Exe -ErrorAction SilentlyContinue)
if (-not $exePath) { Write-Output "FAIL 缺产物 ($Exe 不存在)"; exit 1 }
$exePath = $exePath.Path
$peBytes = [IO.File]::ReadAllBytes($exePath)
$peMachine = [BitConverter]::ToUInt16($peBytes, [BitConverter]::ToInt32($peBytes, 0x3C) + 4)
if ($peMachine -ne 0x014C) { Write-Output ("FAIL 位宽不符 (machine=0x{0:X4}, 期望 0x014C x86)" -f $peMachine); exit 1 }
$wd = Split-Path $exePath
if (-not $OutDir) { $OutDir = Join-Path $wd "mclistbox_tabswitch_px" }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

if (-not [MCTS]::ScreenLive()) { Write-Output "SKIP 无交互桌面 (session 0)"; exit 2 }

$logOut = Join-Path $OutDir "mcts.out"
$logErr = Join-Path $OutDir "mcts.err"
$env:C3_CRASH_TRACE = "1"
$proc = Start-Process -FilePath $exePath -WorkingDirectory $wd -RedirectStandardOutput $logOut -RedirectStandardError $logErr -PassThru
if (-not $proc) { Write-Output "FAIL 无法启动 $exePath"; exit 1 }
try { $proc.WaitForInputIdle(8000) | Out-Null } catch { }
$pid32 = [uint32]$proc.Id

function Cleanup-Kill { try { if (-not $proc.HasExited) { $proc.Kill(); $proc.WaitForExit(3000) | Out-Null } } catch { } }

# 1) frmBrowser + Done → frmListBox
$browser = [IntPtr]::Zero
$deadline = (Get-Date).AddSeconds($Sec)
while ((Get-Date) -lt $deadline -and $browser -eq [IntPtr]::Zero) {
    Start-Sleep -Milliseconds 200; if ($proc.HasExited) { break }
    $browser = [MCTS]::FindTop($pid32, "McBrowser")
}
if ($browser -eq [IntPtr]::Zero) { Cleanup-Kill; Write-Output ("FAIL 未起 frmBrowser; 顶层: " + ([MCTS]::TopTitles($pid32) -join ", ")); exit 1 }
$done = [MCTS]::FindChild($browser, "Done")
if ($done -eq [IntPtr]::Zero) { Cleanup-Kill; Write-Output "FAIL 未找到 Done 按钮"; exit 1 }
[void][MCTS]::SendMessageW($done, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)

$lb = [IntPtr]::Zero
$deadline2 = (Get-Date).AddSeconds(5)
while ((Get-Date) -lt $deadline2 -and $lb -eq [IntPtr]::Zero) {
    Start-Sleep -Milliseconds 200; if ($proc.HasExited) { break }
    $lb = [MCTS]::FindTop($pid32, "McListBox 2\.1")
}
if ($lb -eq [IntPtr]::Zero) { Cleanup-Kill; Write-Output ("FAIL 未出 frmListBox; 顶层: " + ([MCTS]::TopTitles($pid32) -join ", ")); exit 1 }
Start-Sleep -Milliseconds 800

# 2) 找 SSTab 的 SysTabControl32
$tab = [MCTS]::FindTabCtrl($pid32)
if ($tab -eq [IntPtr]::Zero) { Cleanup-Kill; Write-Output "FAIL 未找到 SysTabControl32 (SSTab1)"; exit 1 }
$tr = New-Object MCTS+RECT; [void][MCTS]::GetWindowRect($tab, [ref]$tr)
$tw = $tr.r - $tr.l
$cell = [double]$tw / 6.0

# 内容区 (SSTab 显示区, tab 条下方) 相对 frmListBox 客户区坐标
$wr = New-Object MCTS+RECT; [void][MCTS]::GetWindowRect($lb, [ref]$wr)
$cx0 = [Math]::Max(0, $tr.l - $wr.l + 8)
$cy0 = [Math]::Max(0, $tr.t - $wr.t + 34)   # tab 条下方
$cx1 = [Math]::Min(605, $tr.r - $wr.l - 4)
$cy1 = [Math]::Min(446, $tr.b - $wr.t - 6)

function ClickTab($idx) {
    $lx = [int]($idx * $cell + $cell / 2.0)
    $ly = 10
    $lp = [IntPtr]((($ly -shl 16) -bor ($lx -band 0xFFFF)))
    # 先 PostMessage (VB6 风格异步点击), 再补一发 SendMessage (同步, 强制目标线程处理),
    # 两种都试以最大化 CI 上 comctl 接受合成点击的概率; 任一让 curSel 变即可。
    [void][MCTS]::PostMessageW($tab, 0x0201, [IntPtr]0x0001, $lp)   # WM_LBUTTONDOWN, MK_LBUTTON
    [void][MCTS]::PostMessageW($tab, 0x0202, [IntPtr]0, $lp)        # WM_LBUTTONUP
    Start-Sleep -Milliseconds 200
    if (([MCTS]::CurSel($tab)) -ne $idx) {
        [void][MCTS]::SendMessageW($tab, 0x0201, [IntPtr]0x0001, $lp)
        [void][MCTS]::SendMessageW($tab, 0x0202, [IntPtr]0, $lp)
    }
    Start-Sleep -Milliseconds 400
}

# 3) 点 tab0 → 抓 A
ClickTab 0
$sel0 = [MCTS]::CurSel($tab)
$shotA = [MCTS]::Grab($lb)
if ($null -eq $shotA) { Cleanup-Kill; Write-Output "FAIL 抓 tab0 失败"; exit 1 }
$shotA.Save((Join-Path $OutDir "mcts_tab0.png"), [System.Drawing.Imaging.ImageFormat]::Png)

# 点 tab3 → 抓 B
ClickTab 3
$sel3 = [MCTS]::CurSel($tab)
$shotB = [MCTS]::Grab($lb)
if ($null -eq $shotB) { $shotA.Dispose(); Cleanup-Kill; Write-Output "FAIL 抓 tab3 失败"; exit 1 }
$shotB.Save((Join-Path $OutDir "mcts_tab3.png"), [System.Drawing.Imaging.ImageFormat]::Png)

# 4) 比对内容区差异
$diff = 0; $tot = 0
for ($y = $cy0; $y -lt $cy1; $y += 2) {
    for ($x = $cx0; $x -lt $cx1; $x += 2) {
        $ca = $shotA.GetPixel($x, $y); $cb = $shotB.GetPixel($x, $y); $tot++
        $d = [Math]::Abs([int]$ca.R - $cb.R) + [Math]::Abs([int]$ca.G - $cb.G) + [Math]::Abs([int]$ca.B - $cb.B)
        if ($d -gt 60) { $diff++ }
    }
}
$shotA.Dispose(); $shotB.Dispose()
Cleanup-Kill

$crashed = $false
if (Test-Path $logErr) { $crashed = [bool]((Get-Content $logErr -ErrorAction SilentlyContinue) | Where-Object { $_ -match "C3_CRASH" }) }
if ($crashed) { Write-Output "FAIL 抓图前进程已崩 (C3_CRASH)"; exit 1 }

$pct = if ($tot -gt 0) { [Math]::Round(100.0 * $diff / $tot, 1) } else { 0 }
Write-Output ("tab rect w=$tw cell=$([Math]::Round($cell,1)) 内容区 x=$cx0..$cx1 y=$cy0..$cy1  curSel: tab0点击后=$sel0 tab3点击后=$sel3  差异=$diff/$tot ($pct%)")

# curSel 没真变 → 合成点击没被 comctl 接受 → SKIP (环境脆, 不算回归)
if ($sel0 -ne 0 -or $sel3 -ne 3) {
    Write-Output ("SKIP PostMessage 点 tab 后 curSel 未达 0/3 (得 $sel0/$sel3), CI 上合成鼠标可能不被 comctl 接受, 判环境不支持")
    exit 2
}
if ($pct -lt 8.0) {
    Write-Output ("FAIL SSTab 切页后内容区几乎没变 ($pct% < 8%), 疑页内控件没按页显隐 (blade-431 回归)")
    exit 1
}
Write-Output ("PASS SSTab 切页生效: tab0↔tab3 内容区差异 $pct%, 页内控件按页显隐 (blade-431)")
exit 0
