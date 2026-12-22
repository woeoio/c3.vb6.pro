# ucslider_wheel.ps1 - ucSlider_2022 的「滚轮转发」判据 (第351格)
#
# 覆盖的代码路线：Form1.Form_Load 把 Form1 与 Picture1 子类化，然后 ssc_AddMsg 只挂
# WM_MOUSEWHEEL；滚动时 clsSubClass 的事件回到 Form1，由它把 mCtlSlider.Value 加/减一档。
#
# 修前状态（两档都红，红的形状不同）：
#   · x64：clsSubClass 是 Paul Caton 的 32 位机器码 thunk，x64 上根本无法子类化，
#          Form1.Form_Load 用 #If Win64 整段跳过 ⇒ 滚轮什么都不发生（green_after=0）；
#   · 改用 comctl32 SetWindowSubclass 之后，x64 与 x86 走同一条路径，两边都应 0 -> 上千。
#
# 采集口径与 ucslider_px.ps1 一致：只抓客户区，只数轨道绿 (57,140,0) 一族。
# 退出码：0 = PASS；1 = FAIL 或前置条件不满足（本脚本不提供 SKIP）。
param(
    [Parameter(Mandatory=$true)][string]$Exe,
    [string]$OutDir = "",
    [int]$Sec = 10
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies 'System.Drawing' @"
using System;
using System.Runtime.InteropServices;
public class UcsWheel {
  [DllImport("user32.dll")] public static extern bool GetClientRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool ClientToScreen(IntPtr h, ref POINT p);
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, uint d, IntPtr e);
  [DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr h, uint msg, IntPtr w, IntPtr l);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L,T,R,B; }
  [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X,Y; }
}
"@

if ($OutDir -ne "") { New-Item -ItemType Directory -Force -Path $OutDir | Out-Null }

function Count-TrackGreen([System.Drawing.Bitmap]$bmp) {
    $n = 0
    for ($y = 0; $y -lt $bmp.Height; $y++) {
        for ($x = 0; $x -lt $bmp.Width; $x++) {
            $p = $bmp.GetPixel($x, $y)
            if ([Math]::Abs($p.R - 57) -le 12 -and [Math]::Abs($p.G - 140) -le 14 -and [Math]::Abs($p.B - 0) -le 14) { $n++ }
        }
    }
    return $n
}

$proc = Start-Process -FilePath $Exe -PassThru
try {
    $hwnd = [IntPtr]::Zero
    $deadline = (Get-Date).AddSeconds($Sec)
    while ((Get-Date) -lt $deadline -and $hwnd -eq [IntPtr]::Zero) {
        Start-Sleep -Milliseconds 300
        $proc.Refresh()
        $hwnd = $proc.MainWindowHandle
    }
    if ($hwnd -eq [IntPtr]::Zero) { Write-Host "FAIL 找不到主窗口"; exit 1 }

    [void][UcsWheel]::SetForegroundWindow($hwnd)
    $r = New-Object UcsWheel+RECT
    [void][UcsWheel]::GetClientRect($hwnd, [ref]$r)
    $pt = New-Object UcsWheel+POINT
    [void][UcsWheel]::ClientToScreen($hwnd, [ref]$pt)
    $cw = $r.R - $r.L
    $ch = $r.B - $r.T
    $scale = [double]$cw / 816.0

    # 光标先离开再停在 ucSlider4 (456,32,113,329 DIP) 中部：确保产生一次
    # 真实 MouseEnter（CI 上光标若恰好已在目标点，单次 SetCursorPos 不会发移动消息），
    # 让 Form1 的 mCtlSlider 指向这颗滑块 —— 滚轮处理器只对 mCtlSlider 生效。
    [void][UcsWheel]::SetCursorPos($pt.X + 4, $pt.Y + 4)
    Start-Sleep -Milliseconds 150
    $cx = $pt.X + [int][Math]::Round((456 + 113 / 2.0) * $scale)
    $cy = $pt.Y + [int][Math]::Round((32 + 150) * $scale)
    [void][UcsWheel]::SetCursorPos($cx, $cy)
    Start-Sleep -Milliseconds 700

    $before = New-Object System.Drawing.Bitmap($cw, $ch)
    $g = [System.Drawing.Graphics]::FromImage($before)
    $g.CopyFromScreen($pt.X, $pt.Y, 0, 0, $before.Size)
    $g.Dispose()
    $g0 = Count-TrackGreen $before
    if ($OutDir -ne "") { $before.Save((Join-Path $OutDir "ucslider_wheel_before.png"), [System.Drawing.Imaging.ImageFormat]::Png) }
    $before.Dispose()

    # 5 拍滚轮，每拍 +120 => Max=100 时 lStep=10，值应涨到 50
    for ($i = 0; $i -lt 5; $i++) {
        [UcsWheel]::mouse_event(0x0800, 0, 0, 120, [IntPtr]::Zero)
        Start-Sleep -Milliseconds 180
    }
    Start-Sleep -Milliseconds 500

    $grabAfter = {
        $after = New-Object System.Drawing.Bitmap($cw, $ch)
        $g2 = [System.Drawing.Graphics]::FromImage($after)
        $g2.CopyFromScreen($pt.X, $pt.Y, 0, 0, $after.Size)
        $g2.Dispose()
        $n = Count-TrackGreen $after
        if ($OutDir -ne "") { $after.Save((Join-Path $OutDir "ucslider_wheel_after.png"), [System.Drawing.Imaging.ImageFormat]::Png) }
        $after.Dispose()
        return $n
    }
    $g1 = & $grabAfter

    # CI runner 的非交互桌面可能拒绝 SetForegroundWindow：WM_MOUSEWHEEL 跟着前台焦点走,
    # mouse_event 会被送到别的窗口 (mouse_event 按键却按光标命中, 所以拖动用例仍能过)。
    # 此时直接向窗体投递 WM_MOUSEWHEEL, 继续验证 SetWindowSubclass 的收包与转发。
    if ($g1 -lt 400) {
        $wParam = [IntPtr](120 -shl 16)
        $lParam = [IntPtr]((($cy -band 0xFFFF) -shl 16) -bor ($cx -band 0xFFFF))
        for ($i = 0; $i -lt 5; $i++) {
            [void][UcsWheel]::SendMessage($hwnd, 0x020A, $wParam, $lParam)
            Start-Sleep -Milliseconds 120
        }
        Start-Sleep -Milliseconds 500
        $g1 = & $grabAfter
    }

    $proc.Refresh()
    $alive = -not $proc.HasExited

    $line = ("ucslider wheel cw={0}x{1} scale={2} green_before={3} green_after={4} alive={5}" -f $cw, $ch, $scale, $g0, $g1, $alive)
    if ($g0 -le 200 -and $g1 -ge 400 -and $alive) {
        Write-Host ($line + " PASS")
        exit 0
    }
    Write-Host ($line + " FAIL (要 green_before<=200 / green_after>=400 / 进程仍活)")
    exit 1
}
finally {
    $proc.Refresh()
    if (-not $proc.HasExited) { $proc.Kill() }
}