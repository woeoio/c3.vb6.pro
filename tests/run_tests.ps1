# c3 编译器自动化测试框架
# 用途: .\run_tests.ps1 [-Category <all|compile|run|syntax>] [-Verbose]
#
# 参数说明:
#   smoke   - 冒烟测试 (编译+链接+运行; 主要验证 .build\C3.exe 能被正常生成并运行)
#   compile - 编译测试 (c3 .bas -> .exe, 只编译不运行)
#   run     - 运行测试 (编译+链接后运行, 校验输出是否符合预期)
#   syntax  - 语法测试 (仅 --syntax-only, 不生成可执行文件)
#   gui     - 只跑 GUI 表 (M2 数据驱动用例)
#   guisample - 只跑 GUISample 的真编+真跑 (**本机验收夹具**, 不入 CI 判据; 见文件末尾那段)
#   all     - 全部测试 (编译+链接+运行所有分类)

param(
    [string]$Category = "all",
    [switch]$Verbose,
    [string]$OutputDirectory = "",
    [int]$Jobs = 1,          # >1 时并行运行纯 .bas 用例 (每 worker 独立输出目录); GUI/VBP 始终串行
    [int]$BasShard = 0,      # bas 分片当前编号 (1..BasShardTotal); 0=不分片整队跑
    [int]$BasShardTotal = 1, # bas 分片总数 (供 CI 用多 runner 并行跑 bas 用例)
    [int]$VbpShard = 0,      # vbp 分片当前编号 (1..VbpShardTotal); 0=不分片整队跑
    [int]$VbpShardTotal = 1, # vbp 分片总数 (供 CI 用多 runner 并行跑 vbp 用例)
    # compile 段的「静态对表」(census) 分片。这一段是 ~100 个纯扫源的检查, 不编译不跑程序,
    # 实测占 Tests(compile) 那格 227s 里的 158s (10 例真编只占 17s) —— 而它们不经过
    # Enter-VbpShard, 所以 -VbpShard 对这一格完全无效, 必须自成一个开关。
    # 只给 compile 段用; 别的类别传了也不影响 (计数器根本不会动)。
    [int]$StaticShard = 0,      # 静态 census 分片当前编号 (1..StaticShardTotal); 0=不分片整队跑
    [int]$StaticShardTotal = 1, # 静态 census 分片总数
    # 分片时**只有一片**该做那 10 例真编译 (test_comprehensive ×2 + P7 窗体 ×8)。
    # 理由不是省 17s, 是 objcache 的键含 job 名 ⇒ 第二片拿不到第一片编出来的 obj, 会从零重编
    # 那 65 个 RTL .c (~2.3 min), 比省下来的还多。所以非首片显式跳过真编。
    [switch]$SkipRealCompile,
    # 单条用例「运行」阶段的墙钟预算 (秒)。5s 在 -Jobs 20 的并行编译下会误杀: 4 vCPU runner 上
    # 被 cl/link 压住时, 健康的小 exe 也可能 >5s 才跑完 (实测卡住的进程只有 15ms CPU、线程 Ready)。
    # 真挂 (模态框/死锁) 靠这个上限兜底; 超时时会把 CPU 时间/状态/最后一行输出写进日志, 见下两处。
    [int]$RunTimeoutSec = 60,
    # ai/030 T30-B(本地先行): 传了这个开关, 套件里每次**真实构建**才带 --incremental。
    # 不传时 @IncArg 是空数组, 命令行逐字不变 (空数组 splat 的透明性单独验过: 输出与退出码都不动)。
    # 默认路径 = 今天的默认路径。
    [switch]$Incremental,
    # 账 #305 工具刀 (2026-11-25, 不占刀号): GUI/像素用例从**阻塞门**里拿出来。
    # 那一族靠 CopyFromScreen 抳真桌面 (拿不到就 SKIP)、跟单实例主窗互抢、
    # 判据是墨水计数/几何 (DPI/主题/字体版本一动就漂) —— 当阻塞门用就是拿环境
    # 噪声当回归信号。传了这个开关: vbp 分片里不再调 Invoke-GuiVbpTable,
    # 也不再计 GUI 用例的格数; 它们跑在 CI 的 gui 那只**不阻塞**的 job 里
    # (-Category gui)。本地默认路径不变 (不传 = 照旧跑)。
    [switch]$SkipGui
)

$ErrorActionPreference = "SilentlyContinue"

# 输出编码说明: PS5.1 终端按 Windows 控制台代码页解释输出; 本脚本统一以 UTF-8 写入
# 兼容 VS2022 的 Community/Professional/Enterprise/BuildTools 任一版本 (供 CI 使用)。详见 scripts\README.md
$Root = Split-Path -Parent $PSScriptRoot
$C3 = Join-Path $Root ".build\C3.exe"
$Tests = $PSScriptRoot
# T0 拆分 (2026-09-20): 语法/冒烟用例 git mv 至 tests_github\t0_cases\, 跨目录引用同一份文件 (无副本)
$GHTests = Join-Path $Tests "..\tests_github\t0_cases"
$OutDir = if ($OutputDirectory) { $OutputDirectory } else { Join-Path $Root "output" }

# ai/030 T30-B: 只有 -Incremental 时才有的实参; 见 param 处的说明。
$IncArg = @()
if ($Incremental) { $IncArg = @('--incremental') }
# === 获取 MSVC 编译环境 (通用) ===
# 设计原则: 不依赖 cmd.exe / vcvarsall 解析 (易因安全策略/编码/PATH 大小写失效),
# 不硬编码 VS 版本 (2019/2022/2026 均可) 与 Windows SDK 版本号 (动态发现)。
# 优先用环境变量 C3_VCVARSALL 指向的 vcvarsall.bat 推导 VS 根; 否则用 vswhere 取最新已装 VS。
function Get-MsvcToolset {
    # 返回 @{ VsRoot; ToolVer; SdkVer; BinX64; BinX86; Include; LibX64; LibX86 }
    # 1) C3_VCVARSALL -> 上溯 4 级 (...\<Edition>\VC\Auxiliary\Build\vcvarsall.bat) 得 VS 根目录
    $vsRoot = $null
    if ($env:C3_VCVARSALL -and (Test-Path $env:C3_VCVARSALL)) {
        $p = $env:C3_VCVARSALL
        for ($i = 0; $i -lt 4; $i++) { $p = Split-Path -Parent $p }
        $vsRoot = $p
    }
    # 2) 否则 vswhere 探测已安装的最新 VS (Community/Pro/Enterprise/BuildTools 任一版本)
    if (-not $vsRoot) {
        $vswhere = Join-Path ${env:ProgramFiles(x86)} "Microsoft Visual Studio\Installer\vswhere.exe"
        if (Test-Path $vswhere) {
            $vsPath = & $vswhere -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath 2>$null
            if ($vsPath) { $vsRoot = $vsPath }
        }
    }
    if (-not $vsRoot -or -not (Test-Path $vsRoot)) {
        Write-Host "[ERROR] 未找到 Visual Studio (含 VC.Tools 工作负载)" -ForegroundColor Red
        Write-Host "        请安装任意版本 VS 并勾选 [使用 C++ 的桌面开发], 或设置环境变量 C3_VCVARSALL 指向 vcvarsall.bat" -ForegroundColor Red
        exit 1
    }
    # 3) 动态发现 MSVC toolset 版本 (VC\Tools\MSVC\<ver>) -- 不硬编码
    $msvcRoot = Join-Path $vsRoot "VC\Tools\MSVC"
    $toolVer = Get-ChildItem $msvcRoot -Directory -ErrorAction SilentlyContinue |
        Sort-Object Name -Descending | Select-Object -First 1 -ExpandProperty Name
    if (-not $toolVer) { Write-Host "[ERROR] 未找到 MSVC toolset ($msvcRoot)" -ForegroundColor Red; exit 1 }
    # 4) 动态发现 Windows SDK 根 (Windows Kits\10) -- 不硬编码盘符/版本
    #    优先读注册表 KitsRoot10 (vcvarsall 自身定位方式), 其次标准 Program Files 位置,
    #    再回退扫描常见盘符。
    $kitRoot = $null
    foreach ($base in @(${env:ProgramFiles(x86)}, $env:ProgramFiles)) {
        if ($base -and (Test-Path (Join-Path $base "Windows Kits\10\Include"))) {
            $kitRoot = Join-Path $base "Windows Kits\10"; break
        }
    }
    if (-not $kitRoot) {
        foreach ($rp in @("HKLM:\SOFTWARE\Microsoft\Windows Kits\Installed Roots",
                          "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows Kits\Installed Roots")) {
            if (Test-Path $rp) {
                $kr = (Get-ItemProperty -Path $rp -ErrorAction SilentlyContinue).KitsRoot10
                if ($kr) {
                    $kr = $kr.TrimEnd('\')
                    if (Test-Path (Join-Path $kr "Include")) { $kitRoot = $kr; break }
                }
            }
        }
    }
    if (-not $kitRoot) {
        foreach ($d in @("D:","E:","F:")) {
            $cand = Join-Path $d "Windows Kits\10"
            if (Test-Path (Join-Path $cand "Include")) { $kitRoot = $cand; break }
        }
    }
    if (-not $kitRoot) { Write-Host "[ERROR] 未找到 Windows SDK (Windows Kits\10\Include)" -ForegroundColor Red; exit 1 }
    $sdkVer = Get-ChildItem (Join-Path $kitRoot "Include") -Directory -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -match '^\d+\.\d+\.\d+\.\d+$' } |
        Sort-Object Name -Descending | Select-Object -First 1 -ExpandProperty Name
    if (-not $sdkVer) { Write-Host "[ERROR] 未找到 Windows SDK Include 版本 ($kitRoot\Include)" -ForegroundColor Red; exit 1 }

    $tool   = Join-Path $msvcRoot $toolVer
    $binX64 = Join-Path $tool "bin\Hostx64\x64"
    $binX86 = Join-Path $tool "bin\Hostx64\x86"
    $incDir = Join-Path $kitRoot "Include"
    $libDir = Join-Path $kitRoot "Lib"
    $Include = "$tool\include;$incDir\$sdkVer\um;$incDir\$sdkVer\ucrt;$incDir\$sdkVer\shared;$incDir\$sdkVer\winrt;$incDir\$sdkVer\cppwinrt"
    $LibX64  = "$tool\lib\x64;$libDir\$sdkVer\um\x64;$libDir\$sdkVer\ucrt\x64"
    $LibX86  = "$tool\lib\x86;$libDir\$sdkVer\um\x86;$libDir\$sdkVer\ucrt\x86"
    return [pscustomobject]@{ VsRoot=$vsRoot; ToolVer=$toolVer; SdkVer=$sdkVer;
        BinX64=$binX64; BinX86=$binX86; Include=$Include; LibX64=$LibX64; LibX86=$LibX86 }
}

$msvc = Get-MsvcToolset
# 原生 $env: 赋值: 子进程(含 C3 启动的 cl/link)可靠继承; 同时含 x64 与 x86 交叉工具链
$env:PATH    = "$($msvc.BinX64);$($msvc.BinX86);$env:PATH"
$env:INCLUDE = $msvc.Include
$env:LIB     = "$($msvc.LibX64);$($msvc.LibX86)"
$clCmd = Get-Command cl.exe -ErrorAction SilentlyContinue
if (-not $clCmd) { Write-Host "[ERROR] 设置 MSVC 环境后仍找不到 cl.exe (PATH 前段=$($msvc.BinX64))" -ForegroundColor Red; exit 1 }
Write-Host ("  MSVC 环境: VS=$($msvc.VsRoot)  toolset=$($msvc.ToolVer)  SDK=$($msvc.SdkVer)") -ForegroundColor Gray
Write-Host ("  cl.exe: $($clCmd.Source)") -ForegroundColor Gray

if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir | Out-Null }

# === 测试基础函数 ===
# 运行超时时的读数: 报出已烧掉的 CPU 时间、进程状态与最后一行输出。
# 判据: CPU≈0 且没有任何输出 = 进程根本没被调度 (机器被并行编译压满, 不是用例的错);
#       CPU 不小却一直不退出 = 它自己在转/在等, 那是真问题。
function Get-RunTimeoutDiag {
    param($Proc)
    $cpu = -1; $st = '?'; $win = ''
    try { $cpu = [int]$Proc.TotalProcessorTime.TotalMilliseconds } catch { }
    try { if ($Proc.HasExited) { $st = "exited=$($Proc.ExitCode)" } else { $st = 'alive' } } catch { }
    # GUI 用例最有用的那一条: 它还带着哪个顶层窗。有窗 = 卡在消息循环里 (窗体没被 Unload);
    # 无窗 = 卡在创建/退出之外的什么地方 (或压根没起来)。
    try { $Proc.Refresh(); $win = [string]$Proc.MainWindowTitle } catch { }
    $parts = @("cpu=${cpu}ms", $st)
    if ($win) { $parts += "win='$win'" }
    return " (" + ($parts -join ', ') + ")"
}

# 超时被杀**之后**才读得到的东西: Kill 掉进程 ⇒ 管道关闭 ⇒ ReadToEndAsync 这时才完成,
# 于是拿得到它在被杀前已经写出的那部分输出 (返回 @{ Out; Err; Last; Lines })。
#
# ⚠ 旧版把这段放在 Kill **之前**: 进程还活着 ⇒ 管道绝不关闭 ⇒ ReadToEndAsync 不可能完成,
#   Wait(1500) 必然超时 ⇒ last 恒为 '' —— 每一次卡死都只能读到 `last=''`, 等于没有线索
#   (GA 上 ctrlsstab / ctrldlg_probe 那两例GUI 超时就是这么"看不见"的)。
#   顺序必须是: 量 CPU/存活/窗口 → Kill → WaitForExit → 才读输出。
function Read-KilledProcOutput {
    param($OutTask, $ErrTask)
    $out = ''; $err = ''
    try { if ($OutTask -and $OutTask.Wait(3000)) { $out = [string]$OutTask.Result } } catch { }
    try { if ($ErrTask -and $ErrTask.Wait(3000)) { $err = [string]$ErrTask.Result } } catch { }
    $last = ''
    foreach ($txt in @($out, $err)) {
        if ($txt) { $line = @($txt.TrimEnd() -split "`r?`n" | Where-Object { $_ }); if ($line.Count -gt 0) { $last = $line[-1] } }
    }
    $lines = 0
    if ($out) { $lines += @($out -split "`r?`n" | Where-Object { $_ }).Count }
    return @{ Out = $out; Err = $err; Last = $last; Lines = $lines }
}
$script:pass = 0
$script:fail = 0
$script:skip = 0
$script:total = 0

# vbp 分片闸门: 每个 CI job 只跑 vbp 队列的 1/N, 把那条 12.8 min 的关键路径摊到 N 个
# runner 上 (实测 123 例 / 714s, 最慢一例 41s, 分布很平 ⇒ 分片收益几乎线性)。
#
# 按**调用次序取模**而不是切段, 两个理由:
#   1. vbp 的用例是就地写在分类块里的一条条 Test-* 调用, 没有 bas 那样的 $basQueue 可切。
#      按次序就不必把上百个调用点重排成数据 —— 改动面小一个数量级, 也就不会碰到那些
#      内联断言块里的细节 (它们只能整体包 if, 不能像函数体那样提前 return)。
#   2. 不需要知道用例总数。加一条 vbp 用例不用同步改任何常数, 也就不会出现
#      "总数写死、加了用例就静默漏跑" —— 分片漏跑 = 覆盖面静默缩小, 是最坏的一类退化。
#
# 可复现性: 一个 job 只跑一个 category, 且 vbp/GUI 始终串行 ⇒ 同一次提交下第 k 片的
# 内容每次都一样, 不会这次归 1 片那次归 2 片。
#
# **分组**: vbp 里有几处用例靠 $OutDir 里的文件互相接续 (先编出 exe, 后一条再去查那个 exe)。
# 纯取模会把这一对拆到两个 runner, 后一条就报 "no exe" —— 头一次分片就是这么红的
# (run 36423080858: vbp #1/#2/#3 挂在 frx_extract_content / ctrlmanifest_builtin /
# balloon_manifest_is_user_supplied 三处)。所以带 Group 的调用按**组首次出现时占到的槽**
# 定位, 同组永远落同一片; 原本的隐式顺序依赖就此变成代码里写明的事实。
$script:VbpCaseNo = 0
$script:VbpSkipped = 0
$script:VbpGroupSlot = @{}
function Enter-VbpShard {
    param([string]$Group = "")
    if ($VbpShardTotal -le 1) { return $true }   # 不分片: 计数器都不必动
    if ($Group -ne "" -and $script:VbpGroupSlot.ContainsKey($Group)) {
        $slot = $script:VbpGroupSlot[$Group]     # 同组复用首次的槽
    } elseif ($Group -ne "") {
        $slot = $script:VbpCaseNo++
        $script:VbpGroupSlot[$Group] = $slot
    } else {
        $slot = $script:VbpCaseNo++
    }
    $mine = $VbpShard - 1
    if (($slot % $VbpShardTotal) -eq $mine) { return $true }
    $script:VbpSkipped++
    return $false
}
if ($VbpShardTotal -gt 1) {
    if ($VbpShard -lt 1 -or $VbpShard -gt $VbpShardTotal) {
        Write-Host "[ERROR] VbpShard 需在 1..VbpShardTotal" -ForegroundColor Red
        exit 1
    }
    Write-Host "  (vbp shard ${VbpShard}/${VbpShardTotal})" -ForegroundColor Cyan
}
# --- compile 段「静态对表」的分片器 (见 param 里 $StaticShard 的注释) ---
# 与 Enter-VbpShard 同一套取模口径, 但用**独立计数器**: 静态 census 与 vbp 用例是两条不相交的
# 序列, 共用一个计数器会让"vbp 片数变了"顺手改掉静态分片的落点 (反过来的耦合同理)。
# ⚠ 这里只负责"这一条归不归本片"; 判断点必须逐个套在 census 调用外面 —— 漏套的后果是
#   **两片都跑它**(双跑, 只多花时间), 不会变成没人跑。这个失效方向是刻意选的: 漏一个检查
#   比让门哑掉严重得多。
$script:StaticCaseNo = 0
function Enter-StaticShard {
    if ($StaticShardTotal -le 1) { return $true }   # 不分片: 计数器都不必动
    $slot = $script:StaticCaseNo++
    return (($slot % $StaticShardTotal) -eq ($StaticShard - 1))
}
if ($StaticShardTotal -gt 1) {
    if ($StaticShard -lt 1 -or $StaticShard -gt $StaticShardTotal) {
        Write-Host "[ERROR] StaticShard 需在 1..StaticShardTotal" -ForegroundColor Red
        exit 1
    }
    Write-Host "  (static census shard ${StaticShard}/${StaticShardTotal})" -ForegroundColor Cyan
}
# ai/022 B13c: 类型库 / COM 服务器表 / 接口 vtable ä¸条通道是否同值,
# 取读数的助手单独一个文件（tests\tlb_identity.ps1）。它只用 $C3/$Tests/$OutDir,
# 这里都已经就位。
. (Join-Path $PSScriptRoot "tlb_identity.ps1")
# ai/022 B14: 同样单独一个文件 —— 这回是「真客户端」：
# tests\disp_invoke.ps1 用 tests\tools\disp_probe.c（LoadLibrary + DllGetClassObject）
# 把产出的 DLL 真的按 IDispatch 调一遍，不再只比字节。
. (Join-Path $PSScriptRoot "disp_invoke.ps1")
# ai/022 B16: 类型库的「契约面」读数（tests\tools\tlb_slots.cpp）——
# 库里那一档真接口发不发成员、槽偏移/调用约定对不对；x86 与 x64 各一条读数。
. (Join-Path $PSScriptRoot "tlb_contract.ps1")
# ai/022 B17: 外部激活 —— 真注册 (DllRegisterServer) + 走系统那条路的客户：
# tests\tools\com_act_probe.c 按 CLSID/ProgID `CoCreateInstance` 拿 IDispatch（= CreateObject
# 那条路）与接口薄指针（早绑定直调契约槽），并证明反注册后三类键都不留。
. (Join-Path $PSScriptRoot "com_activate.ps1")
# ai/022 B19: 控制台/管道的**编码**用例 —— 程序输出在 cmd 与重定向下都不许乱码
# (中文/日文/韩文/英文四语种; 覆盖 WriteConsoleW 那条与“控制台代码页”那条字节路)。
. (Join-Path $PSScriptRoot "console_enc.ps1")

# === ODBC 驱动是否注册 ===
# Adodc / DataGrid 夹具（C30-5）的底座是 ACE（Microsoft Access Database Engine），
# 它是一个**外装的** ODBC 驱动，GitHub runner 上一般没有。缺失时真实现场是
# `AD3-open=0` + 碰 `Recordset` 抛 438（不是产品回归）⇒ SKIP，不许降级成 PASS。
# 视图与 Test-ComRegistered 同口径：32 位程序读 WOW6432Node。
function Test-OdbcDriver {
    param([string]$Name, [string]$Arch = "")
    $view = if ($Arch -eq "x86") { "WOW6432Node\" } else { "" }
    return (Test-Path -Path ("HKLM:\SOFTWARE\" + $view + "ODBC\ODBCINST.INI\" + $Name))
}

# === COM 测试前: 检查相关 COM 组件是否已注册 ===
# 仅当所需的 COM 组件已注册时, 才执行对应的 COM 测试 (例如 VBMANLIB)
# 若所需 COM 组件缺失: 相关用例 SKIP 而非 FAIL
# 32 位程序 (Arch=x86) 需读取 32 位注册表视图 (WOW6432Node), 本脚本统一处理
function Test-ComRegistered {
    param([string]$ProgId, [string]$Arch)
    if ($Arch -eq "x86") {
        $paths = @("HKLM:\SOFTWARE\WOW6432Node\Classes\$ProgId")
    } else {
        $paths = @("HKLM:\SOFTWARE\Classes\$ProgId")
    }
    foreach ($p in $paths) {
        if (Test-Path -Path $p) { return $true }
    }
    return $false
}

# === 静态对表: DI 桩 census ===
# 判据与基线都在 scripts/check_di_stubs.ps1 + scripts/di_stubs_manifest.txt (只许增不许静默减)。
# 子进程跑 (脚本以 exit 收尾, 直接 & 调用会把本 runner 一起 exit 掉)。
# 解释器: 优先 pwsh (CI 的 shell), 没有就**退回 Windows PowerShell**, 不 SKIP ——
#   2026-10-06 发现: 本机没有 pwsh, 老写法 (缺 pwsh 即 SKIP) 让这条哨兵在这台机器上长期形同虚设,
#   而 dbgdlg 的 LNK2019 恰恰就是在"以为有哨兵"的窗口里漏过去的。哨兵不许自废。
#   check_di_stubs.ps1 只用 5.1 也有的东西 (Get-Content -Raw / HashSet / regex), 可安全下调。
function Test-DiStubCensus {
    $script:total++
    Write-Host -NoNewline "  [STATIC] di_stubs_census ... "
    $psExe = "powershell"
    $ps7 = Get-Command pwsh -ErrorAction SilentlyContinue
    if ($ps7) { $psExe = $ps7.Source }
    $out = & $psExe -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_di_stubs.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -Last 14 | ForEach-Object { Write-Host "  $_" }
    }
}

# === 静态对表: di 桩签名 ↔ C3 的 Declare→C 映射 (账 #610 第342刀) ===
# 判据在 scripts/check_di_stub_boolean_map.ps1。为什么要这道:
#   di 桩定义与 C3 生成的 extern 原型**分处两个翻译单元** ⇒ 链接期不检查类型 ⇒
#   签名不一致时既不报错也不红, 只是 x86 stdcall 下参数宽度错位 (行为错, 运行时才炸)。
#   本刀补的 vb6_di_AttachThreadInput / vb6_di_IsIconic 正好踩在这条缝上:
#   上游 FIX-006 文档给的是 intptr_t 全形, 本项目 C3 实际生成 int16_t (Boolean 档)。
# 解释器口径同 Test-DiStubCensus: 优先 pwsh, 没有就退回 Windows PowerShell, 不许自废。
function Test-DiStubBooleanMap {
    $script:total++
    Write-Host -NoNewline "  [STATIC] di_stub_boolean_map ... "
    $psExe = "powershell"
    $ps7 = Get-Command pwsh -ErrorAction SilentlyContinue
    if ($ps7) { $psExe = $ps7.Source }
    $out = & $psExe -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_di_stub_boolean_map.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -Last 14 | ForEach-Object { Write-Host "  $_" }
    }
}
# === 静态对表 + 两腿 emit: 内建 Scripting 签名表 (C30-11 第十二刀) ===
# 判据在 scripts/check_builtin_com_sigs.ps1。为什么要这道:
#   内建表只在「这台机器没有 scrrun 类型库」时生效。签名差一档（Boolean 写成 Long）
#   不会让任何静态检查红，只会让无库的机器发出另一发调用（ComCallBool ⇄ ComCallInt），
#   运行期表现为 VarType/CStr 与有库时不同。所以除了数成员，还要拿一份探针
#   在「默认」与 C3_TEST_NO_SCRRUN_TLB=1 两种编译下逐字节对 emit。
function Test-BuiltinComSigs {
    $script:total++
    Write-Host -NoNewline "  [STATIC] builtin_com_sigs ... "
    $psExe = "powershell"
    $ps7 = Get-Command pwsh -ErrorAction SilentlyContinue
    if ($ps7) { $psExe = $ps7.Source }
    $out = & $psExe -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_builtin_com_sigs.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -Last 14 | ForEach-Object { Write-Host "  $_" }
    }
}
# === 静态对表: ByVal String 副本的释放闭环 (账 #610 第343刀) ===
# 判据在 scripts/check_byval_str_copy.ps1。为什么要这道:
#   副本释放是**运行期**行为 (堆), 形状门 (只哈希 --emit-c 的 stdout) 看不见;
#   而「出口释放带不带判等」「两轮发还是单轮发」「Function 侧有没有误 free」
#   这几格形状门一个字都不管 ⇒ 必须有静态哨兵逐字钉住。
#   ⚠ Function 侧零回归这一格**必须按过程作用域**判 (切函数体) —— 同一份产物里
#   Sub 侧必然有那枚副本变量, 整文件 grep 判会恒红。
# 解释器口径同 Test-DiStubCensus: 优先 pwsh, 没有就退回 Windows PowerShell, 不许自废。
function Test-ByValStrCopy {
    $script:total++
    Write-Host -NoNewline "  [STATIC] byval_str_copy ... "
    $psExe = "powershell"
    $ps7 = Get-Command pwsh -ErrorAction SilentlyContinue
    if ($ps7) { $psExe = $ps7.Source }
    $out = & $psExe -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_byval_str_copy.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -Last 14 | ForEach-Object { Write-Host "  $_" }
    }
}
# === 静态对表: VT_ARRAY|VT_VARIANT 入站档 (账 #610 第344刀) ===
# 判据在 scripts/check_var_arr_inbound.ps1。为什么要这道:
#   形状门只哈希 --emit-c 的 stdout => **RTL 内部**改了什么它一个字都不管;
#   这一刀改的正是 RTL 内部 (逐枚深拷贝那一支) => 没有静态哨兵就只剩真 COM 客户端
#   在场时才有证人。哨兵是兜底: 有人把逐枚那一支删掉/改回 memcpy => 立刻红。
# 解释器口径同 Test-DiStubCensus: 优先 pwsh, 没有就退回 Windows PowerShell, 不许自废。
function Test-VarArrInbound {
    $script:total++
    Write-Host -NoNewline "  [STATIC] var_arr_inbound ... "
    $psExe = "powershell"
    $ps7 = Get-Command pwsh -ErrorAction SilentlyContinue
    if ($ps7) { $psExe = $ps7.Source }
    $out = & $psExe -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_var_arr_inbound.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -Last 14 | ForEach-Object { Write-Host "  $_" }
    }
}
# === 静态对表: MouseEnter/MouseLeave 数组档派发与定义侧同源 (账 #610 第345刀) ===
# 判据在 scripts/check_mouse_enter_index.ps1。为什么要这道:
#   形状门只哈希 --emit-c 的 stdout => 看得见"发码变了", 看不见"定义与派发是否自洽"。
#   本刀修的正是自洽性 (定义 int16_t* INDEX vs 派发 int16_t 值) => 只有逐字钉住派发形态才抓得到。
# 解释器口径同 Test-DiStubCensus: 优先 pwsh, 没有就退回 Windows PowerShell, 不许自废。
function Test-MouseEnterIndex {
    $script:total++
    Write-Host -NoNewline "  [STATIC] mouse_enter_index ... "
    $psExe = "powershell"
    $ps7 = Get-Command pwsh -ErrorAction SilentlyContinue
    if ($ps7) { $psExe = $ps7.Source }
    $out = & $psExe -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_mouse_enter_index.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -Last 14 | ForEach-Object { Write-Host "  $_" }
    }
}
# === 静态对表: .vbp 夹具 census (每个夹具都必须入册) ===
# 判据与基线都在 scripts/check_vbp_fixture_census.ps1 + scripts/vbp_fixtures_unregistered.txt。
# 由来 (2026-10-06, 与上面那条 di_stubs_census 是同一件事的两面):
#   dbgdlg 的 `vb6_di_PageSetupDlgA` 缺桩是**真红**, 可它在门禁里连"红"都算不上 —— 因为
#   dbgdlg 这个夹具压根不在任何清单里, 门禁从不编它。"编不过的东西在门禁里等于不存在"。
#   补 dbgdlg 只修了这一枚; 这道哨兵把"入册"本身变成判据, 才堵得住这一类。
# 解释器口径同 Test-DiStubCensus: 优先 pwsh, 没有就退回 Windows PowerShell, 不许自废。
function Test-VbpFixtureCensus {
    $script:total++
    Write-Host -NoNewline "  [STATIC] vbp_fixture_census ... "
    $psExe = "powershell"
    $ps7 = Get-Command pwsh -ErrorAction SilentlyContinue
    if ($ps7) { $psExe = $ps7.Source }
    $out = & $psExe -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_vbp_fixture_census.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -Last 20 | ForEach-Object { Write-Host "  $_" }
    }
}

# === 冒烟测试 (编译+链接+运行) ===
function Test-Compile {
    param([string]$Name, [string]$Source)
    $script:total++
    Write-Host -NoNewline "  [COMPILE] $Name ... "
    
    $result = & $C3 $Source --output-dir $OutDir @IncArg 2>&1
    $exitCode = $LASTEXITCODE
    
    if ($exitCode -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        if ($Verbose) { Write-Host ($result | Out-String) }
    }
}

# === 负控编译: 必须报指定诊断, 且不得产出 exe ===
# 用于「真 VB6 也拒绝」的夹具 (如 Implements 少写成员): 判据是编译器**拒**,
# 不是夹具能编过。三条同时成立才算绿: exit != 0 / 输出含 needle / 无 exe。
function Test-CompileFails {
    param([string]$Name, [string]$Source, [string]$Needle)
    $script:total++
    Write-Host -NoNewline "  [COMPILE-FAIL] $Name ... "
    $negOut = Join-Path $OutDir ("neg_" + $Name)
    $result = & $C3 $Source --output-dir $negOut @IncArg 2>&1
    $exitCode = $LASTEXITCODE
    $text = ($result | Out-String)
    $hit = $text.IndexOf($Needle, [StringComparison]::OrdinalIgnoreCase) -ge 0
    $exe = Get-ChildItem $negOut -Filter *.exe -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($exitCode -ne 0 -and $hit -and -not $exe) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        if ($Verbose) {
            Write-Host ("exit=$exitCode needle=$hit exe=" + [bool]$exe)
            Write-Host $text
        }
    }
}

# 判据匹配器 —— 进程内路径的单一出口, 按**字面**子串比 (忽略大小写, 与 -like 原本的
# 大小写行为一致, 只去掉通配语义)。
# 旧代码在 4 个点各自写 -like 通配匹配, 而 [ ] * ? 在 needle 里会被当成通配符:
# 输出本来带方括号的读数 (例如 Join(Array("a","b"), "|") 打出的 [a|b]) 永远匹配不上,
# 因为 [ab] 被解释成"取一个字符的字符集"。上一批 Fix 161b-decl-out 撞上同一件事后
# 改的是夹具 (另打一行无括号标记) 并留了一条警告注释 —— 那是让测试迁就工具,
# 下一个带方括号的读数还会再红一次。这里把语义钉死: needle 是字面子串。
# ⚠ 本函数**不能**在 -Parallel 的 runspace 里调用 (runspace 看不到脚本函数, 表现为
#   每条 needle 都判不中 => 整批 output mismatch)。那一段的比较必须内联, 见
#   Invoke-BasParallel 里的内联判定。
# 注: 脚本里另有一批 .Contains 比较点, 语义与本函数一致 (同为字面), 不动。
function Test-NeedleHit {
    param($Lines, [string]$Needle)
    foreach ($l in @($Lines)) {
        if ($null -eq $l) { continue }
        if (([string]$l).IndexOf($Needle, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
    }
    return $false
}

# === 编译测试 (能生成 exe 但没有 Main, 仅验证编译通过) ===
# 返回 @{ Ok; ExitCode; Output; Detail } 供调用方判定编译/运行结果
#
# 输出日志说明: 不同终端编码下, 输出内容可能略有差异,
# 使用方法: 参考 codes\smoke.bas 中带主入口的示例
#   start ".\build\C3.exe" 由调用方传入, 这里统一封装运行逻辑
#   启动并等待, 捕获标准输出/错误, 汇总为 @{ Ok; ExitCode; Output; Detail }
#   方案 A: .NET Process + Diagnostic (ReadToEndAsync, 不阻塞)
#   方案 B: Start-Process -RedirectStandardOutput (简单但不支持实时读取)
# 若启用了 VCVARSALL, 会自动按它配置编译环境, 生成的目标写于 "output\" 目录
# === 逐例跑步预算：这一问只有这一处答案 (新账 §B140) ============================================
# 「这一枚用例该给几秒」以前只有全局那一个数 (`-RunTimeoutSec = 60`)，而 GUI 里**真弹模态框**的那几枚
# 天生吃墙钟余量：`tests/ctrldlg` 本机空载 2.8s，8 枚忙等压 4 vCPU 时读到 13.8 / 31.4 / 34.5s（台账 §B133 量的），
# 同一份产物在 CI 上能被负载推过 60s ⇒ 红的是余量，不是判据。两次现场同一形状（门 #484 与门 #491 的
# `Tests (vbp #1)`）：那片工件里 `DlApp.out` 停在 `DL10`、而 `DlApp.err` **不存在** —— 超时那一支只在
# stderr 非空才写 .err，所以「只有 .out 且半截」就是被杀现场（崩溃那支两枚都写）。
# 三条规矩都是读数逼出来的，别改：
#   ① 只给**具名**的夹具加数，全局那个数不许动 —— 把 60 抬大等于把所有真挂死的用例一起放出去；
#   ② 不许为了让它过而减判据（`DL11..DL14` 四条读数一条不能少，少了就等于把真模态那一格判没了）；
#   ③ 键 = **产物的名**（两条路都取源文件基名：`DlApp`、`rs_gbk_crlf`）—— 同一个夹具在两条路上
#      必须问到同一个数；写了却不存在的键会**静默按全局**走 = "只接了一半"，所以哨兵逐枚问「这键认得吗」。
$RunBudgetSec = @{
    'DlApp' = 150    # tests/ctrldlg/DlApp.vbp —— ctrldlg / ctrldlg_probe 两片 × x64/x86 都吃这一个数
}

function Get-RunBudgetSec {
    param([string]$Name)
    if ($Name -and $RunBudgetSec.ContainsKey($Name)) { return [int]$RunBudgetSec[$Name] }
    return [int]$RunTimeoutSec
}

# === 晚绑定出口的「非 IDispatch 接收者」= 0 (账 #305 第二百六十二刀 丙) ================
# 七个晚绑定出口 (ComCall / ComCallByDispid / ComGetProp / ComGetPropArg /
# ComSetProp / ComSetPropArg / ComSetRef) 现在都带一道护栏: 接收者既不是真 IDispatch、
# 也不是宿主伪对象 (字体 / Extender / 宿主对象: HWND / 控件集合 / Collection / UC 实例)
# 时, 往 stderr 打一行 [C3_LATEBIND_MISS #n] 并计数。**行为不变** (仍按原路返回 NULL /
# 空), 变的只是「静默」→「响亮」—— 这一族以前漏了没人知道漏在哪一枚。
# 判据: 每枚夹具跑完, stderr 里那几行必须**恰好**等于期望条数; 期望默认 0。
# 那张表只装**故意**留的负控 (接收者是 Nothing 的那一枚), 键 = 产物名 (§B140 规矩③),
# 值 = 精确条数 (不是开关: 多一条少一条都红 —— 「负控必须恰好响一次」本身就是判据)。
$LateBindMissAllow = @{
    'B446' = 1        # tests/b446_latebind —— 负控: Nothing 接收者必须恰好响一次
    # 下面那一行（B190）是**已知缺口**的精确条数 (不是「可以随便漏」的白名单) ——
    # 每一行都要写清是哪个缺口、哪几处、为什么这一刀不修。
    # 条数一变就红 ⇒ 逼着人回来改数字并说明 (门 #40495973903 四条红的归因)。
    # 第一百一十八刀 (§B217): B190 8 -> 0（条目删掉 = 期望恰 0）。
    # 旧读数 8 = 4 处缺口 × 2 行（DispView + ComGetProp）：`As Object` 形参收工程类实例时
    # 发的是裸 `vb6_cls_B190A*`，vb6_ComIsDispatchable 判否 ⇒ kind=notdispatchable。
    # 本刀把「可装箱」与「可对外创建」拆成两条判据（Symbol::isLateBindClass），
    # 缺省 Instancing 的类也占一行 desc（progId 空 ⇒ 不注册），装箱腿这才敢包。
    # 本机 x86 实测：8 -> 0；同一产物 12 个探针值全部落成
    # P3/P4 A1、P9/P10 A-label、P6 Nothing、P7/P8/P11/P12 B190A/B190B。
    # 同族 9 个夹具（b168..b173/b183/b184/b190_memberarray）本机也全绿、miss=0。
    # 第一百一十六刀 (§11.98): Proyecto1 23 -> 0 / czFormDemo 3 -> 0（条目删掉 = 期望恰 0）。
    # 两条旧读数的原形（都是宿主 Font 臂恒交 Empty，接收者 NULL）：
    #   Proyecto1 23 条 = site=ComGetProp  name="Size"  disp=0  —— Charts2020/ClsResizer.cls:107
    #                    `CallByName(oCtrl, "Font", VbGet).Size`
    #   czFormDemo 3 条 = site=ComSetProp name="Name"/"Size"/"Bold" disp=0 —— txtEmbed.Font
    # 本机 x86 同一产物、同样跑 8~10 秒实测：旧编译 23 / 3，新编译 0 / 0。
    # 旧的 67 -> 23（第一百一十四刀）也跟着这轮出完：45 x Collection.Add 已在 §11.96 真落地。
    # 当天 CI 实测读数 (Charts2020.err): miss=23 且 name 分组只有 "Size" 一项, 一个 Add 也没有。
    # GUISample 本机验收 (-Category guisample, 不入 CI 判据) 实测基线。
    # 旧值 3: ① CommandBars.EnableGroups ② 全局 Workspace.Flags ③ CommandBars.RefreshColors。
    # 2026-11-04 TabWorkspace 那条接通后 (ShowTabWorkspace 返回真对象, 不再是 Nothing),
    # ①/② 两处**不再落空** —— frmMain.frm:363-364 拿到的是真 TabWorkspace,
    # 只剩 ③ frmDocument.Form_Activate 里的 RefreshColors (form 自身方法经 Object 调用,
    # 与 B190/czFormDemo 同根); 条数 3 -> 1 是缺口缩小, 不是放宽判据。
    'guisample' = 1
}

function Get-LateBindMissExpected {
    param([string]$Name)
    if ($Name -and $LateBindMissAllow.ContainsKey($Name)) { return [int]$LateBindMissAllow[$Name] }
    return 0
}

# 读数只认**标记前缀** (行尾那几列有机器地址, 按内容匹配太脆)。
function Get-LateBindMissCount {
    param([string]$StderrFile)
    if (-not $StderrFile -or -not (Test-Path $StderrFile)) { return 0 }
    $n = 0
    foreach ($l in @(Get-Content $StderrFile -ErrorAction SilentlyContinue)) {
        if ([string]$l -match '\[C3_LATEBIND_MISS #') { $n++ }
    }
    return $n
}

# 返回 $null = 过; 否则返回一句诊断 (调用方把它并进 Detail)。
function Get-LateBindMissDetail {
    param([string]$Name, [string]$StderrFile)
    $got = Get-LateBindMissCount -StderrFile $StderrFile
    $exp = Get-LateBindMissExpected -Name $Name
    if ($got -eq $exp) { return $null }
    return ("latebind-miss: {0} 期望 {1} 条, 实到 {2} 条 (stderr: {3})" -f $Name, $exp, $got, (Split-Path -Leaf $StderrFile))
}

function Invoke-TestExe {
    param(
        [string]$ExePath,
        [string]$WorkDir,
        [string]$Name,
        [hashtable]$EnvVars = @{},  # 显式注入子进程环境 (不依赖宿主进程级变量)
        [string]$LogName = ''       # 现场文件的名字 = **用例名** (不给就退回产物名)
    )

    # 日志统一写入 output 目录: 使用 Open ... For Output 追加写入同一日志文件
    # (scores.txt / test_output.txt / *.dat 等), 不同进程写入不同实时文件
    # 账 #305 §B157: 现场文件名与预算键是**两个身份** —— 预算按产物名问 (§B140 规矩③, 那张表
    # 的键就是产物名), 现场按用例名落盘。改前两者合成一个 $Name(=产物名): 四枚 ctrldlg 用例共用
    # 产物名 DlApp ⇒ 同一 job 里后跑的把先跑的 .out 盖掉, 门红了看不出究竟是哪一枚的现场。
    $logBase = $Name
    if ($LogName) { $logBase = $LogName }
    $stdoutFile = Join-Path $WorkDir "$logBase.out"
    $stderrFile = Join-Path $WorkDir "$logBase.err"
    # #44: 逐条判存在再删, 不依赖 Remove-Item 对"路径不存在"的宽容度。
    # 实证: 某些宿主(带 safe-delete 钩子的沙箱)把 Remove-Item 换成 fail-closed 版本,
    # 目标不存在时抛**终止**异常 —— 客户进程因此一次都没跑, 表现为"零输出、
    # 全部 needle 缺失", 且 detail 里看不出任何异常痕迹(最难查的一种红)。
    foreach ($stale in @($stdoutFile, $stderrFile)) {
        if (Test-Path $stale) { Remove-Item $stale -ErrorAction SilentlyContinue }
    }

    # 唯一出口：这一枚的墙钟预算（表里没有就回落全局那个数，见上面那张具名预算表的三条规矩）
    $budgetSec = Get-RunBudgetSec $Name
    $errors = @()

    # --- 方案 A: .NET Process + 重定向 (实时读取, 推荐) ---
    try {
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $ExePath
        $psi.WorkingDirectory = $WorkDir
        $psi.UseShellExecute = $false
        $psi.CreateNoWindow = $false
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError = $true
        # P20-44: 显式注入子进程环境块 (RTL 的 GetEnvironmentVariableW 读的就是它)。
        # 比只改宿主进程级变量可靠: 子进程的环境块在这里被直接写定。
        foreach ($ek in $EnvVars.Keys) { $psi.EnvironmentVariables[$ek] = [string]$EnvVars[$ek] }

        $proc = [System.Diagnostics.Process]::Start($psi)
        $soTask = $proc.StandardOutput.ReadToEndAsync()
        $seTask = $proc.StandardError.ReadToEndAsync()
        if (-not $proc.WaitForExit($budgetSec * 1000)) {
            # 两步读数: 杀之前只能量 CPU/存活/窗口 (管道还开着, 读不到输出); 杀掉、管道关闭
            # 之后才拿得到"被杀前已经写出的那部分输出"。缺了后半步就只剩 last='' —— 看不出
            # 卡在哪一步 (是 Form_Load 就没起来, 还是 Timer 没触发, 还是 Unload 没落地)。
            $diag = Get-RunTimeoutDiag -Proc $proc
            try { $proc.Kill() } catch { }
            $proc.WaitForExit()
            $partial = Read-KilledProcOutput -OutTask $soTask -ErrTask $seTask
            # 落盘: CI 的 "Upload test logs" 收的就是这两个文件, 下次超时能直接翻到现场。
            if ($partial.Out) { [System.IO.File]::WriteAllText($stdoutFile, [string]$partial.Out, [System.Text.Encoding]::Default) }
            if ($partial.Err) { [System.IO.File]::WriteAllText($stderrFile, [string]$partial.Err, [System.Text.Encoding]::Default) }
            $tail = " last='$($partial.Last)' lines=$($partial.Lines)"
            return @{
                Ok       = $false
                ExitCode = $null
                Output   = @()
                Detail   = "run timeout: ${budgetSec}s$diag$tail"
            }
        }
        $stdout = $soTask.Result
        $stderr = $seTask.Result

        # 输出可能包含 ANSI/UTF-8 混合编码, 按标准输出逐行读取以降低乱码 (当前按 ANSI 处理)
        [System.IO.File]::WriteAllText($stdoutFile, [string]$stdout, [System.Text.Encoding]::Default)
        [System.IO.File]::WriteAllText($stderrFile, [string]$stderr, [System.Text.Encoding]::Default)

        # 晚绑定护栏 (账 #305 第二百六十二刀 丙): 非 IDispatch 接收者进晚绑定出口 = 0。
        # 读 stderr 现场 (stdout 只有程序输出, 标记打在 stderr ⇒ 必须读那一半)。
        $lbDetail = Get-LateBindMissDetail -Name $Name -StderrFile $stderrFile
        if ($lbDetail) {
            return @{
                Ok       = $false
                ExitCode = $proc.ExitCode
                Output   = (Get-Content $stdoutFile -ErrorAction SilentlyContinue)
                Detail   = "dotnet; " + $lbDetail
            }
        }

        return @{
            Ok       = $true
            ExitCode = $proc.ExitCode
            Output   = (Get-Content $stdoutFile -ErrorAction SilentlyContinue)
            Detail   = "dotnet"
        }
    } catch {
        $errors += ("[dotnet] " + $_.Exception.Message)
    }

    # --- 方案 B: Start-Process -RedirectStandard* (简单, 但编码不可控) ---
    try {
        $proc = Start-Process -FilePath $ExePath -NoNewWindow -Wait -PassThru `
            -WorkingDirectory $WorkDir `
            -RedirectStandardOutput $stdoutFile `
            -RedirectStandardError $stderrFile `
            -ErrorAction Stop
        $lbDetail = Get-LateBindMissDetail -Name $Name -StderrFile $stderrFile
        if ($lbDetail) {
            return @{
                Ok       = $false
                ExitCode = $proc.ExitCode
                Output   = (Get-Content $stdoutFile -ErrorAction SilentlyContinue)
                Detail   = "start-process; " + $lbDetail
            }
        }
        return @{
            Ok       = $true
            ExitCode = $proc.ExitCode
            Output   = (Get-Content $stdoutFile -ErrorAction SilentlyContinue)
            Detail   = "start-process"
        }
    } catch {
        $errors += ("[start-process] " + $_.Exception.Message)
    }

    return @{
        Ok       = $false
        ExitCode = $null
        Output   = @()
        Detail   = ($errors -join " | ")
    }
}

# 账 #166: 产物名只有**一个权威** —— `.vbp` 里的 `ExeName32`。驱动落盘用的就是它
# (`src/driver/driver_compile.cpp:88`：优先 `ExeName32` 的 stem，缺键才回落到 vbp 文件名)，
# 而这里以前默认取**文件名** —— 两个权威管同一个名字。不一致时的症状很有欺骗性：本地手动跑
# (跑的是那个不一致的名字) 退出码与读数全对，只有门禁两条架构一起 `FAIL (no exe)`
# (门 #218 的 tabwalk 就是这么红的)。VB6 对这个键可写 "Foo" 也可写 "Foo.exe"，两种都折成 stem。
# `-ExeName` 降级成**显式覆盖**（只剩 BalloonTooltips 一处用它，因为那个工程的名字确实不同）。
function Resolve-VbpExeBase {
    param([string]$VbpFile, [string]$ExeName = "")
    if ($ExeName) { return [IO.Path]::GetFileNameWithoutExtension($ExeName) }
    $stem = [IO.Path]::GetFileNameWithoutExtension($VbpFile)
    if (Test-Path $VbpFile) {
        foreach ($ln in (Get-Content $VbpFile)) {
            if ($ln -match '^\s*ExeName32\s*=\s*(.+?)\s*$') {
                $v = $Matches[1].Trim().Trim('"').Trim()
                if ($v) { $stem = [IO.Path]::GetFileNameWithoutExtension($v) }
                break
            }
        }
    }
    return $stem
}

# ---------------------------------------------------------------------------
# M2 (2026-11-02): GUI 用例数据驱动 + 三条固定断言
#   ① 窗口起了: WindowWaitMs 内出现主窗口, 且进程结束前**至少采样到过它一次**。
#                PASS/FAIL 只由三要素组成: 采样命中过窗口 + 检查点齐全 + 退出码 0。
#                GuiSampleMs(20ms) 的采样次数 / 可观测跨度只作读数进日志, 不参与判定 ——
#                窗口寿命由被测程序自己决定 (ctrlsstab 是 tmrCheck.Interval=100 那一拍才
#                Unload), 拿"次数"或"毫秒门槛"去量寿命都会贴边。HoldWindowMs 只表示
#                关窗前的驻留时间 (给初始化/绘制留余量), 同样不参与判定。
#   ② 检查点  : Needles 全中, 且 (可选) WindowTitle 命中 —— 两种来源至少要有一种
#   ③ 退出码  : Mode=self/close 必须 0; Mode=auto 里若进程由 CloseMainWindow 收尾也必须是 0;
#              只有"窗口拒绝关闭、只能 Kill"这一档拿不到退出码, 结果里记 killed=true (报告里单列)
# 每条都留下 compile.log / <Name>.out / <Name>.err / <Name>.result.json, 便于回归定位。
#
# 免注册 COM: 被测 OCX/DLL 由 harness 复制到 exe 旁, 走 C3 RTL 已有的
# LoadLibrary+DllGetClassObject 直加载路径 (不依赖 regsvr32)。mt.exe 存在与否只作读数记录;
# 本轮不注入 SxS manifest —— 拿不到 OCX 的 assemblyIdentity 就注入, 反而会把原本能起窗的
# 用例改成 SxS 加载失败。组件缺失 / 位数不符 / 加载失败一律 SKIP 并写明缺什么, 绝不降级成 PASS。
function Get-PeMachine {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return "" }
    $fs = $null
    try {
        $fs = [System.IO.File]::OpenRead($Path)
        if ($fs.Length -lt 0x40) { return "" }
        $br = New-Object System.IO.BinaryReader($fs)
        $fs.Position = 0x3C
        $peOff = $br.ReadInt32()
        if ($peOff -le 0 -or ($peOff + 6) -gt $fs.Length) { return "" }
        $fs.Position = $peOff + 4
        $machine = $br.ReadUInt16()
        return ("0x{0:X4}" -f $machine)
    } catch {
        return ""
    } finally {
        if ($fs) { $fs.Dispose() }
    }
}

function Get-MtExe {
    # 只认能在本机跑的 mt.exe。Windows SDK 里同一目录树带 arm64/arm/x86/x64 多份,
    # Get-ChildItem -Recurse 会先摸到 arm64 那份 (x64 Windows 上根本起不来) ——
    # 实测本机首个命中就是 bin\10.0.19041.0\arm64\mt.exe。按 PE machine 过滤成 x64。
    $c = Get-Command mt.exe -ErrorAction SilentlyContinue
    if ($c -and (Get-PeMachine $c.Source) -eq "0x8664") { return $c.Source }
    $roots = @()
    if (${env:ProgramFiles(x86)}) { $roots += (Join-Path ${env:ProgramFiles(x86)} "Windows Kits\10\bin") }
    if ($env:ProgramFiles) { $roots += (Join-Path $env:ProgramFiles "Windows Kits\10\bin") }
    $roots += "D:\Windows Kits\10\bin"
    foreach ($r in $roots) {
        if (-not (Test-Path -LiteralPath $r)) { continue }
        $f = Get-ChildItem -LiteralPath $r -Recurse -Filter mt.exe -ErrorAction SilentlyContinue |
            Where-Object { (Get-PeMachine $_.FullName) -eq "0x8664" } | Select-Object -First 1
        if ($f) { return $f.FullName }
    }
    return ""
}

# 主窗口的子窗口数: 没有 stdout/标题契约的 GUI 用例 (NewTab 的无边框窗体) 用它当
# "控件真的建出来了" 的检查点。GetWindow(GW_CHILD) 拿首个子窗, GW_HWNDNEXT 走兄弟链。
function Get-ChildWindowCount {
    param([IntPtr]$Hwnd)
    if ($Hwnd -eq [IntPtr]::Zero) { return 0 }
    if (-not ("C3GuiWin32" -as [type])) {
        Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public class C3GuiWin32 {
    [DllImport("user32.dll")] public static extern IntPtr GetWindow(IntPtr hWnd, int uCmd);
}
"@
    }
    $n = 0
    $child = [C3GuiWin32]::GetWindow($Hwnd, 5)   # GW_CHILD
    while ($child -ne [IntPtr]::Zero -and $n -lt 4096) {
        $n++
        $child = [C3GuiWin32]::GetWindow($child, 2)   # GW_HWNDNEXT
    }
    return $n
}

function Write-GuiResult {
    param([string]$Dir, [string]$Name, [string]$Status, [hashtable]$Data)
    $obj = [ordered]@{ case = $Name; status = $Status }
    foreach ($k in $Data.Keys) { $obj[$k] = $Data[$k] }
    try {
        [System.IO.File]::WriteAllText((Join-Path $Dir ($Name + ".result.json")),
            (($obj | ConvertTo-Json -Depth 4) + "`r`n"), (New-Object System.Text.UTF8Encoding($true)))
    } catch { }
}

# ---------------------------------------------------------------------------
# GUI 用例表: 新增用例 = 加一行, 不改 runner 主体。
# CtrlSSTab 的 TS0..TS36 是样板: 它的检查点全部来自 stdout (Debug.Print)。
# 其余工程没有 stdout 契约, 检查点用窗口标题 (Caption) 作为**可观测输出**。
# ---------------------------------------------------------------------------
$guiTsNeedles = @(
    "TS1-TABS=3", "TS2-TAB=1", "TS3-ORIENT=0", "TS4-STYLE=0", "TS5-PERROW=3",
    "TS6-WRAP=False", "TS7-SET0=0", "TS8-SET2=2", "TS9-OOR=2", "TS10-ORIENT=1",
    "TS11-STYLE=1", "TS12-PERROW=4", "TS13-WRAP=True", "TS14-TABS5=5",
    "TS15-TABAFTERGROW=2", "TS16-TABS2=2", "TS17-TABAFTERSHRINK=1",
    "TS18-CAP0=常规", "TS19-CAP0B=改过", "TS20-VIS1=-1", "TS21-VIS1B=0",
    "TS22-P0LEFT=240", "TS23-P1LEFT=240", "TS24-P2LEFT=240",
    "TS31-TIP0=tip0", "TS32-TIP2=tip2", "TS33-TIP1=",
    "TS25-TABVIS=True", "TS26-AT0-P0VIS=True P1VIS=False P2VIS=False",
    "TS27-AT1-P0VIS=False P1VIS=True P2VIS=False", "TS28-AT2-P0VIS=False P1VIS=False P2VIS=True",
    "TS29-SETTAB2=2", "TS29B-SETTAB0=0", "TS34=True/Boolean/11",
    "TS35-ARM-TAB=1/0", "TS36-ARM-FRAME=0/1",
    "CTRLSSTAB-DONE", "CTRLSSTAB-VISDONE", "CTRLSSTAB-CLICKDONE"
)
$script:GuiCases = @(
    @{ Name = "VbQRCodegen";      Vbp = "$Tests\VbQRCodegen-master\test\Project1.vbp"; Mode = "close";
       WindowTitle = "Form1"; HoldWindowMs = 1000 },
    # BalloonTooltips 家族 (2026-11-06): 工具提示的**颜色/字体**判据落在 PixelAssert。
    # Arch=x86 与参考 VB6 产物同宽 (32 位 PE), 夹具只按这一档编。
    @{ Name = "BalloonTooltips";  Vbp = "$Tests\BalloonTooltips\prjBalloonTooltips.vbp"; ExeName = "BalloonTooltips";
       Arch = "x86"; Mode = "close"; WindowTitle = "Balloon Tooltips"; HoldWindowMs = 1000;
       ShardGroup = "balloon"; PixelAssert = @("guisample\balloontips_px.ps1") },
    @{ Name = "Charts2020";       Vbp = "$Tests\Charts 2020\Proyecto1.vbp"; Arch = "x86"; Mode = "auto";
       AutoExitSec = 3; HoldWindowMs = 1000; WindowTitle = "Form2"; DumpMinColors = 40 },
    @{ Name = "czUI";             Vbp = "$Tests\czUI-main\czFormDemo.vbp"; Arch = "x86"; Mode = "auto";
       AutoExitSec = 3; HoldWindowMs = 1000; WindowTitle = "czForm Demo" },
    @{ Name = "FlexGridX86";      Vbp = "$Tests\VBFlexGridDemo\VBFlexGridDemo.vbp"; Arch = "x86"; Mode = "auto";
       AutoExitSec = 3; HoldWindowMs = 1000; WindowTitle = "VBFlexGrid Demo" },
    # NewTab 是无边框窗体: 主窗口标题实测为空 (Caption 不进顶层窗), 因此检查点改用
    # 「主窗口真的有子窗」—— 控件建不出来时 GW_CHILD 恒为 0。
    @{ Name = "NewTab";           Vbp = "$Tests\NewTab-test\Test.vbp"; Arch = "x86"; Mode = "auto";
       AutoExitSec = 3; HoldWindowMs = 1000; MinChildWindows = 1;
       RequiresFiles = @("NewTab01.ocx") },
    @{ Name = "ExtShow";          Vbp = "$Tests\ext_show_test\test_ext_show.vbp"; Mode = "auto";
       AutoExitSec = 3; HoldWindowMs = 1000; WindowTitle = "ExtShow" },
    # 自退用例: 窗口起来后 tmrCheck 一拍 (100ms) 印完 TS25..TS36 就退。判据是"采样命中过窗口
    # + 39 条检查点全中 + 退出码 0" —— 检查点必须等 100ms 的 tick 才印得出, 它们本身就是
    # "窗口活过并转过消息循环"的证据; 不要再用采样次数/存活时长当寿命判据 (会贴边)。
    @{ Name = "ctrlsstab";        Vbp = "$Tests\ctrlsstab\CtrlSSTab.vbp"; Mode = "self";
       WindowTitle = "CtrlSSTab"; Needles = $guiTsNeedles },
    # TeeChart Pro v5 官方示例 (厂商源码已复制进 tests\TeeChartChartDisplay, 不依赖本机安装路径)。
    # C30-10 第十九刀：TeeChart.TChart 已是内置控件，**不再加载 TeeChart5.ocx** ——
    # 以前靠 RequiresFiles 把“CI 缺商业 OCX”做成 SKIP（本地有 OCX 才跑），现在两边都真跑。
    # Arch 仍钉 x86：不是 OCX 要 32 位，而是这条判据的参照读数（514x539 / 498x500 / 401x257）
    # 录自 x86 真 VB6 产物，位宽不符说明没按夹具约定编译。
    @{ Name = "TeeChartChartDisplay"; Vbp = "$Tests\TeeChartChartDisplay\DisplayProject.vbp";
       Arch = "x86"; Mode = "close"; WindowTitle = "Chart appearance"; HoldWindowMs = 2000;
       MinChildWindows = 8;
       PixelAssert = @("guisample\teechart_display_px.ps1") },
    # C30-10 内置版的像素判据：夹具客户区与真 VB6 参照同几何（401x257），
    # 比对同一组结构读数（标题中心 / 图例框 / 上前轴线行），读数见 tc_px.ps1 头部。
    # 内置实现没有 32 位约束，x64 也照跑。
    @{ Name = "ctrlteechart_px"; Vbp = "$Tests\ctrlteechart\TcPxApp.vbp"; Mode = "close";
       WindowTitle = "TChart px"; HoldWindowMs = 2000; MinChildWindows = 1;
       PixelAssert = @("ctrlteechart\tc_px.ps1") },
    # C30-10 第二十刀：勾选框那批属性以前只存不画，勾了一个个都没反应。
    # 夹具把渐变（红→蓝）/ 外框关 / 四壁关 / 2D 一次设成非默认值，判据量：
    # (2,2) 红、(2,254) 蓝、绘图区右侧不再是墙灰。读数见 tc_fx_px.ps1 头部。
    @{ Name = "ctrlteechart_fx_px"; Vbp = "$Tests\ctrlteechart\TcFxApp.vbp"; Mode = "close";
       WindowTitle = "TChart fx"; HoldWindowMs = 2000; MinChildWindows = 1;
       PixelAssert = @("ctrlteechart\tc_fx_fx.ps1") },
    # 同一批：背板 Brush=vbGreen 必须真刷绿，LeftWall.Visible=False 必须整面消失
    # （3D 下左壁那道斜带不能还在）。读数见 tc_fx_px.ps1 头部。
    @{ Name = "ctrlteechart_fxwalls_px"; Vbp = "$Tests\ctrlteechart\TcFx2App.vbp"; Mode = "close";
       WindowTitle = "TChart walls"; HoldWindowMs = 2000; MinChildWindows = 1;
       PixelAssert = @("ctrlteechart\tc_fx_walls.ps1") },
    # C30-10 饼图掰开判据：四等份扇区、只掰第 0 块 18px ⇒ 它的可见半径 ≈ r+18，
    # 其余三块 ≈ r（读数见 tc_pie_px.ps1 头部）。这同时挡住了“GDI Pie 扫反方向”那个坑：
    # 扫反时最后一块颜色会吃掉大半个圆，第 0 块的可见半径会畸变成 270° 补集。
    @{ Name = "ctrlteechart_pie_px"; Vbp = "$Tests\ctrlteechart\TcPieApp.vbp"; Mode = "close";
       WindowTitle = "TChart pie"; HoldWindowMs = 2000; MinChildWindows = 1;
       PixelAssert = @("ctrlteechart\tc_pie_px.ps1") },
    # C30-10 3D 判据：View3D 打开后柱形要真按深度画 —— 侧面右缘比正面右缘多 12px、
    # 顶面上缘比柱顶高 12px（深度常量当尺子）。读数见 tc_3d_px.ps1 头部。
    @{ Name = "ctrlteechart_3d_px"; Vbp = "$Tests\ctrlteechart\Tc3dApp.vbp"; Mode = "close";
       WindowTitle = "TChart 3d"; HoldWindowMs = 2000; MinChildWindows = 1;
       PixelAssert = @("ctrlteechart\tc_3d_px.ps1") },
    # C30-10 透视判据：View3D+Perspective 时三根柱子的侧面色带宽成梯度（左厚右薄），
    # 平行投影下三根一样宽 —— 只看一根柱子分不出“透视没做”和“深度常量改了”。
    @{ Name = "ctrlteechart_persp_px"; Vbp = "$Tests\ctrlteechart\TcPerspApp.vbp"; Mode = "close";
       WindowTitle = "TChart persp"; HoldWindowMs = 2000; MinChildWindows = 1;
       PixelAssert = @("ctrlteechart\tc_persp_px.ps1") },
    # C30-10 四壁判据：3D 下应当出现左壁 + 背板（墙色灰 192）。判据量墙的包络，
    # 不量像素总数：最左=plot.left、最右=plot.right+12、最上=plot.top-12。
    @{ Name = "ctrlteechart_wall_px"; Vbp = "$Tests\ctrlteechart\TcWallApp.vbp"; Mode = "close";
       WindowTitle = "TChart walls"; HoldWindowMs = 2000; MinChildWindows = 1;
       PixelAssert = @("ctrlteechart\tc_wall_px.ps1") },
    # C30-10 面积 3D 带判据：3D 下整块面积向后上平移 12px 再画一遍（暗色）堆成“带”。
    # 量两闸的相对位置（上缘差、顶行起点差）而不是面积，只中一条就说明画歪了。
    @{ Name = "ctrlteechart_area3d_px"; Vbp = "$Tests\ctrlteechart\TcArea3dApp.vbp"; Mode = "close";
       WindowTitle = "TChart area3d"; HoldWindowMs = 2000; MinChildWindows = 1;
       PixelAssert = @("ctrlteechart\tc_area3d_px.ps1") },
    # C30-10 点系列 3D 判据：每个点先画暗色偏移圆（+4,-4）再压正面圆，成一枚扁墩。
    # 点径只有 3px，所以厚度按点径定（4px），不跟柱形的 12px。
    @{ Name = "ctrlteechart_point3d_px"; Vbp = "$Tests\ctrlteechart\TcPoint3dApp.vbp"; Mode = "close";
       WindowTitle = "TChart point3d"; HoldWindowMs = 2000; MinChildWindows = 1;
       PixelAssert = @("ctrlteechart\tc_point3d_px.ps1") },
    # C30-10 导出判据：Form_Load 里真存 JPEG + 真拷剪贴板。判据回头看两样东西——
    # 文件要能解码且柱色还在，剪贴板要有 CF_BITMAP 且尺寸/像素对得上。
    @{ Name = "ctrlteechart_export_px"; Vbp = "$Tests\ctrlteechart\TcExportApp.vbp"; Mode = "close";
       WindowTitle = "TChart export"; HoldWindowMs = 2000; MinChildWindows = 1;
       PixelAssert = @("ctrlteechart\tc_export_px.ps1") },
    # C30-10 横向柱 + As* 切面判据：AddSeries 2 以前落到 default 成了折线（不报错、但图是错的）。
    # 判据量横柱的包络 + x=40 竖扫出的窄带数/厚度，顺带核对切面读回值。
    @{ Name = "ctrlteechart_hbar_px"; Vbp = "$Tests\ctrlteechart\TcHbarApp.vbp"; Mode = "close";
       WindowTitle = "TChart hbar"; HoldWindowMs = 2000; MinChildWindows = 1;
       PixelAssert = @("ctrlteechart\tc_hbar_px.ps1") },
    # C30-10 三种新图表类型 + 不支持类型的报错口径（同一个探针，-Mode 分派）：
    #   gantt：三条横带、包络 28..302；bubble：最大圆直径 24±6；
    #   donut：圆心 = Panel 底色（有洞）、半径 70 处有环；badtype：Err.Number=5、Count=0。
    @{ Name = "ctrlteechart_gantt_px"; Vbp = "$Tests\ctrlteechart\TcGanttApp.vbp"; Mode = "close";
       WindowTitle = "TChart gantt"; HoldWindowMs = 2000; MinChildWindows = 1;
       PixelAssert = @("ctrlteechart\tc_gantt_px.ps1") },
    @{ Name = "ctrlteechart_bubble_px"; Vbp = "$Tests\ctrlteechart\TcBubbleApp.vbp"; Mode = "close";
       WindowTitle = "TChart bubble"; HoldWindowMs = 2000; MinChildWindows = 1;
       PixelAssert = @("ctrlteechart\tc_bubble_px.ps1") },
    @{ Name = "ctrlteechart_donut_px"; Vbp = "$Tests\ctrlteechart\TcDonutApp.vbp"; Mode = "close";
       WindowTitle = "TChart donut"; HoldWindowMs = 2000; MinChildWindows = 1;
       PixelAssert = @("ctrlteechart\tc_donut_px.ps1") },
    @{ Name = "ctrlteechart_badtype"; Vbp = "$Tests\ctrlteechart\TcBadTypeApp.vbp"; Mode = "close";
       WindowTitle = "TChart badtype"; HoldWindowMs = 2000; MinChildWindows = 1;
       PixelAssert = @("ctrlteechart\tc_badtype_px.ps1") },
    # VB6 用户控件工程 (ucSegmentedControl.ctl 900 行, 5 个窗体实例 + 属性页)。
    # 参考产物是真 VB6 编出的 SegmentedControl.exe: 窗口 766x558 / 客户区 751x520,
    # 12 个可见 UC 实例的 rect 全等于 Form1.frm 的设计期 twips/15。UC 在真 VB6 里是
    # windowless (无独立 HWND), C3 用 VB6_UserControlHost 承载 ⇒ 子窗个数不同属实现差异,
    # 断言只看"宿主 rect 是否等于设计期布局"与像素读数 (见 segmented_px.ps1 头部对照表)。
    # .ctl 时代码走 GDI+ 自绘 + 设计期 .frx 二进制属性 (image_N 图标) 回灌, 无外部 OCX。
    @{ Name = "ucSegmentedControl"; Vbp = "$Tests\ucSegmentedControl\SegmentedControl.vbp";
       Arch = "x86"; Mode = "close"; WindowTitle = "Form1"; HoldWindowMs = 2000;
       MinChildWindows = 13;
       PixelAssert = @("guisample\segmented_px.ps1") }
)

# 子进程 stdout/stderr 的编码 = 它实际写出的那条代码页。
# 依据 RTL 的写出路径 (src\rtl\core\vb6rtl\vb6rtl_conv.c: vb6_ConWriteHandle):
#   ① 不是在控制台上写 ⇒ cp = GetConsoleOutputCP(), 取不到 (0) 才退回 GetACP();
#   ② 这条 cp 装不下该串 (WideCharToMultiByte 报 usedDefault) ⇒ 整串退回 UTF-8。
# 于是采集端照抄同一条规则:
#   · cp = ACP。子进程是 CreateNoWindow + 重定向起的, **没有控制台**, 实测 (本机控制台
#     CP=65001 时子进程仍写 GBK "常规" = B3 A3 B9 E6) ⇒ GetConsoleOutputCP() 恒 0, 走 ACP;
#   · 用这条 CP 试写 "常规": 能原样往返 ⇒ 子进程发的就是这条 CP 的字节; 写不出 (1252/437)
#     ⇒ 子进程已按 ② 退回 UTF-8, 采集端也用 UTF-8。
# 旧版钉死 936: 本机 ACP=936 恰好对, 而 CI runner 的 ACP 装不下中文 ⇒ 子进程发 UTF-8,
# 采集端按 GBK 解 ⇒ TS18/TS19 的 "常规/改过" 恒被读成 "甯歌/鏀硅繃"(artifact 里就是这个)。
# 也不能钉 65001: ACP=936 的机器(如本机)发的 GBK 会被解成 U+FFFD。必须跟着机器算。
function Get-C3ChildEncoding {
    if (-not ('C3Util.Acp' -as [type])) {
        Add-Type -Namespace C3Util -Name Acp -MemberDefinition `
            '[DllImport("kernel32.dll")] public static extern uint GetACP(); [DllImport("kernel32.dll")] public static extern uint GetConsoleOutputCP();' -ErrorAction SilentlyContinue
    }
    $cp = [int][C3Util.Acp]::GetACP()
    $enc = [System.Text.Encoding]::GetEncoding($cp)
    # 往返探针 = RTL ② 分支的等价判定 (装不下时 .NET 给 '?' , 也就往返不回来)
    $probe = [string]$enc.GetString($enc.GetBytes("常规"))
    if ($probe -ne "常规") { return [System.Text.Encoding]::UTF8 }
    return $enc
}
$script:C3ChildOutEnc = Get-C3ChildEncoding

# --- 窗口判据的采样口径 ---
# 为什么不再断言"窗口出现后存活 >= 某个值"或"连续 N 次可见":
#   ① 旧版 ctrlsstab 取 MinWindowMs=100ms, 实测首轮 98ms 就红、重跑 438ms 绿 —— 两毫秒之差
#      量到的是调度抖动, 不是正确性;
#   ② 改成"连续 3 次可见"同样贴边: ctrlsstab 的窗口寿命由 tmrCheck.Interval=100 决定
#      (tick 里跑完 TS25..TS36 就 Unload Me, 实测约 100ms), 而 CI runner 上 20ms 的
#      Start-Sleep 会被并行负载拉长, 100ms 窗口里塞不下 3 次 (GA 实测只拿到 2 次)。
# 所以采样只承担"观测到过窗口"这一件事, 次数/跨度是读数; "窗口确实活过并转过消息循环"
# 由检查点自己证明 —— ctrlsstab 的 40 条检查点必须等 100ms 的 timer tick 才印得出来。
# 真需要"窗要活够久"的用例, 在用例条目里显式声明 (HoldWindowMs 的驻留), 默认不加时长门槛。
$script:GuiSampleMs = 20

# 采样一次并累加状态。判定必须用 Refresh 之后的主窗口句柄 (刷新前是缓存值);
# 进程已退出时句柄归零, 于是连续计数归零, 但 MaxConsec/首末时刻保留下来供读数。
function Update-WinSample {
    param($Proc, $Sw, $State)
    try { $Proc.Refresh() } catch { }
    $vis = $false
    try { $vis = (-not $Proc.HasExited) -and ($Proc.MainWindowHandle -ne [IntPtr]::Zero) } catch { }
    if ($vis) {
        $State.Consec++
        if ($State.Consec -gt $State.MaxConsec) { $State.MaxConsec = $State.Consec }
        if ($State.FirstMs -lt 0) { $State.FirstMs = $Sw.ElapsedMilliseconds }
        $State.LastMs = $Sw.ElapsedMilliseconds
        # 账 (TeeChart 夹具): 主窗句柄一出现就可见, 但 Caption 可能还没落地 ——
        # TeeChart 走 OLE 就地激活 (LoadLibrary + PersistStream.Load + DoVerb),
        # 首次采样 (20ms) 时窗体是可看见的空标题, 标题几百毫秒后才由 CreateControls/
        # SetWindowText 写上。原来只在"首次可见"那一刻读一次, 于是恒读到 ''。
        # 这里改成**采样期间持续记第一个非空标题**, 判据本身不变 (仍要求标题对上)。
        if (-not $State.Title) {
            try { $t = [string]$Proc.MainWindowTitle; if ($t) { $State.Title = $t } } catch { }
        }
    } else {
        $State.Consec = 0
    }
    return $vis
}

function Test-GuiVbpCase {
    param([hashtable]$Case)
    $name = [string]$Case.Name
    # 账 #305 工具刀 (2026-11-25, 不占刀号): -SkipGui 时整族交回 (连格数也不计) ——
    # 它们跑在 CI 的 gui 那只非阻塞 job 里 (-Category gui)。
    if ($SkipGui) { return }
    $group = ""
    if ($Case.ContainsKey("ShardGroup")) { $group = [string]$Case.ShardGroup }
    # vbp 分片: 本片不跑这例 —— 闸门必须在任何副作用之前 (建目录/起进程)。
    if (-not (Enter-VbpShard -Group $group)) { return }
    $script:total++
    Write-Host -NoNewline "  [GUI] $name ... "

    $guiOut = Join-Path $OutDir $name
    New-Item -ItemType Directory -Path $guiOut -Force | Out-Null
    $vbp = [string]$Case.Vbp
    $arch = ""
    if ($Case.ContainsKey("Arch")) { $arch = [string]$Case.Arch }
    $exeName = ""
    if ($Case.ContainsKey("ExeName")) { $exeName = [string]$Case.ExeName }

    if ($arch) {
        $compileResult = & $C3 $vbp --arch $arch --output-dir $guiOut @IncArg 2>&1
    } else {
        $compileResult = & $C3 $vbp --output-dir $guiOut @IncArg 2>&1
    }
    $rc = $LASTEXITCODE
    $compileLog = Join-Path $guiOut "compile.log"
    try {
        $ctext = (@($compileResult | ForEach-Object { [string]$_ }) -join "`r`n")
        [System.IO.File]::WriteAllText($compileLog, $ctext, (New-Object System.Text.UTF8Encoding($true)))
    } catch { }
    if ($rc -ne 0) {
        $script:fail++
        Write-GuiResult -Dir $guiOut -Name $name -Status "FAIL" -Data @{ exitCode = $rc; detail = "compile rc=$rc"; compileLog = $compileLog }
        Write-Host "FAIL (compile)" -ForegroundColor Red
        if ($Verbose) { Write-Host ([string]$compileResult | Out-String) }
        return
    }

    # 自动把工程目录下的原生依赖 (OCX/DLL/TLB) 复制到 exe 所在目录 (与产物同目录),
    # 以支持免注册便携部署: 第三方 OCX 控件无需本机注册即可 LoadLibrary 加载
    $srcDir = Split-Path $vbp -Parent
    if (Test-Path -LiteralPath $srcDir) {
        Get-ChildItem $srcDir -File | Where-Object { $_.Extension -match '\.(ocx|dll|tlb)$' } | ForEach-Object {
            Copy-Item -Force $_.FullName $guiOut | Out-Null
        }
    }
    # 工程数据文件: TabWorkspace 接通后启动链会真的创建 frmDocument, 它按 App.Path 读
    # SampleFrm.txt / StartPageSample.xaml —— 没带过去就是 VB 错误 53 (File not found),
    # 窗口还没起就退 (实测 exit=53)。
    if ($Case.ContainsKey("DataFiles")) {
        foreach ($df in @($Case.DataFiles)) {
            $dp = Join-Path $srcDir ([string]$df)
            if (Test-Path -LiteralPath $dp) { Copy-Item -Force $dp $guiOut | Out-Null }
        }
    }

    # 免注册预检: 组件文件缺失 / 位数不符 -> SKIP 并写明缺什么 (不跑、不算 PASS)
    $requires = @()
    if ($Case.ContainsKey("RequiresFiles")) { $requires = @($Case.RequiresFiles) }
    $missingReq = @()
    foreach ($rf in $requires) {
        $p = Join-Path $srcDir ([string]$rf)
        if (-not (Test-Path -LiteralPath $p)) { $missingReq += ([string]$rf + " (文件缺失)"); continue }
        $expect = ""
        if ($arch -eq "x86") { $expect = "0x014C" } elseif ($arch -eq "x64") { $expect = "0x8664" }
        $m = Get-PeMachine $p
        if ($expect -and $m -and $m -ne $expect) { $missingReq += ([string]$rf + " (位数不匹配: " + $m + " != " + $expect + ")") }
    }
    if ($missingReq.Count -gt 0) {
        $reason = "组件不可用: " + ($missingReq -join " / ")
        $script:skip++
        Write-GuiResult -Dir $guiOut -Name $name -Status "SKIP" -Data @{ detail = $reason; requiresFiles = ($requires -join ","); arch = $arch }
        Write-Host ("SKIP (" + $reason + ")") -ForegroundColor Yellow
        return
    }

    # 账 #166: 名字走单一权威 `Resolve-VbpExeBase`（读 .vbp 的 ExeName32），不再各算各的。
    $exeBase = Resolve-VbpExeBase -VbpFile $vbp -ExeName $exeName
    $exe = Join-Path $guiOut ($exeBase + ".exe")
    if (-not (Test-Path -LiteralPath $exe)) {
        $script:fail++
        Write-GuiResult -Dir $guiOut -Name $name -Status "FAIL" -Data @{ detail = "no exe: $exe"; compileLog = $compileLog }
        Write-Host "FAIL (no exe: $exe)" -ForegroundColor Red
        return
    }
    if ($arch -eq "x86" -and (Get-PeMachine $exe) -ne "0x014C") {
        $msg = "产物位数不是 x86: " + (Get-PeMachine $exe)
        $script:fail++
        Write-GuiResult -Dir $guiOut -Name $name -Status "FAIL" -Data @{ detail = $msg }
        Write-Host ("FAIL (" + $msg + ")") -ForegroundColor Red
        return
    }

    $windowWaitMs = 10000
    if ($Case.ContainsKey("WindowWaitMs")) { $windowWaitMs = [int]$Case.WindowWaitMs }
    # 驻留时间 (关窗/自退前的观察窗口), 只影响"什么时候关", 不参与判据。
    $holdWindowMs = 1000
    if ($Case.ContainsKey("HoldWindowMs")) { $holdWindowMs = [int]$Case.HoldWindowMs }
    $minChildWindows = 0
    if ($Case.ContainsKey("MinChildWindows")) { $minChildWindows = [int]$Case.MinChildWindows }
    $mode = "close"
    if ($Case.ContainsKey("Mode")) { $mode = [string]$Case.Mode }
    $autoExitSec = 0
    if ($Case.ContainsKey("AutoExitSec")) { $autoExitSec = [int]$Case.AutoExitSec }
    $titleWant = ""
    if ($Case.ContainsKey("WindowTitle")) { $titleWant = [string]$Case.WindowTitle }
    $needles = @()
    if ($Case.ContainsKey("Needles")) { $needles = @($Case.Needles) }
    if (-not $titleWant -and $needles.Count -eq 0 -and $minChildWindows -le 0) {
        $script:fail++
        Write-GuiResult -Dir $guiOut -Name $name -Status "FAIL" -Data @{ detail = "用例没有检查点来源 (Needles/WindowTitle/MinChildWindows 都空)" }
        Write-Host "FAIL (no checkpoint source)" -ForegroundColor Red
        return
    }
    $dumpDir = ""
    if ($Case.ContainsKey("DumpMinColors") -and [int]$Case.DumpMinColors -gt 0) {
        $dumpDir = Join-Path $guiOut "ucdump"
        New-Item -ItemType Directory -Force -Path $dumpDir | Out-Null
        $env:C3_UC_DUMPDIR = $dumpDir
    }

    $guiErr = Join-Path $guiOut ($name + ".err")
    $guiOutFile = Join-Path $guiOut ($name + ".out")
    $proc = $null
    $seen = $false
    $winMs = 0
    $winTitle = ""
    $killed = $false
    $exitCode = $null
    $aliveMs = 0
    $obsSpanMs = 0
    $maxConsec = 0
    # 采样状态: Consec=当前连续可见次数, MaxConsec=历史最大, FirstMs/LastMs=可见段的首末时刻。
    $samp = @{ Consec = 0; MaxConsec = 0; FirstMs = -1; LastMs = 0; Title = "" }
    $issues = @()
    $miss = @()
    $hit = 0
    $cpText = "0/0"
    $childCount = 0
    try {
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $exe
        $psi.WorkingDirectory = $guiOut
        $psi.UseShellExecute = $false
        $psi.CreateNoWindow = $true
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError = $true
        # C3 的 Debug.Print / RTL 把宽串按 **ACP** 转窄字节写 stdout：本机 ACP=936 交 GBK
        # ("常规" = B3 A3 B9 E6)，CI runner ACP=65001 交 UTF-8 (E7 8E B7 E6 ...)。
        # 采集端必须与子进程同用 ACP —— 旧版钉死 936，在 ACP=65001 的 runner 上把 UTF-8
        # 字节按 GBK 解，于是 TS18/TS19 的 "常规/改过" 恒被读成 "甯歌/鏀硅繃"。
        $psi.StandardOutputEncoding = $script:C3ChildOutEnc
        $psi.StandardErrorEncoding = $script:C3ChildOutEnc
        $proc = [System.Diagnostics.Process]::Start($psi)
        $so = $proc.StandardOutput.ReadToEndAsync()
        $se = $proc.StandardError.ReadToEndAsync()
        $sw = [Diagnostics.Stopwatch]::StartNew()

        # ① 等主窗口出现 (20ms 采样; 首次可见后继续在下面的等待循环里采样)
        while ($sw.ElapsedMilliseconds -lt $windowWaitMs) {
            $vis = Update-WinSample -Proc $proc -Sw $sw -State $samp
            if ($vis -and -not $seen) {
                $seen = $true
                $winMs = $sw.ElapsedMilliseconds
                try { $winTitle = [string]$proc.MainWindowTitle } catch { }
                try { $childCount = Get-ChildWindowCount $proc.MainWindowHandle } catch { }
            }
            if ($seen -or $proc.HasExited) { break }
            Start-Sleep -Milliseconds $script:GuiSampleMs
        }
        if (-not $seen -and -not $proc.HasExited) {
            try { $proc.Kill() } catch { }
            $killed = $true
            $proc.WaitForExit(5000) | Out-Null
        }

        if ($seen) {
            if ($mode -eq "self") {
                while (-not $proc.HasExited -and $sw.ElapsedMilliseconds -lt ($RunTimeoutSec * 1000)) {
                    Start-Sleep -Milliseconds $script:GuiSampleMs
                    $null = Update-WinSample -Proc $proc -Sw $sw -State $samp
                }
                if (-not $proc.HasExited) {
                    try { $proc.Kill() } catch { }
                    $killed = $true
                    $proc.WaitForExit(5000) | Out-Null
                }
            } elseif ($mode -eq "auto") {
                $until = [Math]::Max(($autoExitSec * 1000), ($winMs + $holdWindowMs))
                while (-not $proc.HasExited -and $sw.ElapsedMilliseconds -lt $until) {
                    Start-Sleep -Milliseconds $script:GuiSampleMs
                    $null = Update-WinSample -Proc $proc -Sw $sw -State $samp
                }
                # 收尾: 先请求关闭 (能拿到 0 退出码), 关不掉才 Kill
                if (-not $proc.HasExited) {
                    $proc.Refresh()
                    try { $childCount = [Math]::Max($childCount, (Get-ChildWindowCount $proc.MainWindowHandle)) } catch { }
                    try { [void]$proc.CloseMainWindow() } catch { }
                }
                $closeSw = [Diagnostics.Stopwatch]::StartNew()
                while (-not $proc.HasExited -and $closeSw.ElapsedMilliseconds -lt 3000) {
                    Start-Sleep -Milliseconds 50
                    $proc.Refresh()
                }
                if (-not $proc.HasExited) {
                    try { $proc.Kill() } catch { }
                    $killed = $true
                    $proc.WaitForExit(5000) | Out-Null
                }
            } else {
                # close: 先驻留 HoldWindowMs (给初始化/绘制留余量), 再走正常关闭
                while (-not $proc.HasExited -and (($sw.ElapsedMilliseconds - $winMs) -lt $holdWindowMs)) {
                    Start-Sleep -Milliseconds $script:GuiSampleMs
                    $null = Update-WinSample -Proc $proc -Sw $sw -State $samp
                }
                if (-not $proc.HasExited) {
                    $proc.Refresh()
                    try { $childCount = [Math]::Max($childCount, (Get-ChildWindowCount $proc.MainWindowHandle)) } catch { }
                    if (-not $proc.CloseMainWindow()) { $issues += "Main window refused close" }
                }
                $closeSw = [Diagnostics.Stopwatch]::StartNew()
                while (-not $proc.HasExited -and $closeSw.ElapsedMilliseconds -lt 5000) {
                    Start-Sleep -Milliseconds 50
                    $proc.Refresh()
                }
                if (-not $proc.HasExited) {
                    try { $proc.Kill() } catch { }
                    $killed = $true
                    $proc.WaitForExit(5000) | Out-Null
                }
            }
        }

        # 进程退出后 pipes 才关闭, 这时读得到完整输出
        $out = ""
        $err = ""
        try { if ($so.Wait(3000)) { $out = [string]$so.Result } } catch { }
        try { if ($se.Wait(3000)) { $err = [string]$se.Result } } catch { }
        try { [System.IO.File]::WriteAllText($guiOutFile, $out, (New-Object System.Text.UTF8Encoding($false))) } catch { }
        try { [System.IO.File]::WriteAllText($guiErr, $err, (New-Object System.Text.UTF8Encoding($false))) } catch { }
        $proc.Refresh()
        if ($proc.HasExited) { try { $exitCode = $proc.ExitCode } catch { } }
        if ($seen) {
            $aliveMs = $sw.ElapsedMilliseconds - $winMs
            $maxConsec = [int]$samp.MaxConsec
            if ($samp.FirstMs -ge 0 -and $samp.LastMs -ge $samp.FirstMs) {
                $obsSpanMs = [int]($samp.LastMs - $samp.FirstMs)
            }
        }

        # ② 检查点
        $allText = $out + "`r`n" + $err
        # 首次可见时读到空标题的用例 (见 Update-WinSample 的注释): 用采样期间补记的第一个非空标题。
        if (-not $winTitle -and $samp.Title) { $winTitle = [string]$samp.Title }
        foreach ($n in $needles) {
            if ($allText.IndexOf([string]$n, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $hit++ } else { $miss += [string]$n }
        }
        $titleHit = $false
        if ($titleWant -and $seen) {
            if ($winTitle.IndexOf($titleWant, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $titleHit = $true }
        }
        $cpTotal = $needles.Count
        if ($titleWant) { $cpTotal++ }
        if ($minChildWindows -gt 0) { $cpTotal++ }
        $cpHit = $hit
        if ($titleHit) { $cpHit++ }
        if ($minChildWindows -gt 0) {
            if ($seen -and $childCount -ge $minChildWindows) {
                $cpHit++
            } else {
                $issues += ("子窗口数 " + $childCount + " < MinChildWindows=" + $minChildWindows + " (控件未建出)")
            }
        }
        $cpText = "$cpHit/$cpTotal"
        if ($miss.Count -gt 0) { $issues += ("检查点缺失 " + $miss.Count + "/" + $needles.Count + ": " + ($miss -join ", ")) }
        if ($titleWant -and $seen -and -not $titleHit) { $issues += ("窗口标题 '" + $winTitle + "' 不含 '" + $titleWant + "'") }

        # ① 窗口起来过: 采样命中过窗口即可。判据只有三要素 —— 命中过 + 检查点齐全 + 退出码 0。
        # samples/obsSpan 只是读数, 不参与判定 (理由见文件上方"窗口判据的采样口径")。
        if (-not $seen) {
            $tail = (@((([string]$err) -split "`r?`n") | Where-Object { $_ }) | Select-Object -Last 6) -join " | "
            $loadPat = 'DllGetClassObject|LoadLibrary|C3_COM|C3_HOST_MEMBER|class not registered|0x80040154|0xC0000135|0xC0000142|SideBySide|SxS|manifest'
            # 账 (TeeChart 夹具): 「资产可用却 SKIP」必须判红。RequiresFiles 全在 (+位数对) 时,
            # 组件加载失败就是真缺口, 不许走下面这条"缺资产"兜底 SKIP; 用例条目显式声明
            # FailIfAssetPresentAndLoadFails 才收紧 (默认行为不变, 老用例零影响)。
            $strictAsset = $false
            if ($Case.ContainsKey("FailIfAssetPresentAndLoadFails")) { $strictAsset = [bool]$Case.FailIfAssetPresentAndLoadFails }
            $assetsPresent = ($requires.Count -gt 0 -and $missingReq.Count -eq 0)
            if (($err -match $loadPat) -and -not ($strictAsset -and $assetsPresent)) {
                $script:skip++
                Write-GuiResult -Dir $guiOut -Name $name -Status "SKIP" -Data @{
                    detail = "组件加载失败: $tail"; exitCode = $exitCode; killed = $killed
                    requiresFiles = ($requires -join ","); arch = $arch
                }
                Write-Host ("SKIP (组件加载失败: " + $tail + ")") -ForegroundColor Yellow
                return
            }
            if ($exitCode -ne $null -and -not $killed) {
                $issues += ("窗口未出现就退出 (exit=$exitCode): " + $tail)
            } else {
                $issues += ("窗口在 ${windowWaitMs}ms 内未出现 (超时后已 Kill)")
            }
        }

        # 账 #175: 每控件的绘制缓冲真画了东西 (>=MinColors)
        if ($dumpDir -and $seen) {
            try { Assert-UcDumpPainted -Dir $dumpDir -MinColors ([int]$Case.DumpMinColors) }
            catch { $issues += $_.Exception.Message }
        }

        # 晚绑定护栏 (账 #305 第二百六十二刀 丙): 跑完数一遍 stderr 里的漏, 期望 0
        $lbDetail = Get-LateBindMissDetail -Name $exeBase -StderrFile $guiErr
        if ($lbDetail) { $issues += $lbDetail }

        # ③ 退出码: 只有"关不掉被 Kill"这一档拿不到
        if (-not $killed -and $exitCode -ne 0 -and $exitCode -ne $null) {
            $issues += ("退出码 $exitCode (期望 0)")
        }

        # ④ 可选像素夹具 (本机验收): "图标周围像素 = 树底色", 不许纯黑方底。
        # 判据落在 tests\guisample\tree_icons_px.ps1 (CopyFromScreen 真桌面捕获;
        # 取不到桌面时它自己输出 SKIP, 这里如实记为 SKIP 而不是 PASS/FAIL)。
        $pxStatus = ""
        $pxDetail = ""
        if ($seen -and $Case.ContainsKey("PixelAssert")) {
            $pxDir = Join-Path $guiOut "pixels"
            # 支持多个夹具 (字符串或数组): 每个夹具自己起一枚产物实例。汇总口径
            # FAIL > SKIP > PASS (任一件红即红; 全过才算过; 有 SKIP 无 FAIL 记 SKIP)。
            $pxAll = @()
            # 像素夹具自己起一枚产物实例; 本用例那枚还活着时两个实例抢同一个单实例主窗,
            # 后起的那枚不给可见主窗 ⇒ 夹具如实 SKIP (实测 2026-11-04: 同一产物手动单跑
            # 是 PASS icons=9, 而套件里跑成 SKIP 主窗未找到)。先收掉本用例进程再跑夹具。
            if ($proc -and -not $proc.HasExited) {
                try { $proc.Kill(); $proc.WaitForExit(5000) | Out-Null } catch { }
                Start-Sleep -Milliseconds 300
            }
            foreach ($pxRel in @($Case.PixelAssert)) {
                $pxScript = Join-Path $Tests ([string]$pxRel)
                $pxTag = [System.IO.Path]::GetFileName([string]$pxRel)
                $pxText = ""
                $pxRc = 1
                try {
                    $pxText = (& powershell -NoProfile -ExecutionPolicy Bypass -File $pxScript -Exe $exe -OutDir $pxDir -Sec 10 2>&1 | Out-String).Trim()
                    $pxRc = $LASTEXITCODE
                } catch {
                    $pxText = "夹具异常: " + $_.Exception.Message
                    $pxRc = 1
                }
                if ($pxRc -eq 0) {
                    $pxAll += ("PASS " + $pxTag + ": " + $pxText)
                    Write-Host ("    pixels: " + $pxText) -ForegroundColor DarkGray
                } elseif ($pxRc -eq 2) {
                    $pxAll += ("SKIP " + $pxTag + ": " + $pxText)
                    Write-Host ("    pixels: " + $pxText) -ForegroundColor Yellow
                } else {
                    $pxAll += ("FAIL " + $pxTag + ": " + $pxText)
                    $issues += ("像素判据 [" + $pxTag + "]: " + $pxText)
                }
            }
            if ($pxAll | Where-Object { $_ -like "FAIL*" }) { $pxStatus = "FAIL" }
            elseif ($pxAll | Where-Object { $_ -like "SKIP*" }) { $pxStatus = "SKIP" }
            else { $pxStatus = "PASS" }
            $pxDetail = ($pxAll -join " | ")
        }

        $data = @{
            mode = $mode; arch = $arch; exitCode = $exitCode; killed = $killed
            windowSeen = $seen; windowTitle = $winTitle; windowMs = $winMs; aliveMs = $aliveMs
            maxConsec = $maxConsec; obsSpanMs = $obsSpanMs
            childWindows = $childCount; checkpoints = $cpText; missing = ($miss -join ", "); requiresFiles = ($requires -join ",")
            compileLog = $compileLog; mtExe = $script:GuiMtExe
            pixelCheck = $pxStatus; pixelDetail = $pxDetail
        }
        if ($issues.Count -gt 0) {
            $data.detail = ($issues -join "; ")
            $script:fail++
            Write-GuiResult -Dir $guiOut -Name $name -Status "FAIL" -Data $data
            Write-Host ("FAIL (" + ($issues -join "; ") + ")") -ForegroundColor Red
            if ($Verbose) {
                Write-Host ("    compile.log=" + $compileLog) -ForegroundColor DarkGray
                Write-Host ("    out/err=" + $guiOutFile + " | " + $guiErr) -ForegroundColor DarkGray
            }
        } else {
            $codeText = if ($killed) { "killed after ${autoExitSec}s" } else { "code=0" }
            $childText = if ($minChildWindows -gt 0) { " children=$childCount" } else { "" }
            Write-GuiResult -Dir $guiOut -Name $name -Status "PASS" -Data $data
            $script:pass++
            Write-Host ("PASS (window=${winMs}ms samples=${maxConsec} span=${obsSpanMs}ms checkpoints=$cpText$childText $codeText)") -ForegroundColor Green
        }
    } catch {
        $script:fail++
        try { Write-GuiResult -Dir $guiOut -Name $name -Status "FAIL" -Data @{ detail = $_.Exception.Message; mode = $mode; arch = $arch } } catch { }
        Write-Host ("FAIL (" + $_.Exception.Message + ")") -ForegroundColor Red
        if ($Verbose) { Write-Host ($_.ScriptStackTrace) -ForegroundColor DarkGray }
    } finally {
        if ($dumpDir) { Remove-Item Env:\C3_UC_DUMPDIR -ErrorAction SilentlyContinue }
        if ($proc -and -not $proc.HasExited) { try { $proc.Kill(); $proc.WaitForExit(5000) | Out-Null } catch { } }
    }
}

function Invoke-GuiVbpTable {
    $script:GuiMtExe = Get-MtExe
    if ($script:GuiMtExe) {
        Write-Host ("  regfree: mt.exe=" + $script:GuiMtExe + " (本轮不注入 SxS manifest)") -ForegroundColor DarkGray
    } else {
        Write-Host "  regfree: mt.exe 未找到 -> 用 C3 直加载 (LoadLibrary+DllGetClassObject), 不注入 manifest" -ForegroundColor DarkGray
    }
    foreach ($c in $script:GuiCases) { Test-GuiVbpCase -Case $c }
}

# 账 #175: 读 C3_UC_DUMPDIR 落下的每控件绘制缓冲, 数**不同颜色**个数。
# 为什么用这个读数: 图体空白在「窗口出来了」「退出码 0」两条判据下都是绿的 —— 只有
# 缓冲本身能说话。BASE (改前) 实测个位数, NEW 实测 >=63, 阈值取 40 留两侧余量。
function Assert-UcDumpPainted {
    param([string]$Dir, [int]$MinColors, [int]$MinFiles = 3)
    $files = @(Get-ChildItem $Dir -Filter *.bmp -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike 'FORM_*' })
    if ($files.Count -lt $MinFiles) { throw "ucdump: only $($files.Count) bmp (< $MinFiles) in $Dir" }
    foreach ($f in $files) {
        $b = [IO.File]::ReadAllBytes($f.FullName)
        if ($b.Length -lt 54) { throw ("ucdump: " + $f.Name + " too short") }
        $off = [BitConverter]::ToInt32($b, 10)
        $w = [BitConverter]::ToInt32($b, 18)
        $h = [BitConverter]::ToInt32($b, 22)
        $bpp = [BitConverter]::ToInt16($b, 28)
        $bytes = $bpp / 8
        $stride = ((($w * $bpp) + 31) / 32) * 4
        $set = @{}
        for ($y = 0; $y -lt $h; $y += 2) {
            $row = $off + $y * $stride
            for ($x = 0; $x -lt $w; $x += 2) {
                $k = $row + $x * $bytes
                if ($k + 2 -lt $b.Length) { $set[[int]$b[$k] * 65536 + [int]$b[$k+1] * 256 + [int]$b[$k+2]] = 1 }
            }
        }
        if ($set.Count -lt $MinColors) {
            throw ("ucdump blank: " + $f.Name + " " + $w + "x" + $h + " distinct=" + $set.Count + " (< " + $MinColors + ")")
        }
    }
}

function Test-UcScaleUnitsCensus {
    $script:total++
    Write-Host -NoNewline "  [STATIC] uc_scale_units_census ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_uc_scale_units.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -Last 14 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #305 第303刀: 窗体默认图标 (VB6 默认 = RT_GROUP_ICON 1 / RT_ICON 30001..30003)。
# 产物里一枚图标资源都没有时, 标题栏画的是 shell 兜底图; 而只注入资源不设窗口图标, 标题栏
# 还是兜底图 —— 两半缺一不可。形状细节见 scripts/check_form_icon.ps1 头注释。
function Test-FormIconCensus {
    $script:total++
    Write-Host -NoNewline "  [STATIC] form_icon_census ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_form_icon.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -Last 14 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #305 第329+331刀 (账 #608/#609): Print # / Write # 的两问各收成一位主人 ——
# 「这枚实参是不是 BSTR」(第329刀：闸门原先抄两份且只问局部那张表 ⇒ 模块级 String 落进兜底，
# 文件里只剩一枚指针数) 与「该以什么形状交给出口」(第331刀：非 BSTR 那半原先自留一条 int32 兜底，
# 一次塌三档，现与窗体面 Print 同走 wrapToBSTR)。形状细节见 scripts/check_fileout_bstr_gate.ps1 头注释。
function Test-FileOutBstrGateCensus {
    $script:total++
    Write-Host -NoNewline "  [STATIC] fileout_bstr_gate ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_fileout_bstr_gate.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -Last 14 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #159: 宿主伪成员只有一张表 (名字 / 类型 / 可否裸写 / 赋值拆数值)。哨兵逐行把
# 表与 src/rtl/core/vb6rtl/vb6rtl_userctl.h 的 extern 声明对照, 并禁止那五份旧清单
# 回潮 (成员名字面量再出现在消费点 = 抄了第二份)。
function Test-HostPseudoTableCensus {
    $script:total++
    Write-Host -NoNewline "  [STATIC] host_pseudo_table_census ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_host_pseudo_table.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -Last 14 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #184: AddressOf 交出去的必须是桩地址。口径收在 CCodeGen::addressOfTargetCName 一处,
# 这条哨兵拦"又加一个把 (void*) 直接拼 cProcName 的取址出口" —— 那种写法 x64 毫无症状,
# 只有 x86 运行期才炸, 所以必须静态钉住 (负控: 同一份脚本在 HEAD~1 的树上四条规则全红)。
# 账 #185: 子类化分层的槽位哨兵 (一个属性名 = 一层, 谁都不许跟谁抢)。
# 这一类缺陷的症状是「装了但没装」—— 编得过、发码对、事件一次也不响, 只有运行期看得见,
# 所以静态钉住。同一份脚本在 HEAD 的树上 S1~S4 一起红 (实测 6 行)。
# 账 #188: 浮点字面量的形状只有一个出口 (src/common/float_literal.hpp)。
# 手拼 "f" 后缀这件事在 x86/x64 都不会有运行期症状 —— 它是**编不过**, 而带小数点的设计值 (8.25)
# 恰好躲过, 所以必须静态钉。同一份脚本在 HEAD 的树上 R1~R3 全红 (R1 当场点出那 6 个手拼点)。
# 账 #305 第313刀 (§B239): 无后缀进制字面量的档位与值只有一个主人 (radixTierOf + makeRadixToken)。
# 这一族的病**没有编译症状** —— &HBF32 折成 +48946 在 C 里只是个合法正数, 要等用户点下 Command2
# 才由 vb6_ChkInt 抛运行期错误 6 打死进程, 所以必须静态钉 (R1~R5 逐条对应一个假改动, 见脚本头)。
function Test-RadixTierSites {
    $script:total++
    Write-Host -NoNewline "  [STATIC] radix_tier_sites ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_radix_tier_sites.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-IntSuffixSites {
    $script:total++
    Write-Host -NoNewline "  [STATIC] int_suffix_sites ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_int_suffix_sites.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
# 账 #305 第320刀（账 #592）：App.Title 与 MsgBox 默认题头的唯一一格（RTL 那一枚 setter/getter/borrow）。
# 这一族的病三面：读折成 EXE 名、写发成 `vb6_App_EXEName() = ...`（cl C2106 整棵工程编不过）、
# MsgBox 省略题头递空串 ⇒ 必须有静态哨兵把「只有一个主人」钉住（见脚本头 R1~R9）。
function Test-AppTitleAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] app_title_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_app_title_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
# 账 #604（第321刀）：混合标签 Select Case 的标签箱谁放 —— 319 刀发的 `_vb6_select_lbl_N`
# 从不 VariantClear（每执行一次漏一枚 BSTR）；漏与"把借来的那几枚也清掉"两侧都要静态钉住，
# 见脚本头 R1~R7。
function Test-SelectLabelOwner {
    $script:total++
    Write-Host -NoNewline "  [STATIC] select_label_owner ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_select_label_owner.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-ScaleModeWriters {
    $script:total++
    Write-Host -NoNewline "  [STATIC] scalemode_writers ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_scalemode_writers.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-TypelibPayloadWriters {
    $script:total++
    Write-Host -NoNewline "  [STATIC] typelib_payload_writers ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_typelib_payload_writers.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
# 规模哨兵（账 §25）：类型库/内建符号只许造一份，不许随模块数线性重造。
# 语料 = N 份同构小类 + PhotoDemon 同款两条 Reference（shell32 / stdole2），--syntax-only 各跑一次。
# 判据用 **per-module 斜率**（Δpeak/ΔN），标定于 2026-11-10 本机 Release：
#   共享层落地后 4.10 MB/模块，改造前 7.64 MB/模块 ⇒ 阈值 5.5 落在两者之间，能抓住回退。
function Test-TypelibScaleSentinel {
    $script:total++
    Write-Host -NoNewline "  [STATIC] typelib_scale_sentinel ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_typelib_scale_sentinel.ps1" `
        -C3 "$Root\.build\C3.exe" -N1 8 -N2 64 -MaxSlopeMB 5.5 -MaxPeakMB 700 -MaxSeconds 180 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-VbpSourceExt {
    $script:total++
    Write-Host -NoNewline "  [STATIC] vbp_source_ext ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_vbp_source_ext.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-ExtenderPushPop {
    $script:total++
    Write-Host -NoNewline "  [STATIC] extender_push_pop ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_extender_push_pop.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) { $script:pass++; Write-Host "PASS" -ForegroundColor Green }
    else { $script:fail++; Write-Host "FAIL" -ForegroundColor Red; $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" } }
}
function Test-ExtenderEmitChannel {
    $script:total++
    Write-Host -NoNewline "  [STATIC] extender_emit_channel ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root/scripts/check_extender_emit_channel.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) { $script:pass++; Write-Host "PASS" -ForegroundColor Green }
    else { $script:fail++; Write-Host "FAIL" -ForegroundColor Red; $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" } }
}
function Test-FormatDateArgArm {
    $script:total++
    Write-Host -NoNewline "  [STATIC] format_date_arg_arm ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_format_date_arg_arm.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) { $script:pass++; Write-Host "PASS" -ForegroundColor Green }
    else { $script:fail++; Write-Host "FAIL" -ForegroundColor Red; $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" } }
}
function Test-B433DateFormalAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] b433_date_formal_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_b433_date_formal_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) { $script:pass++; Write-Host "PASS" -ForegroundColor Green }
    else { $script:fail++; Write-Host "FAIL" -ForegroundColor Red; $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" } }
}
function Test-NoLocaleNeedles {
    $script:total++
    Write-Host -NoNewline "  [STATIC] no_locale_needles ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_no_locale_needles.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) { $script:pass++; Write-Host "PASS" -ForegroundColor Green }
    else { $script:fail++; Write-Host "FAIL" -ForegroundColor Red; $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" } }
}
function Test-B438VoidParamCensus {
    $script:total++
    Write-Host -NoNewline "  [STATIC] b438_void_param_census ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_b438_void_param_census.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) { $script:pass++; Write-Host "PASS" -ForegroundColor Green }
    else { $script:fail++; Write-Host "FAIL" -ForegroundColor Red; $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" } }
}
function Test-B437FormatLeadingGroup {
    $script:total++
    Write-Host -NoNewline "  [STATIC] b437_format_leading_group ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_b437_format_leading_group.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) { $script:pass++; Write-Host "PASS" -ForegroundColor Green }
    else { $script:fail++; Write-Host "FAIL" -ForegroundColor Red; $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" } }
}
function Test-B439FormatUseParens {
    $script:total++
    Write-Host -NoNewline "  [STATIC] b439_format_useparens ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_b439_format_useparens.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) { $script:pass++; Write-Host "PASS" -ForegroundColor Green }
    else { $script:fail++; Write-Host "FAIL" -ForegroundColor Red; $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" } }
}
function Test-B442DateaddInterval {
    $script:total++
    Write-Host -NoNewline "  [STATIC] b442_dateadd_interval ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_b442_dateadd_interval.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) { $script:pass++; Write-Host "PASS" -ForegroundColor Green }
    else { $script:fail++; Write-Host "FAIL" -ForegroundColor Red; $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" } }
}
function Test-B425DateserialDomain {
    $script:total++
    Write-Host -NoNewline "  [STATIC] b425_dateserial_domain ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_b425_dateserial_domain.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) { $script:pass++; Write-Host "PASS" -ForegroundColor Green }
    else { $script:fail++; Write-Host "FAIL" -ForegroundColor Red; $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" } }
}
function Test-B424DatedPartParams {
    $script:total++
    Write-Host -NoNewline "  [STATIC] b424_datedpart_params ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_b424_datedpart_params.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) { $script:pass++; Write-Host "PASS" -ForegroundColor Green }
    else { $script:fail++; Write-Host "FAIL" -ForegroundColor Red; $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" } }
}
function Test-B436FdtBounds {
    $script:total++
    Write-Host -NoNewline "  [STATIC] b436_fdt_bounds ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_b436_fdt_bounds.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) { $script:pass++; Write-Host "PASS" -ForegroundColor Green }
    else { $script:fail++; Write-Host "FAIL" -ForegroundColor Red; $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" } }
}
function Test-B423IntervalPerBuiltin {
    $script:total++
    Write-Host -NoNewline "  [STATIC] b423_interval_per_builtin ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_b423_interval_per_builtin.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) { $script:pass++; Write-Host "PASS" -ForegroundColor Green }
    else { $script:fail++; Write-Host "FAIL" -ForegroundColor Red; $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" } }
}
function Test-B440SerialSplitAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] b440_serial_split_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_b440_serial_split_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) { $script:pass++; Write-Host "PASS" -ForegroundColor Green }
    else { $script:fail++; Write-Host "FAIL" -ForegroundColor Red; $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" } }
}
function Test-ExtenderGlobalCensus {
    $script:total++
    Write-Host -NoNewline "  [STATIC] extender_global_census ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_extender_global_census.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) { $script:pass++; Write-Host "PASS" -ForegroundColor Green }
    else { $script:fail++; Write-Host "FAIL" -ForegroundColor Red; $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" } }
}
function Test-ControlDC {
    $script:total++
    Write-Host -NoNewline "  [STATIC] control_dc ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_control_dc.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-ColorRefAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] color_ref_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_color_ref_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-ToolTipAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] tooltip_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_tooltip_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-UcTreeViewAuthority {
    # ucTreeView (2026-11-06): 事件分派 miss / 模态唯一出口 / TreeView 槽位 / 多窗体。
    # 用户口径: 先落哨兵钉住"改前状态", 不许放宽阈值收尾; 红线见脚本头注释。
    $script:total++
    Write-Host -NoNewline "  [STATIC] uctreeview_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_uctreeview_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-SaAccess {
    $script:total++
    Write-Host -NoNewline "  [STATIC] sa_access ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_sa_access.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-BitwiseAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] bitwise_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_bitwise_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-BodyDeclShape {
    $script:total++
    Write-Host -NoNewline "  [STATIC] bodydecl_shape ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_bodydecl_shape.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-DocHostAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] dochost_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_dochost_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-CaseIsShape {
    $script:total++
    Write-Host -NoNewline "  [STATIC] caseis_shape ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_caseis_shape.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-RtlNakedNames {
    $script:total++
    Write-Host -NoNewline "  [STATIC] rtl_naked_names ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_rtl_naked_names.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-RtlResourceIds {
    $script:total++
    Write-Host -NoNewline "  [STATIC] rtl_resource_ids ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_rtl_resource_ids.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
# 账 #305 §B146 (第三十九刀): 「内置出口交出来的 C 是不是整只槽」那张手写表与 RTL 对账。
# 少一名 = 消费点按裸标量发码 (实物: CDec 那四行, BASE 真编译 6 条错)；多一名 = 死名骗人
# (本刀清掉 11 条)。两侧都是真代价, 所以这道针两个方向都要问。
function Test-BuiltinSlotReturns {
    $script:total++
    Write-Host -NoNewline "  [STATIC] builtin_slot_returns ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_builtin_slot_returns.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}
# 账 #305 §B153 (第四十一刀): 「内置出口省略实参时补哪一档」那张表与 RTL / 语义名单逐名对账。
# 收表之前这个决定在发码侧有 28 位主人, 而答案住在 VB6 形参表与 RTL 的 C 声明里 —— 三份从不汇合:
# 少一档 = C2198 (实物: §B149 的 DeleteSetting 两参形), 多一档 = 位置错接 (§B121 那格实测段错误),
# 补错值 = 静默答错 (Mid 省略 length 补 0 曾让 czUI 整屏颜色错)。四个方向都要问, 所以单独一道。
function Test-BuiltinOptDefaults {
    $script:total++
    Write-Host -NoNewline "  [STATIC] builtin_opt_defaults ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_builtin_opt_defaults.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}
# 账 #240: RTL 的头与体必须同一张签名（参数个数）。本机那台 cl 在 C 模式下不诊断「实参过多」，
# 头追不上体的缺陷只有 runner 上新 cl 才报 error C2197 ⇒ 判据不能靠真编，只能对着源码比。
# 账 #278 §B72 把同一把针往外接两头：发码那几张控件方法表（名字 + 实参个数, 恰好 23 行 =
# 第十二刀那 7 行 + 第十三刀 Winsock 那一族 8 行 + 第十四刀并进零实参表的 8 行）要与 RTL 头、与 cgen_util_type.cpp 那张
# 运行时参数表对上，且与**产物里实际递出的实参数**对上（跑一次 --emit-c 数
# tests/ctrlzero/ZeroForm.frm 里那 22 枚调用, 只走前端不起 cl）。反过来的形状
# —— RTL 加形参、发码仍递旧个数 —— 本机只 warning C4020, 到新 cl 才升 error C2197,
# 所以两头都必须钉在源码与产物上, 不能等编译红。§B128 又订正了一格识别面: 认「这是一条声明」之前
# 要把 `/* … */` 也剥掉 —— RTL 头大量写法是 `void f(…);   /* 说明 */`, 从前尾巴不是 ';' 就两头一起隐身。另钉 R5: 表里那些出口名不许在别处再拼一遍（比 "名字" 与 "名字(" 两种字面量开头 —— 码头习惯把左括号拼进同一条串,
# 只比前者会漏掉一半站点, 第十三刀实测就这样少报过; 第十四刀把口径收严）;
# 而「没括号那一形」的 Winsock 码头拿的是表里「个数 == 1」那一档 —— 个数在这里不只是判据,
# 还是接不接这条形的条件。
function Test-RtlProtoArity {
    $script:total++
    Write-Host -NoNewline "  [STATIC] rtl_proto_arity ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_rtl_proto_arity.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #278 §B124（第十五刀）：Data 控件的 recordset 成员面从前住着两套答案 —— 一整套
# `vb6_Data_Self(` 前缀直译（Refresh/Move*/Fields/FieldValueStr，五格认前缀 + 三格抠槽 + 三格再认求值结果）
# 与 memberobj 交出的真 IDispatch。§B124 的九形探针量到前者在产物里 0 处（那条路从没被走过），
# 第十二刀立起的 census（arity 哨兵 R5）把它点名为"同一个事实的第二份答案"。撤完钉四头：
# 夹具那十形仍只发 vb6_Data_RecordsetObj + vb6_Com*（逐成员名字面量条数钉死）、
# 撤掉的那七枚出口名不许在 src/backend 的非注释行里再出现成字面量、RTL 那头也不许留它们当
# "没人叫的出口"（§B127：撤了读者就把被读者一起撤，判据去注释后各恰好 0 次）、
# 两张名单与两头普查（backend 122 份 / rtl 127 份）自己不许变空。
function Test-RsRecordsetShape {
    $script:total++
    Write-Host -NoNewline "  [STATIC] data_recordset_shape ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_data_recordset_shape.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #206 §B41 第一格（himetric 设计块）+ §B129（himetric 折算在 RTL 里住了 5 份文件）：
# 状态条面板宽这一族今天有两处答案要钉 —— 发码侧认不认 `Object.Width` 那一行，
# 以及 himetric→像素是不是只有 vb6_HimetricToPxX 一枚按真实 DPI 答。四头各带假改动证过能红。
function Test-SbPanelHm {
    $script:total++
    Write-Host -NoNewline "  [STATIC] statusbar_panel_hm ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_statusbar_panel_hm.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# §B93（从 origin/ferock/0.10.7 的 5735aff6 捞回）：Join-Path 在 Windows PowerShell 5.1 只有两个位置参数，
# 第三段写成位置参数会抛 ParameterBindingException，而它常待在 "$(...)" 内插里 —— 报错只剩一行噪声、那一段**静默变空**。
# 本机实测改前 Get-MsvcToolset：5.1 下 IncludeSegs 6→1、LibSegs 3→0、空段 8（SDK 五段全丢）⇒ cl C1083 找不到 stddef.h，
# 而 pwsh 7 下一直是 6/3/0 ⇒ 这族缺陷真跑覆盖不到（CI 用 pwsh 7），只能靠结构判据钉住。
function Test-Ps51JoinPath {
    $script:total++
    Write-Host -NoNewline "  [STATIC] ps51_joinpath ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_ps51_joinpath.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 10 | ForEach-Object { Write-Host "  $_" }
    }
}
# 第一百六十刀「判据」的实物（2026-10-21，门 #829 三条红的真因）：给本文件打补丁的 Python 脚本把双引号串里的
#   反斜杠+t 写成了一枚真制表符，四条夹具路径静默坏成「反斜杠被制表符顶掉 + est_static_array.bas」—— 后果分两种，两种都坏：
#   运行期那两例（Add-BasTest）连名字都没出现在 CI 日志里 ⇒ 用例凭空消失，判据看着绿其实一条没跑；
#   发码那两例（Test-EmitcShape / Test-EmitcAbsent）报红却说「missing 全部针」与「还在场:（空）」⇒ 看着像发码回归，
#   实际是命令行里那个源文件压根没打开。全仓 .ps1 今天 0 个裸制表符，判据不设豁免名单；细则与改法见那份哨兵。
function Test-NoRawTab {
    $script:total++
    Write-Host -NoNewline "  [STATIC] no_raw_tab ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_no_raw_tab_in_ps1.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 10 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-UcArrayEventSites {
    $script:total++
    Write-Host -NoNewline "  [STATIC] uc_array_event_sites ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_uc_array_event_sites.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-IntLiteralShape {
    $script:total++
    Write-Host -NoNewline "  [STATIC] int_literal_shape ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_int_literal_shape.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-FloatLiteralShape {
    $script:total++
    Write-Host -NoNewline "  [STATIC] float_literal_shape ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_float_literal_shape.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}


function Test-SubclassSlotSites {
    $script:total++
    Write-Host -NoNewline "  [STATIC] subclass_slot_sites ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_subclass_slots.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -Last 14 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-CtrlArrayMemberSites {
    $script:total++
    Write-Host -NoNewline "  [STATIC] ctrl_array_members ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_ctrl_array_members.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-G4ReceiverClassGate {
    $script:total++
    Write-Host -NoNewline "  [STATIC] g4_receiver_class_gate ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_g4_receiver_class_gate.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-G4EventIndexForward {
    $script:total++
    Write-Host -NoNewline "  [STATIC] g4_event_index_forward ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_g4_event_index_forward.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-G4UdtMemberNd {
    $script:total++
    Write-Host -NoNewline "  [STATIC] g4_udt_member_nd ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_g4_udt_member_nd.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-G4NegFirstArg {
    $script:total++
    Write-Host -NoNewline "  [STATIC] g4_neg_first_arg ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_g4_neg_first_arg.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-G4ValueMemberParen {
    $script:total++
    Write-Host -NoNewline "  [STATIC] g4_value_member_paren ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_g4_value_member_paren.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-NpCallFirstArgBinop {
    $script:total++
    Write-Host -NoNewline "  [STATIC] np_call_firstarg_binop ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_np_call_firstarg_binop.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-UcDefaultMember {
    $script:total++
    Write-Host -NoNewline "  [STATIC] uc_default_member ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_uc_default_member.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-OnErrorGotoZero {
    $script:total++
    Write-Host -NoNewline "  [STATIC] onerror_goto_zero ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_onerror_goto_zero.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-CreatedObjectTypeName {
    $script:total++
    Write-Host -NoNewline "  [STATIC] created_object_typename ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_created_object_typename.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-ByRefVariantElemArg {
    $script:total++
    Write-Host -NoNewline "  [STATIC] byref_variant_elem_arg ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_byref_variant_elem_arg.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-ArrayLiteralVariants {
    $script:total++
    Write-Host -NoNewline "  [STATIC] array_literal_variants ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_array_literal_variants.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-NDVariantComRoundTrip {
    $script:total++
    Write-Host -NoNewline "  [STATIC] nd_variant_com_roundtrip ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_nd_variant_com_roundtrip.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}


function Test-UdtCallretNoparens {
    $script:total++
    Write-Host -NoNewline "  [STATIC] udt_callret_noparens ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_udt_callret_noparens.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-VariantUnbox {
    $script:total++
    Write-Host -NoNewline "  [STATIC] variant_unbox ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_variant_unbox.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-M3BuiltinOptDefaults {
    $script:total++
    Write-Host -NoNewline "  [STATIC] m3_builtin_opt_defaults ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_m3_builtin_opt_defaults.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-CtrlPropTypeAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] ctrl_prop_type_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_ctrl_prop_type_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-FormDrawState {
    $script:total++
    Write-Host -NoNewline "  [STATIC] form_draw_state ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_form_draw_state.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-StaticSentinelRegistration {
    $script:total++
    Write-Host -NoNewline "  [STATIC] static_sentinel_registration ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_static_sentinel_registration.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-QuitPumpInvariant {
    $script:total++
    Write-Host -NoNewline "  [STATIC] quit_pump_invariant ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_quit_pump_invariant.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-ComMarkerWriteSites {
    $script:total++
    Write-Host -NoNewline "  [STATIC] com_marker_write_sites ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_com_marker_write_sites.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-ComLatebindGuard {
    $script:total++
    Write-Host -NoNewline "  [STATIC] com_latebind_guard ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_com_latebind_guard.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-SetRhsObjectContext {
    $script:total++
    Write-Host -NoNewline "  [STATIC] set_rhs_object_context ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_set_rhs_object_context.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-UdtMemberDims {
    $script:total++
    Write-Host -NoNewline "  [STATIC] udt_member_dims ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_udt_member_dims.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
# 账 #78: 判据助手的名字唯一性 + 可达性 + 身份（重名遮蔽 = 覆盖面安静地消失，见 §B98）。
function Test-TestHelperIntegrity {
    $script:total++
    Write-Host -NoNewline "  [STATIC] test_helper_integrity ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot\..\scripts\check_test_helper_integrity.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
# 账 §B97: 多模块名单的**顺序权威**（发码头上的 #include 段与 init 调用段都吃它）。
function Test-ModuleOrderAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] module_order_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot\..\scripts\check_module_order_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
# 账 §B99: 语料输入与 emit-manifest.expected.txt 的**登记面**是否对齐（门 #434 那格红的原因）。
function Test-ManifestCoverage {
    $script:total++
    Write-Host -NoNewline "  [STATIC] manifest_coverage ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot\..\scripts\check_manifest_coverage.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
# 账 §B99: 磁盘上的 src/rtl 与 C3.exe 里内嵌的那 125 份 RCDATA 是否逐字节同步（#225 那类对调/漏 touch）。
# 账 §B73/§B94: 跨阶段递信息的签名载体结构体，字段没默认初值 = 拿栈上残值答题（两台工具链会稳定答不同档）。
function Test-ComSigFieldDefaults {
    $script:total++
    Write-Host -NoNewline "  [STATIC] com_sig_field_defaults ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot\..\scripts\check_com_sig_field_defaults.ps1" 2>&1
    $rc = $LASTEXITCODE
    if ($rc -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-DiagIdExclusivity {
    $script:total++
    Write-Host -NoNewline "  [STATIC] diag_id_exclusivity ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot\..\scripts\check_diag_id_exclusivity.ps1" 2>&1
    $rc = $LASTEXITCODE
    if ($rc -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-ProjectConstVisibility {
    $script:total++
    Write-Host -NoNewline "  [STATIC] project_const_visibility ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot\..\scripts\check_project_const_visibility.ps1" 2>&1
    $rc = $LASTEXITCODE
    if ($rc -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-BuiltinGlobalObjects {
    $script:total++
    Write-Host -NoNewline "  [STATIC] builtin_global_objects ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot\..\scripts\check_builtin_global_objects.ps1" 2>&1
    $rc = $LASTEXITCODE
    if ($rc -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-FormPseudoTable {
    $script:total++
    Write-Host -NoNewline "  [STATIC] form_pseudo_table ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot\..\scripts\check_form_pseudo_table.ps1" 2>&1
    $rc = $LASTEXITCODE
    if ($rc -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-ProjectFormNames {
    $script:total++
    Write-Host -NoNewline "  [STATIC] project_form_names ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot\..\scripts\check_project_form_names.ps1" 2>&1
    $rc = $LASTEXITCODE
    if ($rc -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-RtlEmbedded {
    $script:total++
    Write-Host -NoNewline "  [STATIC] rtl_embedded ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot\..\scripts\check_rtl_embedded.ps1" 2>&1
    $rc = $LASTEXITCODE
    if ($rc -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-ComSigCollisionPolicy {
    $script:total++
    Write-Host -NoNewline "  [STATIC] com_sig_collision_policy ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot\..\scripts\check_com_sig_collision_policy.ps1" 2>&1
    $rc = $LASTEXITCODE
    if ($rc -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
# 账 #218 第三刀: 内在常量的答案来源只许有一处 (那张表)。三格机制里 RTL 的 #define 与发码的
# 逐名折叠各自管过一批名字, 语义层不知道 => 没 Option Explicit 的模块读 vbPicTypeBitmap 拿到
# 隐式 Variant 变量的 Empty(实测 0), 而 vbUseSystem 在同一份源文件里两条读法交出 -1 与 0。
# 哨兵钉的是「来源」, 不是某一次的读数: scripts/check_builtin_const_authority.ps1。
function Test-BuiltinConstAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] builtin_const_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot\..\scripts\check_builtin_const_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-ComPropTypeAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] com_prop_type_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_com_prop_type_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-EmitcArtifactCaliber {
    $script:total++
    Write-Host -NoNewline "  [STATIC] emitc_artifact_caliber ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_emit_c_artifact_caliber.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-FloatToIntRound {
    $script:total++
    Write-Host -NoNewline "  [STATIC] float_to_int_round ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_float_to_int_round.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-CtrlGeomCache {
    $script:total++
    Write-Host -NoNewline "  [STATIC] ctrl_geom_cache ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_ctrl_geom_cache.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-VariantCmpBoxing {
    $script:total++
    Write-Host -NoNewline "  [STATIC] variant_cmp_boxing ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_variant_cmp_boxing.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-VariantI8Coverage {
    $script:total++
    Write-Host -NoNewline "  [STATIC] variant_i8_coverage ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_variant_i8_coverage.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-VariantSlotStore {
    $script:total++
    Write-Host -NoNewline "  [STATIC] variant_slot_store ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_variant_slot_store.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-ImplicitCstrStation {
    # 账 #305 §B174 (第六十五刀): 「数值实参交进 VB 的字符串形参 ⇒ 隐式 CStr」这条规则的
    # 站点/位号/档位/形状四问各只许有一位主人 (站点=arg_emit 的 Fix 175)。
    $script:total++
    Write-Host -NoNewline "  [STATIC] implicit_cstr_station ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_implicit_cstr_station.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-CurrencyRoundStation {
    # 账 #305 §11.158 (第一百七十五刀): Currency 是定点 4 位 —— 赋值站圈数只许问
    # RTL 的 vb6_CCur 一位主人, Assignment 与 Let 两站共用一枚出口。
    $script:total++
    Write-Host -NoNewline "  [STATIC] currency_round_station ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_currency_round_station.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-ParamArrayReclaim {
    $script:total++
    Write-Host -NoNewline "  [STATIC] paramarray_reclaim ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_paramarray_reclaim.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-BstrBorrowSlot {
    $script:total++
    Write-Host -NoNewline "  [STATIC] bstr_borrow_slot ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_bstr_borrow_slot.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-RunBudget {
    $script:total++
    Write-Host -NoNewline "  [STATIC] run_budget ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_run_budget.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-FixtureTimerClose {
    $script:total++
    Write-Host -NoNewline "  [STATIC] fixture_timer_close ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_fixture_timer_close.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}


function Test-EventHandlerNames {
    $script:total++
    Write-Host -NoNewline "  [STATIC] event_handler_names ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_event_handler_names.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-DiagMessageText {
    $script:total++
    Write-Host -NoNewline "  [STATIC] diag_message_text ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_diag_message_text.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}

# 富贵竹 FIX-011/012 (账 #610 第341刀): [out] VARIANT 出参通路的形状哨兵。
# 这条不能靠形状门 —— 形状门只哈希 --emit-c 的 stdout, 看不见**头文件里有没有
# 原型**; 而生成码只 include "vb6com.h", vb6_ComVariantOuts 若缺声明就是 C4013
# 隐式声明 (返回 int 截断指针, x64 崩雷; GA 的 cl 19.51 还会把后续 argcount
# 判成 C2172/C2197/C2198/C2224)。首轮真编译实测出现过 (ModProbe.c(19) C4013)。
function Test-ComVariantOutRef {
    $script:total++
    Write-Host -NoNewline "  [STATIC] com_variant_out_ref ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_com_variant_out_ref.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-UcInstanceExit {
    $script:total++
    Write-Host -NoNewline "  [STATIC] uc_instance_exit ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_uc_instance_exit.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 6 | ForEach-Object { Write-Host "  $_" }
    }
}


function Test-AddressOfThunkSites {
    $script:total++
    Write-Host -NoNewline "  [STATIC] addrof_thunk_sites ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_addressof_thunk_sites.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -Last 14 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #305 §B185(第七十七刀): 服务端进门那趟的错误边界 + 交回形状只住一处
function Test-ComServerErrorFrame {
    $script:total++
    Write-Host -NoNewline "  [STATIC] com_server_error_frame ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_com_server_error_frame.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# ai/022 §B187 (第七十九刀): 工程类登记表「扫到哪儿」只许一处答 + 读者普查
function Test-ProjClassScanBound {
    $script:total++
    Write-Host -NoNewline "  [STATIC] projclass_scan_bound ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_projclass_scan_bound.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# ai/022 §B218 (第一百七十三刀): Type 的成员表 —— 作者只许一个、跨模块转抄只许三处、
# 代表表换人只许 空→非空 一个方向 (反向一出现, 空占位又能当代表, 新账 #468 原样复发)
function Test-CrossmodUdtMembers {
    $script:total++
    Write-Host -NoNewline "  [STATIC] crossmod_udt_members ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_crossmod_udt_members.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# ai/022 §B218 (第一百七十二刀): 视图在被接收那一头只有这几位主人 —— wrap 名 / 认视图槽 /
# 装箱答案 / 形参槽名单 各一处答，加读者要回台账改数 (六条规则各配一枚沙盒负控)
function Test-LegacyViewArgOwners {
    $script:total++
    Write-Host -NoNewline "  [STATIC] legacy_view_arg_owners ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_legacy_view_arg_owners.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-LegacySlotKeyOwners {
    $script:total++
    Write-Host -NoNewline "  [STATIC] legacy_slot_key_owners ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_legacy_slot_key_owners.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# ai/022 §B187 第二腿 (第八十三刀): 泛对象槽的装箱腿只许一站 + coclass 判据只许一处答
function Test-ObjectSlotBoxing {
    $script:total++
    Write-Host -NoNewline "  [STATIC] object_slot_boxing ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_object_slot_boxing.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #305 §B217 (第一百二十一刀): ByRef Variant 实参那枚临时槽的语句末收回只许一处登记 + 顺序必须晚于最后一次引用
# 账 #305 第一百九十七刀: 属性写的值槽档位只许一处回答 (writeValArgForParamSlot) + 解箱表只许一份
function Test-DeclAliasGuard {
    $script:total++
    Write-Host -NoNewline "  [STATIC] decl_alias_guard ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_decl_alias_guard.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-PropWriteValueSlot {
    $script:total++
    Write-Host -NoNewline "  [STATIC] prop_write_value_slot ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_prop_write_value_slot.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-BoxTempReclaim {
    $script:total++
    Write-Host -NoNewline "  [STATIC] box_temp_reclaim ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_box_temp_reclaim.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #305 §B221/#449 (第一百二十五刀): 「这一枚表达式是视图还是实例」只许一位主人 —— vtable 发射形状
# 恰好 1 处 · ifaceViewOfExpr 消费文件恰好 4 份 · "vb6_ivref_" 字面量文件恰好 6 份
function Test-ClassRefcountAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] class_refcount_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_class_refcount_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-IfaceViewAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] iface_view_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_iface_view_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}
# 账 #305 §B219 (第二百二十刀): 入站「VARIANT → 形参声明档」那一问只许一位主人 ——
# 服务端不再自己换算(R1)、唯一出口的定义/声明/调用各一枚(R2)、发码读臂不看标签(R3)、
# 档位答案只住 cDispatchArgVt(R4)、VB6_ARGVT_SKIP 与字段桥那两行(R5)、表的新字段(R6)。
# 行为面在 tests\b220_args 那两格真跑; 这道门钉的是「别再长出第二份」。
function Test-DispInboundArgvtAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] disp_inbound_argvt_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_disp_inbound_argvt_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}
# 账 #305 §B220 (第二百二十二刀): 类字段出厂那一圈「是不是数组」必须问在元素档之前 ——
# 标量那一支的发码点只许一枚(R1)、问序钉死(R2)、载体交回 vb6_SA_Destroy(R3)、注册腿不动(R4)、
# 夹具三形都在(R5)、判据已进门禁(R6)。行为面在 tests\b221_strarr 那两格真跑。
function Test-ClassFieldReleaseOrder {
    $script:total++
    Write-Host -NoNewline "  [STATIC] class_field_release_order ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_class_field_release_order.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #305 SB220 (第二百二十四刀): 通用销毁 vb6_SA_Destroy 必须**按运行期秩**选口径 ——
# 多维定长字段的载体是 vb6_SafeArrayND*, 它的存储也可能是 1D*(`Dim x()` 再 ReDim 成多维),
# 所以秩只能问运行期 (vb6_SaIs1D)。x86 上把 ND 当 1D 销毁 = free(totalElements) = AV。
# 账 #305 SB220 (第二百二十七刀): CLSID 的补齐必须**逐表逐符号**按名做（两趟：收集非空 / 填空值），
# 而且不许住在「默认接口 IID 还空」那道闸里 —— 住进去时 View / PopupMenu 那种「有默认成员」的类
# 整块被跳过，dll_entry 会自己 mint 第二枚 CLSID，库里广告的那枚从此答 0x80040111。
function Test-ClsidSyncAllCopies {
    $script:total++
    Write-Host -NoNewline "  [STATIC] clsid_sync_all_copies ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_clsid_sync_all_copies.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #305 SB222 (第二百三十刀): 数组形参的出站回写 —— 槽里那枚 1D 描述符必须**变成真 SAFEARRAY**
# 落到客户 VARIANT 的 pparray 上，而且要在 vb6_VariantSlotRelease **之前**跑（反了就是读已释放的载体）。
# 六道各点各的红：定义/声明各 1、服务端只调 1 次且行号在收尾之前、入槽认 VT_BYREF、回写只认 BYREF|ARRAY、
# 夹具三件、判据两格两台 + 探针两条臂。
# 账 #305 SB223 (第二百三十三刀): ByRef 标量形参的两半 —— 入槽按 pointee 拷值
# + 调用后按 pointee 的类型写回。六道：定义/声明各 1、服务端只调 1 次且行号在收尾之前、
# 入槽与出站吐同一组六档（I4/I2/R8/R4/BOOL/UI1）、夹具三件、判据两格两台 + 探针两条臂。
function Test-ByRefScalarWriteBack {
    $script:total++
    Write-Host -NoNewline "  [STATIC] byref_scalar_writeback ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_byref_scalar_writeback.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #305 SB224 (第二百三十八刀): 「VARIANT -> 目标档」唯一出口 —— 布尔转字符串按 VB 语言答 True/False
# (真 VB6 服务端实测, ai/probes/bool_string A1/A2), 不是 Automation 的 -1/0。
# 五道: 目的档 BSTR 不许直调 / 定义 1 + 声明 2 / 消费者四处 / 布尔那一支的形状 / b220 判据两针一台各一份。
# 账 #305 SB224 第二半 (第二百三十九刀): 晚绑定实参按引用发 —— 五档打包器 + 唯一问句 + 两处闸 + 判据面。
function Test-ByRefArgPackAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] byref_arg_pack_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_byref_arg_pack_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #305 第二百四十四刀: 「把一条 C 表达式折成 VB6 的真值」只有一位主人 —— 裸晚绑定调用
# 交回的是堆上 VARIANT 的指针, 从前条件那一读直接 if (ptr) ⇒ 恒真 (真语料按产物 82 处)。
# 五道: RTL 出口 (定义/声明/三问顺序) / 主人定义+声明+七站 / 裸调用那一问只许主人问 /
# 站点不许自问「是不是槽」 / 判据面 7 枚正针 + 14 枚键位 + 登记。
# 账 #305 第二百四十九刀: 「值语境吃到交回对象的那枚 COM 出口」只有一位主人 —— 对象出口
# 交回的是 IDispatch 指针 (非对象档压根交回 NULL, VariantChangeType 实测 0x80020005),
# 从前两条实参臂各自把手抄名单里的它当成「裸晚绑定结果」包进 vb6_VariantFromComResult
# ⇒ 句柄档属性读恒 0。六道: 主人 + 三对孪生表 / 消费者两站 / 那两站不抄前缀 / 两站各自
# 那道「要的是对象指针」的闸 / 反向那一半同住一处 / 判据面 (整工程产物只许用反面针)。
function Test-ComValueTwinAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] com_value_twin_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_com_value_twin_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-ByRefElementAddressAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] byref_element_address_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_byref_element_address_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-ConditionTruthAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] condition_truth_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_condition_truth_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-SelectCarrierAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] select_carrier_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_select_carrier_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-EventParamAbiAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] event_param_abi_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_event_param_abi_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-VariantToStringAuthority {
    $script:total++
    Write-Host -NoNewline "  [STATIC] variant_to_string_authority ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_variant_to_string_authority.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-ArraySlotWriteBack {
    $script:total++
    Write-Host -NoNewline "  [STATIC] array_slot_writeback ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_array_slot_writeback.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-SaDestroyRankAware {
    $script:total++
    Write-Host -NoNewline "  [STATIC] sa_destroy_rank_aware ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_sa_destroy_rank_aware.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #454 §B164 形① (第一百三十五刀): 「谁存住了传进去的带权值」那张 KEEPS 表 ——
# 出口面出自 RTL 的 24 个权威头（不是 grep 名单）· 三分类 0/1/U · unclassified == 0
# · 三锚（正控 = 存进全局那一枚 / 负控 = 只读那一枚 / 灰控 = 用户过程 + 晚绑定 COM 归 U）
# 这道门**钉的是新表**，不钉旧机制（旧的 ownedTempsToFree_ 已随撤回那一版删掉）。
function Test-OwnedTempKeeps {
    $script:total++
    Write-Host -NoNewline "  [STATIC] owned_temp_keeps ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_owned_temp_keeps.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #463 §B164 (第一百六十三刀): VB 那一面的**参考实现**（VBScript）——
# 「语句里现造的带权临时量」在 VB 家族那一面是**值**还是**别名**、是什么**档**、
# 赋值是不是**拷贝** —— 这三问由参考件回答，不由编译器自己的推理想当然。
# ⚠ 这一道**只答 VB 那一面**；「谁负责放掉」（C 层的 free/clear）由
# check_owned_temp_keeps.ps1 从 RTL 实读回答（[consumes] 节）。两面分开记。
function Test-OwnedTempSemantics {
    $script:total++
    Write-Host -NoNewline "  [STATIC] owned_temp_semantics ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_owned_temp_semantics.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #464 §B164 (第一百六十四刀): 「现造的带权临时量」提成具名临时量之后**收回**的那一族发码形状 ——
# 档对不对 / 放几次 / 用完才放 / 拼接站那条暗道没被动过 / 判据没翻面 / 声明与收回同过程。
function Test-OwnedTempReclaim {
    $script:total++
    Write-Host -NoNewline "  [STATIC] owned_temp_reclaim ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_owned_temp_reclaim.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #305 #416 (第九十三刀): 文本进严格转换的那一句解析只许问 oleaut32 一次 + 两位桥分开
function Test-ConvStrictParse {
    $script:total++
    Write-Host -NoNewline "  [STATIC] conv_strict_parse ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_conv_strict_parse.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #305 (#417, 第九十四刀): 文本→日期只许一条解析站点、报错那一句只许两位主人各答一次。
function Test-DateConv {
    $script:total++
    Write-Host -NoNewline "  [STATIC] date_conv ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_date_conv.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #305 (#418, 第九十五刀): Is* 那一族问文本只许问「认不认得出」那一层，且不许报错。
function Test-IsPredText {
    $script:total++
    Write-Host -NoNewline "  [STATIC] ispred_text ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_ispred_text.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #305 (#419, 第九十六刀): DATE 双半边的拆分只许住在一枚四舍五入的出口里。
function Test-TimeSplit {
    $script:total++
    Write-Host -NoNewline "  [STATIC] time_split ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_time_split.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

# 账 #305 (#422, 第九十七刀): DatePart 的两条臂 —— 「d」与「y」是两问、「年第几周」只许住一处。
function Test-DatePartArms {
    $script:total++
    Write-Host -NoNewline "  [STATIC] datepart_arms ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_datepart_arms.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-FormatAmPm {
    $script:total++
    Write-Host -NoNewline "  [STATIC] format_ampm ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_format_ampm.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-EmittedDeclared {
    $script:total++
    Write-Host -NoNewline "  [STATIC] emitted_declared ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_emitted_declared.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 8 | ForEach-Object { Write-Host "  $_" }
    }
}
# 账 #305 #427 (§B201) 的结构性哨兵: 「日期令牌从哪儿进日期臂、周数与星期序号由谁答」这两问各只许住一处。
function Test-FormatDateTokens {
    $script:total++
    Write-Host -NoNewline "  [STATIC] format_date_tokens ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_format_date_tokens.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 12 | ForEach-Object { Write-Host "  $_" }
    }
}
# 账 #305 #429 ①+④ (§B203) 的结构性哨兵: 「general date 给不给时间段」与「locale 那四问由谁答」各只许住一处。
function Test-GeneralDateOutlets {
    $script:total++
    Write-Host -NoNewline "  [STATIC] general_date_outlets ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_general_date_outlets.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 12 | ForEach-Object { Write-Host "  $_" }
    }
}

function Test-DateSerialTag {
    $script:total++
    Write-Host -NoNewline "  [STATIC] dateserial_tag ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_dateserial_tag.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 12 | ForEach-Object { Write-Host "  $_" }
    }
}
function Test-FormatDateTimeArgs {
    $script:total++
    Write-Host -NoNewline "  [STATIC] formatdatetime_args ... "
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File "$Root\scripts\check_formatdatetime_args.ps1" 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -First 12 | ForEach-Object { Write-Host "  $_" }
    }
}
# === 编译冒烟测试 (编译+链接, 不运行生成物) ===
function Test-Run {
    param(
        [string]$Name, 
        [string]$Source,
        [string[]]$ExpectedOutputs,  # 预期输出 (可含多个子串, 逐一匹配)
        [string]$Arch = ""            # 可选架构参数 (x86/x64)
    )
    $script:total++
    Write-Host -NoNewline "  [RUN] $Name ... "
    
    # 编译: 输入源文件, 经中间C代码 -> cl/link -> 生成目标 (默认输出到 output 目录)
    if ($Arch) {
        $compileResult = & $C3 $Source --arch $Arch --output-dir $OutDir @IncArg 2>&1
    } else {
        $compileResult = & $C3 $Source --output-dir $OutDir @IncArg 2>&1
    }
    if ($LASTEXITCODE -ne 0) {
        $script:fail++
        Write-Host "FAIL (compile)" -ForegroundColor Red
        if ($Verbose) { Write-Host ($compileResult | Out-String) }
        return
    }
    
    # 验证编译产物 exe 是否存在: 若缺失则标记 FAIL (no exe) 并中断本次用例
    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($Source)
    $exePath = Join-Path $OutDir "$baseName.exe"
    if (-not (Test-Path $exePath)) {
        $script:fail++
        Write-Host "FAIL (no exe)" -ForegroundColor Red
        return
    }
    
    # 运行冒烟测试: 校验输出 (详见 smoke 用例; 若超时则按 SKIP 处理)
    # 可选环境变量 (P20-44: frmevents 的 OLE 无头联测要 C3_OLEDDB_TEST=1 才驱动)
    $savedEnv = @{}
    $envMap = @{}
    if ($Env) {
        foreach ($kv in $Env.Split(';')) {
            if (-not $kv) { continue }
            $pp = $kv.Split('=', 2)
            $envMap[$pp[0]] = $pp[1]
            $savedEnv[$pp[0]] = [Environment]::GetEnvironmentVariable($pp[0])
            [Environment]::SetEnvironmentVariable($pp[0], $pp[1])   # 兜底
        }
    }
    $run = Invoke-TestExe -ExePath $exePath -WorkDir $OutDir -Name $baseName -LogName $Name -EnvVars $envMap
    foreach ($k in $savedEnv.Keys) {
        [Environment]::SetEnvironmentVariable($k, $savedEnv[$k])
    }
    if (-not $run.Ok) {
        $script:fail++
        Write-Host "FAIL (run error)" -ForegroundColor Red
        Write-Host ("    " + $run.Detail) -ForegroundColor Red
        return
    }
    $runOutput = $run.Output
    
    # 编译通过 + 冒烟运行通过
    if ($ExpectedOutputs -and $ExpectedOutputs.Count -gt 0) {
        $allMatch = $true
        foreach ($expected in $ExpectedOutputs) {
            $found = Test-NeedleHit -Lines $runOutput -Needle $expected
            if (-not $found) {
                $allMatch = $false
                break
            }
        }
        if ($allMatch) {
            $script:pass++
            Write-Host "PASS" -ForegroundColor Green
        } else {
            $script:fail++
            Write-Host "FAIL (output mismatch)" -ForegroundColor Red
            if ($Verbose) {
                Write-Host "  Expected: $($ExpectedOutputs -join ', ')"
                Write-Host "  Got: $($runOutput -join '`n')"
            }
        }
    } else {
        # 该测试用例预期会编译失败 (负向用例)
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    }
}

# === URL 图片加载链 (账 #417) =====================================================
# 链: CreateObject("Microsoft.XMLHTTP") -> .Open/.send -> readyState=4 -> Status=200
#     -> .responseBody (VT_ARRAY|VT_UI1) -> Byte() 赋值。
# urlpic_local: 起 127.0.0.1 loopback 最小服务 (tests/urlpic/serve.ps1), 真跑; 绑定失败
#               记 SKIP(asset/local-http) 并写明, 不许当 PASS。
# urlpic_net  : 打真 URL, 带 asset/network 门控 (目标 host:port 连不上 => SKIP 写明)。
#               "探得通却跑失败" 一律 FAIL —— 资产在则不降级。
function Test-UrlPicture {
    param(
        [string]$Name,
        [string]$Url,
        [string[]]$Needles = @(),
        [switch]$LocalServer,
        [int]$Port = 8765
    )
    $script:total++
    Write-Host -NoNewline "  [RUN] $Name ... "
    $outDir = Join-Path $OutDir ("urlpic_" + $Name)
    New-Item -ItemType Directory -Force -Path $outDir | Out-Null
    $src = Join-Path $Tests "urlpic\UrlPicMain.bas"
    $srv = $null

    if ($LocalServer) {
        $root = Join-Path $Tests "urlpic\www"
        if (-not (Test-Path (Join-Path $root "probe.png"))) {
            $script:fail++
            Write-Host "FAIL (asset missing: tests\urlpic\www\probe.png)" -ForegroundColor Red
            return
        }
        $hostExe = (Get-Command pwsh -ErrorAction SilentlyContinue)
        if (-not $hostExe) { $hostExe = (Get-Command powershell -ErrorAction SilentlyContinue) }
        if (-not $hostExe) {
            $script:skip++
            Write-Host "SKIP (asset/local-http: 找不到 pwsh/powershell 来起最小服务)" -ForegroundColor Yellow
            return
        }
        $srv = Start-Process -FilePath $hostExe.Source -PassThru -WindowStyle Hidden `
            -ArgumentList @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File", (Join-Path $Tests "urlpic\serve.ps1"), "-Port", "$Port", "-Root", $root)
        $up = $false
        for ($i = 0; $i -lt 40; $i++) {
            Start-Sleep -Milliseconds 100
            if ($srv.HasExited) { break }
            try {
                $tp = [System.Net.Sockets.TcpClient]::new()
                $tp.Connect("127.0.0.1", $Port)
                $tp.Close()
                $up = $true
                break
            } catch { }
        }
        if (-not $up) {
            if ($srv -and -not $srv.HasExited) { Stop-Process -Id $srv.Id -Force -ErrorAction SilentlyContinue }
            $script:skip++
            Write-Host ("SKIP (asset/local-http: 127.0.0.1:$Port 起不来 —— 端口被占或沙箱禁 listen)") -ForegroundColor Yellow
            return
        }
    } else {
        # 外网门控: 只认"真的连上了目标 host:port"; 连不上 => SKIP(asset/network)
        try {
            $u = [Uri]$Url
            $tp = [System.Net.Sockets.TcpClient]::new()
            $ar = $tp.BeginConnect($u.Host, $u.Port, $null, $null)
            if (-not $ar.AsyncWaitHandle.WaitOne(3000)) { throw "connect timeout" }
            $tp.EndConnect($ar)
            $tp.Close()
        } catch {
            $script:skip++
            Write-Host ("SKIP (asset/network: 连不上 $($u.Host):$($u.Port) —— " + $_.Exception.Message + ")") -ForegroundColor Yellow
            return
        }
    }

    try {
        $cr = & $C3 $src --arch x86 --output-dir $outDir @IncArg 2>&1
        if ($LASTEXITCODE -ne 0) {
            $script:fail++
            Write-Host "FAIL (compile)" -ForegroundColor Red
            if ($Verbose) { Write-Host (($cr | Out-String).Trim()) }
            return
        }
        $exe = Join-Path $outDir "UrlPicMain.exe"
        if (-not (Test-Path $exe)) {
            $script:fail++
            Write-Host "FAIL (no exe)" -ForegroundColor Red
            return
        }
        $stdout = Join-Path $outDir "run.out.txt"
        $stderr = Join-Path $outDir "run.err.txt"
        $p = Start-Process -FilePath $exe -ArgumentList @($Url) -NoNewWindow -Wait -PassThru `
            -RedirectStandardOutput $stdout -RedirectStandardError $stderr
        $lines = @()
        if (Test-Path $stdout) { $lines = Get-Content $stdout }
        $miss = @()
        foreach ($n in $Needles) {
            if (-not (Test-NeedleHit -Lines $lines -Needle $n)) { $miss += $n }
        }
        if ($miss.Count -eq 0) {
            $script:pass++
            Write-Host "PASS" -ForegroundColor Green
        } else {
            $script:fail++
            Write-Host "FAIL (output mismatch)" -ForegroundColor Red
            if ($Verbose) {
                Write-Host ("  Miss: " + ($miss -join " | "))
                Write-Host ("  Got : " + (($lines | Out-String).Trim()))
            }
        }
    } finally {
        if ($srv -and -not $srv.HasExited) { Stop-Process -Id $srv.Id -Force -ErrorAction SilentlyContinue }
    }
}

# === 纯 .bas 用例串行执行 (默认路径; 与 Tests 逐个调用 Test-Run 等价) ===
function Invoke-BasSetSerial {
    param([object[]]$Items)
    foreach ($it in $Items) {
        Test-Run $it.Name $it.Source $it.Expected $it.Arch
    }
}

# === 纯 .bas 用例并行执行 (多个 C3 实例同时编译+运行) ===
# 每个 worker 独立输出目录 (避免 exe/日志文件互相覆盖); 仅限 PowerShell 7+
# (ForEach-Object -Parallel); 每个 worker 返回汇总对象, 由调用方合并计数.
function Invoke-BasSetParallel {
    param([object[]]$Items, [int]$Jobs)
    if ($Items.Count -eq 0) { return }

    # 均分 (按遍历顺序切片, 每片尽可能均匀)
    $per = [int][Math]::Ceiling($Items.Count / [double]$Jobs)
    $shards = @()
    for ($i = 0; $i -lt $Items.Count; $i += $per) {
        $end = [Math]::Min($i + $per - 1, $Items.Count - 1)
        $shards += ,@(@( $Items[$i..$end] ), (Join-Path $OutDir ("job" + $shards.Count)))
    }
    if ($shards.Count -eq 0) { return }

    # -Parallel 的 runspace 里调不到脚本函数 ⇒ 读数逻辑内联，预算则在下面逐枚问权威
    # runspace 里调不到脚本函数 ⇒ 「这一枚几秒」在**进 runspace 之前**按同一处权威问一遍，runspace 只消费那个数
    foreach ($it in $Items) { $it.BudgetMs = (Get-RunBudgetSec ([IO.Path]::GetFileNameWithoutExtension($it.Source))) * 1000 }
    $results = $shards | ForEach-Object -Parallel {
        $shardItems = $_[0]
        $workDir    = $_[1]
        New-Item -ItemType Directory -Path $workDir -Force | Out-Null
        $c3 = $using:C3
        # 预算已逐枚带在 $it.BudgetMs 里（上面那一趟问的是同一处权威）
        $incArg = $using:IncArg   # ai/030 T30-B: runspace 里够不到脚本变量
        $p = 0; $f = 0; $details = @()
        foreach ($it in $shardItems) {
            if ($it.Arch) {
                $cr = & $c3 $it.Source --arch $it.Arch --output-dir $workDir @IncArg 2>&1
            } else {
                $cr = & $c3 $it.Source --output-dir $workDir @IncArg 2>&1
            }
            $ec = $LASTEXITCODE
            if ($ec -ne 0) {
                $f++
                # 可观测性约定 (同下面的 output mismatch): 编译失败必须带实际错误行。
                # 以前只报 "compile FAIL" —— 编译输出既不落盘也不在 CI 工件里 (工件只收
                # output/**/*.out 与 *.err, 那两份是**运行**期的 stdout/stderr), 于是
                # GA 上一条编译红根本无从判断是哪一条 C 错误 (实测 test_variant_boxing
                # 在 CI 上 compile FAIL、本地同一条命令干净, 来回三轮都拿不到信息)。
                $ce = @($cr | ForEach-Object { [string]$_ } | Where-Object { $_ -match 'error C\d+' } | Select-Object -First 2)
                if ($ce.Count -gt 0) {
                    $details += "$($it.Name): compile FAIL :: " + ($ce -join " | ")
                } else {
                    $tail = @($cr | ForEach-Object { [string]$_ } | Select-Object -Last 2)
                    $details += "$($it.Name): compile FAIL (exit $ec, 无 error C 行) :: " + ($tail -join " / ")
                }
                continue
            }

            $baseName = [IO.Path]::GetFileNameWithoutExtension($it.Source)
            $exePath = Join-Path $workDir "$baseName.exe"
            if (-not (Test-Path $exePath)) { $f++; $details += "$($it.Name): no exe"; continue }

            # --- 运行 (语义与 Invoke-TestExe 一致; 见 -RunTimeoutSec) ---
            $stdoutFile = Join-Path $workDir "$($it.Name).out"
            $stderrFile = Join-Path $workDir "$($it.Name).err"
            $runOk = $false
            try {
                $psi = New-Object System.Diagnostics.ProcessStartInfo
                $psi.FileName = $exePath
                $psi.WorkingDirectory = $workDir
                $psi.UseShellExecute = $false
                $psi.CreateNoWindow = $false
                $psi.RedirectStandardOutput = $true
                $psi.RedirectStandardError = $true
                $proc = [System.Diagnostics.Process]::Start($psi)
                $soTask = $proc.StandardOutput.ReadToEndAsync()
                $seTask = $proc.StandardError.ReadToEndAsync()
                if (-not $proc.WaitForExit($it.BudgetMs)) {
                    # 读数: CPU 时间 + 进程状态 + 顶层窗口 + 最后一行输出 (CPU≈0 且无输出 = 没被调度, 不是挂)
                    $cpu = -1; $st = '?'; $win = ''
                    try { $cpu = [int]$proc.TotalProcessorTime.TotalMilliseconds } catch { }
                    try { if ($proc.HasExited) { $st = "exited=$($proc.ExitCode)" } else { $st = 'alive' } } catch { }
                    try { $proc.Refresh(); $win = [string]$proc.MainWindowTitle } catch { }
                    if ($win) { $win = ", win='$win'" }
                    # ⚠ 顺序不能倒: 必须 Kill + WaitForExit **之后**管道才关闭, ReadToEndAsync
                    #   才完成 ⇒ 这时才拿得到被杀前已写出的输出 (杀之前读只会拿到空串)。
                    try { $proc.Kill() } catch { }
                    $proc.WaitForExit()
                    $last = ''
                    foreach ($t in @($soTask, $seTask)) {
                        if ($t -and $t.Wait(1500)) {
                            $txt = ''
                            try { $txt = [string]$t.Result } catch { }
                            if ($txt) { $line = @($txt.TrimEnd() -split "`r?`n" | Where-Object { $_ }); if ($line.Count -gt 0) { $last = $line[-1] } }
                        }
                    }
                    $f++; $details += "$($it.Name): run timeout (budget=$($it.BudgetMs)ms, cpu=${cpu}ms, ${st}$win, last='$last')"; continue
                }
                [IO.File]::WriteAllText($stdoutFile, [string]$soTask.Result, [Text.Encoding]::Default)
                [IO.File]::WriteAllText($stderrFile, [string]$seTask.Result, [Text.Encoding]::Default)
                # 晚绑定护栏 (同 Invoke-TestExe 那条): 这段跑在 -Parallel 的 runspace 里,
                # 调不到脚本函数 ⇒ 判定必须内联; 期望数问 $using 那张表 (键 = 产物名)。
                $lbAllow = $using:LateBindMissAllow
                $lbExp = 0
                if ($lbAllow.ContainsKey($baseName)) { $lbExp = [int]$lbAllow[$baseName] }
                $lbGot = 0
                if (Test-Path $stderrFile) {
                    foreach ($l in @(Get-Content $stderrFile -ErrorAction SilentlyContinue)) {
                        if ([string]$l -match '\[C3_LATEBIND_MISS #') { $lbGot++ }
                    }
                }
                if ($lbGot -ne $lbExp) {
                    $f++; $details += ("{0}: latebind-miss 期望 {1} 条, 实到 {2} 条" -f $it.Name, $lbExp, $lbGot); continue
                }
                $runOk = $true
            } catch {
                $f++; $details += "$($it.Name): run error ($($_.Exception.Message))"; continue
            }

            if ($it.Expected -and $it.Expected.Count -gt 0 -and $runOk) {
                $runOut = @(Get-Content $stdoutFile -ErrorAction SilentlyContinue)
                $allMatch = $true
                foreach ($exp in $it.Expected) {
                    # ⚠ 这段跑在 -Parallel 的 runspace 里, 调不到脚本函数 (见上面
                    # Invoke-BasParallel 里那条同规则注释) ⇒ 字面判定必须内联写在这里。
                    $found = $false
                    foreach ($l in @($runOut)) {
                        if ($null -ne $l -and ([string]$l).IndexOf($exp, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $found = $true; break }
                    }
                    if (-not $found) { $allMatch = $false; break }
                }
                if ($allMatch) { $p++ } else { $f++; $details += "$($it.Name): output mismatch" }
            } else {
                $p++
            }
        }
        [pscustomobject]@{ Pass = $p; Fail = $f; Details = $details }
    } -ThrottleLimit $Jobs

    foreach ($r in $results) {
        $script:pass += $r.Pass
        $script:fail += $r.Fail
        $script:total += ($r.Pass + $r.Fail)
        foreach ($d in $r.Details) {
            Write-Host "  [RUN] $d" -ForegroundColor Red
        }
    }
    $sumPass = ($results | Measure-Object -Property Pass -Sum).Sum
    $sumFail = ($results | Measure-Object -Property Fail -Sum).Sum
    Write-Host "  (parallel: $($results.Count) worker(s), pass=$sumPass fail=$sumFail)"
}

# === VBP 工程测试 (编译+链接+运行) ===
# ai/029 C29-M: 断**产物里的应用清单**（不重建，拿 Test-Vbp 刚产出的那份 exe）。
# 为什么在产物面上断：清单的作用全在运行期 —— 少了那条 #1 RT_MANIFEST，SxS 就把 comctl32
# 解析成 System32 的 5.82，本线所有原生控件换成 v5 的类表与消息语义，而编译/链接/退出码
# 全都好看（这条洞就是 C29-M 修的那件事）。
# 断两样：`</assembly>` 的**个数**（两份 #1 会让加载器直接报错，所以"恰好一份"是硬要求，
# 也是"内置那份有没有叠到用户那份上"的读数）+ 内容里的特征串（用户那份带 dpiAware，
# 内置那份带 Microsoft.Windows.Common-Controls 但没有 dpiAware）。
function Test-ProductManifest {
    param(
        [string]$Name,
        [string]$ExeFile,
        [int]$ManifestCount,
        [string]$MustContain = "",
        [string]$MustNotContain = "",
        [string]$ShardGroup = ""   # 见 Enter-VbpShard: 与别的用例靠产物接续时同组同片
    )
    # vbp 分片: 本片不跑这例 —— 闸门必须在任何副作用之前 (建目录/起进程)。
    if (-not (Enter-VbpShard -Group $ShardGroup)) { return }
    $script:total++
    Write-Host -NoNewline "  [MANIFEST] $Name ... "
    if (-not (Test-Path $ExeFile)) {
        $script:fail++
        Write-Host "FAIL (no exe: $ExeFile)" -ForegroundColor Red
        return
    }
    $text = [System.Text.Encoding]::ASCII.GetString([System.IO.File]::ReadAllBytes($ExeFile))
    $got = ([regex]::Matches($text, '</assembly>')).Count
    $problems = @()
    if ($got -ne $ManifestCount) { $problems += "清单数=$got 期望=$ManifestCount" }
    if ($MustContain -and $text.IndexOf($MustContain) -lt 0) { $problems += "缺串 '$MustContain'" }
    if ($MustNotContain -and $text.IndexOf($MustNotContain) -ge 0) { $problems += "不该有串 '$MustNotContain'" }
    if ($problems.Count -gt 0) {
        $script:fail++
        $msg = "FAIL (" + ($problems -join '; ') + ")"
        Write-Host $msg -ForegroundColor Red
        return
    }
    $script:pass++
    Write-Host "OK ($ManifestCount 份清单)" -ForegroundColor Green
}

function Test-Vbp {
    param(
        [string]$Name,
        [string]$VbpFile,
        [string[]]$ExpectedOutputs,
        [string]$Arch = "",           # 可选架构参数 (x86/x64)
        [string]$RequiresCom = "",    # 依赖的 COM ProgId (未注册则 SKIP, 否则 FAIL)
        [string]$Env = "",            # 可选环境变量, "K1=V1;K2=V2" (跑 exe 前设, 跑完还原)
        [int]$MaxHostMiss = -1,       # >=0 时: stderr 里 C3_HOST_MEMBER_MISS 的条数上限
                                      # (-1 = 不检查, 保持所有既有用例的行为逐字不变)
        [string]$ShardGroup = "",    # vbp 分片组名 (见 Enter-VbpShard): 与别的用例靠 $OutDir 里的
                                      # 文件接续时, 同组用例必须落同一片, 否则后一条报 "no exe"
        [int]$ExpectExitCode = -1     # >=0 时: 进程退出码必须等于该值 (0 = 断言"没崩"),
                                      # -1 = 不检查, 保持所有既有用例的行为逐字不变
    )
    # vbp 分片: 本片不跑这例 —— 闸门必须在任何副作用之前 (建目录/起进程)。
    if (-not (Enter-VbpShard -Group $ShardGroup)) { return }
    $script:total++
    Write-Host -NoNewline "  [VBP] $Name ... "

    # 若依赖的 COM 组件未注册 (即缺失): 标记 SKIP (不影响通过率, 不计 FAIL)
    if ($RequiresCom -and -not (Test-ComRegistered $RequiresCom $Arch)) {
        $script:skip++
        $view = if ($Arch -eq "x86") { "WOW6432Node (32-bit)" } else { "64-bit" }
        Write-Host "SKIP (COM '$RequiresCom' 未注册 $view 视图)" -ForegroundColor Yellow
        return
    }

    # 编译 VBP 工程: 输入 VBP 文件, 经 cl/link 生成可执行文件
    if ($Arch) {
        $compileResult = & $C3 $VbpFile --arch $Arch --output-dir $OutDir @IncArg 2>&1
    } else {
        $compileResult = & $C3 $VbpFile --output-dir $OutDir @IncArg 2>&1
    }
    if ($LASTEXITCODE -ne 0) {
        $script:fail++
        Write-Host "FAIL (compile)" -ForegroundColor Red
        # 账 #612: 编译失败时把编译器自己的最后几行贴出来 —— 否则 CI 上只看得到
        # 「FAIL (compile)」一个词，本地又复现不了（本机编得过、CI 红），无从下手。
        # 只加日志，不改判据。
        if ($compileResult) {
            $compileResult | Select-Object -Last 8 | ForEach-Object { Write-Host ("    " + $_) }
        }
        if ($Verbose) { Write-Host ($compileResult | Out-String) }
        return
    }

    # 处理 VBP 编译输出: 校验是否包含 expected 输出 (可含多个子串)
    # 账 #166: 名字走单一权威 `Resolve-VbpExeBase`（读 .vbp 的 ExeName32）。以前这里只认**文件名**，
    # 连 `-ExeName` 的口子都没有 ⇒ 凡 ExeName32 与文件名不同的工程，本地看不出、门禁必红。
    $baseName = Resolve-VbpExeBase -VbpFile $VbpFile
    $exePath = Join-Path $OutDir "$baseName.exe"
    if (-not (Test-Path $exePath)) {
        $script:fail++
        # 哨兵：把"按什么名字找的 / .vbp 里声明的是什么"一起打出来，下次这类红一句话就能定位
        $declared = '(no ExeName32 key)'
        if (Test-Path $VbpFile) {
            foreach ($ln0 in (Get-Content $VbpFile)) {
                if ($ln0 -match '^\s*ExeName32\s*=\s*(.+?)\s*$') { $declared = $Matches[1].Trim(); break }
            }
        }
        Write-Host "FAIL (no exe)" -ForegroundColor Red
        Write-Host ("    找的是 " + $exePath + " ；vbp 文件名=" + [IO.Path]::GetFileNameWithoutExtension($VbpFile) + " ；声明的 ExeName32=" + $declared) -ForegroundColor Red
        return
    }

    # 免注册便携部署: 把工程目录下的原生依赖 (OCX/DLL/TLB) 复制到 exe 同目录 ($OutDir),
    # 与 Test-GuiVbp 行为一致 (否则依赖免注册 OCX 的用例在 CI 上拿不到控件文件 → LoadLibrary 失败)。
    # Fix <vbeclipse> 2026-10-06: axcontrolsadd 的运行时 Me.Controls.Add 走 Object= 免注册表,
    # 需要 NewTab01.ocx 在 exe 旁才能 regfree 加载。
    $srcDir = Split-Path $VbpFile -Parent
    if (Test-Path $srcDir) {
        Get-ChildItem $srcDir -File | Where-Object { $_.Extension -match '\.(ocx|dll|tlb)$' } | ForEach-Object {
            Copy-Item -Force $_.FullName $OutDir | Out-Null
        }
    }

    # 可选环境变量 "K1=V1;K2=V2" → 显式注入子进程环境块 (RTL 用 GetEnvironmentVariableW 读它)。
    # ⚠ Test-Vbp 曾经声明了 $Env 却忘了往下传 ⇒ 调用点写的 -Env 被静默吞掉: frmevents 的
    # OLE 无头联测 (C3_OLEDDB_TEST=1) 在 CI 上从不启用, 症状是 EV24/EV25 缺失 → FAIL
    # (output mismatch)。这是脚本 bug, 不是编译器回归 —— 同一形态的判断先查这里。
    $envMap = @{}
    if ($Env) {
        foreach ($kv in $Env.Split(';')) {
            if (-not $kv) { continue }
            $pp = $kv.Split('=', 2)
            if ($pp.Count -eq 2) { $envMap[$pp[0]] = $pp[1] }
        }
    }
    # 编译失败则标记 FAIL (compile); 生成物缺失标记 FAIL (no exe)
    $run = Invoke-TestExe -ExePath $exePath -WorkDir $OutDir -Name $baseName -LogName $Name -EnvVars $envMap
    if (-not $run.Ok) {
        $script:fail++
        Write-Host "FAIL (run error)" -ForegroundColor Red
        Write-Host ("    " + $run.Detail) -ForegroundColor Red
        return
    }
    $runOutput = $run.Output

    # 退出码断言: 只在显式给了 -ExpectExitCode 的用例生效 (-1 = 不查, 存量用例逐字不变)。
    # 判据必须是退出码, 不能拿"输出里还有后续行"替代 —— 崩在最后一行之后时输出仍齐全。
    if ($ExpectExitCode -ge 0 -and $run.ExitCode -ne $ExpectExitCode) {
        $script:fail++
        Write-Host ("FAIL (exit code $($run.ExitCode) != $ExpectExitCode)") -ForegroundColor Red
        return
    }

    # 账 #305 第三百五十一刀: 宿主属性面的**响度**判据。stdout 的 needle 只说"值读得回",
    # 说不出一件事: 那些"以前不认识所以报 miss、现在认得了"的名字是不是真的不报了。
    # 所以这里数 stderr 的 C3_HOST_MEMBER_MISS (与 C3_LATEBIND_MISS 同族, 也在 stderr)。
    # 只对显式给了 -MaxHostMiss 的用例生效 (-1 = 不查), 既有 300 多条用例逐字不变。
    if ($MaxHostMiss -ge 0) {
        # 与 Invoke-TestExe 的落盘口径一致: -LogName = 用例名, 目录 = $OutDir。
        $hmFile = Join-Path $OutDir ($Name + ".err")
        $hmCount = 0
        if (Test-Path $hmFile) {
            foreach ($l in @(Get-Content $hmFile -ErrorAction SilentlyContinue)) {
                if ([string]$l -match '\[C3_HOST_MEMBER_MISS #') { $hmCount++ }
            }
        }
        if ($hmCount -gt $MaxHostMiss) {
            $script:fail++
            Write-Host ("FAIL (host-miss $hmCount > $MaxHostMiss)") -ForegroundColor Red
            if ($Verbose) {
                $hmNames = @(Get-Content $hmFile -ErrorAction SilentlyContinue |
                             Where-Object { $_ -match '\[C3_HOST_MEMBER_MISS #' } |
                             ForEach-Object { if ($_ -match 'name="([^"]*)"') { $Matches[1] } })
                Write-Host ("  host-miss names: " + ($hmNames -join ", ")) -ForegroundColor DarkGray
            }
            return
        }
    }

    # 编译失败提示
    if ($ExpectedOutputs -and $ExpectedOutputs.Count -gt 0) {
        $allMatch = $true
        foreach ($expected in $ExpectedOutputs) {
            $found = Test-NeedleHit -Lines $runOutput -Needle $expected
            if (-not $found) {
                $allMatch = $false
                break
            }
        }
        if ($allMatch) {
            $script:pass++
            Write-Host "PASS" -ForegroundColor Green
        } else {
            $script:fail++
            Write-Host "FAIL (output mismatch)" -ForegroundColor Red
            if ($Verbose) {
                Write-Host "  Expected: $($ExpectedOutputs -join ', ')"
                Write-Host "  Got: $($runOutput -join '`n')"
            }
        }
    } else {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    }
}

# === 语法检查测试 ===
# Negative syntax case: --syntax-only must FAIL and report the given (ASCII) text.
# Used by the tB-extension contract diagnostics (ai/022 B01+).
# Multi-source --syntax-only probes (ai/022 B07): C3.exe accepts several positional files
# and driver_frontend picks the module kind per extension, so class-Inherits cases that need
# the base class in a *second* module are testable without a full vbp build.
function Invoke-SyntaxProj {
    param([array]$Sources)
    $argList = (($Sources | ForEach-Object { '"' + $_ + '"' }) -join ' ')
    $out = & cmd /c ('"' + $C3 + '" ' + $argList + ' --syntax-only 2>&1')
    $script:syntaxProjExit = $LASTEXITCODE
    return (($out | Out-String) -replace '\s+', ' ')
}

function Test-SyntaxFailMulti {
    param([string]$Name, [array]$Sources, [string]$Needle)
    $script:total++
    Write-Host -NoNewline "  [SYNTAX-FAIL] $Name ... "
    $text = Invoke-SyntaxProj $Sources
    if ($script:syntaxProjExit -ne 0 -and $text.Contains($Needle)) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        Write-Host "  expected failing compile containing: $Needle" -ForegroundColor DarkGray
        if ($Verbose) { Write-Host $text }
    }
}

# ai/022 B11/C04: --syntax-only must SUCCEED and the merged output must carry every needle
# (and none of the -Absent ones). Folding legacy header attributes is a read-only information
# channel, so "what got folded" and "what deliberately did NOT" is asserted here, not by
# an exit code (D52).
function Test-SyntaxNote {
    param([string]$Name, [array]$Sources, [array]$Needles, [array]$Absent = @())
    $script:total++
    Write-Host -NoNewline "  [SYNTAX-NOTE] $Name ... "
    $text = Invoke-SyntaxProj $Sources
    $bad = @($Needles | Where-Object { -not $text.Contains($_) })
    $hit = @($Absent | Where-Object { $text.Contains($_) })
    if ($script:syntaxProjExit -eq 0 -and $bad.Count -eq 0 -and $hit.Count -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        Write-Host ("  exit=" + $script:syntaxProjExit + " missing: " + ($bad -join ' | ') +
                    " unexpected: " + ($hit -join ' | ')) -ForegroundColor DarkGray
        if ($Verbose) { Write-Host $text }
    }
}

function Test-SyntaxMulti {
    param([string]$Name, [array]$Sources)
    $script:total++
    Write-Host -NoNewline "  [SYNTAX] $Name ... "
    $text = Invoke-SyntaxProj $Sources
    if ($script:syntaxProjExit -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        if ($Verbose) { Write-Host $text }
    }
}

# Codegen-stage probes (ai/022 B08e-6): diagnostics raised while C is being emitted never
# reach --syntax-only (driver_compile.cpp returns before codegen), and a full build would
# pay for cl.exe + link. `--emit-c` runs the whole front end plus codegen and stops there.
# 账 #491 (§11.174 收尾): `--emit-c` 的 stdout 是 C3 自己写的 UTF-8, 而 PS5.1 的
# [Console]::OutputEncoding 默认是 OEM 代码页 (中文机器 = 936) ⇒ 含中文注释的针脚在
# CI (PS5.1) 与本机 (pwsh 7, 默认 UTF-8) 判据不一致: 同一份产物一边“在”、一边“不在”，
# 而红的是**判据**不是产物 (k3100 那一轮就吃过这个: 本机 5 红 / CI 3 红)。
# 口径统一在这里: 抓 --emit-c 时把解码口顶成 UTF-8, 抓完还原 —— cl.exe 那一路的诊断
# 仍按原代码页解, 不被牵连。
function Invoke-C3EmitC {
    param([string]$ArgumentLine)
    $prevConsole = $null
    $prevOutEnc = $OutputEncoding
    try { $prevConsole = [Console]::OutputEncoding } catch { }
    try {
        try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch { }
        $OutputEncoding = New-Object System.Text.UTF8Encoding($false)
        $out = & cmd /c ('"' + $C3 + '" ' + $ArgumentLine + ' 2>&1')
        $script:lastC3Exit = $LASTEXITCODE
    } finally {
        if ($null -ne $prevConsole) { try { [Console]::OutputEncoding = $prevConsole } catch { } }
        $OutputEncoding = $prevOutEnc
    }
    return $out
}

function Invoke-CodegenProj {
    param([array]$Sources)
    $argList = (($Sources | ForEach-Object { '"' + $_ + '"' }) -join ' ')
    $out = Invoke-C3EmitC ($argList + ' --emit-c')
    $script:codegenProjExit = $script:lastC3Exit
    return (($out | Out-String) -replace '\s+', ' ')
}

function Test-CompileFail {
    param([string]$Name, [array]$Sources, [array]$Needles, [array]$Absent = @())
    $script:total++
    Write-Host -NoNewline "  [COMPILE-FAIL] $Name ... "
    $text = Invoke-CodegenProj $Sources
    $bad = @($Needles | Where-Object { -not $text.Contains($_) })
    $hit = @($Absent | Where-Object { $text.Contains($_) })
    if ($script:codegenProjExit -ne 0 -and $bad.Count -eq 0 -and $hit.Count -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        Write-Host ("  expected failing codegen containing: " + ($Needles -join ' | ') +
                    "  unexpected: " + ($hit -join ' | ')) -ForegroundColor DarkGray
        if ($Verbose) { Write-Host $text }
    }
}

# ai/028 V2: --emit-c 通路上断言"必须出现的读数" (退出码 0 + 每条 needle 都在)。
# 语义层的检查 (未声明标识符 VB3001 一族) 在 --syntax-only 上根本看不见 —— 那条通路停在
# parse 之后 —— 所以"孔里就是普通表达式"这条判据只能走 codegen 通路量。
function Test-CodegenNote {
    param([string]$Name, [array]$Sources, [array]$Needles, [array]$Absent = @())
    $script:total++
    Write-Host -NoNewline "  [CODEGEN-NOTE] $Name ... "
    $text = Invoke-CodegenProj $Sources
    $bad = @($Needles | Where-Object { -not $text.Contains($_) })
    $hit = @($Absent | Where-Object { $text.Contains($_) })
    if ($script:codegenProjExit -eq 0 -and $bad.Count -eq 0 -and $hit.Count -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host ("  exit=" + $script:codegenProjExit + " missing: " + ($bad -join ' | ') +
                    " unexpected: " + ($hit -join ' | ')) -ForegroundColor DarkGray
        if ($Verbose) { Write-Host $text }
    }
}

# 账 #78: 这一枚以前叫 Test-Compile —— 与 303 行那枚**真构建**的同名助手撞了。
# PowerShell 里后定义的赢，于是 compile 组打印着 [COMPILE]、注释写着「编译+运行」，
# 实际只跑了 --emit-c：那 10 份夹具（test_comprehensive[2].bas + 8 枚 .frm）在门里
# 一条 cl 也没编过，而且安静得没有红点。名字改成它真正做的事，构建那一枚留回 Test-Compile。
function Test-CodegenOk {
    param([string]$Name, [array]$Sources)
    $script:total++
    Write-Host -NoNewline "  [CODEGEN-OK] $Name ... "
    $text = Invoke-CodegenProj $Sources
    if ($script:codegenProjExit -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        if ($Verbose) { Write-Host $text }
    }
}

# ai/028 V1: --emit-c 的字面量形状断言 (故意不折叠空白 —— 行结构本身就是读数)。
# 多行串必须在词法出口折成「一行 C 字面量 + \r\n 转义」; 真换行若漏进 C 源码就会把一枚
# 字面量劈成两行, 于是「带字面量的行里未转义的双引号必须成对」就是这条判据的不变式。
function Test-EmitcShape {
    param([string]$Name, [array]$Sources, [array]$Needles)
    # vbp 分片: 本片不跑这例 —— 闸门必须在任何副作用之前 (建目录/起进程)。
    if (-not (Enter-VbpShard)) { return }
    $script:total++
    Write-Host -NoNewline "  [EMITC-SHAPE] $Name ... "
    $argList = (($Sources | ForEach-Object { '"' + $_ + '"' }) -join ' ')
    $out = Invoke-C3EmitC ($argList + ' --emit-c')
    $code = $script:lastC3Exit
    $raw = ($out | Out-String)
    $bad = @($Needles | Where-Object { -not $raw.Contains($_) })
    $odd = 0
    foreach ($ln in ($raw -split "`r?`n")) {
        if ($ln.Contains('vb6_BSTR_FromStr(')) {
            # 账 #419 (2026-11-07): 只数**未转义**的引号。旧写法 (?<!\\)" 把
            # `L"\\"` 的收尾引号也当成被转义（前面确实有一个 `\`），于是只要产物里有
            # 路径分隔符字面量就恒 odd=19 —— head 6be8fce3 的 CI 就是这么红的
            # (missing: 空, odd-literal-lines=19)。正确口径：引号前连续反斜杠个数为
            # 偶数才是字符串边界。
            $n = 0
            foreach ($qm in [regex]::Matches($ln, '(\\*)"')) {
                if (($qm.Groups[1].Value.Length % 2) -eq 0) { $n++ }
            }
            if ($n % 2 -ne 0) { $odd++ }
        }
    }
    if ($code -eq 0 -and $bad.Count -eq 0 -and $odd -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host ("  exit=" + $code + " missing: " + ($bad -join ' | ') +
                    " odd-literal-lines=" + $odd) -ForegroundColor DarkGray
        if ($Verbose) { Write-Host $raw }
    }
}

# Test-EmitcShape 的反面：断 --emit-c 的输出里**没有**某些形状。用在 D6 那一类改动上
# （"这一类控件不再走 OCX 晚绑定"）—— 只断"原生入口在"不够，残留的 OCX 形状会让两条路
# 并存，读数目视上全绿、发码却还在 CoCreateInstance。
function Test-EmitcAbsent {
    param([string]$Name, [array]$Sources, [array]$Needles)
    # vbp 分片: 本片不跑这例 —— 闸门必须在任何副作用之前 (建目录/起进程)。
    if (-not (Enter-VbpShard)) { return }
    $script:total++
    Write-Host -NoNewline "  [EMITC-ABSENT] $Name ... "
    $argList = (($Sources | ForEach-Object { '"' + $_ + '"' }) -join ' ')
    $out = Invoke-C3EmitC ($argList + ' --emit-c')
    $code = $script:lastC3Exit
    $raw = ($out | Out-String)
    $hit = @($Needles | Where-Object { $raw.Contains($_) })
    if ($code -eq 0 -and $hit.Count -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host ("  exit=" + $code + " 还在场: " + ($hit -join ' | ')) -ForegroundColor DarkGray
        if ($Verbose) { Write-Host $raw }
    }
}

# 账 #267: --emit-c 打到 stdout 的那份 C，必须与 C3 自己写进中间目录、cl 按 /utf-8 编的那两份 .h/.c
# **逐字节相同**。老写法是 std::cout << cgen.sourceCode() —— 而 stdout 一进进程就被 ConsoleUtf8Buf 接管，
# 句柄是**管道/文件**那一支按**控制台代码页**转字节：本机钉 936 就交 GBK，CI 交 UTF-8 —— 同一个问题两个
# 答案，其中一个还是机器的函数。诊断文本留在那一层是对的 (cmd/PowerShell 都按控制台代码页解码)，产物不该
# 跟着走。修法 = encoding.hpp 的 writeStdoutRaw 把内部 UTF-8 直接落 fwrite (stdout 是文本流，'\n' 照旧翻成
# CRLF，与 ofstream 写那两份文件的行为一致)。判据钉三件，缺一不算数：
#   ① stdout 的前 len(.h)+2+len(.c)+2 个字节 == .h + CRLF + .c + CRLF (后面只许跟 --keep-for-debug 的诊断)；
#   ② 控制台代码页钉成两档各跑一趟 (原档 + 936)，两档都必须过 ① —— 改前那一枚在 936 这档当场红；
#   ③ 产物里要有非 ASCII 字节，且能按 UTF-8 **严格**解码 (出现半个汉字就是被代码页折过) —— 缺了 ③，
#     ①② 在一枚纯 ASCII 的夹具上会空转。
function Test-EmitcByteCaliber {
    param([string]$Name, [string]$Source, [string]$ModuleBase)
    # vbp 分片: 本片不跑这例 —— 闸门必须在任何副作用之前 (建目录/起进程)。
    if (-not (Enter-VbpShard)) { return }
    $script:total++
    Write-Host -NoNewline "  [EMITC-CALIBER] $Name ... "
    $why = @()
    $orig = ((& cmd /c "chcp") -replace "[^0-9]", "")
    if (-not $orig) { $orig = "65001" }
    $cps = @($orig)
    if ($orig -ne "936") { $cps += "936" }      # 第二档：钉一个装得下汉字的非 UTF-8 代码页
    foreach ($cp in $cps) {
        $c3c = Join-Path $env:TEMP "C3C"
        $pre = @(Get-ChildItem $c3c -Directory -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
        $outF = Join-Path $env:TEMP ("c3calib_" + [guid]::NewGuid().ToString("N") + ".bin")
        & cmd /c ("chcp " + $cp + " >nul & " + '"' + $C3 + '" "' + $Source + '" --emit-c --keep-for-debug > "' + $outF + '" 2>nul') | Out-Null
        $post = @(Get-ChildItem $c3c -Directory -ErrorAction SilentlyContinue |
                  ForEach-Object { $_.FullName } | Where-Object { $pre -notcontains $_ })
        if (-not (Test-Path $outF)) { $why += ("cp=" + $cp + ": 没有产物"); continue }
        $got = [System.IO.File]::ReadAllBytes($outF)
        Remove-Item $outF -Force -ErrorAction SilentlyContinue
        if ($post.Count -ne 1) {
            $why += ("cp=" + $cp + ": 中间目录应有且只有一趟新增 (实测 " + $post.Count + ")")
        } else {
            $hF = Join-Path $post[0] ($ModuleBase + ".h")
            $cF = Join-Path $post[0] ($ModuleBase + ".c")
            if (-not (Test-Path $hF) -or -not (Test-Path $cF)) {
                $why += ("cp=" + $cp + ": 中间目录缺 " + $ModuleBase + ".h/.c")
            } else {
                $hb = [System.IO.File]::ReadAllBytes($hF)
                $cb = [System.IO.File]::ReadAllBytes($cF)
                $crlf = [byte[]](13, 10)
                $ms = New-Object System.IO.MemoryStream
                $ms.Write($hb, 0, $hb.Length); $ms.Write($crlf, 0, 2)
                $ms.Write($cb, 0, $cb.Length); $ms.Write($crlf, 0, 2)
                $want = $ms.ToArray(); $ms.Dispose()
                if ($got.Length -lt $want.Length) {
                    $why += ("cp=" + $cp + ": stdout 比那两份文件还短 (" + $got.Length + " < " + $want.Length + ")")
                } else {
                    $bad = -1
                    for ($k = 0; $k -lt $want.Length; $k++) { if ($got[$k] -ne $want[$k]) { $bad = $k; break } }
                    if ($bad -ge 0) {
                        $why += ("cp=" + $cp + ": 第 " + $bad + " 字节与中间目录那两份不同 (stdout=" +
                                 $got[$bad] + " 文件=" + $want[$bad] + ")")
                    }
                }
            }
            Remove-Item $post[0] -Recurse -Force -ErrorAction SilentlyContinue
        }
        if (@($got | Where-Object { $_ -gt 127 }).Count -eq 0) {
            $why += ("cp=" + $cp + ": 产物里没有一个非 ASCII 字节 (判据空转)")
        }
        $strict = New-Object System.Text.UTF8Encoding($false, $true)
        try { [void]$strict.GetString($got) }
        catch { $why += ("cp=" + $cp + ": 不是合法 UTF-8 (被控制台代码页折过)") }
    }
    & cmd /c ("chcp " + $orig + " >nul") | Out-Null
    if ($why.Count -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        foreach ($w in $why) { Write-Host ("    " + $w) }
    }
}
function Test-SyntaxFail {
    param([string]$Name, [string]$Source, [string]$Needle)
    $script:total++
    Write-Host -NoNewline "  [SYNTAX-FAIL] $Name ... "
    # Native stderr under SilentlyContinue is dropped by `& 2>&1`; let cmd.exe merge the
    # streams, and collapse whitespace so long diagnostics cannot be word-wrapped apart.
    $result = & cmd /c ('"' + $C3 + '" "' + $Source + '" --syntax-only 2>&1')
    $text = (($result | Out-String) -replace '\s+', ' ')
    if ($LASTEXITCODE -ne 0 -and $text.Contains($Needle)) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        Write-Host "  expected failing compile containing: $Needle" -ForegroundColor DarkGray
        if ($Verbose) { Write-Host $text }
    }
}

# ai/022 B11/C02: CoClass identity assertions. The resolver prints one info line per block on
# stderr -- note-level *diagnostics* cannot be the surface here, because Diagnostics::toString()
# is only dumped when a stage fails, so a note never reaches a successful compile (ai/022 D46).
function Invoke-IdentityText {
    param([string]$Proj)
    $out = & cmd /c ('"' + $C3 + '" "' + $Proj + '" --syntax-only 2>&1')
    $script:identityExit = $LASTEXITCODE
    return (((@($out | Where-Object { "$_" -match 'identity:' })) | Out-String) -replace '\s+', ' ')
}

function Test-IdentityNote {
    param([string]$Name, [string]$Proj, [array]$Needles)
    $script:total++
    Write-Host -NoNewline "  [IDENTITY] $Name ... "
    $text = Invoke-IdentityText $Proj
    $bad = @($Needles | Where-Object { -not $text.Contains($_) })
    if ($script:identityExit -eq 0 -and $bad.Count -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        Write-Host ("  exit=" + $script:identityExit + " missing: " + ($bad -join ' | ')) -ForegroundColor DarkGray
        if ($Verbose) { Write-Host $text }
    }
}

function Test-IdentityStable {
    param([string]$Name, [string]$Proj)
    $script:total++
    Write-Host -NoNewline "  [IDENTITY] $Name ... "
    $a = Invoke-IdentityText $Proj
    $b = Invoke-IdentityText $Proj
    if ($a.Length -gt 0 -and $a -ceq $b) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        Write-Host "  two runs of the same project differ (or printed nothing)" -ForegroundColor DarkGray
    }
}

function Test-Syntax {
    param([string]$Name, [string]$Source)
    $script:total++
    Write-Host -NoNewline "  [SYNTAX] $Name ... "
    
    $result = & $C3 $Source --syntax-only 2>&1
    if ($LASTEXITCODE -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        if ($Verbose) { Write-Host ($result | Out-String) }
    }
}

# ai/023 S01: vbp-level negative case. The package hard checks run in driver stage 0
# (before the pipeline), so --syntax-only is enough: compile must FAIL and the output
# must contain the given ASCII needle.
# ai/030 T30-A: 内容寻址 obj store 的判据。用例跑在自己的 store 里 (C3 的缓存根取自
# %LOCALAPPDATA%，拿不到才退回 <outputDir>/.c3obj)，于是这几条能精确断、不受机器上历史
# 缓存摆布：空 store 首编必全 miss、次编必全命中 (缓存真跨构建复用)、换 -O 2 之后 RTL 那一族
# 仍是一格不多 (RTL 的编译档与用户 -O 解耦) 而用户码必须多占一格 (键确实跟着优化档走)、
# 三臂产物跑起来 stdout 逐字相同 (命中不改产物 —— 这条才是"敢默认开"的前提)。
# 本机实测：冷编 24.5 s / 全命中 2.9 s / 换 -O 2 6.5 s / 换架构 x86 24.6 s。
# objcache .inc 依赖跟踪 (本刀): 三臂还各读一个 frag=<n> —— 本轮纳入键的**函数体片段**
# (.inc) 数。只收 .h 时这个字段根本不打印 (= -1) ⇒ 该判据直接红。三臂值必须一致且 >0，
# 配合下面原有的「第二次全命中」一起钉住两条: ① .inc 真的进了键; ② 没有把不稳定的东西
# 塞进键导致每次都全 miss。FIX-010 前三轮 CI 红、本机全绿的真因就是 .inc 没进键。
function Test-ObjCache {
    param([string]$Name, [string]$Source)
    # vbp 分片: 本片不跑这例 —— 闸门必须在任何副作用之前 (建目录/起进程)。
    if (-not (Enter-VbpShard)) { return }
    $script:total++
    Write-Host -NoNewline "  [OBJCACHE] $Name ... "
    $reasons = @()
    $outs = @('', '', '')
    $rtl = @('', '', ''); $usr = @('', '', '')
    $frags = @(-1, -1, -1)
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($Source)

    $sandbox = Join-Path $OutDir ("{0}_store" -f $Name)
    if (Test-Path $sandbox) { Remove-Item -Recurse -Force $sandbox }
    New-Item -ItemType Directory -Force -Path $sandbox | Out-Null
    $ladSaved = $env:LOCALAPPDATA
    $env:LOCALAPPDATA = $sandbox
    try {
        for ($i = 0; $i -lt 3; $i++) {
            # NB: 别拿 @(@(), @(), @('-O','2')) 枚举三臂 —— PS 把里面的空数组压平, 三臂会
            # 悄悄变成 "-O" / "2" / 无 (踩过)。
            $extra = @()
            if ($i -eq 2) { $extra = @('-O', '2') }
            $dir = Join-Path $OutDir ("{0}_{1}" -f $Name, $i)
            if (Test-Path $dir) { Remove-Item -Recurse -Force $dir }
            New-Item -ItemType Directory -Force -Path $dir | Out-Null
            $c3Args = @($Source, '--output-dir', $dir, '--incremental') + $extra
            $log = (& $C3 @c3Args 2>&1) | Out-String
            if ($LASTEXITCODE -ne 0) { $reasons += ("build{0} rc={1}" -f $i, $LASTEXITCODE); continue }
            $m = [regex]::Match($log, 'OBJCACHE rtl=(\d+)/(\d+) user=(\d+)/(\d+)')
            if (-not $m.Success) { $reasons += ("build{0} 没读到 OBJCACHE 读数" -f $i); continue }
            $rtl[$i] = ('{0}/{1}' -f [int]$m.Groups[1].Value, [int]$m.Groups[2].Value)
            $usr[$i] = ('{0}/{1}' -f [int]$m.Groups[3].Value, [int]$m.Groups[4].Value)
            $fm = [regex]::Match($log, 'frag=(\d+)')
            if ($fm.Success) { $frags[$i] = [int]$fm.Groups[1].Value }
            $exe = Join-Path $dir ($stem + '.exe')
            if (-not (Test-Path $exe)) { $reasons += ("build{0} 无 exe" -f $i); continue }
            $run = Invoke-TestExe -ExePath $exe -WorkDir $dir -Name ("{0}run{1}" -f $Name, $i)
            if (-not $run.Ok) { $reasons += ("build{0} 跑失败 {1}" -f $i, $run.Detail); continue }
            $outs[$i] = ($run.Output -join "`n")
        }
    } finally {
        $env:LOCALAPPDATA = $ladSaved
    }

    # 每个源占几格: 键 = 去掉尾部 _<hex> 之后的源名。
    $store = Join-Path (Join-Path $sandbox 'C3') 'objcache'
    $nUser = -1; $nRtl = 0
    if (Test-Path $store) {
        $slots = @{}
        foreach ($f in [System.IO.Directory]::GetFiles($store)) {
            $mm = [regex]::Match([System.IO.Path]::GetFileName($f), '^(.+)_[0-9a-f]{8,}\.obj$')
            if (-not $mm.Success) { continue }
            $k = $mm.Groups[1].Value
            if ($slots.ContainsKey($k)) { $slots[$k] = $slots[$k] + 1 } else { $slots[$k] = 1 }
        }
        foreach ($k in $slots.Keys) {
            if ($k -eq $stem) { $nUser = $slots[$k] }
            elseif ($k -like 'vb6rtl*') { if ($slots[$k] -gt $nRtl) { $nRtl = $slots[$k] } }
        }
    }
    $a = @($rtl[0].Split('/'))

    if ($reasons.Count -eq 0) {
        if ($a.Count -ne 2 -or [int]$a[1] -le 0) { $reasons += 'RTL 计数读不到 (读数形状变了?)' }
        elseif ([int]$a[0] -ne 0) { $reasons += ("空 store 第一次竟命中 {0}" -f $rtl[0]) }
        elseif ($frags[0] -le 0 -or $frags[0] -ne $frags[1] -or $frags[1] -ne $frags[2]) {
            $reasons += ("frag 读数 {0}/{1}/{2} 异常 (期望 >0 且三臂一致: .inc 没进键?)" -f $frags[0], $frags[1], $frags[2])
        }
        elseif ($rtl[1] -ne ('{0}/{0}' -f $a[1])) { $reasons += ("第二次没全命中: {0}" -f $rtl[1]) }
        elseif ($rtl[2] -ne $rtl[1]) { $reasons += ("-O 2 之后 RTL 变了: {0} (解耦破了)" -f $rtl[2]) }
        elseif ([int](@($usr[2].Split('/'))[0]) -ne 0) { $reasons += ("-O 2 竟复用了 /O0 的用户码 obj: {0}" -f $usr[2]) }
        elseif ($nRtl -ne 1) { $reasons += ("RTL 占了 {0} 格 (与用户 -O 无关, 该只 1 格)" -f $nRtl) }
        elseif ($nUser -ne 2) { $reasons += ("用户码 {1}.c 占了 {0} 格 (该是 /O0 与 /O2 两格)" -f $nUser, $stem) }
        elseif ($outs[0] -ne $outs[1] -or $outs[1] -ne $outs[2]) { $reasons += '三臂产物输出不一致 (命中改了产物)' }
    }
    if ($reasons.Count -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host ("FAIL: " + ($reasons -join ' | ')) -ForegroundColor Red
        if ($Verbose) { Write-Host ("  rtl=" + ($rtl -join ' ') + " user=" + ($usr -join ' ') + " frag=" + ($frags -join '/')) }
    }
}

# ai/030 §九 欠账②: 失效负控 —— 「改源内容 (且动到生成的公开面) ⇒ 该格与依赖它的模块格
# 一起失效, RTL 不动; 复编回到全命中」。夹具用两模块的 M6Test (MathHelper), MainApp.c
# include MathHelper.h ⇒ 改 MathHelper 的公开面必须至少打掉两格 (hits <= total-2)。
# 绝不改 tests\ 下的原件: vbp 与两个 .bas 先拷进沙箱再动刀。
function Test-ObjCacheInvalidate {
    param([string]$Name)
    if (-not (Enter-VbpShard)) { return }
    $script:total++
    Write-Host -NoNewline "  [OBJCACHE-NEG] $Name ... "
    $reasons = @()
    $sandbox = Join-Path $OutDir ("{0}_store" -f $Name)
    if (Test-Path $sandbox) { Remove-Item -Recurse -Force $sandbox }
    $src = Join-Path $sandbox 'src'
    New-Item -ItemType Directory -Force -Path $src | Out-Null
    foreach ($f in @('M6Test.vbp', 'm6_math.bas', 'm6_main.bas')) {
        Copy-Item -LiteralPath (Join-Path $Tests $f) -Destination (Join-Path $src $f) -Force
    }
    $ladSaved = $env:LOCALAPPDATA
    $env:LOCALAPPDATA = $sandbox
    $hits = @()
    try {
        for ($i = 0; $i -lt 4; $i++) {
            if ($i -eq 2) {
                Add-Content -LiteralPath (Join-Path $src 'm6_math.bas') -Value "Public Function M6NegProbe() As Long`r`n    M6NegProbe = 7`r`nEnd Function"
            }
            $dir = Join-Path $OutDir ("{0}_{1}" -f $Name, $i)
            if (Test-Path $dir) { Remove-Item -Recurse -Force $dir }
            New-Item -ItemType Directory -Force -Path $dir | Out-Null
            $log = (& $C3 (Join-Path $src 'M6Test.vbp') '--output-dir' $dir '--incremental' 2>&1) | Out-String
            if ($LASTEXITCODE -ne 0) { $reasons += ("build{0} rc={1}" -f $i, $LASTEXITCODE); continue }
            $m = [regex]::Match($log, 'OBJCACHE rtl=(\d+)/(\d+) user=(\d+)/(\d+)')
            if (-not $m.Success) { $reasons += ("build{0} 没读到 OBJCACHE" -f $i); continue }
            $hits += , @([int]$m.Groups[3].Value, [int]$m.Groups[4].Value,
                         [int]$m.Groups[1].Value, [int]$m.Groups[2].Value)
            $exe = Join-Path $dir 'M6Test.exe'
            if (-not (Test-Path $exe)) { $reasons += ("build{0} 无 exe" -f $i); continue }
            $run = Invoke-TestExe -ExePath $exe -WorkDir $dir -Name ("{0}run{1}" -f $Name, $i)
            if (-not $run.Ok) { $reasons += ("build{0} 跑失败 {1}" -f $i, $run.Detail) }
        }
    } finally {
        $env:LOCALAPPDATA = $ladSaved
    }
    if ($reasons.Count -eq 0) {
        if ($hits.Count -ne 4) { $reasons += ('四臂读数缺') }
        elseif ($hits[0][0] -ne 0) { $reasons += ("空 store 第一次竟有用户码命中: {0}/{1}" -f $hits[0][0], $hits[0][1]) }
        elseif ($hits[1][0] -ne $hits[1][1]) { $reasons += ("第二次没全命中: {0}/{1}" -f $hits[1][0], $hits[1][1]) }
        elseif ($hits[2][2] -ne $hits[2][3]) { $reasons += ("改源之后 RTL 竟失效: {0}/{1}" -f $hits[2][2], $hits[2][3]) }
        elseif ($hits[2][0] -gt ($hits[2][1] - 2)) {
            $reasons += ("改公开面后用户码只掉 {0} 格 (该 >=2: 自身 + include 依赖者)" -f ($hits[2][1] - $hits[2][0]))
        }
        elseif ($hits[3][0] -ne $hits[3][1]) { $reasons += ("复编没回全命中: {0}/{1}" -f $hits[3][0], $hits[3][1]) }
    }
    if ($reasons.Count -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host ("FAIL: " + ($reasons -join ' | ')) -ForegroundColor Red
        if ($Verbose) { Write-Host ("  hits=" + (($hits | ForEach-Object { $_ -join '/' }) -join ' ')) }
    }
}

# ai/030 §九 欠账①: store 淘汰 —— C3_OBJCACHE_CAP_MB=1 压到 1MB: 一次构建把 80+ 个 RTL obj
# 灌进 store 后应被裁回上限内 (跑到 80%), 且产物照常。上限默认 2 GiB, 只在测试里压小。
function Test-ObjCacheEvict {
    param([string]$Name, [string]$Source)
    if (-not (Enter-VbpShard)) { return }
    $script:total++
    Write-Host -NoNewline "  [OBJCACHE-CAP] $Name ... "
    $reasons = @()
    $sandbox = Join-Path $OutDir ("{0}_store" -f $Name)
    if (Test-Path $sandbox) { Remove-Item -Recurse -Force $sandbox }
    New-Item -ItemType Directory -Force -Path $sandbox | Out-Null
    $dir = Join-Path $OutDir ("{0}_0" -f $Name)
    if (Test-Path $dir) { Remove-Item -Recurse -Force $dir }
    New-Item -ItemType Directory -Force -Path $dir | Out-Null
    $ladSaved = $env:LOCALAPPDATA
    $capSaved = $env:C3_OBJCACHE_CAP_MB
    $env:LOCALAPPDATA = $sandbox
    $env:C3_OBJCACHE_CAP_MB = '1'
    try {
        $log = (& $C3 $Source '--output-dir' $dir '--incremental' 2>&1) | Out-String
        if ($LASTEXITCODE -ne 0) { $reasons += ("rc={0}" -f $LASTEXITCODE) }
    } finally {
        $env:LOCALAPPDATA = $ladSaved
        $env:C3_OBJCACHE_CAP_MB = $capSaved
    }
    $store = Join-Path (Join-Path $sandbox 'C3') 'objcache'
    if (-not (Test-Path $store)) {
        $reasons += 'store 不存在 (没走增量路?)'
    } else {
        $sum = (Get-ChildItem $store -File -ErrorAction SilentlyContinue |
                Measure-Object -Property Length -Sum).Sum
        if ($null -eq $sum) { $sum = 0 }
        if ($sum -gt 1100000) { $reasons += ("store {0} 字节 > 1MB 上限 (淘汰没跑?)" -f [int]$sum) }
    }
    $exe = Join-Path $dir 'hello.exe'
    if (-not (Test-Path $exe)) { $reasons += '无 exe' }
    if ($reasons.Count -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host ("FAIL: " + ($reasons -join ' | ')) -ForegroundColor Red
    }
}

function Test-VbpFail {
    param([string]$Name, [string]$VbpFile, [string]$Needle)
    $script:total++
    Write-Host -NoNewline "  [VBP-FAIL] $Name ... "
    $result = & cmd /c ('"' + $C3 + '" "' + $VbpFile + '" --syntax-only 2>&1')
    $text = (($result | Out-String) -replace '\s+', ' ')
    if ($LASTEXITCODE -ne 0 -and $text.Contains($Needle)) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        Write-Host "  expected failing compile containing: $Needle" -ForegroundColor DarkGray
        if ($Verbose) { Write-Host $text }
    }
}

# ai/023 S03: vbp-level negative case that only surfaces in the FULL pipeline
# (package export boundary fires at visit time / stage 3.5, not syntax-only).
function Test-VbpBuildFail {
    param([string]$Name, [string]$VbpFile, [string]$Needle)
    $script:total++
    Write-Host -NoNewline "  [VBP-BUILD-FAIL] $Name ... "
    $result = & cmd /c ('"' + $C3 + '" "' + $VbpFile + '" --output-dir "' + $OutDir + '" 2>&1')
    $text = (($result | Out-String) -replace '\s+', ' ')
    if ($LASTEXITCODE -ne 0 -and $text.Contains($Needle)) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        Write-Host "  expected failing build containing: $Needle" -ForegroundColor DarkGray
        if ($Verbose) { Write-Host $text }
    }
}

# ai/023 S05: build must SUCCEED but emit the given warning text (D7: 校验不拒收,
# 警告必须可见 —— 成功路径吞警告的坑在 S01 已修, 本用例防回归).
# 账 #187: 真工程「编得过、链得动、出得了 exe」的正面积。三个 helper 各管一头 ——
# Test-Vbp 要跑起来并校验输出（这些第三方工程没有自退出口，CI 里会一直挂着）、
# Test-VbpBuildFail 只钉"必须红"，中间那一格"必须绿"以前没人管：本轮 #188/#190/#191 三刀
# 全落在 Charts 2020 的 UC 子工程上，而它们压根不在任何清单里，每次都靠手工真编译才看得见
# （ucChartBar 的 LNK2019 就是手工编译才抓到的 —— 编不过的东西在门禁里连"红"都算不上，是根本不存在）。
# 输出目录**按用例隔离**：这四份 .vbp 的 ExeName32 全写着 Proyecto1.exe，共用 $OutDir 会互相盖掉
# （#166 那条"exe 名有两个权威"的姊妹坑：名字修对了还会串味）。先删干净再编，
# 免得 Test-Path 命中上一轮的旧 exe —— 记忆里那条教训原话是「Test-Path $exe 不是构建成功的判据」。
# 红的用例必须自带诊断：Test-VbpBuild 的 stdout 只有 C3 那几行「编译失败 (exit code 2)」，
# 真正的 cl/link 报错只落在 outputDir/c3-error.log 里 (driver_compile.cpp:791/:801 -> writeErrorLog,
# 而 msvc_driver.cpp:416 把 cl/link 的整段输出也写进同一个文件)，CI 的工件通配符
# (output/**/*.out|*.err|*.txt|*.dat|scores.txt) 收不到这个文件名 ⇒ 门上只剩一行 FAIL rc=1 exe=False，
# 本地两台都编得过时只能猜 (2026-10-06 的 olecon 就是这么卡的)。
# 只挑报错行、别摊尾巴：本地实物 (b475 一枚刻意失败的工程) 量过，那 264 行里绝大部分是 RTL 的
# C4819/C5105/C4028 警告，摊 40 行尾巴只会把 LNK/error 那几行挤出去。
function Show-BuildErrorLog {
    param([string]$Dir)
    $logPath = Join-Path $Dir "c3-error.log"
    if (-not (Test-Path $logPath)) {
        Write-Host ("    [diag] no c3-error.log under " + $Dir) -ForegroundColor DarkGray
        return
    }
    $lines = @(Get-Content -LiteralPath $logPath -ErrorAction SilentlyContinue)
    Write-Host ("    [diag] c3-error.log lines=" + $lines.Count) -ForegroundColor DarkGray
    $bad = @($lines | Where-Object { $_ -match '(error C[0-9]{4}|: error |fatal error|LNK[0-9]{4}|unresolved external|=== C3 Diagnostics)' })
    Write-Host ("    [diag] error-ish lines=" + $bad.Count + " (first 25):") -ForegroundColor DarkGray
    foreach ($ln in ($bad | Select-Object -First 25)) { Write-Host ("      " + $ln) -ForegroundColor DarkGray }
    if ($bad.Count -eq 0) { foreach ($ln in ($lines | Select-Object -Last 15)) { Write-Host ("      " + $ln) -ForegroundColor DarkGray } }
}

# === Codejock 资产探测 (vbp#7 guisample; 2026-11-04) ===
# 三档口径 (用户拍板):
#   资产**可用**   → 必须编, 任何失败都是 FAIL;
#   资产**缺失**   → SKIP (harness exit 2, CI 侧只出 ::warning:: 不上红);
#   探测**抛异常** → FAIL —— "探测出错"不许被当成"缺资产"。
#
# "可用"照 C3 真实的取用路径 (src\driver\driver_compile.cpp 对 Object= 的处理), 两条各算数:
#   ① .vbp 目录下有同名 OCX 文件 —— C3 对已存在的 Object 文件直接按路径 LoadTypeLib;
#   ② 或 HKCR\TypeLib\{LibID} 里有一条 Win32 路径且该文件真实存在 —— C3 走 loadByClsid 的注册表查。
# 期望版本**只用于报"缺什么"**, 不作为可用判据: 本机实测注册键是 14.3 而文件名是 v20.3.0,
# C3 并不按 .vbp 的 #20.3# 钉 TypeLib 版本 —— 拿它当门禁会在有资产的机器上误红。
function Get-CodejockVbpRefs {
    param([string]$VbpFile)
    $refs = @()
    foreach ($ln in @(Get-Content -LiteralPath $VbpFile -ErrorAction Stop)) {
        if ($ln -match '^\s*Object=(\{[0-9A-Fa-f\-]+\})#([^#]+)#\d+;\s*(.+?)\s*$') {
            if ($Matches[3] -like 'Codejock.*') {
                $refs += [pscustomobject]@{ LibId = $Matches[1]; Ver = $Matches[2]; File = $Matches[3] }
            }
        }
    }
    return $refs
}

function Test-TypeLibRegistered {
    param([string]$LibId)
    $root = 'Registry::HKEY_CLASSES_ROOT\TypeLib\' + $LibId
    if (-not (Test-Path -LiteralPath $root)) { return $false }
    foreach ($v in @(Get-ChildItem -LiteralPath $root -ErrorAction Stop)) {
        $p32 = Join-Path $v.PSPath '0\Win32'
        if (Test-Path -LiteralPath $p32) {
            $val = [string](Get-Item -LiteralPath $p32 -ErrorAction Stop).GetValue('')
            if ($val -and (Test-Path -LiteralPath $val)) { return $true }
        }
    }
    return $false
}

function Test-CodejockAssets {
    param([string]$VbpFile)
    try {
        $refs = @(Get-CodejockVbpRefs -VbpFile $VbpFile)
        if ($refs.Count -eq 0) {
            return @{ State = "error"; Detail = ("在 " + $VbpFile + " 里没解析到任何 Codejock Object= 行 (工程变了? 探测口径要跟着改)") }
        }
        $srcDir = Split-Path -Parent $VbpFile
        $missing = @()
        foreach ($r in $refs) {
            $hasFile = Test-Path -LiteralPath (Join-Path $srcDir $r.File)
            $hasReg = Test-TypeLibRegistered -LibId $r.LibId
            if (-not $hasFile -and -not $hasReg) {
                $missing += ("{0} / {1} (期望 {2}): 文件不在 {3}, 且 HKCR\TypeLib 无指向存在文件的注册" -f $r.LibId, $r.File, $r.Ver, $srcDir)
            }
        }
        if ($missing.Count -gt 0) {
            return @{ State = "missing"; Detail = ("缺 " + $missing.Count + "/" + $refs.Count + " 个 Codejock 类型库: " + ($missing -join "; ")) }
        }
        return @{ State = "available"; Detail = ("OK (" + $refs.Count + " 个 Codejock 类型库可用)") }
    } catch {
        return @{ State = "error"; Detail = ("资产探测抛异常: " + $_.Exception.Message) }
    }
}

$script:CodejockProbe = $null
$script:CodejockSkipped = $false

# 反向守卫: SKIP 只允许发生在"探测确认缺失"时。资产可用 / 探测异常却出现 SKIP = 红。
# 它读的是探测那一刻记下的状态与 SKIP 标记，不依赖 skip 分支怎么写 —— 以后有人把
# SKIP 条件写宽 (例如"编不过也跳过")，这条会立刻红。
function Assert-CodejockSkipInvariant {
    if (-not $script:CodejockProbe) { return }   # 本分片没跑到 guisample, 不判
    $script:total++
    Write-Host -NoNewline "  [GUARD] codejock_skip_invariant ... "
    $state = [string]$script:CodejockProbe.State
    if ($state -eq "missing" -and -not $script:CodejockSkipped) {
        $script:fail++
        Write-Host "FAIL (探测说缺失, 却没有 SKIP —— 缺失口径与 skip 分支脱节)" -ForegroundColor Red
        return
    }
    if ($state -ne "missing" -and $script:CodejockSkipped) {
        $script:fail++
        Write-Host ("FAIL (资产状态 " + $state + " 却走了 SKIP: " + $script:CodejockProbe.Detail + ")") -ForegroundColor Red
        return
    }
    $script:pass++
    Write-Host ("PASS (state=" + $state + ")") -ForegroundColor Green
}

function Test-VbpBuild {
    param([string]$Name, [string]$VbpFile, [string]$Arch = "", [switch]$RequiresCodejock,
          [string]$AssetDir = "", [string[]]$AssetFile = @(), [string[]]$PixelAssert = @())
    $script:total++
    if (-not (Enter-VbpShard)) { return }
    Write-Host -NoNewline "  [VBP-BUILD] $Name ... "
    if ($RequiresCodejock) {
        # 判定放在任何副作用 (清目录 / 真编译) 之前: 缺资产时不留半截 build_ 目录。
        $probe = Test-CodejockAssets -VbpFile $VbpFile
        $script:CodejockProbe = $probe
        if ($probe.State -eq "error") {
            $script:fail++
            Write-Host ("FAIL (" + $probe.Detail + ")") -ForegroundColor Red
            return
        }
        if ($probe.State -eq "missing") {
            $script:skip++
            $script:CodejockSkipped = $true
            Write-Host ("SKIP (" + $probe.Detail + ")") -ForegroundColor Yellow
            return
        }
    }
    $buildDir = Join-Path $OutDir ("build_" + $Name)
    if (Test-Path $buildDir) { Remove-Item -Recurse -Force $buildDir }
    New-Item -ItemType Directory -Force -Path $buildDir | Out-Null
    $argList = '"' + $VbpFile + '" --output-dir "' + $buildDir + '"'
    if ($Arch -ne "") { $argList += " --arch " + $Arch }
    $result = & cmd /c ('"' + $C3 + '" ' + $argList + ' 2>&1')
    $text = (($result | Out-String) -replace '\s+', ' ')
    $rc = $LASTEXITCODE
    $exePath = Join-Path $buildDir ((Resolve-VbpExeBase -VbpFile $VbpFile) + ".exe")
    if ($rc -eq 0 -and (Test-Path $exePath)) {
        # 工程目录下的资产子目录 (如 ucTreeView 的 img\) 要跟着产物走: 像素夹具跑的是
        # 产物自己的 App.Path\img, 不拷就一个图标都取不到 (那不是代码缺陷, 是夹具缺资产)。
        if ($AssetDir -ne "") {
            $aSrc = Join-Path (Split-Path $VbpFile -Parent) $AssetDir
            $aDst = Join-Path $buildDir $AssetDir
            if (Test-Path $aSrc) {
                if (Test-Path $aDst) { Remove-Item -Recurse -Force $aDst }
                Copy-Item -Recurse -Force $aSrc $aDst
            }
        }
        # 单文件资产 (如 ucTreeView 的 ejemplo.xml): 代码里按 App.Path & "\<名>" 读,
        # 产物目录没有它 ⇒ Load 返回 False ⇒ 点了按钮什么也不发生 (夹具缺资产, 不是代码缺陷)。
        foreach ($af in $AssetFile) {
            if ($af -ne "") {
                $fSrc = Join-Path (Split-Path $VbpFile -Parent) $af
                $fDst = Join-Path $buildDir $af
                if (Test-Path $fSrc) { Copy-Item -Force $fSrc $fDst }
            }
        }
        $script:pass++
        Write-Host ("PASS (" + (Get-Item $exePath).Length + " bytes)") -ForegroundColor Green
        # 可选像素判据 (口径与 $Cases 里的 PixelAssert 一致: rc 0=PASS 2=SKIP 其余=FAIL;
        # 旧行为必须红 —— 判据脚本自己不认"整块灰底"为通过)。
        if ($PixelAssert.Count -gt 0) {
            $pxDir = Join-Path $buildDir "pixels"
            foreach ($pxRel in $PixelAssert) {
                $pxScript = Join-Path $Tests ([string]$pxRel)
                $pxTag = [System.IO.Path]::GetFileName([string]$pxRel)
                $pxRc = 1; $pxText = ""
                try {
                    $pxText = (& powershell -NoProfile -ExecutionPolicy Bypass -File $pxScript -Exe $exePath -OutDir $pxDir -Sec 10 2>&1 | Out-String).Trim()
                    $pxRc = $LASTEXITCODE
                } catch {
                    $pxText = "夹具异常: " + $_.Exception.Message
                    $pxRc = 1
                }
                if ($pxRc -eq 0) {
                    Write-Host ("    pixels: " + $pxText) -ForegroundColor DarkGray
                } elseif ($pxRc -eq 2) {
                    $script:pass--
                    $script:skip++
                    Write-Host ("    pixels SKIP: " + $pxText) -ForegroundColor Yellow
                } else {
                    $script:pass--
                    $script:fail++
                    # 用例行格式 ([类别] 名 ... 读数) 是 ci.yml 那个命名 matcher 唯一的入口;
                    # 以前这行写的是 "    pixels FAIL [x]: ..." —— 不在 matcher 里, 于是 vbp #3
                    # 明明 tally 到 1 个 FAIL, 注解却报 "naming found only 0"。改成用例行本身。
                    Write-Host ("  [PIXELS] " + $pxTag + " ... FAIL (" + $pxText + ")") -ForegroundColor Red
                }
            }
        }
    } else {
        $script:fail++
        Write-Host ("FAIL rc=" + $rc + " exe=" + (Test-Path $exePath)) -ForegroundColor Red
        Write-Host ("    找的是 " + $exePath) -ForegroundColor DarkGray
        if ($Verbose) { Write-Host $text }
        Show-BuildErrorLog $buildDir
    }
}

function Test-VbpWarn {
    param([string]$Name, [string]$VbpFile, [string]$Needle)
    $script:total++
    Write-Host -NoNewline "  [VBP-WARN] $Name ... "
    $result = & cmd /c ('"' + $C3 + '" "' + $VbpFile + '" --output-dir "' + $OutDir + '" 2>&1')
    $text = (($result | Out-String) -replace '\s+', ' ')
    if ($LASTEXITCODE -eq 0 -and $text.Contains($Needle)) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        Write-Host "  expected successful build containing: $Needle" -ForegroundColor DarkGray
        if ($Verbose) { Write-Host $text }
    }
}

# === 窗体图标落在产物的资源目录里 (账 #305 第328刀) ===
# 这一族的判据不在发码里 —— `--emit-c` 一个字都看不见资源，只有真链接出来的那台 exe 作数。
# 尺住在 scripts/check_form_icon_resources.ps1：打开 PE 的 .rsrc，数 RT_ICON 的 id/长度，
# 再校验组里点到的每一帧都在、长度对得上。两条来路各验一档 = 正证 + 反面证人。
function Test-FormIconResources {
    if (-not (Enter-VbpShard)) { return }
    # 文件名写在本函数体内：R1/R1b 那两道 census 按「被裸调用的 Test-* 体内出现 check_*.ps1」认覆盖面。
    $ruler = Join-Path $Root "scripts\check_form_icon_resources.ps1"
    $cases = @(
        @("balloon_icon_project", "$Tests\BalloonTooltips\prjBalloonTooltips.vbp", "BalloonTooltips", "30001=744,30002=296", 34),
        @("sbevent_icon_default", "$Tests\c29statusbarevt\SbEvent.vbp", "SbEvent", "30001=304,30002=744,30003=296", 48)
    )
    foreach ($c in $cases) {
        $name = $c[0]; $vbp = $c[1]; $exeNm = $c[2]; $expect = $c[3]; $grpSize = $c[4]
        $script:total++   # 一枚用例 = 一次真链接 + 一次读资源，计数按用例走
        Write-Host -NoNewline ("  [VBP-ICON] " + $name + " ... ")
        $buildDir = Join-Path $OutDir ("icon_" + $name)
        if (Test-Path $buildDir) { Remove-Item -Recurse -Force $buildDir }
        New-Item -ItemType Directory -Force -Path $buildDir | Out-Null
        $argList = '"' + $vbp + '" --output-dir "' + $buildDir + '"'
        $null = & cmd /c ('"' + $C3 + '" ' + $argList + ' 2>&1')
        $rc = $LASTEXITCODE
        $exePath = Join-Path $buildDir ($exeNm + ".exe")
        if ($rc -ne 0 -or -not (Test-Path $exePath)) {
            $script:fail++
            Write-Host ("FAIL build rc=" + $rc + " exe=" + (Test-Path $exePath)) -ForegroundColor Red
            continue
        }
        $psExe = "powershell"
        $ps7 = Get-Command pwsh -ErrorAction SilentlyContinue
        if ($ps7) { $psExe = $ps7.Source }
        $out = & $psExe -NoProfile -ExecutionPolicy Bypass -File $ruler -Exe $exePath -Expect $expect -ExpectGroupSize $grpSize 2>&1
        if ($LASTEXITCODE -eq 0) {
            $script:pass++
            Write-Host "PASS" -ForegroundColor Green
        } else {
            $script:fail++
            Write-Host "FAIL" -ForegroundColor Red
            $out | Select-Object -Last 8 | ForEach-Object { Write-Host "  $_" }
        }
    }
}

# ai/023 S05/S06: generic CLI check — exit 0 and output contains needle.
function Test-CliOk {
    param([string]$Name, [string[]]$C3Args, [string]$Needle, [string]$ShardGroup = "")
    # vbp 分片: 本片不跑这例 —— 闸门必须在任何副作用之前 (建目录/起进程)。
    if (-not (Enter-VbpShard -Group $ShardGroup)) { return }
    $script:total++
    Write-Host -NoNewline "  [CLI] $Name ... "
    $result = & cmd /c (('"' + $C3 + '" ' + ($C3Args -join ' ') + ' 2>&1'))
    $text = (($result | Out-String) -replace '\s+', ' ')
    if ($LASTEXITCODE -eq 0 -and $text.Contains($Needle)) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        Write-Host "  expected exit 0 containing: $Needle" -ForegroundColor DarkGray
        if ($Verbose) { Write-Host $text }
    }
}

# ai/023 S06: pack -> unpack -> every file byte-identical (acceptance: 逐文件 cmp).
function Test-PackRoundtrip {
    param([string]$Name, [string]$PkgDir)
    $script:total++
    Write-Host -NoNewline "  [PACK-RT] $Name ... "
    $tmp = Join-Path $OutDir ("packrt_" + [guid]::NewGuid().ToString("N").Substring(0,8))
    try {
        New-Item -ItemType Directory -Path $tmp | Out-Null
        Copy-Item -Recurse -Path "$PkgDir\*" -Destination $tmp
        & cmd /c (('"' + $C3 + '" --pack "' + $tmp + '" 2>&1')) | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "pack failed" }
        $pkgFile = Get-ChildItem -Path $tmp -Filter "*.c3pkg" | Select-Object -First 1
        if (-not $pkgFile) { throw "no .c3pkg produced" }
        $outDir = Join-Path $tmp "unpacked"
        & cmd /c (('"' + $C3 + '" --unpack "' + $pkgFile.FullName + '" --output-dir "' + $outDir + '" 2>&1')) | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "unpack failed" }
        foreach ($f in (Get-ChildItem -Path $PkgDir -File)) {
            if ($f.Extension -eq ".c3pkg") { continue }
            $srcHash = (Get-FileHash -Algorithm SHA1 $f.FullName).Hash
            $dst = Join-Path $outDir $f.Name
            if (-not (Test-Path $dst)) { throw "missing after unpack: $($f.Name)" }
            $dstHash = (Get-FileHash -Algorithm SHA1 $dst).Hash
            if ($srcHash -ne $dstHash) { throw "content differs: $($f.Name)" }
        }
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } catch {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        Write-Host "  $($_.Exception.Message)" -ForegroundColor DarkGray
    } finally {
        if (Test-Path $tmp) { Remove-Item -Recurse -Force $tmp }
    }
}

# =============================================
# 语法检查: 用 -syntax-only 验证源码合法性; 未生成目标时仍计为通过
# =============================================

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  C3 Compiler Test Suite" -ForegroundColor Cyan
Write-Host "  $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# --- 语法测试 (--syntax-only) ---
# 说明 C3.exe 的构建链路: "源文件.bas -> 中间C -> cl/link -> 可执行文件"
# 参考 tests_github\t0_cases\smoke.bas (内含防呆提醒: 运行中弹 MsgBox 的用例需获得前台焦点)
if ($Category -in @("all", "smoke")) {
    Write-Host "--- Smoke Test (C3.exe end-to-end) ---" -ForegroundColor Yellow

    Test-Run "smoke" "$GHTests\smoke.bas" @("SMOKE-1:OK", "SMOKE-2:OK", "SMOKE-3:OK", "SMOKE PASS")
    Write-Host ""
}

# --- 纯 .bas 用例 (编译+运行; 支持 -Jobs 并行) ---
if ($Category -in @("all", "run", "bas")) {
    # 纯 .bas 用例统一入队; VBP/GUI 用例在独立分类 (vbp) 中保持串行
    $basQueue = @()
    function Add-BasTest {
        param([string]$Name, [string]$Source, $Expected = @(), [string]$Arch = "")
        $script:basQueue += @{
            Name     = $Name
            Source   = $Source
            Expected = @($Expected)
            Arch     = $Arch
        }
    }

    Write-Host "--- Regression (Compile+Run) ---" -ForegroundColor Yellow

    Add-BasTest "hello" "$Tests\hello.bas"
    Add-BasTest "test_m5" "$Tests\test_m5.bas"
    Add-BasTest "test_rtl" "$Tests\test_rtl.bas"
    Add-BasTest "test_array" "$Tests\test_array.bas" @("wa-clone=22", "wa-ub=3", "wa-str=65", "wa-rt=65", "=== Array Tests PASSED ===")
    # 第一百一十二刀 (§11.94): 模块级 UDT 初始化 —— 零初始化语义（Variant=Empty / String="" /
    # Long=0、嵌套同形）与模块级槽的 438 守卫（UDTMOD-6 与真机 probe111 Q2 逐字一致）。
    Add-BasTest "test_udtmod" "$Tests\test_udtmod.bas" @(
        "UDTMOD-1 VarType=0 IsEmpty=True IsNull=False",
        "UDTMOD-2 uv.f=7 VarType=2",
        "UDTMOD-3 nst.inner.f=[] nst.s=[] nst.n=0",
        "UDTMOD-4 x|abc|42",
        "UDTMOD-5 IsEmpty(pv.f)=True",
        "UDTMOD-6 v=111 err=438",
        "UDTMOD-7 isobj=True err=0",
        "UDTMOD-DONE")
    # 第一百一十三刀 (§11.95): 内建 Collection 的未知名成员 —— 真机 probe112 P3 = 438 且不写目标。
    # 修前宿主模型对 Collection 任何未知成员 `return 1`（答了但没答），438 收口走不到。
    Add-BasTest "test_collmiss" "$Tests\test_collmiss.bas" @(
        "CM-1 count=1",
        "CM-2 item=5",
        "CM-3 v=[111] err=438",
        "CM-4 count=1 err=0",
        "CM-5 v=[222] err=438",
        "COLLMISS-DONE")
    # 第一百一十五刀 (§11.97): Collection 的**调用臂** —— Count / 空名默认成员 / 未知名 438。
    # 真机 probe113: Q2 v=[1] err=0 VarType=3 / Q2b v=[5] err=0 / Q2c v=[111] err=438。
    Add-BasTest "test_collcall" "$Tests\test_collcall.bas" @(
        "CC-1 count v=[1] VarType=3",
        "CC-2 item v=[5]",
        "CC-3 v=[111] err=438",
        "CC-4 count=1 err=0",
        "CC-5 withitem=[7] count=1",
        "CC-6 stmt err=438",
        "COLLCALL-DONE")
    # <vbeclipse>: Array() 空数组那一形 (UBound=-1/LBound=0/For Each 零次) 与"未分配 →
    # 运行时错误 9"两形; 读数全取自真实输出。常量实参那形见 arr_n01_ubound_vbnull。
    Add-BasTest "test_arr_empty" "$Tests\test_arr_empty.bas" @("EA-ub=-1", "EA-lb=0", "EA-n=0", "EA-isarr=True", "EA-join=[", "EA-fe=0", "EA-vub=-1", "EA-3ub=2", "EA-e2=9", "EA-rb-lb=1", "EA-rb-ub=3", "EA-err=9", "EA-ea-nullread=9", "EA-ea-nullwrite=9",
        "EA-ea-in=20/30/50", "EA-ea-above=9", "EA-ea-below=9", "EA-ea-udt-in=11/22/0/0",
        "EA-ea-udt=9", "EA-ea-before=8", "EA-ea-erase=9", "EA-ea-loop=100",
        "UB-null=13", "UB-lnull=13", "UB-empty=13", "UB-scalar=13",
        "UB-arr=3/0", "UB-larr=1/0", "UB-unalloc=9", "EA-DONE")
    # <vbeclipse> 账 #214: 多维数组的**元素**访问收成一处带检查的出口 —— 越界 / 未分配一律错误 9
    # (以前: 二维越界静默拿到隔壁那格、二维未分配读 NULL->data 当场 AV、4 秩连"在范围内"都崩 ——
    #  发码那一条把实参拼成 (int[]){i0, i1} 只塞了两个下标却按实际秩数交出去)。NA-in / NA-dyn-in 是范围内的负控。
    Add-BasTest "test_arr_nd" "$Tests\test_arr_nd.bas" @("NA-udt=5/6", "NA-in=0/23/211/2112",
        "NA-above=9", "NA-below=9", "NA-null=9", "NA-dyn-in=102/23", "NA-rank=9", "NA-DONE")
    # <vbeclipse> 账 #216: 位运算 (And/Or/Xor/Eqv/Imp) 与一元 Not 的**结果类型**收成一处权威
    # (TypeSystem::bitwiseResult / logicalNotResult，语义层与发码层都调它)。改前发码那份
    # oracle 恒答 Boolean，于是位运算数一进字符串上下文就打 True/False，COM 实参还被装箱成
    # VT_BOOL (真工程里 MainForm 的 Render(hdc Or 0, ...) 就是这一条)。两头钉：数值档按数答
    # (BF-or/xor/and/not/eqv/imp/byte*/int-not/dblnot)，两侧都是 Boolean 时**仍**是 Boolean
    # (BF-bool-or / BF-bool-and / BF-boolbox)，条件位照旧当真假用 (BF-cond) —— 拦反向错。
    # C30-10 第五十三刀: `BF-byte-not` 从 -86 改成 **170** —— `Not <Byte>` 在真 VB6 里是
    # **Byte 档的 8 位取反**（采集器 U 的 N03 `Not CByte(200)` = 17/Byte 55；200=0xC8 取反
    # 0x37=55），不是 Integer 档的 -86。by1=85(0x55) ⇒ 0xAA = 170。
    $bitsNeedles = @("BF-or-lit=51", "BF-or-var=51", "BF-xor=17", "BF-and=34", "BF-not=-6",
        "BF-int-or=3", "BF-mixed=-1", "BF-cstr=51", "BF-left=51", "BF-byte-and=80",
        "BF-byte-or=95", "BF-byte-not=170", "BF-int-not=-2", "BF-dblnot=-3", "BF-eqv=-7",
        "BF-imp=-5", "BF-assigned=51", "BF-bool-or=True", "BF-bool-and=False", "BF-boolbox=False",
        "BF-cond=hit", "BF-boolcond=miss", "BF-sum=85", "BF-DONE")
    Add-BasTest "test_bitops" "$Tests\test_bitops.bas" $bitsNeedles
    Add-BasTest "test_bitops_x86" "$Tests\test_bitops.bas" $bitsNeedles -Arch "x86"
    # <vbeclipse> ai/032: VB.NET 那批运算符与整型扩展 —— 位移 Shl/Shr、复合赋值
    # (+= -= *= /= \= ^= &= <<= >>= Mod=)、IsNot、If 三元运算符 (等价于 C 的 ?:,
    # **短路**; 与 IIf 那个"两支都先算好"的函数是两条不同的路, 由 VE-iif-eager=ERROR11
    # 反向钉住), 以及 SByte/UInteger/ULong/ULongLong 与 CSByte/CUInt/CULng/CULngLng。
    # VE-promote-* 八条是本用例的重点负控 —— 给这 4 个类型补 TypeSystem::promote 的
    # rank 档位时踩过的坑: 64 位整型按位宽排在 Single(4)/Double(5)/Currency(6) 之上,
    # 而 promote 是"取 rank 大者", 于是 `u3 + 1.5` 被判成整型、上层 CStr 选整型入口
    # 把小数截掉 (修前实测 u3_plus_dbl=5 / lp_plus_dbl=4 / lp_mul_dbl=7)。
    # 修法是 promote 里加"浮点/货币/Decimal 侧必胜, 与位宽无关"(对改动前的类型表是
    # 恒等变换), 并让 LongPtr **刻意不登记档位** —— 它的宽度目标相关 (x86 4 / x64 8),
    # 而 TypeSystem 拿不到目标架构, 写死 6 会让 x86 目标下 CStr(p + 1.5) 出 4。
    # VE-promote-ll-wide 同时钉住 "LongLong + Long 保住高 32 位"(改前 rank 落 0 档退化成 Long)。
    $vbnetExtNeedles = @(
        "VE-shl-1-4=16", "VE-shl-256-4=16", "VE-shl-prec-arith=32", "VE-shl-prec-cmp=T",
        "VE-shl-prec-intdiv=16", "VE-shr-signed=-4", "VE-shl-wrap=0", "VE-shl-mask=1048576",
        "VE-add-eq=15", "VE-sub-eq=5", "VE-mul-eq=50", "VE-intdiv-eq=3", "VE-pow-eq=100",
        "VE-mod-eq=1", "VE-shleq=8", "VE-shreq=4", "VE-div-eq=2.5", "VE-amp-eq=ab",
        "VE-isnot-nothing=F", "VE-isnot-negated=T",
        "VE-if-basic=5", "VE-if-neg=5", "VE-if-nested=z", "VE-if-in-cond=7",
        "VE-if-short-circuit=42", "VE-iif-eager=ERROR11",
        "VE-ulong-max=4294967295", "VE-ulong-wrap=0", "VE-ulong-shr-logical=134217728",
        "VE-ulonglong-mul=4294967296", "VE-uinteger-max=65535", "VE-sbyte-min=-128",
        "VE-uinteger-wrap=0", "VE-sbyte-wrap=-128",
        "VE-op-u-add=4000000000", "VE-op-u-sub=3000000000", "VE-op-u-mul=1410065408",
        "VE-op-u-intdiv=1073741824", "VE-op-u-mod=1", "VE-op-u-and=251662080",
        "VE-op-u-or=4278255615", "VE-op-u-xor=16711935",
        "VE-op-u-cmp-gt=T", "VE-op-u-cmp-lt1=F",
        "VE-op-u3-sub=1099511627775", "VE-op-u3-intdiv=549755813888", "VE-op-u3-mod=1",
        "VE-op-u3-or=1099511628031", "VE-op-u3-and=0",
        "VE-conv-csbyte=100", "VE-conv-cuint=65535", "VE-conv-culng=4294967295",
        "VE-conv-culnglng=4294967296", "VE-conv-case=7", "VE-conv-in-expr=4294967295",
        "VE-mod-ulong=4294967295", "VE-dbg-ulong=4294967295", "VE-mod-ulong-intdiv=2000000000",
        "VE-mod-ulonglong=1099511627776", "VE-dbg-ulonglong=1099511627776",
        # ai/032 rev2: 有符号/无符号混算的 VB.NET 提升规则。前六条是**反向**判据 ——
        # C 的通常算术转换对同宽异符号取无符号 (uint32+int32→uint32), 于是
        # &HFFFFFFFF + 1 回绕成 0、4294967295 > -1 判假; 按 VB.NET 的
        # 异符号取更宽的有符号型 才得 4294967296 / 真。`\` 与 `Mod` 同档
        # (vb6_IntDivLongLong / Num_ModLongLong: 4294967295 \ -2 = -2147483647)。
        # 后四条是提升到 8→16 / 16→32 / 32→64 / 64 各档的**锁定值** (含 64 位异符号
        # 那一档: 没有更宽的有符号整型, VB.NET 给 Decimal, C3 取 ULongLong)。
        # 注意: 本注释里不要出现双引号 —— 它会被测试登记表的字符串扫描当成一条 needle。
        "VE-mix-u32-plus-long=4294967296", "VE-mix-long-plus-u32=4294967296",
        "VE-mix-u32-gt-neg=T", "VE-mix-neg-lt-u32=T",
        "VE-mix-u32-intdiv-neg=-2147483647", "VE-mix-u32-mod-neg=0",
        "VE-mix-u64-plus-i64=4294967295", "VE-mix-u64-sub-i64=4294967297",
        "VE-mix-u64-plus-u32=4294967297", "VE-mix-i64-plus-u32=4294967294",
        "VE-mix-byte-plus-sbyte=127", "VE-mix-uint-plus-int=32767",
        # ai/032 rev2: 两组操作数**本来就都是 64 位**的 \ 与 Mod —— 上面那些只覆盖到
        # 混符号被提升到 64 位那一档, 这一组补的是 64 位档自身的取值。被除数取低 32
        # 位为 0 的 2^33 / 2^40 / 2^62: 任何 32 位收口都会算成 0 或丢高位。
        # 前六条走 rev2 新增的 vb6_IntDivLongLong / vb6_Num_ModLongLong, 末条是无符号
        # 64 位那条既有档的回归。
        # 本注释不要出现双引号, 也不要有以右括号结尾的行 —— 断言核对脚本用非贪婪正则
        # 取数组体, 前者会被当成一条 needle, 后者会把数组体截断而漏掉后面的 needle。
        "VE-mix-ll-intdiv=2863311530", "VE-mix-ll-mod=2",
        "VE-mix-ll-intdiv-neg=-2863311530", "VE-mix-ll-mod-neg=-2",
        "VE-mix-ll-intdiv-one=1099511627776", "VE-mix-ll-intdiv-p62=2305843009213693952",
        "VE-mix-ll-u64-intdiv=2147483648",
        "VE-promote-lp-dbl=4.5", "VE-promote-lp-mul=7.5", "VE-promote-ll-dbl=5.5",
        "VE-promote-ll-cur=5.5", "VE-promote-u3-dbl=5.5", "VE-promote-u3-cur=5.5",
        "VE-promote-dbl-ll=5.5", "VE-promote-ll-wide=4294967300",
        # ai/032 §6.6/§6.7 收口: 无符号两档 Variant 装箱的真值 (VT_UI4/VT_UI8) 与
        # Eqv/Imp 的 64 位路径。装箱改档前的答案是 -1 / 空串那一家, 读取侧全表同刀补齐。
        # 本注释里不要出现双引号。
        "VE-ubox-u=4294967295", "VE-ubox-u-tn=ULong", "VE-ubox-u-vt=19",
        "VE-ubox-u-cmp=True", "VE-ubox-u-fmt=4294967295",
        "VE-ubox-u3=78187493530", "VE-ubox-u3-vt=21",
        "VE-ei-u3-eqvsame=18446744073709551615", "VE-ei-u3-eqv0=18446743995522058085",
        "VE-ei-u3-imp0=18446743995522058085", "VE-ei-u-imp0=0",
        "VE-DONE")
    Add-BasTest "test_vbnet_ext" "$Tests\test_vbnet_ext.bas" $vbnetExtNeedles
    Add-BasTest "test_vbnet_ext_x86" "$Tests\test_vbnet_ext.bas" $vbnetExtNeedles -Arch "x86"

    # 账 #433 (§B207, 第一百零五刀): 「日期形参吃 As String 实参」承面九格。
    # 改前这九格全是 cl C2440(无法从 BSTR 转换为 double) —— 两臂(有/无类型化形参表)都以
    # argIsVariant 为闸, 文本实参压根进不去, 于是 BSTR 裸递进 double date 形参。
    # 每一格都与引擎逐格相同 (cscript 尺 .build/k207f_oracle.vbs / _g_oracle.vbs):
    # 2026/1/5 → 2026 / 1 / 5 / 2 / 0 / +1日 / 2026 / 31;纯数字文本 "46027" 按**序列号**那天。
    # ⚠ FormatDateTime 那两格**只钉 1/0 不钉字面量**: namedFormat=0 是 vbShortDate =
    #   **跟着区域设置走**的一档(本机 zh-CN 读 "2026/1/5", CI 那台 en-US 读 "1/5/2026"),
    #   钉字面量必假红 —— 与 §B142 "`VB-dec-fmt` 照打不钉(区域设置)" 同一个坑, 本刀踩了一次。
    #   同理 Boolean 也不钉(CStr(True) 的字面文本各语言不同), 比成数字 1/0。
    # 出口是 vb6_CDate 而不是账本原候选的 vb6_DateValue(后者严格, DateValue("46027") 引擎
    #   也报 13 = 会判死合法实参); 实测值由上面 Y/M/D 三格逐字钉死。
    # NEG 那格是**负控**: 数值形参那一族(Sqr/Abs)不在本刀名单内, 照 C 签名反推会把它误伤。
    $b433Needles = @(
        "Y=2026", "M=1", "D=5", "W=2", "H=0", "ADD=2026/01/06",
        "PART=2026", "DIFF=31", "FDT-ok=1", "FDTNUM-ok=1",
        "NEG-sqr-untouched=1", "B433-DONE")
    Add-BasTest "b433_strdatearg" "$Tests\b433_strdatearg.bas" $b433Needles
    Add-BasTest "b433_strdatearg_x86" "$Tests\b433_strdatearg.bas" $b433Needles -Arch "x86"

    # 账 #434 (§B208, 第一百零六刀): 「数值形参吃 As String 实参」—— §B207 的另一半,
    # 承面量测 = **0 处**(真语料没有把文本喂数值形参), 由 §B207 的负控顺手发现。
    # 出口 vb6_CDbl 而不是 vb6_CDate: 判别格 `Sqr("2026/1/5")` = **err13**(日期串进数值形参
    #   要报错, 折成序列号就答错); 也不是 vb6_Val(Val 宽松语义、永不报错, 与 13 相反)。
    # 逐格与引擎相同 (cscript 尺 .build/k434_oracle.vbs): Sqr("4")=2 / Int("3.7")=3 /
    #   区域化数字("1,234.5")**收** / 前后空白(" 42 ")**收** / "abc"=13 / "2026/1/5"=13。
    # ADDnum 与 ADDdate 是**逐位登记**的证据: 同一枚 DateAdd, 位 1 走数值、位 2 走日期。
    # FDT-ok 是**负控**: §B207 那一族仍是日期解析, 没被本刀改成数值折算。
    $b434Needles = @(
        "SQR=2", "ABS=4", "INT=3", "SGN=1", "SQRlit=4",
        "SQRdate-err=13", "SQRabc-err=13", "SQRfmt-err=0", "SQRspc-err=0",
        "ADDnum=2026/01/09", "ADDdate=2026/01/08", "FDT-ok=1", "B434-DONE")
    Add-BasTest "b434_numfold" "$Tests\b434_numfold.bas" $b434Needles
    Add-BasTest "b434_numfold_x86" "$Tests\b434_numfold.bas" $b434Needles -Arch "x86"

    # 账 #305 第313刀 (§B239, 任务 #591) = 无后缀进制字面量的**位模式**按写下的那一档补码读:
    # &HBF32 = -16590、&HFFFF = -1、&O177777 = -1 (&B 是 C3 的扩展, VB6 与 VBScript 都不认它)。
    # 病灶由第312刀符号化打在**一条语句**上: ComCtlsDemo 点 Command2 → Common.PictureFromHandle 的
    # `CLSID.Data2 = &HBF32` 发成 vb6_ChkInt(48946) ⇒ 运行期错误 6 打死进程。BASE 负控就是本夹具自己:
    # 改前两台 (x64 与 x86) 都是 rc=0x00000006 且 stdout **零行** —— 第一条 Debug.Print 都跑不到。
    # 分界量的是数值位宽、不是位数: 证人 RT-w-above16 (&H10000=+65536) 与 RT-w-o200000 钉住 16 位档
    # **以上**不许动; RT-w-h32 (&HFFFFFFFF=-1) 钉住 32 位档那条老规矩; RT-w-amp / RT-w-pct 钉住显式
    # % 与 & 两枚后缀各自的规矩 (&HFFFF& = 65535 由同机 cscript 引擎实测, 它**不**跟着折叠)。
    # RT-mask 是这一族最宽的那一格: 255 Or &HFF00 在 VB 里 = -1 (掩码按 16 位补码自己符号扩展)。
    $rtNeedles = @("RT-store=-16590", "RT-h8000=-32768", "RT-hffff=-1", "RT-h8def=-29201",
        "RT-hf082=-3966", "RT-o177777=-1", "RT-o100000=-32768", "RT-b16ones=-1", "RT-mask=-1",
        "RT-w-low=255", "RT-w-above16=65536", "RT-w-o200000=65536", "RT-w-h32=-1",
        "RT-w-max=2147483647", "RT-w-amp=65535", "RT-w-pct=255", "RT-DONE")
    Add-BasTest "b591_radixtier" "$Tests\b591_radixtier.bas" $rtNeedles
    Add-BasTest "b591_radixtier_x86" "$Tests\b591_radixtier.bas" $rtNeedles -Arch "x86"

    # 账 #440 (§B209，第一百零七刀) = #420 (§B194) + #421 (§B195) 一次结掉:
    # 「一枚序列号拆成日期 + 日内秒」原本**两处各答一半**。
    #   ① §B194: 一天末尾只归零日内秒、日期那一半**不进位** ⇒ 46023.9999988426 改前答 Day=1
    #   ② §B195: epoch 之前零头与运行期**反号**(运行期取绝对值, 本仓原 `+1.0`)
    #      ⇒ -657433.395833333 改前答 14:30, 运行期 9:30
    # 两半符号对称(负数那一侧日期也进位: -46023.9999988426 → 1773/12/28), 由 cscript 同机
    # 代理逐格量死 (尺 .build/k421_grid.vbs 12 格 + k420b_grid.vbs 进位边界 8 格 = 20 格零失配)。
    # pos/whole/frac6 三格是**不许动**的对照 (§B193 那条 +0.5 进位口径仍要成立)。
    $b440Needles = @(
        "roll-hms=0/0/0", "roll-day=2", "neghi-day=28",
        "neg-hms=9/30/0", "neg-day=2/1/100", "neg4-hms=6/0/0", "neg6-hms=18/0/0",
        "pos-hms=14/30/45", "whole-hms=0/0/0", "frac6-hms=23/59/59", "B440-DONE")
    Add-BasTest "b440_serialsplit" "$Tests\b440_serialsplit.bas" $b440Needles
    Add-BasTest "b440_serialsplit_x86" "$Tests\b440_serialsplit.bas" $b440Needles -Arch "x86"

    # 账 #423 (§B197，第一百零八刀) = DateDiff 的「ww」与「w」两条臂。
    # 病根 = vb6_parse_interval 是 DateAdd/DateDiff/DatePart **三家共用**的一问，而 w 与 ww 的
    #   含义**按 builtin 分岔**(DatePart w=星期序号 / DateDiff w=整段七天)。改那枚共用枚举会把
    #   另外两家的正确答案一起弄坏 ⇒ **枚举那一问不动**，DateDiff 自己认这一格。
    # 改前这一格落进 vb6_di_weekday 的 d2-d1 ⇒ 答**天数**(1/5→1/12 答 7、1/5→2/5 答 31);
    #   运行期两格都答 1 / 4。「w」与周首**无关**(w-f2 与 w-f7 同答 4)、「ww」与周首**有关**。
    # NC-ok 是**负控**: 共用解析器那一家(DatePart 的 w/ww、DateAdd 的 w)本刀一个字没动。
    # 承面 = 0 处(真语料 76 处 DateDiff 全三实参形、区间只有 d/s/m/n/y)，纸面缺口。
    $b423Needles = @(
        "w-7d=1", "w-31d=4", "w-rev=-1", "w-same=0", "w-f2=4", "w-f7=4",
        "ww-7d=1", "ww-rev=-1", "ww-31d=4", "ww-f2=4", "ww-f7=4", "NC-ok=1", "B423-DONE")
    Add-BasTest "b423_datediff_w" "$Tests\b423_datediff_w.bas" $b423Needles
    Add-BasTest "b423_datediff_w_x86" "$Tests\b423_datediff_w.bas" $b423Needles -Arch "x86"

    # 账 #436 (§B210，第一百零九刀) = 账 #429 (§B203) 的 ②③ 两格(① 尾随空格已随上一刀转绿)。
    # ② 越界 namedFormat(9/99/-1) ⇒ **err 5**;改前落 default 当 general date 照常交卷。
    # ③ 不再拿「今天」兜底 —— 本刀量出账上没列、更根本的两条:
    #   (a) **序列号 0 是合法日期(1899-12-30)、不是哨兵**(改前答今天);
    #   (b) `VariantTimeToSystemTime` **成功 ≠ 运行期会交卷** —— 它能翻出 1601 年以前的年份,
    #       而 GetDateFormatW 下限就是 1601 ⇒ 改前那一段交**空串 + err=0**。
    #   窗逐格二分 = **年份 1601**(尺 .build/k429e|429f|429g|429h.vbs): -109200→1601/1/6 ok、
    #   -109300→ERR5。窗外现在报 err 5。
    # ⚠ 本夹具**一个字都不钉格式化字面量**(namedFormat 1/2/4 全是 locale 档, 跨机器必假红,
    #   与 §B142 同一个坑本刀踩了两次): 值走 Year/Month/Day 数值 getter, 报错走 Err。
    # NC-nospace 是**负控**: 零头为 0 的 general date 不许多尾随空格(① 已转绿, 盯住别退)。
    $b436Needles = @(
        "ok1=OK", "ok2=OK", "ok4=OK",
        "bad9=ERR5", "bad99=ERR5", "badneg=ERR5",
        "zero-y=1899/12/30", "out1601=ERR5", "in1601-y=1601", "neg1-y=1899/12/29",
        "NC-nospace=1", "B436-DONE")
    Add-BasTest "b436_fdt_bounds" "$Tests\b436_fdt_bounds.bas" $b436Needles
    Add-BasTest "b436_fdt_bounds_x86" "$Tests\b436_fdt_bounds.bas" $b436Needles -Arch "x86"

    # 账 #424 (§B198，第一百零九刀) = DatePart/DateDiff 那两条形参的两档口径。**由用户拍板**。
    #   ① firstWeekOfYear >= 4 ⇒ **报 err 5**（对齐运行期：cscript 实测 fwy=4/5 两格当场抛，
    #      尺 .build/k424_oracle.vbs）；改前静默按 1 档答 2。合法档 0..3 逐格不变（0 与 1 同档）。
    #   ② firstDayOfWeek = 0 (vbGeneral) ⇒ **继续 clamp 到 vbSunday**，作为一条**显式的已知偏离**：
    #      运行期交系统（本机=周一）⇒ 跟随系统跨机器不可复现；clamp 换来读数稳定，那是本仓
    #      emit-manifest / 夹具逐字节对账的前提。本机量不出差别（f=0/1/2/7 同答 2）。
    # NC-fdow 两格是**负控**：那一处偏离是**有意保留**的，哨兵盯住它别被顺手改成"跟随系统"。
    $b424Needles = @("fwy0=2", "fwy1=2", "fwy2=1", "fwy3=1",
        "fwy4=ERR5", "fwy5=ERR5", "fwy9=ERR5", "NC-fdow0=2", "NC-fdow7=2", "B424-DONE")
    Add-BasTest "b424_datedpart_params" "$Tests\b424_datedpart_params.bas" $b424Needles
    Add-BasTest "b424_datedpart_params_x86" "$Tests\b424_datedpart_params.bas" $b424Needles -Arch "x86"

    # 账 #425 (§B199，第一百一十刀) = **只结账、不改行为**：「月/日超出范围」那一问，
    #   量完的结论是「**现成的出口已经对了，别盲修**」。本夹具把两半都钉住:
    #   域内(月份 1..14) 九格与运行期**逐格相同**；域外(月份 >= 15) 两格钉住"**仍然是偏的**"。
    # 承面(本刀重新点过): 真语料 DateSerial **46 处**，月份 > 14 的 **0 处** ⇒ 域外不可达。
    # ⚠ 域外偏差只有 **2 天**（`30.6001` 与 `365.25` 两项互相抵消，只剩小残差) ⇒ **看起来几乎是对的**，
    #   编译与运行都不会响。所以必须钉住 + 由哨兵 R1 禁止"顺手补归一"——补归一恰好是**引入偏差**。
    $b425Needles = @(
        "mm01=2026-1-1", "mm12=2026-12-31", "mm13=2027-1-1", "mm14=2027-2-1", "leap=2024-2-29",
        "d00=2025-12-31", "d32=2026-2-1", "d40=2026-2-9", "d400=2027-2-4",
        "mm15=2027-3-3", "mm25=2028-1-3", "OUT-OF-DOMAIN-is-off=1", "B425-DONE")
    Add-BasTest "b425_dateserial_domain" "$Tests\b425_dateserial_domain.bas" $b425Needles
    Add-BasTest "b425_dateserial_domain_x86" "$Tests\b425_dateserial_domain.bas" $b425Needles -Arch "x86"

    # 账 #442 (§B211，第一百一十一刀) = **只钉行为、不改行为**：DateAdd 的「w / ww」那一格。
    # #423 给 DateDiff 补了「按 builtin 分岔」之后，隔壁 DateAdd 的同款分岔看着可疑 ——
    #   共享枚举把单枚 w 答成 vb6_di_weekday，而 DateAdd 的 weekday 臂是 `datePart += n`（加**天**），
    #   于是「DateAdd("w",1,·) 只加一天」看着像 bug。
    # ⚠ **量完证明它是对的**（cscript 同机代理逐格量 **12 格零失配**）：
    #     DateAdd("w",  1, #2026/1/5#) = 2026-01-06   ← w  = 加**天**
    #     DateAdd("ww", 1, #2026/1/5#) = 2026-01-12   ← ww = 加**周**
    # 顺带**反证 #423 的架构是对的**：那枚共享枚举对 DateAdd 与 DatePart 两家都恰好正确，
    #   只有 DateDiff 一家分岔 ⇒ #423「不动枚举、让 DateDiff 自己认」是唯一正解；
    #   若当时顺手统一成 DateDiff 口径，DateAdd 与 DatePart 会**同时**被弄坏。
    $b442Needles = @(
        "w_p1=2026-1-6", "ww_p1=2026-1-12", "w_m1=2026-1-4", "w_p3=2026-1-8", "w_0=2026-1-5",
        "ww_m2=2025-12-22", "w_cross=2026-12-29", "w_leap=2024-2-27",
        "d_p1=2026-1-6", "m_p1=2026-2-5", "y_p1=2026-1-6", "h_p1=2026-1-6", "B442-DONE")
    Add-BasTest "b442_dateadd_interval" "$Tests\b442_dateadd_interval.bas" $b442Needles
    Add-BasTest "b442_dateadd_interval_x86" "$Tests\b442_dateadd_interval.bas" $b442Needles -Arch "x86"

    # 账 #439 (§B212，第一百一十二刀) = FormatNumber / FormatCurrency / FormatPercent 三家两笔账。
    # ① **编不过那一族**：`FormatCurrency(x)` / `FormatPercent(x)` 发 1 个实参进 5 参的 RTL 出口
    #   = cl C2198 整份编不过。病根 = 省略实参的默认档表 `kOD_FormatNum` **只登记了 FormatNumber**，
    #   而三家 C 签名与可选实参完全同形 ⇒ 两家补同一张表。
    # ② **读数那一族**：三家出口都写着 `(void)incLeading; (void)useParens; (void)groupDigits;`
    #   ⇒ UseParentheses 被丢掉，负数永远交 `-1,234.57`；运行期该为真时交 `(1,234.57)`。
    # ⚠ 本刀真正的坑 = **省略档与显式 True 在 C 侧同码**：VB6 的 True 恒为 -1，而省略档原先也填
    #   -1 ⇒ 「省略」与「显式 True」分不开（当默认 ⇒ 显式 True 被吃；当真 ⇒ 省略档全变括号）。
    #   VB6 里 UseParentheses 默认是 **False**，故发码那一档改成 **0**（位 1/2/4 仍是 -1）。
    #   `def=` 与 `false=` 两格钉住「默认形态不许变」，`true=`/`skip=` 钉住「显式 True 要括号」。
    # 三家那一族只钉**括号形状**不钉货币符号（符号跟着区域设置走，§B142 同一条纪律）。
    $b439Needles = @(
        "def-1arg=1", "cur-1arg=1", "pct-1arg=1", "cur-2arg=1",
        "def=-1,234.57", "false=-1,234.57", "true=(1,234.57)", "pos=1,234.57", "skip=(1,234.57)",
        "cur-def-parens=False", "cur-true-parens=True", "pct-true-parens=True", "B439-DONE")
    Add-BasTest "b439_format_useparens" "$Tests\b439_format_useparens.bas" $b439Needles
    Add-BasTest "b439_format_useparens_x86" "$Tests\b439_format_useparens.bas" $b439Needles -Arch "x86"

    # 账 #437 (§B213，第一百一十三刀) = 5 位签名上**剩下那两枚**被 `(void)` 丢掉的位。
    # §B212 收了 useParens，incLeading 与 groupDigits 当时一个字没动 ⇒ 接着量，全是**静默答错**。
    #   IncludeLeadingDigits：显式 False ⇒ 整数部分**恰为 "0"** 时去掉那个 0。实测 `0.50`/`.50`/
    #     `-.50`/`.00`，而 `FormatNumber(0,0,False)` 是**空串**、`FormatPercent(0,0,False)` 是 **`%`**。
    #   GroupThousands：显式 False ⇒ 不插千分位。实测 `1,234.50`/`1234.50`/`1,234.50%`。
    # ⚠ 这一族还**顺手逮到 §B212 错了一刀**：夹具当时只钉 `InStr(s,"(")>0` 的形状，于是「货币符号
    #   该在括号里还是括号外」没人看见 —— 引擎是 `(¥1,234.57)`，我们交的是 `¥(1,234.57)`。
    #   `k_cur_par=` / `k_cur_ng=` 两格把**位置**连同千分位一起钉；`k_pct_true=` 钉住千分位在
    #   括号里**照插**（引擎 `(123,456.78%)`，而 §B212 记的「同读数」其实是形状同、数字不同）。
    $b437Needles = @(
        "inc_T=0.50", "inc_def=0.50", "inc_F=.50", "inc_F_neg=-.50", "inc_F_zero=.00",
        "inc_F_empty=[]", "inc_F_odd=1,234.50",
        "grp_T=1,234.50", "grp_def=1,234.50", "grp_F=1234.50", "grp_F_neg=-1234.50",
        "grp_big=1,000,000.00",
        "pct_inc_T=0.50%", "pct_inc_F=.50%", "pct_inc_F_pct=[%]",
        "pct_grp_T=1,234.50%", "pct_grp_F=1234.50%", "pct_grp_def=1,234.50%",
        "cur_inc_T=0.50", "cur_inc_F=.50", "cur_grp_T=1,234.50", "cur_grp_F=1234.50",
        "cur_grp_neg=-1234.50",
        "k_def=-1,234.57", "k_false=-1,234.57", "k_true=(1,234.57)", "k_skip=(1,234.57)",
        "k_pct_def=12.34%", "k_pct_neg=-123,456.78%", "k_pct_true=(123,456.78%)",
        "k_pct_ng=(123456.78%)", "k_cur_par=(1,234.57)", "k_cur_ng=(1234.57)", "B437-DONE")
    Add-BasTest "b437_format_leading_group" "$Tests\b437_format_leading_group.bas" $b437Needles
    Add-BasTest "b437_format_leading_group_x86" "$Tests\b437_format_leading_group.bas" $b437Needles -Arch "x86"

    # 账 #438 (§B214) = 「(void) 形参」那一族的普查结论 —— **三条全是误报，逐条钉死防误修**。
    # §B212 与 §B213 两刀都是从「某处写着 (void)x;」这句源码里读出来的；普查顺着同一句找到
    # 121 枚 (void)，其中三枚最像「静默丢了一位」，量完之后**全是误报**：
    #   ① `vb6_DateDiff` 的 `(void)firstWeekOfYear` = **实测惰性**，不是丢掉了一位。
    #      尺 `.build/kfwy.vbs`：6 间隔(w/ww/y/q/m/d) x 5 组**跨年边界**，fwy=1/2/3 **全同**。
    #      §B197 那两条公式只吃 f=firstDayOfWeek ⇒ 这里 (void) 是对的。任何普查都会重新举它一次，
    #      然后有人去「修」，把对的实现改成错的 ⇒ `w_f1..3` / `ww_f1..3` / `wwb_*` 六格钉住「全同」。
    #   ② `vb6_IIfLong/Double` 的 `(void)falsepart` = **多余**，下一行就用到了。而且这三个出口
    #      发码真的走得到（`cgen_expr_call_builtin_pre.inc` 会发 vb6_IIfLong/Double/BSTR），
    #      IIf 是 VB6 高频件而**普查前一处回归都没有** ⇒ 这里补 `iifL_*`/`iifD_*`/`iifS_*`。
    #      `iifL_n=7` 钉的是「**非零（含负）即真**」—— 我第一版注释写成该交 8，量出来 7，
    #      **注释错了代码是对的**；真正的风险方向是把负数当假。
    #   ③ `vb6_IPmt` 的 `(void)nper` / `(void)fv` = 同样多余，两个都喂给了下一行的 vb6_Pmt。
    # ⚠ 诚实性：**本机没有财务族的引擎代理** —— VBScript 压根没有财务函数（连 IIf 也没有），
    #   所以夹具**不钉** IPmt/PPmt/Pmt 的绝对读数，只在哨兵里钉「形参仍被引用」这条静态事实。
    $b438Needles = @(
        "w_f1=52", "w_f2=52", "w_f3=52", "ww_f1=53", "ww_f2=53", "ww_f3=53",
        "wwb_1=1", "wwb_2=1",
        "iifL_t=11", "iifL_f=22", "iifD_t=1.5", "iifD_f=2.5", "iifS_t=yes", "iifS_f=no",
        "iifL_0=8", "iifL_n=7", "B438-DONE")
    Add-BasTest "b438_void_param_census" "$Tests\b438_void_param_census.bas" $b438Needles
    Add-BasTest "b438_void_param_census_x86" "$Tests\b438_void_param_census.bas" $b438Needles -Arch "x86"
    # <vbeclipse> 账 #215: 体级声明收成「一条声明符一条 LocalDeclStmt」。改前四条体级路两种形状 ——
    # Dim 自己手写一遍展开(那份副本漏了 WithEvents 与「后缀即类型」)，Const/Static/体级 Public 把
    # MultiDecl 原样交给语义层(switch 不认) ⇒ 一枚名字都不登记、每条使用一条 VB3001(真工程一片 276 条)，
    # 而 `Dim a&, b&` 第二枚落回 Variant 是**真值差**(BD-empty 改前 3/0)。BD-* 其余六条是护栏(改前改后同)。
    # 第三十二刀改口: `vA = 1` 这一枚 Variant 在真 VB6 里装的是 Integer(VT_I2) 而不是 Long ——
    # BD-variant 以前记的是 C3 的旧答案(整数一律按 I4 装箱), 现在读 Integer。其余七格逐字未动。
    $bdNeedles = @("BD-dim=9", "BD-suffix=Long/Long/15", "BD-empty=3/3", "BD-const=345",
        "BD-static=33", "BD-arr=13/2/3", "BD-variant=Integer/String/1", "BD-DONE")
    Add-BasTest "test_bodydecl" "$Tests\test_bodydecl.bas" $bdNeedles
    Add-BasTest "test_bodydecl_x86" "$Tests\test_bodydecl.bas" $bdNeedles -Arch "x86"
    # <vbeclipse> 账 #217 第一刀: `Case Is > 2` 里的 Is 不是标识符。改前 parser 造一枚
    # IdentifierExpr("Is") 留在 AST 里借优先级解析，语义层就把它当未声明的名字 —— 模块写着
    # Option Explicit 时每形一条 VB3001(两份真工程 36 条，发码语料全仓 138 条)，没写的那面
    # 每枚用到的过程发一枚没人引用的 vb6_VARIANT 局部(探针实测)。发码从来只读比较符与右操作数，
    # 值一直是对的，所以这里钉的是「形状换了、判定没换」: 六个关系符各自的分档(CI-rel/CI-ne)、
    # Is 与普通值混写同一形(CI-mixed，优先级不能把 `, 1` 吃进右操作数)、字符串 Select(CI-word)、
    # Single Select(CI-half，Fix 136 那一档的 Case 侧)、Variant 测试表达式(CI-var)。
    # 第319刀：混合标签（串+数）的 Variant Select Case 走逐项 vb6_VarCmp*，CI-mixtag 从
    # 旧期望 else/num 翻成 str/num（VB6 答 str），另两格钉范围与 Case Is 两种条件形状。
    $ciNeedles = @("CI-rel=lt/le/eq/gt/ge/ge", "CI-ne=is4/ne4", "CI-mixed=big/big/two/rest",
        "CI-word=beq/gtm/rest", "CI-half=hi/lo/mid", "CI-var=hi/lo/hi",
        "CI-vartag=bbb/bbb/aaa/else", "CI-mixtag=str/num",
        "CI-mixrng=srng/nrng/else", "CI-mixis=gt100/ge5/lo",
        "CI-seltype=else/num7/else", "CI-DONE")
    Add-BasTest "test_caseis" "$Tests\test_caseis.bas" $ciNeedles
    Add-BasTest "test_caseis_x86" "$Tests\test_caseis.bas" $ciNeedles -Arch "x86"
    # 发码形状：混合档的三条出口各钉一枚；反面钉「拿 ToLong 解包出来的 int32 去比串指针」那一形
    # （311 以前的病灶）不许再出现，同时整档 Long 解包（全数值标签那一形）必须还在。
    Test-EmitcShape 'test_caseis_mixvar_shape' @("$Tests\test_caseis.bas") @(
        'vb6_VarSelCmpEq(&_vb6_select_',
        'vb6_VarSelCmpGe(&_vb6_select_',
        'vb6_VarSelCmpLe(&_vb6_select_',
        'vb6_VarSelCmpGt(&_vb6_select_',
        'int32_t _vb6_select_')
    Test-EmitcAbsent 'test_caseis_mixvar_lesion' @("$Tests\test_caseis.bas") @(
        '== vb6_BSTR_FromStr(')
    # <vbeclipse> Fix 2026-10-06: Err.LastDllError 必须是"Declare 调用那一刻的快照"。
    # VB6 每次由 Declare 发起的 DLL 调用: 1) 先 SetLastError(0), 2) 调 API,
    # 3) 返回后立刻 GetLastError() 存进 Err.LastDllError (MSDN ErrObject.LastDllError +
    # 社区对 VB6 运行时的逆向, tek-tips 222-475113 "VB 里 GetLastError 恒为 0")。
    # 改前 cgen_expr_member_precheck.inc / cgen_expr_with.cpp 把 Err.LastDllError 直接映成
    # **访问那一刻**的 GetLastError(), 三条可观测后果全反; 现在由 cgen_decl_api.cpp 为每个
    # Declare 生成的 static __inline 捕获包装承担 (不能改成"调用点插两条语句" —— Declare
    # 调用可以落在 Do While 条件这种表达式位置, 语句注入会把 C 撕成非法代码, 夹具的
    # LDL-loop 就钉这一点)。LDL-survive 是主判据: 200 次字符串拼接 + 打印之后快照仍是 126。
    # LDL-preclear/LDL-cleared 钉 Err.Clear: VB6 文档 "Clear Method (Err Object)" 的 Clear 后
    # 属性表逐项写着 LastDLLError 0 —— 快照不许跨过一次 Clear 存活。
    $ldlNeedles = @("LDL-ret=0", "LDL-fail=126", "LDL-len=492", "LDL-survive=126",
        "LDL-ok=0", "LDL-raw=0", "LDL-loop=4", "LDL-preclear=126", "LDL-cleared=0", "LDL-DONE")
    Add-BasTest "test_lastdllerror" "$Tests\test_lastdllerror.bas" $ldlNeedles
    Add-BasTest "test_lastdllerror_x86" "$Tests\test_lastdllerror.bas" $ldlNeedles -Arch "x86"
    # <vbeclipse> 账 #220: B / BF 曾被 RTL 当成两枚**外部链接的 C 全局** (const int32_t B = 1;
    # BF = 2;) 去接 Picture.Line 发码原样吐出的语法旗标。用户模块一发 `Public B As Long` 就撞成
    # C2373 + C2166 给 const 赋值 —— 改前探针实测 BUILD-RC=1 / 5 条诊断 / no exe。旗标现在由
    # parser 在 Line 的 style 位置折成字面量, 这两个名字整条归还给用户 (位置那一头见 pcline 的
    # [CODEGEN-NOTE]，两处不许互相覆盖)。
    $ncNeedles = @("NC-B=13 NC-BFLEN=2", "NC-ACC=15", "NC-BOX=3/8", "NC-DONE", "NC2-SUM=2101", "NC2-INDEP=101/600")
    Add-BasTest "test_nameclash" "$Tests\test_nameclash.bas" $ncNeedles
    Add-BasTest "test_nameclash_x86" "$Tests\test_nameclash.bas" $ncNeedles -Arch "x86"
    # 账 #219: RTL 那枚裸名全局 Changed 撤掉后, 模块级 Public Changed As Long 整个归用户。
    # 改前实测 BUILD-RC=1 / no exe (C2371 重定义), 改后两种架构都要出 exe 并读出这个数。
    $nc219Needles = @("NC219-CHANGED=6", "NC219-VT=3", "NC219-DONE")
    Add-BasTest "test_rtl_naked_changed" "$Tests\test_rtl_naked_changed.bas" $nc219Needles
    Add-BasTest "test_rtl_naked_changed_x86" "$Tests\test_rtl_naked_changed.bas" $nc219Needles -Arch "x86"
    # <vbeclipse>: Join/Filter 的数组槽 (Variant 数组曾按 BSTR* 读 → 段错误; Filter 的
    # VB6 可选参曾不补 → C2198/C2440 编不过)。含 1-based 源数组、零命中空数组、非字符串元素 → 13。
    Add-BasTest "test_joinfilter" "$Tests\test_joinfilter.bas" @("JF-var=[abc|xyz|abd]", "JF-var-def=[abc xyz abd]", "JF-str=[abc|xyz|abd]", "JF-f-lb=0 ub=1", "JF-f=[abc|abd]", "JF-none-ub=-1", "JF-excl-ub=0", "JF-excl=[xyz]", "JF-num=[1,2,3]", "JF-mix=[1.5,2.25,True,]", "JF-byte=[65-66]", "JF-cy=[1.2345,2]", "JF-null-err=94", "JF-nonarr-err=13", "JF-2d-err=5", "JF-fnum=2/2/1|21", "JF-fmix=2/2,8/1|x1", "JF-fempty=2/0", "JF-fnull=1/94", "JF-nullasc=94", "JF-nulldelim=94", "JF-nullsplit=94", "JF-nullrep=94", "JF-nullcint=94", "JF-nullclng=94", "JF-nullchr=94", "JF-nullmid=94", "JF-nullccur=94", "JF-ccur25=2.5/0", "JF-nullabs=True/0", "JF-nullint=True/0", "JF-nullfix=True/0", "JF-nullhex=True/0", "JF-nulloct=True/0", "JF-hex255=FF/0",
"JF-cmpeq=True/0", "JF-cmpne=True/0", "JF-cmplt=True/0", "JF-cmpeqeq=True/0", "JF-cmpempty=False/True/0", "JF-cmpstr=False/True/0",
"JF-nullcat=True/0", "JF-nullcatone=False/a/0", "JF-nullcatcstr=94", "JF-nullcmpcstr=94",
"JF-nullortrue=False/True/0", "JF-nullorfalse=True/0", "JF-nullandfalse=False/False/0", "JF-nullandtrue=True/0", "JF-cmplogic=False/True/0",
"JF-nullor5=False/5/Integer/0", "JF-nulland0=False/0/Integer/0", "JF-nullor0=True/0", "JF-nulland5=True/0",
"JF-nullxor=True/0", "JF-nullxor2=True/0", "JF-nulleqv=True/0", "JF-nulleqv2=True/0",
"JF-nullimp5=False/5/Integer/0", "JF-nullimptrue=False/True/Boolean/0", "JF-nullimpfalse=True/0",
"JF-nullimpnot=False/-6/Integer/0", "JF-notimptrue=False/True/Boolean/0", "JF-notimpnull=True/0",
"JF-nullorneg=False/-1/Integer/0",
"JF-nullcat3=True/0", "JF-nullcat4=True/0", "JF-nullcat4g=True/0", "JF-nullcat3b=False/1/String/0", "JF-cintempty=0/0", "JF-nullplus=True/0", "JF-concat-ok=xy/0", "JF-isnull=True/0",
"JF-lenv-null=True/0", "JF-trimv-null=True/0", "JF-ltrimv-null=True/0", "JF-rtrimv-null=True/0", "JF-ucasev-null=True/0", "JF-lcasev-null=True/0", "JF-lenv-tn=Null/0", "JF-trimv-str=[ab]/0", "JF-ucasev-str=[  AB  ]/0", "JF-lenv-str=6/0", "JF-lenv-empty=0/0", "JF-trimv-empty=[]/0", "JF-lenv-long=94", "JF-DONE")
    # <vbeclipse>: 内置函数 VB6 合法最小实参形 (Format(x)/Filter(a,x)/GetAttr/SetAttr) 的
    # 编译面护栏 —— 价值在"整条用例能编过", needle 只取 locale 无关读数
    # (AR-fmt2 走小数点, 随区域设置变, 故不入 needle)。
    Add-BasTest "test_builtin_arity" "$Tests\test_builtin_arity.bas" @("AR-fmt=4", "AR-attr=True", "AR-join1=[abc xyz  ]", "AR-filter=[abc]", "AR-DONE")
    # <vbeclipse>: Variant **装箱表本身**的哨兵 (Boolean=11 / Byte=17 / Single=4 / Date=7,
    # 加 CLng/CDbl/CDate/IsDate 的反向档)。装箱以前有两份并行表 + 9 个裸点, 某一档对不对
    # 取决于表达式走哪条路 (DT43 的布尔就是这么漏的) —— 表再漏一档必须红在表上。
    $boxNeedles = @("VB-mod-bool=11/Boolean", "VB-mod-byte=17/Byte", "VB-loc-bool=11/Boolean",
        "VB-loc-byte=17/Byte", "VB-func-bool=11/Boolean", "VB-expr-bool=11", "VB-mod-long=3",
        "VB-mod-int=2", "VB-mod-str=8", "VB-mod-sin=4", "VB-mod-dbl=5", "VB-mod-date=7",
        "VB-asg-bool=11/Boolean", "VB-asg-byte=17/Byte", "VB-asg-date=7", "VB-call-date=7/Date",
        "VB-date-clng=46023", "VB-date-cdbl=46023", "VB-date-isdate=True", "VB-date-cdate=True",
        "VB-sin-cdbl=1.5", "VB-sin-clng=2",
        "VB-ptr-tn=Long", "VB-ptr-isnum=True", "VB-ptr-cbool=True", "VB-ptr-selfeq=True",
        "VB-str-tn=Long",
        # 账 #305 §B141 + §B142: Decimal 这一档「往外读」的针面。CDec 不是位数问题(两架构同一
        # 份表), 故由下面那枚 x86 双胞胎同针同过。第三十四刀之后两台实测全对, 根因两处都是
        # **格式**不是数值: ① DECIMAL.wReserved 其实是 oleaut32 自己的 vt 标签(它写 14), 手填字段那两路
        # 以前留 0 ⇒ 数据全对而 OLE 不认, VariantChangeType 返回 S_OK 却交 0 / 交空串;
        # ② x86 的 VARIANT 装 VT_DECIMAL 不走 pdecVal 指针, 是整枚 16 字节 DECIMAL 内联盖住 VARIANT
        # ⇒ 只填指针时 oleaut32 把那枚地址当数值答出来(读数 = 堆地址形状)。
        # 唯一照打不钉的是 VB-dec-fmt: 带小数点的格式串随区域设置变(与上面 AR-fmt2 同一口径)。
        "VB-dec-tn=Decimal", "VB-dec-isnum=True", "VB-dec-cstr=[5]", "VB-dec2-cstr=[1.25]",
        "VB-dec-clng=5", "VB-dec-cdbl=1.25",
        "VB-decf-tn=Decimal", "VB-decf-cstr=[2.5]", "VB-decf-cdbl=2.5",
        "VB-dec-i4=5", "VB-dec-lp=5", "VB-dec-bb=True",
        "VB-dec-if=True", "VB-dec-add=6", "VB-dec-eq=True",
        # 账 #305 §B145 (第三十六刀): Variant 参与 + - * / 的**精确**读数。改前发码层替运行期
        # 猜了一档整数(Variant 操作数一律发成 vb6_VariantToLong)，BASE 两台逐行同形(探针
        # .build/b1095_arith/probe5.bas，同一枚 exe 修的也就是那一句): Double 盒 1.5+1 答 **3**、
        # 1.5*2 答 **4**、1.5-1 答 **1**；Decimal 盒 1.25+1 答 **2**、1.25*2 答 **2**、
        # 0.1+0.2 答 **0**、TypeName 答 **Long**。现在四处都交 RTL 那一族运行期出口
        # (vb6_VarAddV/SubV/MulV/DivV -> oleaut32 的 VarAdd 一族 = VB6 本人的 Variant 算术)，
        # 数值档由运行期的 vt 决定：Decimal 走 96 位精确，Double 保小数，Long 目标仍按 round。
        # 0.1+0.2 = 0.3 与 0.1*0.2 = 0.02 就是这个功能存在的理由(浮点那两条永远答不精确)；
        # 针面刻意不钉任何平局答案(2.5/3.5 属 §B77① 未拍的口径)，长整目标那条用 5.75+1=6.75->7。
        "VB-ar-dbl-add=2.5", "VB-ar-dbl-mul=3", "VB-ar-dbl-sub=0.5",
        "VB-ar-dec-add=2.25", "VB-ar-dec-mul=2.5", "VB-ar-dec-tn=Decimal",
        "VB-ar-exact=0.3", "VB-ar-exact-mul=0.02",
        "VB-ar-target-long=7", "VB-ar-if=True",
        # 账 #305 §B147 (第三十七刀): 「这枚 C 表达式是不是整只槽」以前有**两条答案** ——
        # 类型 oracle 走 inferExprType (认不出就**默认答 Variant**)、发码改道走 C 文本前缀表。
        # 第 36 刀只把 oracle 那一侧往 Variant 推，于是「AST 答 Variant 而文本表读不出」那一族
        # (实测: 定长 Byte 数组的元素、UC 宿主伪成员 TextHeight、Screen_TwipsPerPixelY) 压根没
        # 改道，却被消费点当成槽 —— 既不提取也不取整，浮点直接进 Byte/Integer/Long 目标 = C 截断。
        # CI 的两份工件逐行比出来 (BASE=run 38110792863 / NEW=run 38119054002): 4 份真工程 +
        # tests/dbgdlg 的 `vb6_ChkByte(vb6_FltToLng(...))` 整块变成 `vb6_ChkByte(...)` = 静默丢
        # 四舍六入五取偶与错误 6。现在两侧同吃一条判据 (改道 = AST ∪ 文本, oracle = AST 那半)，
        # 「oracle 答 Variant」必然蕴含「改道交出真槽」。下面三枚都是 3.5 -> 4 (不是平局，
        # 与 §B77① 未拍的口径无关)：前两枚走运行期出口 (Variant 变量)，第三枚走编译期那一档
        # (定长数组元素 = oracle 答不上来的那一形)，回归那台交 3。
        "VB-ar-div-target-long=4", "VB-ar-div-target-byte=4",
        "VB-ar-div-target-byte-fx=4",
        # 账 #305 §B146 (第三十九刀): 内置出口里「C 返回就是整只槽」的那一族, 以前只按手写
        # 清单登记, 从没与 RTL 的声明对过账 —— CDec / CVErr / GetAllSettings / IIf 与五枚装箱
        # 构造器都不在表里。经 Variant **变量**中转的形, AST 那一半兜住了 (§B145 那些针今天
        # 也是绿的); **直接**调用才暴露: 消费点按裸标量发码。BASE (第三十八刀那台 exe) 真编译
        # 这份夹具当场 6 条错 (ob6/c3-error.log, 两架构同)：
        #   .c(331) C2088 "+" 对于 struct 非法   = CDec(1234567) + 1
        #   .c(337) C2088 "*" 对于 struct 非法   = TypeName(CDec("1.25") * 2)
        #   .c(339) C2440 vb6_VARIANT -> double  = b6d = CDec("2.5")
        #   .c(344) C2440 vb6_VARIANT -> int32_t = IIf(True, CDec(1), CDec(2)) + 1
        # 所以前四枚针是「编不过就整条夹具红」那一类，红面在编译而不是读数。CVErr/GetAllSettings
        # 那三条在 BASE 上编得过 (VarType 的形参本来就是槽)，它们是**读数证人**：vt=10 是
        # VT_ERROR、IsError 答 True，与 VB6 同档。reg-* 两条原本只钉「内置出口交出的槽能走到
        # Variant 目标」这个形状 —— 那时 RTL 交 12/False，与 VB6 的 Null 差一层，记在 §B149。
        # 第四十刀把 §B149 格①② 修成 VB6 口径之后，**门 #538 正是把这两枚针打红的** ⇒ 它们从来
        # 不只是形状证人，而是把当时的错答钉死的判据 (这一格顺带证明「证人会红」)。现在按真跑
        # 读数改钉 Null 那一档：vt=1 / isnull=True，两台逐行相同 (.build/b1306_box/r6.txt / r3.txt)。
        "VB-b146-dec-add=1234568", "VB-b146-dec-vt=14", "VB-b146-dec-tn=Decimal",
        "VB-b146-dec-dbl=2.5", "VB-b146-iif=2",
        "VB-b146-err-vt=10", "VB-b146-err-iserr=True",
        "VB-b146-reg-vt=1", "VB-b146-reg-isnull=True",
        # 账 #305 §B160 (第四十八刀): 一枚**数组变量**递给 ByRef Variant 形参。改前发码交的是
        # `&arr` = 描述符指针的地址, 而被调方按 vb6_VARIANT* 解析 = 静默垃圾 (BASE 真跑读数
        # VarType 40320 / TypeName "Variant"; 探针 .build/k47probe/p47proj —— 而且 cl 只给一条
        # 不兼容指针的警告, BUILD-RC=0、一个错误都不打印, 所以这一族以前"看着是好的"。现在落
        # 一枚具名临时槽, 装箱仍走第四十六刀那枚载体出口 ⇒ 标签问描述符自己: Byte()=8209 /
        # Long()=8195, 固定一维与多维折叠 (ND 描述符投成 1D 载体) 两形同样答对。
        # byte-evt=2 **不是** VB6 的答案 (那一档该 17/Byte): 元素读那张表
        # (vb6_VariantElemFromSlotData, vb6rtl_com.c) 把 vb6_sa_byte 折成 VT_I2, 已按 §B159 的
        # 口径另记一格。这一枚针是形状证人、不是认可 —— 谁修那张表这一行就该红 (val=65 一直对,
        # 坏的只有档名)。
        "VB-b160-byte=8209/Byte()", "VB-b160-byte-evt=2", "VB-b160-byte-val=65",
        "VB-b160-long=8195/Long()", "VB-b160-long-evt=3", "VB-b160-long-val=300",
        "VB-b160-fixed=8195/Long()", "VB-b160-fixed-evt=3", "VB-b160-fixed-val=77",
        "VB-b160-nd=8195/Long()",
# 第四十九刀 (§B161): 同样五条针, 但数组是**模块级**的 —— 那一族以前被 inferExprType
# 答成元素档, 于是分箱走标量臂、把描述符指针塞进标量槽: 实测 m-long=3/"Long"、
# m-byte=17/"Byte"、m-str=8/"String" (String() 那一臂连 cast 都没有), 而元素读静默答
# evt=0 val=0 —— 语料里 VBHacks.IsArrayInitialized 那类「摸 SAFEARRAY 指针」的写法因此
# 一律答「数组没初始化」, 整条分支静默走另一头。修法是「这枚实参是不是数组」那一问提到
# 分档 switch 之前, 两条臂都落到同一枚装箱出口 ⇒ 模块级也答数组档, String()=8200。
        "VB-b160-m-long=8195/Long()", "VB-b160-m-byte=8209/Byte()",
        "VB-b160-m-str=8200/String()", "VB-b160-m-fix=8195/Long()",
        "VB-b160-m-elem=8195/Long()", "VB-b160-m-elem-evt=3", "VB-b160-m-elem-val=210",
        "VB-DONE")
    # ⚠ 这里曾经是字面 TAB: `"$Tests<TAB>est_variant_boxing.bas"`。
    # PowerShell 的 "" 里 **`\t` 不是转义**（转义是反引号），所以只要有人把 `\t` 写成真 TAB,
    # 路径就变成 `tests` + TAB + `est_...` —— 门里读到的是 `error VB1006: 无法打开文件`,
    # 而本机 `Get-ChildItem` 永远看不到它（文件明明在）。判据见文件末尾的
    # `Assert-TestRegistry`（注册表自检: 每条 Add-* 的 .bas/.vbp 必须真存在）。
    Add-BasTest "test_variant_boxing" "$Tests\test_variant_boxing.bas" $boxNeedles
    # 账 #305: 上面那五条 VB-ptr-*/VB-str-tn 是**两架构同一个答案**那一类, 所以 x86 必须同针同过
    Add-BasTest "test_variant_boxing_x86" "$Tests\test_variant_boxing.bas" $boxNeedles -Arch "x86"
    # 账 #305 §B165 (第五十四刀): 宿主存值腿(Host + 内建 Collection 那五站)以前是一张九档手抄表,
    # Date/Currency/I8/Decimal 全落 default => Empty —— 实测 c.Add CDec(5) 之后取回 0|Empty,
    # 两台逐行相同(.build/k54_p/x64b.out / x86b.out)。改后问那两枚权威(布局 = BorrowIntoSlot,
    # 所有权 = ValueCopy), 两台都答 14|Decimal|5; x86 那一台借用回来是一枚悬空指针,
    # 读回 2066035336255469780997 那一类数 —— B165-two 钉的就是「两枚 Decimal 各拿一份」。
    # B165-arr 是刻意不收的那一形(数组归 §B159/§B161), 读数与改前同为 0|Empty = 反面证人;
    # B165-str / B165-long / B165-rem 是「别把串那档与释放侧的收支改坏」的证人。
    # 第三十二刀改口: `Dim l As Variant: l = 42` 那枚槽在真 VB6 里是 Integer(VT_I2), 旧读数 3
    # 是「整数一律 I4」的旧答案。这一格仍是「整数那档别坏」的证人, 只是答案换成 2。
    $b165Needles = @("B165-box=14|Decimal|5", "B165-coll=14|Decimal|5", "B165-two=5/7",
        "B165-fe-1=14|Decimal|5", "B165-fe-2=14|Decimal|7", "B165-str=8|String|abc",
        "B165-long=2|42", "B165-rem=3/7/42",
        "B165-elem=5/7", "B165-whole=5/7/5",
        "B165-arr=0|Empty", "B165-DONE")
    Add-BasTest "test_host_decimal" "$Tests\test_host_decimal.bas" $b165Needles
    Add-BasTest "test_host_decimal_x86" "$Tests\test_host_decimal.bas" $b165Needles -Arch "x86"
    # 账 #305 §B164 形④ (第五十五刀): For Each 的循环变量是一枚 vb6_VARIANT 槽。「把值收进槽」这个
    # 决定原先只发了一半 —— 站点发「e = <带权值>」却少发普通赋值那条路每次都发的「先清槽」, 于是每
    # 遍历一个元素就把上一轮那只 BSTR 忘了(实测 BASE 每元素漏 82/71 字节: x64 1,642,496、x86 1,425,408
    # ÷ 20,000 次)。判据问**每次的增量**, 且四次读数必须都真取到(api=1/1/1/1) —— 缺这条正控, delta
    # 就可能是"自己减自己"的假零。两个计时窗刻意让循环体一句都不分配(只问 VarType), 否则量进来的是
    # 形⑤(换算临时串), 两笔账会互相顶包。
    # 另一半句在本轮实测里现过形: 数组那一站(VB6_SA_AT 裸读)交出去的是**数组自己**那只 BSTR, 槽只是
    # 借用; 只补 Clear 就会把数组还活着的串 free 掉 —— 实测 arr-sum 从 820 变 813/815。故出口按右值
    # 是否自有分两路: 自有 = 清+搬(集合/ParamArray 那三站), 借用 = vb6_VariantAssign(清+深拷贝, 数组站)。
    # 同一问问到普通赋值那一站才算清: `keep = e` 两边都是 Variant 槽时, wrapVariantValue 发的是
    # identity 浅拷贝 ⇒ 两枚槽共用一只缓冲; 上面那声 Clear 一加, 共用就变成二次 free(实测
    # test_host_decimal 的 x86 台 12 次里 7 次 0xC0000374, 补上深拷贝之后 0/14)。B164-alias 就是这一针。
    $b164Needles = @("B164-stores=20000", "B164-api=1/1/1/1", "B164-coll-ok=Y", "B164-arr-ok=Y",
        "B164-sum=820", "B164-last-len=40", "B164-arr-sum=820", "B164-dec=12/14/Decimal",
        "B164-held=40/40", "B164-alias=40/40", "B164-bad=0", "B164-DONE")
    Add-BasTest "test_fe_slot_leak" "$Tests\test_fe_slot_leak.bas" $b164Needles
    Add-BasTest "test_fe_slot_leak_x86" "$Tests\test_fe_slot_leak.bas" $b164Needles -Arch "x86"
    # 发码形状针: 这一对行就是那枚出口的产物, 缺任何一行都是有人把「先清再搬」这个决定又改回一份。
    Test-EmitcShape "b164_slot_store_shape" @("$Tests\test_fe_slot_leak.bas") @(
        'vb6_VariantClear(&e);',
        'e = vb6_VariantFromStackVARIANT(&_fe_var_',   # §11.103: 下标是临时量计数器, 全局 Set 站点占号后会移 (实测 _fe_var_0 -> _fe_var_2)
        'vb6_VariantAssign(&e, vb6_VariantFromValue(VB6_SA_AT(BSTR, gArr, _fe_i6)));',
        'vb6_VariantAssign(&keep, vb6_VariantFromValue(e));'
    )
    # 账 #305 §B164 形⑤ 站③ (第一百八十四刀): 显式 `Let <变体> = …`。目标是不是 Variant 槽
    # 原先只有 AssignmentStmt 问 (六条判据内联), LetStmt 那一站从不问 ⇒ 非变体右值三形
    # (字面量 / String 变量 / 拼接) 发成裸赋值 = cl C2440 (BASE 实测 3 发), 而变体槽与变体
    # 数组元素两形编得过却不清旧值、借来的值还跟槽共用一只 BSTR。s3/s6 是深拷贝证人 (源头
    # 改写后槽里必须仍是旧值)。判据问「值 × VarType」, 不看形状。
    $letSlotNeedles = @("L171-s1=abc/8", "L171-s2=seed/8", "L171-s3=seed", "L171-s4=moved!",
        "L171-s5=src", "L171-s6=src", "L171-s7=arr", "L171-s8=changed", "L171-DONE")
    Add-BasTest "test_let_variant_slot" "$Tests\test_let_variant_slot.bas" $letSlotNeedles
    Add-BasTest "test_let_variant_slot_x86" "$Tests\test_let_variant_slot.bas" $letSlotNeedles -Arch "x86"
    # 发码形状针三形: 非变体右值经 vb6_VariantString 装箱 (前一行是先清旧值) / 槽对槽走深拷贝 /
    # 数组元素走 vb6_VariantAssign。缺任何一条 = 那一站又回到裸赋值。
    # 账 #305 站F 写侧 Set 档 (第一百八十五刀): `Set <视图>.<属性> = …` 也问同一枚写读者。
    # 改前两形各一个硬错: `= New O` 发 `vb6_IK_prop_set_Owner(视图, …)` (首形参 vb6_cls_IK*)
    # ⇒ C2440; `= Nothing` 发 `vb6_ComSetRef(视图, …)` ⇒ C2172。夹具用 Holder 的 Has() 方法
    # 回读 (对象属性**读**那一侧是另一站, 本刀不碰)。
    $setViewNeedles = @("K2947-a=1", "K2947-o=False", "K2947-b=0", "K2947-p=True", "K2947-i=3:a", "K2947-w=False", "K2947-w0=True", "K2947-f=1", "K2947-g=1", "K2947-h=1", "K2947-j=1", "K2947-k=1", "K2947-l=False", "K2947-m=1", "K2947-n=1", "K2947-DONE")
    Add-BasTest "k2947_set_view" "$Tests\k2947_setview\K2947.vbp" $setViewNeedles
    Add-BasTest "k2947_set_view_x86" "$Tests\k2947_setview\K2947.vbp" $setViewNeedles -Arch "x86"
    # 正针已换 canonical 视图 (ivtbl 槽表 + ivref 薄指针 + iimpl 实现表):
    # `x.Vtbl->M(x.obj, …)` 那族 legacy 形是 R4 之前的产物, 保留它们等于把回归钉在旧路上。
    # 末两针 (j/k) 钉的是「裸读属性 (无括号) 也走视图槽」—— 此前发
    # `vb6_IK2947_Has((void*)<视图>)` (接口模块函数首形参是**实例**), 运行值恒 0。
    Test-EmitcShape "k2947_set_view_shape" @("$Tests\k2947_setview\K2947.vbp") @(
        'void (__stdcall *putref_owner)(vb6_ivref_IK2947* self, void* o);',
        'BSTR (__stdcall *get_item)(vb6_ivref_IK2947* self, int32_t i);',
        'vb6_iimpl_H2947_IK2947_putref_owner,',
        'vb6_iimpl_H2947_IK2947_get_item',
        'x->vt->putref_owner(x, (vb6_cls_O2947_New()));',
        'x->vt->putref_owner(x, NULL);',
        'x->vt->put_item(x, 3, vb6_BSTR_FromStr(L"a"));',
        'vb6_BSTR_Assign(&s, x->vt->get_item(x, 3));',
        'vb6_ivref_IK2947* vb6_ret_OwnView = 0;',
        'vb6_ret_OwnView = ((me) ? &(me)->__iv_IK2947 : NULL);',
        # §11.103 (第一百二十一刀): Set 兜底改成三步后占了一个临时量号 ⇒ 视图 With 那几枚
        # _vb6_with_N / __iv* 的**序号**整体后移, 而变量名后面的形状一字未改。钉形状, 不钉序号。
        'vb6_ivref_IK2947* _vb6_with_',
        '= vb6_mdl2947_MakeI()  /* With object ref (视图值拷贝) */;',
        '= vb6_H2947_prop_get_OwnView(h)  /* With object ref (视图值拷贝) */;',
        '->vt->get_owner(_vb6_with_',
        'vb6_ReleaseObject((void**)&o); o = _vref',
        'vb6_ret_ViaMe = __ivrecv',
        'vb6_ivref_IK2947* __ivrecv',
        '->vt->has(__ivrecv'
    )
    Test-EmitcAbsent "k2947_set_view_lesion" @("$Tests\k2947_setview\K2947.vbp") @(
        'prop_set_Owner(x,',
        'vb6_ComSetRef(x, L"Owner"',
        'x.vtbl->Item(x.obj, 3) = ',
        'prop_let_Item(x,',
        'vb6_ComGetObjectProp(x, L"Owner")',
        'vb6_iface_IK2947 vb6_ret_MakeI',
        'vb6_iface_IK2947 vb6_ret_OwnView',
        'vb6_ret_OwnView = me;',
        'vb6_ret_MakeI = (vb6_cls_H2947_New());',
        'vb6_IK2947_Has((void*)vb6_H2947_prop_get_OwnView(h))',
        'vb6_ComGetObjectProp(_vb6_with_',
        '(void*)vb6_mdl2947_MakeI()',
        'vb6_ComGetStringProp(_vb6_with_',
        'vb6_iface_IK2947_call_Has',
        'x.vtbl->'
    )
    Test-EmitcShape "let_variant_slot_shape" @("$Tests\test_let_variant_slot.bas") @(
        'gv = vb6_VariantString(vb6_BSTR_FromStr(L"abc"));',
        'vb6_VariantAssign(&gv, vb6_VariantFromValue(v));',
        'vb6_VariantAssign(&VB6_SA_AT(vb6_VARIANT, ga, 1), vb6_VariantString(vb6_BSTR_FromStr(L"arr")));'
    )
    # 账 #305 §B166 (第五十六刀): 一枚 ParamArray 往返的两半回收各接上一枚出口 —— 调用点现造的
    # 数组归**被调方统一出口**销毁(此前 vb6_PA_Destroy 全仓 0 调用者), For Each 的中间槽 _pa_vN
    # 改问 §B164 那枚出口 + 块尾收尾。两台实测(BASE 存档 .build/k56_fix_base55_*.txt):
    # 数组那一半每次调用漏 158/109 字节, 中间槽那一半每元素再漏 87/61 字节。
    # long-window 那一针是**精确 0**: Long 档元素不带权, 它非 0 只可能是数组本身没人收。
    # loop-bytes 用四窗相减把打包代价与每次调用的尾巴一起抵掉, 只剩 _pa_vN 自己; 判的是带宽
    # (页粒度会抖: 同一台两次读 49,152 与 188,416), BASE 那台在这针上是 N。
    # 字面量在打包站点被现造两次(实测残差 123/100 B/字符串元素)是下一格 ⇒ 这里的针都不看字符串窗口。
    $b166Needles = @("B166-sum8=40", "B166-count=3", "B166-last=XXXX", "B166-long-window=0",
        "B166-loop-ok=Y", "B166-acc=210008", "B166-apiBad=0", "B166-DONE")
    Add-BasTest "test_pa_reclaim" "$Tests\test_pa_reclaim.bas" $b166Needles
    Add-BasTest "test_pa_reclaim_x86" "$Tests\test_pa_reclaim.bas" $b166Needles -Arch "x86"
    # 发码形状针: 那四行就是两枚出口的产物 —— 少任何一行都是有人把回收又改回没人管。
    Test-EmitcShape "b166_pa_reclaim_shape" @("$Tests\test_pa_reclaim.bas") @(
        'vb6_PA_Destroy(items);',
        'vb6_VariantClear(&_pa_v0);',
        '_pa_v0 = vb6_PA_GetVariant(items, _fe_i0);',
        'e = vb6_VariantFromStackVARIANT((VARIANT*)&_pa_v0);'
    )

    # 账 #305 §B167 (第五十七刀): 一枚**借来的 BSTR** 收进 Variant 槽时槽必须另拷一份 ——
    # 装箱出口 vb6_VariantString 只盖章不拷贝, 于是 `Dim v : v = s` 让槽与源头共用同一只块:
    # 源头一次重赋值 = 槽里读已释放的块, 槽一次 Clear = 把源头还活着的块放掉(两台 BASE 实测
    # W2 读成 "W2-SRC="、W7 读成 "8", 存档 .build/k57_base_x64.txt)。14 枚针 = 8 个借用来源
    # (局部/形参/模块级/UDT 串字段/两种串数组元素[甲乙两条文本路]/返回槽) + 两枚"已经在问的站"
    # (UDT Variant 成员、Variant 数组元素 = Fix 154/232, 本刀不动它们, 留着当同口径证人) +
    # 三枚现造形状的证人(字面量/Left 的 mint/槽到槽) + 一枚 200 轮的二次 free  churn。
    $b167Needles = @("B167-W1=hello|5", "B167-W2=sharedbuf|9", "B167-W3=modslot|7",
        "B167-W4=udtfield|8", "B167-W5=arrelem|7", "B167-W6=byvalstr|8",
        "B167-W7=churn200|8", "B167-W8a=errdescw8|9", "B167-W8b=errdescw8|9",
        "B167-W9a=errsrcw9|8", "B167-W9b=errsrcw9|8",
        "B167-X1=udtstr|6", "B167-X2=arrstr|6", "B167-X3=modarr|6",
        "B167-X4=abc|3", "B167-X5=slotone|7", "B167-X6=fromfunc|8", "B167-X7=lit|3",
        "B167-DONE")
    Add-BasTest "test_bstr_borrow_slot" "$Tests\test_bstr_borrow_slot.bas" $b167Needles
    Add-BasTest "test_bstr_borrow_slot_x86" "$Tests\test_bstr_borrow_slot.bas" $b167Needles -Arch "x86"
    # 发码形状针: 借来的三条路(甲=内联 String 档, 乙=_Generic 的 wchar_t* 档)都归 VariantAssign;
    # 现造的(LiteralExpr 那一腿)照旧裸 move。第五十七刀真正改的是**问不问**, 不是拷几次。
    Test-EmitcShape "b167_bstr_borrow_shape" @("$Tests\test_bstr_borrow_slot.bas") @(
        'vb6_VariantAssign(&sA, vb6_VariantString(s));',
        'vb6_VariantAssign(&vb6_ret_LabelOf, vb6_VariantString(gModStr));',
        'vb6_VariantAssign(&sA, vb6_VariantString(rec.Name));',
        'vb6_VariantAssign(&sA, vb6_VariantFromValue(VB6_SA_AT(BSTR, strArr, 0)));',
        'vb6_VariantAssign(&sA, vb6_VariantString(VB6_SA_AT(BSTR, gStrArr, 0)));',
        # 第五十八刀那一枚例外名单: 顶层是调用, 但这两枚 RTL 出口交回的是 Err 自己那只块。
        'vb6_VariantAssign(&sA, vb6_VariantString(vb6_ErrDescription()));',
        'vb6_VariantAssign(&sB, vb6_VariantString(vb6_ErrSource()));',
        # §11.252: Left 进 Variant 槽的 raise 集 ⇒ 这枚 mint 现在裹在语句守卫里（_vs0 是那枚临时）。
        '= vb6_VariantString(vb6_Left(s, 3));',
        'sA = vb6_VariantString(vb6_BSTR_FromStr(L"lit"));'
    )
    # 反面证人: 现造的串不许被多拷一次(那正是 §B164 形① 的漏) —— 两枚 mint 一旦被拖进 Assign 就红。
    Test-EmitcAbsent "b167_bstr_mint_not_recopied" @("$Tests\test_bstr_borrow_slot.bas") @(
        'vb6_VariantAssign(&sA, vb6_VariantString(vb6_Left',
        'vb6_VariantAssign(&sA, vb6_VariantString(vb6_BSTR_FromStr'
    )
    # 账 #305 §B168 (第五十九刀): `<对象>.<类的公共 Variant 字段>` 与类内 `Me.<同一字段>` 的赋值
    # 都从没问过「这是不是 Variant 容器」—— 发的是完全不装箱的裸赋值 (BASE: 7 枚 C2440, 两架构
    # 都没有 exe)。这一族发码形状针钉住「问完之后站④交出的三档」各一枚, 反面证人钉住
    # String/Long 字段**不许**被一起拖进装箱 (那才是这张表答错时的形状)。
    # 读数来源 = .build/k59_fix1.txt (NEW 两台 9 行全对且逐行相同; BASE 两台 NO-EXE) 与
    # .build/k59_wit1.txt (BASE 编得过的那枚证人: WIT-1=bbb 浅存别名, NEW=aaa)。
    Test-EmitcShape "b168_class_var_field_shape" @(
        "$Tests\b168_cvf\B168Holder.cls", "$Tests\b168_cvf\B168Main.bas") @(
        # 借来的串存储 → 深拷贝 (§B167 那一枚 oracle 在本形上生效)
        'vb6_VariantAssign(&h->PV  /* class var .PV field variant */, vb6_VariantString(s));',
        # 槽到槽 → 深拷贝 (不许多共用一只 BSTR)
        'vb6_VariantAssign(&h->PV  /* class var .PV field variant */, vb6_VariantFromValue(w));',
        # 类内 Me.<字段> = ByRef Variant 形参 → 同一问同一答案
        'vb6_VariantAssign(&me->PV  /* class var .PV field variant */, vb6_VariantFromValue((*v)));',
        # 现造的整数/字面量串 → 清 + 搬, 不多拷一次
        # 第三十二刀（标量宽度）: 字面量 7 在真 VB6 里是 Integer ⇒ 装箱交 VT_I2, 这一针跟着
        # 换形 (旧形 vb6_VariantLong(7) 是「一律按 I4 装」那个旧答案, 别再抄回来)。
        'h->PV  /* class var .PV field variant */ = vb6_VariantInt((int16_t)(7));',
        'h->PW  /* class var .PW field variant */ = vb6_VariantString(vb6_BSTR_FromStr(L"noclause"));',
        # §B169 (第六十刀) 之后这一档不再是负控: 同类的 String 字段现在也认得了,
        # 交的是 BSTR 那一枚出口 (自有字面量 = 接管 + 旧值有人放); 剩下的负控只有 Long 字段
        # 照旧裸存 —— 一张表答三档, 答宽了 (把 String/Long 也拖进装箱) 由下面那两条反针钉住
        'vb6_BSTR_AssignMove(&h->PS  /* class var .PS field */, vb6_BSTR_FromStr(L"plainstring"));',
        'h->PL  /* class var .PL field */ = 42;'
    )
    Test-EmitcAbsent "b168_class_var_field_not_boxed" @(
        "$Tests\b168_cvf\B168Holder.cls", "$Tests\b168_cvf\B168Main.bas") @(
        # BASE 的病灶形状本身 (裸存借来的指针 / 裸存整数进槽)
        'h->PV  /* class var .PV field variant */ = s;',
        'me->PV  /* class var .PV field variant */ = (*v);',
        # 非 Variant 字段被误登记的形状 (答宽了就是这两条)
        'h->PS  /* class var .PS field */ = vb6_Variant',
        'h->PL  /* class var .PL field */ = vb6_Variant'
    )

    # 发码形状针: 三档各一枚 + With 那一站各形一枚; 反针 = BASE 的病灶形状与那四个凭空的函数名。
    # 读数来源 = .build/k60_pins.txt (NEW 两台 8 针全中、0 反中; BASE 两台 0 针、6 形病灶都在)。
    Test-EmitcShape "b169_class_field_store_shape" @(
        "$Tests\b169_cfw\B169Holder.cls", "$Tests\b169_cfw\B169Main.bas") @(
        # 形② 直接路: 借来的串 → 深拷贝; 字面量 → 接管 (旧值有人放)
        'vb6_BSTR_Assign(&h->PS  /* class var .PS field */, s);',
        'vb6_BSTR_AssignMove(&h->PS  /* class var .PS field */, vb6_BSTR_FromStr(L"ccc"));',
        'vb6_BSTR_Assign(&me->PS  /* class var .PS field */, (*v));',
        # 形① With 那一站: 同一张表答完三档, 各交各的唯一出口
        'vb6_BSTR_Assign(&_vb6_with_0->PS, w);',
        'vb6_VariantClear(&_vb6_with_0->PV);',
        '_vb6_with_0->PV = vb6_VariantInt((int16_t)(5));',   # 同上: 字面量 5 = Integer(VT_I2)
        '_vb6_with_0->PL = 9;  /* With class field write */',
        '_vb6_with_0->PK = 1;  /* With class field write */'
    )
    Test-EmitcAbsent "b169_class_field_store_lesion" @(
        "$Tests\b169_cfw\B169Holder.cls", "$Tests\b169_cfw\B169Main.bas") @(
        # BASE 的两条病灶形状本身 (裸存借来的指针)
        'h->PS  /* class var .PS field */ = s;',
        'me->PS  /* class var .PS field */ = (*v);',
        # With 那一站不许发裸赋值 (标量档才走那条直发路), 更不许再凭空拼属性写函数名
        '_vb6_with_0->PS = w;',
        'vb6_B169Holder_prop_let_PS(',
        'vb6_B169Holder_prop_let_PL(',
        'vb6_B169Holder_prop_let_PV(',
        'vb6_B169Holder_prop_let_PK('
    )

    Test-EmitcShape "b170_member_read_slot_arm" @(
        "$Tests\b170_mrt\B170Main.bas", "$Tests\b170_mrt\B170Holder.cls",
                 "$Tests\b170_mrt\B170Holder2.cls") @(
        # 撞名的 Variant 字段读 → 槽档; With 那一站同一个答案; Long 字段走数值档; String 字段裸读
        # §11.215 (第二百三十二刀): 整只槽的 CStr 现在统一走 vb6_CStrStrict（Null ⇒ 94），
        # 槽档判定本身一字未变 —— 这里钉的仍是「哪一格交给槽档」。
        'vb6_CStrStrict(h->PV  /* class var .PV field variant */)',
        'vb6_CStrStrict(_vb6_with_0->PV  /* With class .PV field variant */)',
        'vb6_CStrLong(h->Command  /* class var .Command field */)',
        'vb6_Len(k->PV  /* class var .PV field */)',
        'vb6_CStrStrict(h->PZ  /* class var .PZ field variant */)'
    )
    Test-EmitcAbsent "b170_member_read_lesion" @(
        "$Tests\b170_mrt\B170Main.bas", "$Tests\b170_mrt\B170Holder.cls",
                 "$Tests\b170_mrt\B170Holder2.cls") @(
        # BASE 答错的形状: 数值档吃掉了 Variant 槽, 也吃掉了同名的 String 字段 (两台都在场)
        'vb6_CStrDbl(h->PV  /* class var .PV field variant */)',
        'vb6_CStrDbl(k->PV  /* class var .PV field */)',
        'vb6_CStrDbl(_vb6_with_0->PV  /* With class .PV field variant */)',
        # BASE 的 AV 形状: 把 Long 字段当 BSTR 读
        'vb6_Len(h->Command  /* class var .Command field */)',
        'L"B170-4="), h->Command  /* class var .Command field */)'
    )

    # 账 #305 §B171 (第六十二刀): 「把这枚成员读交给要槽的消费者」那一问的第二位主人 ——
    # 按 **C 文本** 认槽的那一位 (cExprIsVariant)。它此前只认得「函数交槽」那一族, 认不出
    # 带尾注的类字段读, 于是装箱站把整只 vb6_VARIANT 塞进标量槽 (两台 6 枚 C2440, 没 exe)。
    # 尾注由 §B168/§B169 那张表盖上, 只在 Variant 那一档多一个 variant 词 —— 下面第六枚
    # 就是那枚证人: 同类的 String 字段一个字没动, 照旧按 BSTR 装。
    Test-EmitcShape 'b171_class_slot_arg_shape' @(
        "$Tests\b171_slotarg\B171Main.bas", "$Tests\b171_slotarg\B171Holder.cls") @(
        'vb6_B171Main_EchoBack(&(h->PZ  /* class var .PZ field variant */))',
        'vb6_B171Main_EchoBack(&(h->PV  /* class var .PV field variant */))',
        'vb6_B171Main_Mutate(&(h->PV  /* class var .PV field variant */))',
        'vb6_B171Main_EchoBack(&(_vb6_with_0->PN  /* With class .PN field variant */))',
        # 账 #464 §B164: 那一格 (Len 的实参) 现在是**一枚具名带权临时量** ——
        # 转换本身 (vb6_VariantToString) 没变, 只是它落进了临时量的声明里, 语句末按档收回。
        # ⇒ 钉的形状从「内联」改成「声明 + 引用」两枚 (档 = BSTR ⇒ 收回用 vb6_BSTR_Free)。
        # §11.259 (第二百七十七刀): Left 的串实参现在改道取子串一族的变体位
        # ⇒ 不再造那枚 _own_1 = vb6_CStrStrict(h->PV) 串临时量，整只槽原样进 vb6_LeftV
        # （Null 进 Null 出）。_own_N 的编号因此也随之前移一位。
        'vb6_CStr(vb6_VariantFromValue(vb6_LeftV(h->PV  /* class var .PV field variant */, 4)))',
        # 第七十一刀 (账 #305 §B219): Len 的整只变体槽实参改道 vb6_LenV —— 这一格不再造
        # 串临时量, 消费形状变成 CStr(VariantFromValue(LenV(...))); 那枚 _own_1 现在归 Left。
        'vb6_CStr(vb6_VariantFromValue(vb6_LenV(h->PV  /* class var .PV field variant */)))',
        # 第七十二刀 (账 #305 §B220): `With h` 体内的 `Len(.PZ)` 以前不走改道 —— 发出来是
        # `vb6_Len(_vb6_with_0->PZ)` (整只 VARIANT 进 BSTR 形参) = cl C2440, 改前就没 exe。
        # 现在与 h->PV 同一形状, 同时**不再造**那枚 `_own_2` 串临时量。
        'vb6_CStr(vb6_VariantFromValue(vb6_LenV(_vb6_with_0->PZ  /* With class .PZ field variant */)))',
        'vb6_B171Main_EchoBack((&(vb6_VARIANT){.vt=VT_BSTR, .bstrVal=h->PS  /* class var .PS field */}))'
    )
    Test-EmitcAbsent 'b171_class_slot_arg_lesion' @(
        "$Tests\b171_slotarg\B171Main.bas", "$Tests\b171_slotarg\B171Holder.cls") @(
        '.bstrVal=h->PZ  /* class var .PZ field variant */',
        '.bstrVal=h->PV  /* class var .PV field variant */',
        '.bstrVal=vb6_VariantToString(h->PN',
        'vb6_Len(h->PV  /* class var .PV field variant */)',
        'vb6_Left(h->PV  /* class var .PV field variant */'
    )

    # 账 #305 §B172 (第六十三刀): 「成员读」还有**第三条**发码路 —— 接收者是类形参时
    # 那一站 (Fix 088c) 连尾注都不写, 于是 §B171 那两半判据都看不见它。修前 InStr(h.PV, …)
    # 发 `vb6_InStr(1, (*h)->PV, …)` = cl C2440 (两台都没 exe); 修后与局部变量那形同出口。
    # 第六枚是证人: 同类的 String 字段 (PS) 不带 variant 词, 裸 BSTR 直送, 一字未动。
    Test-EmitcShape 'b172_param_slot_read_shape' @(
        "$Tests\b172_paramslot\B172Main.bas", "$Tests\b172_paramslot\B172Holder.cls") @(
        'vb6_InStrV(1, (*h)->PV  /* class var .PV field variant */, vb6_VariantFromValue(vb6_BSTR_FromStr(L"t")), 0)',
        'vb6_InStrV(1, (*h)->PZ  /* class var .PZ field variant */, vb6_VariantFromValue(vb6_BSTR_FromStr(L"t")), 0)',
        'vb6_Replace(vb6_CStrStrict((*h)->PV  /* class var .PV field variant */)',
        'vb6_InStrV(1, (*h)->PN  /* class var .PN field variant */, vb6_VariantFromValue(vb6_BSTR_FromStr(L"7")), 0)',
        'vb6_InStrV(1, _vb6_with_0->PZ  /* With class .PZ field variant */, vb6_VariantFromValue(vb6_BSTR_FromStr(L"t")), 0)',
        'vb6_InStr(1, (*h)->PS  /* class var .PS field */,',
        'vb6_InStrV(1, h->PV  /* class var .PV field variant */, vb6_VariantFromValue(vb6_BSTR_FromStr(L"t")), 0)'
    )
    Test-EmitcAbsent 'b172_param_slot_read_lesion' @(
        "$Tests\b172_paramslot\B172Main.bas", "$Tests\b172_paramslot\B172Holder.cls") @(
        'vb6_InStr(1, (*h)->PV',
        'vb6_InStr(1, (*h)->PZ',
        'vb6_InStr(1, (*h)->PN',
        'vb6_Replace((*h)->PV',
        'vb6_InStr(1, _vb6_with_0->PZ',
        'vb6_Len((*h)->PV'
    )
    # 账 #305 §B173 (第六十四刀): 内置/运行时那条实参转换臂 (calleeParams 为空或档为 Variant)
    # 此前**只问文本**「这枚 C 表达式是不是整只槽」, 而上一条「形参类型已知」的臂先问 AST。
    # 同一枚 UDT 的 Variant 成员 u.UV 因此两种命运: Left/Len/Replace/Val 在 builtin_funcs.inc 里
    # 带类型化形参表 => 被 AST 认出并解包; InStr 只登记返回档 (start 可选) => 落这一臂 =>
    # 裸 `vb6_InStr(1, u.UV, …)` = cl C2440 (两台各三枚, 都没 exe)。修后两条臂同口径 (AST ∪ 文本)。
    # 第 3/4 枚 = 六十二/六十三刀那两站今天也走这一臂, 尾注还在; 第 6 枚 = 证人: 形参表已知那一臂
    # 的答案一字未动; 第 7 枚 = String 变量必须继续裸送 (不许二次包装)。
    Test-EmitcShape 'b173_udt_slot_arg_shape' @(
        "$Tests\b173_udtarg\B173Main.bas", "$Tests\b173_udtarg\B173Holder.cls") @(
        'vb6_InStrV(1, u.UV, vb6_VariantFromValue(vb6_BSTR_FromStr(L"t")), 0)',
        'vb6_InStrV(1, u.UV, vb6_VariantFromValue(vb6_BSTR_FromStr(L"7")), 0)',
        'vb6_InStrV(1, (*h)->PV  /* class var .PV field variant */, vb6_VariantFromValue(vb6_BSTR_FromStr(L"t")), 0)',
        'vb6_InStrV(1, m_h->PV  /* class var .PV field variant */, vb6_VariantFromValue(vb6_BSTR_FromStr(L"t")), 0)',
        'vb6_InStr(1, vb6_VariantToString(VB6_SA_AT(vb6_VARIANT, a, 1))',
        # 账 #464 §B164: 这两格 (Len 的实参 / needle 位的字面量) 现在是**具名带权临时量** ——
        # 转换与字面量本身没变, 只是落进了临时量的声明里, 语句末按档收回 ⇒ 钉的形状改成
        # 「声明 + 引用」两枚 (档 = BSTR ⇒ 收回用 vb6_BSTR_Free)。
        'BSTR _own_1 = vb6_CStrStrict(u.UV);',
        # 第七十一刀 (账 #305 §B219): Len(u.UV) 走 vb6_LenV, 少造一枚串临时量 ⇒
        # 后面两枚 needle 的 _own_N 编号前移一位 (4 → 3)。
        'vb6_CStr(vb6_VariantFromValue(vb6_LenV(u.UV)))',
        # §11.259 (第二百七十七刀): Left 改道 vb6_LeftV（不再造串临时量）⇒ 这一格的
        # needle 临时量编号 3 → 2；LeftV 那一形也在这里钉住。
        'vb6_CStr(vb6_VariantFromValue(vb6_LeftV(u.UV, 2)))',
        'BSTR _own_2 = vb6_BSTR_FromStr(L"t");',
        'vb6_InStr(1, s, _own_2)'
    )
    Test-EmitcAbsent 'b173_udt_slot_arg_lesion' @(
        "$Tests\b173_udtarg\B173Main.bas", "$Tests\b173_udtarg\B173Holder.cls") @(
        'vb6_InStr(1, u.UV,',
        'vb6_InStr(1, vb6_VariantToString(vb6_VariantToString',
        'vb6_InStr(1, vb6_VariantToString(s,',
        'vb6_Replace(u.UV,'
    )
    # 账 #305 §B174 (第六十五刀): 「数值实参交进 VB 的字符串形参 ⇒ 按 VB6 的隐式 CStr 折」这条
    # 规则原本有两位主人 —— Fix 175 (问形参表, 形状走 wrapToBSTR) 与 Fix 108c (一张 13 枚名单 +
    # 自己一套形状, 做在 argList 已拼成串之后的文本替换里)。本刀收成一位 = Fix 175, 并补上它
    # 管不着的那一族: **故意不声明形参表**的内在函数 (InStr —— 可选 start 会把位号整体挪错,
    # builtin_funcs.inc:74-76 写明不声明的原因), 位号答在 builtinNoParamTableStringSlot 一处。
    # 第 1/2/3 枚 = 三种数值档各折一次, 且形状都出自 wrapToBSTR (Boolean 那枚从此口径 = "True",
    # 不再是名单自己写的 "-1"); 第 4 枚 = 六十四刀那条槽解包一字未动; 第 5 枚 = 无符号那档从
    # 名单转进共享档位闸 (名单原来独有的四档); 第 6 枚 = 证人: 写了 start 的三实参形, 位号没挪
    # 也没被折; 第 7/8 枚 = 内存宽度那一族 (Len/LenB 对数值与 UDT 交**字节宽度**, VB6 不做 CStr)
    # 仍由它们自己的 sizeof 分派接住 —— 本刀草稿按运行时 C 签名表裸答时, 正是这两条形被打红。
    Test-EmitcShape 'b174_num_str_arg_shape' @(
        "$Tests\b174_numstrarg\B174Main.bas") @(
        'vb6_InStr(1, vb6_CStrLong(n), vb6_BSTR_FromStr(L"1"))',
        'vb6_InStr(1, vb6_CStrDbl(d), vb6_BSTR_FromStr(L"5"))',
        'vb6_InStr(1, vb6_CStrBool(b), vb6_BSTR_FromStr(L"-1"))',
        'vb6_InStrV(1, u.UV, vb6_VariantFromValue(vb6_BSTR_FromStr(L"t")), 0)',
        # 账 #464 §B164: 这两格 (Left 的实参 / needle 位的字面量) 现在是**具名带权临时量** ——
        # 转换与字面量本身没变, 只是落进了临时量的声明里, 语句末按档收回 ⇒ 钉的形状改成
        # 「声明 + 引用」两枚 (档 = BSTR ⇒ 收回用 vb6_BSTR_Free)。
        # 第七十一刀 (账 #305 §B219): 前面 Len 改道后少造一枚串临时量 ⇒ 这两组编号前移一位。
        'BSTR _own_5 = vb6_CStrULong(q);',
        'vb6_Left(_own_5, 10)',
        'BSTR _own_6 = vb6_BSTR_FromStr(L"t");',
        'vb6_InStr(2, s, _own_6)',
        '(int16_t)sizeof(n)',
        '(int32_t)sizeof(vb6_type_U74)'
    )
    Test-EmitcAbsent 'b174_num_str_arg_lesion' @(
        "$Tests\b174_numstrarg\B174Main.bas") @(
        'vb6_InStr(1, n,',
        'vb6_InStr(1, b,',
        'vb6_InStr(vb6_CStrLong(2), s,',
        'vb6_LenB(vb6_CStr',
        'vb6_Len(vb6_CStrLong'
    )

    # <vbeclipse> 账 #305 §B175（第六十六刀）：**没有类型化形参表**的那 66 枚内在函数，字符串
    # 形参位从此也问得到 Fix 175 那一站。八枚 = 注册表家族的四位 + Format 的 style 位 + DeleteSetting
    # 的节位；形状全部出自 wrapToBSTR（与 §B174 同一个口径，档位差异只在那一枚共享闸里）。
    # 第 5/6/7 枚是本格最响的一条：语料里 `GetSetting("A","S","K", 0)` 那一形 369 处、
    # `SaveSetting … , 42` 78 处 —— 修前交的是裸 int32_t，写侧静默存指针、读侧拿它当 wchar_t*。
    Test-EmitcShape 'b175_notab_str_arg_shape' @(
        "$Tests\b175_num_bstr.bas") @(
        'vb6_GetSetting(NB_APP, vb6_BSTR_FromStr(L"Sec"), sKey, vb6_CStrLong(nLen))',
        'vb6_GetSetting(NB_APP, vb6_BSTR_FromStr(L"Sec"), sKey, vb6_CStrDbl(dDef))',
        'vb6_GetSetting(vb6_CStrLong(nLen),',
        'vb6_SaveSetting(NB_APP, vb6_BSTR_FromStr(L"Sec"), sKey, vb6_CStrLong(nSet))',
        'vb6_SaveSetting(NB_APP, vb6_CStrLong(nSec), sKey, vb6_CStrLong(nLen))',
        'vb6_GetAllSettings(NB_APP, vb6_CStrLong(nSec))',
        'vb6_DeleteSetting(_ag1, _ag2, sKey)',
        'vb6_Format(vb6_VariantDouble(1234.567), vb6_CStrLong(nForm)',
        # 第 9/10 枚 = 同一句问句的**反面**: 省略掉的标题位不许折 (真语料 ppProgressCircular.pag:351
        # `InputBox("...", , 100)` —— 占位 0 折成 "0" 就把「没写标题」变成了标题 "0")。
        'vb6_InputBox(vb6_BSTR_FromStr(L"witness omitted title"), 0L, vb6_CStrLong(100), 0, 0'
    )
    # 反针四枚 = 病形本身（数值裸进那一位），第五枚钉「不许二次折」—— 六十五刀在 argtype 那站
    # 量到的双层折 (`vb6_CStrDbl((double)(vb6_VariantToString(...)))`) 不许在这一站重演。
    Test-EmitcAbsent 'b175_notab_str_arg_lesion' @(
        "$Tests\b175_num_bstr.bas") @(
        'vb6_GetSetting(NB_APP, vb6_BSTR_FromStr(L"Sec"), sKey, nLen)',
        'vb6_SaveSetting(NB_APP, vb6_BSTR_FromStr(L"Sec"), sKey, nSet)',
        'vb6_GetSetting(nLen,',
        'vb6_GetAllSettings(NB_APP, nSec)',
        'vb6_InputBox(vb6_BSTR_FromStr(L"witness omitted title"), vb6_CStrLong(0L)',
        'vb6_CStrLong(vb6_CStrLong'
    )
    # 账 #305 §B149 + §B150 (第四十刀): 注册表家族的真往返 + 晚绑定槽的二维元素读写。
    # 读数来源 = .build/b1280_rs (新 exe, x64 与 x86 **逐行相同**, 故同针同过); 外部口径证人 =
    # VB6 真语料 mdoceditor/E-Type/Main.bas:269 (`For i = 0 To UBound(varFiles, 1)` + `varFiles(i, 1)`)。
    # 改前的四档全错而一声不响 (VarType=12 / IsNull=False / UBound 两维都答 0 / 元素读回空串,
    # 见 .build/b1265_nd/r6.txt) => 负控 = 拿 BASE 那台跑同一份新夹具, R1/R2/R4 那几条必红。
    # R3 两枚钉的是「回来的是快照」: 写槽不写注册表 (VB6 同形), 也是「写侧真接到了 ND 落点」的证人。
    # VB6 的 DeleteSetting 有 1/2/3 参三形。第四十一刀 (账 #305 §B149 格③) 接上了**两参那档**:
    #   发码按缺省表把 key 补成空串 → RTL 走 RegDeleteKeyW 删整节。一参那档刻意不补 ——
    #   RTL 在 section 为空时直接 return, 补空串等于把「删应用」静默变成什么都不做 (§B153)。
    #   R6 三枚钉这个两参形状; 负控 = 同一份夹具在 BASE 那台压根编不过 (C2198 参数太少,
    #   .build/b1337_r6/b6/c3-error.log 第 87 行)。R6 的读数在 .build/b1337_r6 (两台逐行相同)。
    # R5 两枚钉的是**同一枚元素的地址**那一形: 发码侧「认这串 C 是不是槽元素读」原先按老名
    # 比文本, 新那枚多维的名字不认 → VarPtr(v(0,1)) 退成复合字面量 (C2440) 或临时盒 (静默)。
    # BASE 上这一条实测交 False (地址没找到) ⇒ 针面能红。
    # ⚠ 变量名刻意不叫 $rsNeedles —— 那名字在下面 rawstr 那一族已经有人用了 (同名后写会盖掉
    #   前写, PSParser 0 错也照样把针换掉, 见 022 记的「PSParser 0 错而绑定已变」那一族)。
    $rsSetNeedles = @("R1-miss-vt=1", "R1-miss-isnull=True",
        "R2-vt=8204", "R2-isnull=False",
        "R2-lb1=0", "R2-ub1=1", "R2-lb2=1", "R2-ub2=2",
        "R2-cell01=K1", "R2-cell02=V1", "R2-cell12=V2",
        "R3-slot-after-write=W2", "R3-registry-unchanged=V2",
        "R5-elemptr-nonzero=True", "R5-cell01-still=K1",
        "R4-after-delete-vt=1", "R4-after-delete-isnull=True",
        "R6-before-vt=8204", "R6-two-arg-delete-vt=1", "R6-two-arg-delete-isnull=True",
        "RS-DONE")
    Add-BasTest "test_registry_settings" "$Tests\test_registry_settings.bas" $rsSetNeedles
    Add-BasTest "test_registry_settings_x86" "$Tests\test_registry_settings.bas" $rsSetNeedles -Arch "x86"

    # <vbeclipse> 回归夹子 (b175_num_bstr, 账 #305 §B175 第六十六刀): 数值实参交进**没有形参表**
    # 的内在函数的字符串形参位 —— 注册表家族真往返 + Format 的 style 位。
    # 读数来源 = .build/k66_fix (新 exe, x64 与 x86 **逐行相同**)。行为负控 = BASE 那台
    # (C3_k66_on.exe = 六十五刀合完那台) 跑同一份夹具: **两台都 cl C2440**
    # (`b175.c(39): 无法从 double 转换到 BSTR`)、无 exe (.build/k66_fix_base/<arch>/c3-error.log)
    # —— 整型那几档今天只是 C4047 (在 -W3 之外) 所以编得过、真跑 AV, 浮点这一档本来就是硬错误。
    # R7/R8 是不依赖地区小数点的证人: 数值 style 折成串之后与手写 "2" 那一形**同答**
    # (Len=8 = 千分位那一形), 于是这条针钉的是「两档汇合」而不是「格式对不对」。
    # ⚠ 变量名不叫 $rsNeedles / $b174Expected —— 那两个名字上面已经有人用了。
    $nb175Needles = @("R1-default-long=12", "R2-default-dbl=1.5", "R3-app-numeric=d3",
        "R4-write-read=42", "R5-num-section=12",
        "R6-gas-vt=8204", "R6-gas-cell=K1|12",
        "R7-fmt-eq=True", "R8-fmt-len=8", "NB-DONE")
    Add-BasTest "b175_num_bstr" "$Tests\b175_num_bstr.bas" $nb175Needles
    Add-BasTest "b175_num_bstr_x86" "$Tests\b175_num_bstr.bas" $nb175Needles -Arch "x86"
    # <vbeclipse> 账 #305 §B176（第六十七刀）：「这一位形参要什么 C 档」原先有三位主人，
    # 第三位（getRuntimeParamCType 那张表）登的是 **VB 书写的个数**、问它的位号却是**发码位置**，
    # 两者不同源 —— InStr 那一格按两参形只登了两枚 BSTR，于是三参形整格错位一格：Variant 的
    # start 位被当成字符串解包、串交进 int32_t 形参。cl 只给一条 C4047（在 -W3 之外，而 C3 的
    # 构建日志根本不打 cl 警告）⇒ 运行期 start = 被截断的指针，InStr **静默答 0**。本刀把这一问
    # 收成一处 builtinNoParamTableFormalCType（档位表），字符串位由它投影出
    # builtinNoParamTableStringSlot —— 同一张表答两问，不再各自抄。
    # 八枚形状针全部出自 .build/k67_w2 的 --emit-c 逐行读数（两台逐字节相同）。
    # 第 2/3 枚 = Variant 进**数值**形参那一半（vb6_VariantToLong），钉「不许裸交结构体」；
    # 第 7/8 枚 = 同一问的两档 arity：三参形 start 在位 0、两参形压根没有 start（haystack
    # 仍在位 0）—— 两枚同时落地才证明位号不再跟书写个数错位。
    Test-EmitcShape 'b176_var_slot_shape' @(
        "$Tests\b176_var_slot.bas") @(
        # 账 #490 §B178: MsgBox 的 RTL 原型扩到 VB6 五参全签名 ⇒ 三参那一形现在补两位
        #   (helpfile/context 的 NULL / 0)。转换本身 (三个 vb6_VariantTo*) 一字没变。
        'vb6_MsgBox(vb6_VariantToString(vP), vb6_VariantToLong(vBtn), vb6_VariantToString(vTitle), NULL, 0)',
        'vb6_SendKeys(vb6_VariantToString(vKeys), vb6_VariantToLong(vWait))',
        'vb6_SetAttr(vb6_VariantToString(vName), vb6_VariantToLong(vAttr))',
        # 账 #464 §B164: 那一格 (SavePicture 的实参) 现在是**一枚具名带权临时量** ——
        # 转换本身没变, 只是它落进了临时量的声明里, 语句末按档收回。
        # §11.263: 同一过程里前面多了两枚 `_own_clng_N` ⇒ 这一枚的号从 _own_5 挪到 _own_9
        #   (号是共享计数器, 只挪位不变形)。
        'BSTR _own_9 = vb6_VariantToString(vName);',
        'vb6_SavePicture(pic, _own_9)',
        # §11.263: Start 位折 CLng 现在提成一条语句 (start 本就最左求值 ⇒ 次序不变),
        #   实参表里因此没有「调用」⇒ §B164 的 gate ④ 仍能提名 needle 的现造串。
        'const int32_t _own_clng_10 = vb6_CLng(vS3);',
        'vb6_InStrV(_own_clng_10, vb6_VariantFromValue(w1), vNeedle, 0)',
        'vb6_InStrC(_own_clng_11, w1, vb6_BSTR_FromStr(L"7"), vb6_VariantToLong(vCmp))',
        'vb6_InStr(_own_clng_1, s1, _own_2)',
        'vb6_InStrV(1, vKey, vb6_VariantFromValue(vb6_BSTR_FromStr(L"text")), 0)'
    )
    # 反针七枚：前四枚 = 病形本身（Variant 裸交进 BSTR 位 / 串交进数值位 / 指针位被解包），
    # 第 5 枚钉「不许二次折」（六十五刀在 argtype 那站量到的双层折不许在这一站重演），
    # 第 6 枚钉 needle 位**不许预先解包** —— vb6_InStr 是 _Generic 宏，它自己会走 vb6_InStrVar
    # 解包并 SysFreeString；发码侧抢先解一次就多出一枚没人回收的临时串（§B176 读数③）。
    Test-EmitcAbsent 'b176_var_slot_lesion' @(
        "$Tests\b176_var_slot.bas") @(
        'vb6_MsgBox(vP,',
        'vb6_GetSetting(BV_APP, vSec,',
        'vb6_InStr(vb6_VariantToString(vS4)',
        'vb6_SavePicture(vb6_VariantToString',
        'vb6_VariantToString(vb6_VariantToString',
        'vb6_InStr(vb6_VariantToLong(vS3), w1, vb6_VariantToString(vNeedle)',
        'vb6_Format(dNum, vStyle'
    )
    # 真跑读数来源 = .build/k67_w2（新 exe，x64 与 x86 **逐行相同**）。V1/V2 是形②那一位的
    # 读数（start 是 Variant 的三参形），V3 是没写 Variant 的那一形 = 证人（老形状不许变），
    # V4 钉两参形不许被当成 start。V5..V7 是注册表家族真往返、V8..V10 是 Format 的 style 位。
    # 行为负控分两条，因为两形的 BASE 表现根本不同：
    #   形①（Variant 进 BSTR 位）：整份夹具在 BASE 那台**压根编不过** —— 两台各十六枚 cl C2440、
    #     无产物（.build/k67_base2/{x64,x86}/c3-error.log）；
    #   形②（Variant 进 int32_t 位）：BASE **编得过、静默答错**。单独一份只含 InStr 的探针
    #     (.build/k67_istr_probe2.bas, BASE 读数 .build/k67_istr2_{x64,x86}) 四行全答 0，
    #     修后六/0/四/七 —— 而这条探针在 BASE x64 上**有过一次答对**（截断后的指针低 32 位
    #     恰好落进串长之内，.build/k67_istr_base/x64 那次 I1=6）⇒ 「BASE 上也对」只是反面证人
    #     不够格，真跑判据必须钉在 NEW 这一台的确定值上（V1=4 与 V2=0 两头，缺一头不成立）。
    $bv176Needles = @("V1-start4=4", "V2-start5=0", "V3-start2=4", "V4-twoarg=0",
        "V5-roundtrip=roundtrip", "V6-vartype=8", "V7-miss=roundtrip",
        "V8-fmt=1235", "V9-fmt-lit=1235", "V10-fmt-len=4", "BV-DONE")
    Add-BasTest "b176_var_slot" "$Tests\b176_var_slot.bas" $bv176Needles
    Add-BasTest "b176_var_slot_x86" "$Tests\b176_var_slot.bas" $bv176Needles -Arch "x86"
    # <vbeclipse> 账 #305 §B177（第六十八刀）：InStr 的 needle 位**一位两答** —— 数值实参要折成串
    # (VB6 隐式 CStr)，Variant 实参要保留整只槽。§11.261 起后者改走 vb6_InStrV（Null 传播），
    # 数值那一半仍由 Fix 175 折成 BSTR；位号仍只由 builtinNoParamTableDispatchSlot 一处给出。
    # 六十七刀把这一位在「写了 start」的两形答成空，于是**数值那一半跟着掉了**：`InStr(2, s, 7)`
    # 发裸 int 进 `wchar_t*`，cl 不报，两台跑到那行都崩（实测修前 x64 与 x86 都停在 N5 那行、
    # 只剩前四行输出；六十六刀那台答 4）。两参形与「串首三参形」早期还多折一层：20000 次
    # `InStr(hay, vStr)` 比同形状的 String 实参多 753664 字节（两台修前 753664、修后 0）。
    # 位号只在一处数（`builtinNoParamTableDispatchSlot`），档位与 Variant 是否保留都是它的投影。
    $b177Needles = @("N1-twoarg-lit=4", "N2-twoarg-long=4", "N5-start-lit=4", "N6-start-long=4",
        "N13-cmp-long=4", "N14-start-cmp-long=4", "N3-twoarg-varstr=4", "N4-twoarg-varnum=4",
        "N7-start-varstr=4", "N8-cmp-varstr=4", "N10-start-cmp-varstr=4", "N15-miss=0",
        "N16-bin-vs-text=0|4", "B177-apiBad=0", "B177-leak-ok=Y", "B177-acc=4",
        "C3ProbeB177-DONE")
    Add-BasTest "b177_instr_needle" "$Tests\b177_instr_needle.bas" $b177Needles
    Add-BasTest "b177_instr_needle_x86" "$Tests\b177_instr_needle.bas" $b177Needles -Arch "x86"
    # 发码针：六枚数值折算（两形不写 start、两形写 start、两形带 compare）+ 五枚 Variant 走 InStrV
    # + 一枚 haystack 位为 Variant 时也走 InStrV，最后一枚保留普通 InStr 的数值 needle 对照。
    Test-EmitcShape 'b177_instr_needle_shape' @(
        "$Tests\b177_instr_needle.bas") @(
        # 账 #464 §B164: needle 位 / haystack 位上**现造**的那些带权临时量现在都**提了名**
        #   (BSTR _own_N = ...; 实参换成 _own_N; 语句末 vb6_BSTR_Free(_own_N);) ——
        #   转换本身 (vb6_CStrLong / vb6_VariantToString) 没变, 只是落进了声明里。
        # ⇒ 钉的形状从「内联」改成「声明 + 引用」两枚 (档 = BSTR)。
        'BSTR _own_1 = vb6_CStrLong(7);',
        'vb6_InStr(1, hay, _own_1)',
        'BSTR _own_2 = vb6_CStrLong(nLong);',
        'vb6_InStr(1, hay, _own_2)',
        'BSTR _own_3 = vb6_CStrLong(7);',
        'vb6_InStr(2, hay, _own_3)',
        'BSTR _own_4 = vb6_CStrLong(nLong);',
        'vb6_InStr(2, hay, _own_4)',
        'BSTR _own_5 = vb6_CStrLong(nLong);',
        'vb6_InStrC(1, hay, _own_5, 1)',
        'BSTR _own_6 = vb6_CStrLong(nLong);',
        'vb6_InStrC(2, hay, _own_6, 1)',
        'vb6_InStrV(1, vb6_VariantFromValue(hay), vStr, 0)',
        'vb6_InStrV(1, vb6_VariantFromValue(hay), vStr, 1)',
        # §11.263: w 族那两条三参形换了个读法 —— `InStr(wHay, wVar, wCmp)` 的首参 wHay 是
        #   Start 位 (不是 String1), 所以它先被提成 `_own_clng_N` 再当起点用; needle 那枚
        #   `_own_9` 因为共享号计数器随后挪到 `_own_10` (形状未变, 只挪位)。
        'const int32_t _own_clng_9 = vb6_CLng(wHay);',
        'vb6_InStrV(_own_clng_9, wVar, wCmp, 0)',
        'vb6_InStrV(wNum, vb6_VariantFromValue(wHay), wVar, vb6_VariantToLong(wCmp))',
        'vb6_InStrV(1, wVar, vb6_VariantFromValue(wHay), 0)',
        'BSTR _own_10 = vb6_CStrLong(7);',
        'vb6_InStr(wNum, wHay, _own_10)'
    )
    # 反针：前两枚 = 六十七刀丢掉的那一半（裸数值进 needle 位），中两枚 = 多折的那一半
    # （needle 位被预先解包），第五枚钉「不许二次折」，最后一枚钉四参形也不许预先解包。
    Test-EmitcAbsent 'b177_instr_needle_lesion' @(
        "$Tests\b177_instr_needle.bas") @(
        'vb6_InStr(2, hay, 7)',
        'vb6_InStr(2, hay, nLong)',
        'vb6_InStr(1, hay, vb6_VariantToString(vStr)',
        'vb6_InStrC(1, hay, vb6_VariantToString(vStr)',
        'vb6_VariantToString(vb6_VariantToString',
        'vb6_InStrC(wNum, wHay, vb6_VariantToString(wVar), '
    )
    # <vbeclipse> 账 #305 第318刀（账 #594）：单模块工程里用户函数返回 Variant 时，发码用的是
    # **裸名** `vb6_<proc>`（只有多模块工程才带模块前缀）。驱动预扫描只登记了
    # `vb6_<模块>_<proc>` 与 `vb6_pv_<proc>` 两形 ⇒ cExprIsVariant 把它答成裸标量，
    # `Select Case Fn()` 于是发 `BSTR _vb6_select_0 = vb6_VPick();`（cl C2440；这份夹具的
    # --emit-c 在 x64 与 x86 上逐字节相同，所以两个架构同一个病）。修法 = 驱动补登裸名，
    # 条件与 cProcName 同一条（externalModules 为空且不是类模块）。
    $b594Needles = @("B594-VS-1=abc", "B594-VS-2=2", "B594-VS-3=pv", "B594-DONE")
    Add-BasTest "b594_variantselect" "$Tests\b594_variantselect.bas" $b594Needles
    Add-BasTest "b594_variantselect_x86" "$Tests\b594_variantselect.bas" $b594Needles -Arch "x86"
    # 发码针：三种返回档（String / 数值 / Private）都进同一枚 Variant 解包出口。
    Test-EmitcShape 'b594_variantselect_shape' @(
        "$Tests\b594_variantselect.bas") @(
        'BSTR _vb6_select_0 = vb6_VariantToString(vb6_VPick());',
        'int32_t _vb6_select_1 = vb6_VariantToLong(vb6_NPick());',
        'BSTR _vb6_select_2 = vb6_VariantToString(vb6_PPick());'
    )
    # 反针：病形本体 = 三枚裸调用赋值（修复前那台的产物逐枚对得上这里）。
    Test-EmitcAbsent 'b594_variantselect_lesion' @(
        "$Tests\b594_variantselect.bas") @(
        'BSTR _vb6_select_0 = vb6_VPick();',
        'int32_t _vb6_select_1 = vb6_NPick();',
        'BSTR _vb6_select_2 = vb6_PPick();'
    )

    # <vbeclipse> 账 #305 第320刀（账 #592）：`App.Title` 的真值是 .vbp 的 Title（VB6 允许运行期改），
    # 不是 EXE 名；MsgBox 省略题头时 VB6 也用它。改前三面各错各的：读折 `vb6_App_EXEName()`、
    # 写发成 `vb6_App_EXEName() = ...`（cl C2106，整棵工程编不过）、省略题头递空串。
    # 修法 = 运行期真值只住 RTL 一格，入口点在 vb6_Init() 之后播种；读写各一处出口；MsgBox 借同一格。
    # 单文件夹具（无 .vbp）钉住旧口径：未播种时读回 EXEName。
    $b592Needles = @("APT-seed=B592 Title", "APT-set=renamed", "APT-empty=[]", "APT-exe=B592AppTitle", "APT-done")
    Test-Vbp "b592_app_title" "$Tests\b592_apptitle\B592.vbp" $b592Needles
    Test-Vbp "b592_app_title_x86" "$Tests\b592_apptitle\B592.vbp" $b592Needles -Arch "x86"
    $b592FbNeedles = @("APT-fallback=b592_apptitle_fallback", "APT-fallback-exe=b592_apptitle_fallback", "APT-fallback-done")
    Add-BasTest "b592_app_title_fallback" "$Tests\b592_apptitle_fallback.bas" $b592FbNeedles
    Add-BasTest "b592_app_title_fallback_x86" "$Tests\b592_apptitle_fallback.bas" $b592FbNeedles -Arch "x86"
    # 发码针：播种（.vbp 的 Title）、读、两种写都要走同一格。
    Test-EmitcShape "b592_app_title_shape" @(
        "$Tests\b592_apptitle\B592.vbp") @(
        'vb6_SetAppTitle(L"B592 Title");',
        'vb6_App_Title()',
        'vb6_SetAppTitle(vb6_BSTR_FromStr(L"renamed"));',
        'vb6_SetAppTitle(vb6_BSTR_FromStr(L""));'
    )
    # 反针：旧左值形本体（`vb6_App_EXEName() = …`）一律不许在场。
    Test-EmitcAbsent "b592_app_title_lesion" @(
        "$Tests\b592_apptitle\B592.vbp") @(
        'vb6_App_EXEName() = '
    )

    # <vbeclipse> 账 #604（第321刀）：319 刀给混合标签的 Variant Select 发的每一枚标签箱是
    # `vb6_VARIANT _vb6_select_lbl_N = vb6_VariantString(vb6_BSTR_FromStr(L"…"));`，那枚临时 VARIANT
    # 从不 VariantClear ⇒ 每执行一次这条 Select，每枚**串字面量标签**现造的那只 BSTR 就漏掉。
    # 实测（同一夹具 + 同一份产物形状，20 万轮 × 3 枚字面标签的 PagefileUsage 增量）：
    #   BASE x64 +31014912 B / x86 +15118336 B（S604-leak-ok=N）；修复后两台都是 0（=Y）。
    # 修法 = 「这枚箱有没有拿下所有权」只问 variantRhsOwnsValue，owns 的在 if 链之后清；
    # borrowed（裸串变量 / Variant 槽的浅别名）一个都不清 —— 清下去放的就是别人还活着的块。
    # 后四条是所有权护栏：借用/槽两形各看「Select 之后改一次再读回」，清错当场踩已释放块。
    $b604Needles = @("S604-lit=1", "S604-borrow=1", "S604-borrow-after=omega", "S604-slot=1",
        "S604-slot-after=zzz", "S604-num=2", "S604-range=3", "S604-warm=50",
        "S604-api1=1", "S604-api2=1", "S604-leak-ok=Y", "S604-acc=200050", "S604-DONE")
    Add-BasTest "b604_select_label_owner" "$Tests\b604_select_label_owner.bas" $b604Needles
    Add-BasTest "b604_select_label_owner_x86" "$Tests\b604_select_label_owner.bas" $b604Needles -Arch "x86"
    # 发码针：字面标签的箱有 VariantClear，借来的那两枚（裸串变量 / Variant 槽）**没有**。
    Test-EmitcShape "b604_select_label_owner_shape" @("$Tests\b604_select_label_owner.bas") @(
        'vb6_VariantClear(&_vb6_select_lbl_',
        'vb6_VARIANT _vb6_select_lbl_'
    )

    # <vbeclipse> 账 #606（第324刀）：Case 标签**本身就是整枚 Variant 槽**时，四条承载档里前三条
    # （串承载 / 浮点承载 / Long 解包）都把主语折成一个标量，再拿标量去比那枚结构体 —— 修复前
    # 四档主语实测全部发**编不过的 C**（同一夹具在修复前那台编译器上 cl exit=2）：
    #   Variant / Long 档 -> error C2088: 「==」对于 struct 非法
    #   String 档        -> error C2440: vb6_VARIANT -> const wchar_t*
    #   Double 档        -> error C2440: vb6_VARIANT -> float
    # 修法 = 主人 selectCaseLabelClass 同一次遍历顺带回答「有没有一枚标签是整枚槽」，有则承载档
    # 一律改走整枚槽 + 逐项 VarCmp；主语不是槽的那三档按 wrapVariantValue 唯一出口装箱。
    # 形状由 check_select_carrier_authority R7 钉（折档那三形回来就红）。
    $b606Needles = @("S606-v-lit=lit", "S606-v-slot=slot", "S606-v-none=none",
        "S606-l-lit=lit", "S606-l-slot=slot", "S606-l-none=none",
        "S606-s-lit=lit", "S606-s-slot=slot", "S606-s-none=none",
        "S606-d-lit=lit", "S606-d-slot=slot", "S606-d-none=none",
        # 末四行 = 槽标签落在关系形 (`Case Is > w`) 与范围形 (`Case 1 To w`) 上。
        "S606-is-gt=gt", "S606-is-no=no", "S606-to-in=in", "S606-to-no=no", "S606-DONE")
    Add-BasTest "b606_slot_label" "$Tests\b606_slot_label.bas" $b606Needles
    Add-BasTest "b606_slot_label_x86" "$Tests\b606_slot_label.bas" $b606Needles -Arch "x86"
    # 发码针：主语与槽标签都在整枚槽上比（装箱走唯一那处），被折档的三形一条都不许留。
    Test-EmitcShape "b606_slot_label_shape" @("$Tests\b606_slot_label.bas") @(
        'vb6_VARIANT _vb6_select_',
        'vb6_VarCmpEq(&_vb6_select_',
        'vb6_VariantFromValue((*w))',
        'vb6_VarCmpGt(&_vb6_select_',
        # Fix 433: `Case 1 To w` 的下界是**类型化字面量** 1 ⇒ 打类型档 vb6_VarSelCmpGe;
        # 上界 w 是槽 ⇒ 仍打混合档 vb6_VarCmpLe (下面那一针)。分档前这里两枚都是 VarCmp。
        'vb6_VarSelCmpGe(&_vb6_select_',
        'vb6_VarCmpLe(&_vb6_select_'
    )
    Test-EmitcAbsent "b606_slot_label_no_fold" @("$Tests\b606_slot_label.bas") @(
        '== (*w)',
        'vb6_StrCmp(_vb6_select_',
        'vb6_VariantToLong((*v))',
        '> (*w)',
        '(float)((*w))'
    )

    # <vbeclipse> 账 #305 §B180（第六十九刀）：`StrPtr(<Variant>)` 曾经发
    # `vb6_StrPtr(vb6_VariantToString(v))` —— 而 `vb6_VariantToString` 的定义就一句 `return vb6_CStr(v)`
    # (= `vb6_Format(...)`) ⇒ **每次调用现造一枚 BSTR**，地址交给 Win32 之后那枚串没人回收。
    # 两台实测（`.build/k69sp`，18000 次减去同形状普通 String 的零分配基线窗）=
    # x64 1089536 / x86 909312 字节；真语料 18 份文件 41 处，全坐在 `lpszIcon` / `pszText` /
    # `CreateWindowExW` / `FindFirstFileW` / `VarI8FromStr` / `dwTypeData` 这些指针交接位上。
    # 修法 = `vt` 已是串时**借**槽里那枚 BSTR（RTL 新出口 `vb6_StrPtrVar`），发码侧由一枚**看实参**的
    # 问句撤回解包 + `builtin_fixup` 改 callee 名（两站同归一处）。⚠ 这一问不许按位号无条件答槽：
    # 同一个 `vb6_StrPtr(` 在全语料 1720 处里只有 41 处是槽，其余 1679 处交的是普通 String 变量 / 数组元素 / 解引用（逐枚分解见台账 §B180 的订正条），无条件答槽会把它们全打成
    # C2440（读数 = `.build/k69_strptr_census.txt`）。非串那档仍 mint，那半归 §B164 形①。
    # BalloonTooltips 家族 (2026-11-06): P2/P3 由 "=0" 改为 "非 0" —— VB6 的 StrPtr 只对
    # vbNullString 答 0, `e = ""` / Variant 装的 "" 是真零长 BSTR (参考 VB6 产物用
    # `SetWindowTheme hTT, StrPtr(""), StrPtr("")` 关视觉样式即为证)。P6 钉"未赋值 = NULL"。
    $b180Needles = @("P1-var-string-nonzero=Y", "P2-empty-string-nonzero=Y",
        "P3-variant-empty-string-nonzero=Y", "P4-var-numeric-nonzero=Y", "P5-stable=Y",
        "P6-unassigned-string-null=Y",
        "B180-apiBad=0", "B180-leak-ok=Y", "B180-acc=-1", "C3ProbeB180-DONE")
    Add-BasTest "b180_strptr_variant" "$Tests\b180_strptr_variant.bas" $b180Needles
    Add-BasTest "b180_strptr_variant_x86" "$Tests\b180_strptr_variant.bas" $b180Needles -Arch "x86"
    # 发码针：三枚 Variant 形走收槽的出口（装串 / 装空串 / 装数值），两枚证人钉「普通 String
    # 变量与空串变量**照旧**走 `vb6_StrPtr`（不许过度改道）， witness 子程序里两枚各一档。
    Test-EmitcShape 'b180_strptr_variant_shape' @(
        "$Tests\b180_strptr_variant.bas") @(
        'vb6_StrPtrVar(vStr);',
        'vb6_StrPtrVar(vEmptyStr);',
        'vb6_StrPtrVar(vNum);',
        'vb6_StrPtr(e);',
        'vb6_StrPtr(s);',
        'vb6_StrPtrVar(wHay);',
        'vb6_StrPtr(wTxt);'
    )
    # 反针：前两枚 = 病形本体（解包后进 StrPtr / mint 分支被绕进解包），中两枚 = 二次解包与
    # 把 String 变量也改道到收槽出口（那正是普查警告过的 1478 处误伤形状）。
    Test-EmitcAbsent 'b180_strptr_variant_lesion' @(
        "$Tests\b180_strptr_variant.bas") @(
        'vb6_StrPtr(vb6_VariantToString(',
        'vb6_StrPtr(vb6_CStr(',
        'vb6_StrPtrVar(vb6_VariantToString(',
        'vb6_VariantToString(vb6_VariantToString(',
        'vb6_StrPtrVar(e)',
        'vb6_StrPtrVar(s)'
    )
    # <vbeclipse> 账 #305 §B181（第七十一刀）：`StrPtr` / `StrConv` 收一枚 **ByRef Byte() 形参**时，
    # 以前交出去的是 SafeArray **描述符**的地址，不是数据首地址 —— cl 在 C 里只警告不拦，静默。
    # 两处独立成因，都用本夹具自己的形状在修前那台（`C3_k69_new.exe`）上量到：① 字节数组名单
    # 压根没有「形参」那条登记路（模块级与局部都有：`cgen_decl_var.cpp:85` / `cgen_localdecl.cpp:104`），
    # ② 剥 `(*x)` 的长度闸写作 `> 4` ⇒ 单字母形参连查表那一步都没进。BASE 读数 = formal 指针 ≠
    # 调用方指针、delta 非 0、`lstrlenW` 把描述符头读成 3；修后两台逐行相同（都是 2 / 都是 Y）。
    $b181Needles = @("C3ProbeB181-P1-short-formal-same=Y", "C3ProbeB181-P2-long-formal-same=Y",
        "C3ProbeB181-P3-short-formal-len=2", "C3ProbeB181-P4-long-formal-len=2",
        "C3ProbeB181-P5-module-len=2", "C3ProbeB181-P6-caller-nonzero=True", "C3ProbeB181-DONE")
    Add-BasTest "b181_baformal" "$Tests\b181_baformal.bas" $b181Needles
    Add-BasTest "b181_baformal_x86" "$Tests\b181_baformal.bas" $b181Needles -Arch "x86"
    # 发码针：单字母与长名两枚形参都走数据指针出口；兄弟站 StrConv 同一条腿；模块级那枚是**证人**
    # （修前修后都在，钉「这一站本来就对的那些形状不许动」）；最后一枚 = 非字节数组的元素照旧走裸
    # `vb6_StrPtr`，钉这一档没被过度改道。
    Test-EmitcShape 'b181_baformal_shape' @(
        "$Tests\b181_baformal.bas") @(
        'vb6_SafeArrayDataPtr((*b))',
        'vb6_SafeArrayDataPtr((*data))',
        'vb6_StrConvFromByteArray((*data)',
        'vb6_SafeArrayDataPtr(m_Module)',
        'vb6_StrPtr(VB6_SA_AT'
    )
    # 反针：前三枚 = 病形本体（描述符指针进 BSTR 形参）；后两枚 = 把 String 数组元素也改道过去
    # 的过度形状（那正是 §B180 那条普查警告过的误伤方向）。
    Test-EmitcAbsent 'b181_baformal_lesion' @(
        "$Tests\b181_baformal.bas") @(
        'vb6_StrPtr((*b))',
        'vb6_StrPtr((*data))',
        'vb6_StrConv((*data)',
        'vb6_SafeArrayDataPtr(VB6_SA_AT',
        'vb6_StrConvFromByteArray(VB6_SA_AT'
    )

    # <vbeclipse> 账 #305 §B182（第七十三刀）：一枚 Integer **形参**的赋值从不查 16 位范围 ——
    # 模块级与局部 Integer 的存值都走 vb6_ChkInt（越界 = run-time error 6 Overflow），而三条形参臂
    # 把 Integer 只折进 knownLongVars_、没进 knownIntVars_ ⇒ 发码成裸 `(*fi) = 40000;`，C 静默
    # 截断成 -25536 并**顺着 ByRef 写回调用方的变量**。BASE 读数 = P2 一声不响、P6 = -25536；
    # 修后两台逐行相同：P2 报 6、P6 保持 1（那次存值被拒 ⇒ 调用方没被污染）。
    # P9 = Long 形参的证人：32 位目标不许被窄检查碰。
    $b182Needles = @("C3ProbeB182-P1-local-raised=6", "C3ProbeB182-P2-formal-raised=6",
        "C3ProbeB182-P3-module-raised=6", "C3ProbeB182-P4-byval-inrange-ok=6",
        "C3ProbeB182-P5-formal-inrange-ok", "C3ProbeB182-P6-sink-after-outofrange=1",
        "C3ProbeB182-P7-sink-after-inrange=7", "C3ProbeB182-P8-untouched=2",
        "C3ProbeB182-P9-long-formal-ok=40000", "C3ProbeB182-DONE")
    Add-BasTest "b182_intformal" "$Tests\b182_intformal.bas" $b182Needles
    Add-BasTest "b182_intformal_x86" "$Tests\b182_intformal.bas" $b182Needles -Arch "x86"
    # 发码针：ByRef 与 ByVal 两形形参都上窄检查；模块级/局部那两枚是**证人**（修前修后都在，钉
    # 「本来就对的那些形状不许动」）；最后一枚 = Long 形参的裸存照旧。
    Test-EmitcShape 'b182_intformal_shape' @(
        "$Tests\b182_intformal.bas") @(
        '(*fi) = vb6_ChkInt(40000)',
        # C30-10 第四十六刀: `fv + 1` 两侧都是 Integer 档 ⇒ 发码逐步套 vb6_ChkInt（越界错误 6），
        # 而赋值那一层的闸不再重套一次（同一个检查只做一遍）。
        'fv = vb6_ChkInt((int32_t)(fv) + (int32_t)(1))',
        'li = vb6_ChkInt(40000)',
        'gi = vb6_ChkInt(40000)',
        '(*lg) = 40000'
    )
    # 反针：前两枚 = 病形本体（形参存值不查范围）；后两枚 = 过度形状的闸（Long 形参、Single 形参
    # 都不许被卷进窄检查——Single 的存值走它自己的浮点档，与这一问无关）。
    Test-EmitcAbsent 'b182_intformal_lesion' @(
        "$Tests\b182_intformal.bas") @(
        '(*fi) = 40000;',
        'fv = (fv + 1);',
        'vb6_ChkInt((*lg))',
        'vb6_ChkInt((*fi) +'
    )

    # <vbeclipse> 账 #305 §B183（第七十四刀）：Integer **类字段**的存值也不查 16 位范围 —— 类成员扫描
    # 把 Long/Integer/Boolean 一起折进放宽档 classLongMembers_，而那张表全仓只有三处过程入口整份拷回
    # knownLongVars_；于是一枚类自己的代码里，裸名成员左值在窄档表之前先被放宽档答成 32 位 ⇒
    # `ci = 40000` 发成裸存：VB6 给 run-time error 6 **且保留旧值**，C 静默截成 -25536 并写回字段。
    # 修法 = 同一条折叠臂旁另立窄档表 classIntMembers_（m_ 与裸名两拼都记）+ 三处入口各补一行恢复；
    # **不摘**放宽档里的 Integer（它另有消费方，双登记是本文件族既有口径：Byte 账 #123 / Boolean
    # ai/022 W1 / Date Fix 175）。窄表全仓只有一位消费点 narrowTargetTypeOf ⇒ 本刀唯一后果 = 越界存值多套一层 vb6_ChkInt。
    # BASE 读数（两台逐行相同）= P1/P2/P7 一声不响、P3/P4 都是 -25536；修后：三处报 6、两处读回保住
    # 上一次那个合法值。P0 = 合法存值照旧落位（检查不许改答案）；P5/P6/P8 = 证人（Byte 字段本来就响、
    # Long 字段不许被卷进窄检查）。
    $b183Needles = @("C3ProbeB183-P0-seed=12345|23456", "C3ProbeB183-P1-bare-raised=6",
        "C3ProbeB183-P2-fromlong-raised=6", "C3ProbeB183-P7-private-raised=6",
        "C3ProbeB183-P3-ci-kept=12345", "C3ProbeB183-P4-pf-kept=23456",
        "C3ProbeB183-P5-byte-raised=6", "C3ProbeB183-P6-long-noerr",
        "C3ProbeB183-P8-cl=40000", "C3ProbeB183-DONE")
    Test-Vbp 'b183_int_field' "$Tests\b183_intfield\B183.vbp" $b183Needles
    Test-Vbp 'b183_int_field_x86' "$Tests\b183_intfield\B183.vbp" $b183Needles -Arch "x86"
    # 发码针：前三枚 = 三条病形（裸名 / 来源是 Long 变量 / 私有字段）都上了 vb6_ChkInt；中间两枚 =
    # 合法值那一趟也被套上但答案不变（钉「检查不改数」）；后两枚 = 证人形状（Byte 仍走 ChkByte、
    # Long 仍是裸存），BASE 与 NEW 都在场。
    Test-EmitcShape 'b183_intfield_shape' @(
        "$Tests\b183_intfield\B183Main.bas",
        "$Tests\b183_intfield\B183Holder.cls") @(
        'me->ci = vb6_ChkInt(40000);',
        'me->ci = vb6_ChkInt(t);',
        'me->pf = vb6_ChkInt(40000);',
        'me->ci = vb6_ChkInt(12345);',
        'me->cb = vb6_ChkByte(300);',
        'me->cl = 40000;'
    )
    # 反针：前四枚 = 病形本体（BASE 产物各命中一次，NEW 全 0）；后两枚 = 过度形状的闸（Long 字段、
    # Byte 字段都不许被挪进 ChkInt——那是把别一档的宽度答案改嫁过来）。
    Test-EmitcAbsent 'b183_intfield_lesion' @(
        "$Tests\b183_intfield\B183Main.bas",
        "$Tests\b183_intfield\B183Holder.cls") @(
        'me->ci = 40000;',
        'me->ci = t;',
        'me->pf = 40000;',
        'me->pf = 23456;',
        'vb6_ChkInt(me->cl)',
        'me->cb = vb6_ChkInt'
    )
    # <vbeclipse> 账 #305 §B184（第七十五刀）：「这枚左值有多窄」那一问收成一张表、四站都问它。
    # 改前这条问句在发码侧住两家：① 赋值站 narrowCheckAssign 自己手抄了一遍宽度 switch，
    # ② COM 字段写回那条链压根不知道有这张表（`me->ci = (int16_t)value.lVal;` 是裸 C 截断）。
    # 另一大片缺的是**接收者拼写出来**的那一族 —— narrowTargetTypeOf 的成员臂只认
    # SymbolKind::UserDefinedType，于是 `Me.ci` / `h.ci`（类形参）/ `k.ci`（局部对象变量）/
    # `With h : .ci` 四种拼法全落同一句裸存：40000 存进 int16_t 变 -25536，而真 VB6 交 error 6
    # **且保住上一个合法值**（第七十四刀 §B183 只修了类内那个裸名拼法 ci = 40000）。
    # 修法 = 表 narrowCheckFnForVbType（Byte/Integer/Long → 检查名 + 位宽，一处声明一处定义）
    # + 字段档权威 classFieldKind（§B169 那趟工程级预扫描）+ §B170 同一条否决（类里有同名
    # 方法/属性时这一句归属性那一路）；With 那一站补上同一个包装。⚠ Long / Boolean 两臂刻意不动：
    # 前者源本就 32 位不截，后者是归一不是截断。
    # BASE 读数（两台逐行相同，.build/k75_base_{x64,x86}/）= P1/P5/P3/P7/P13 一声不响、
    # ci 读回 -25536、cb 读回 44、P12 读回 6（C 截断，VB6 是四舍五入）；修后：五处报 6、
    # 三处读回保住上一次那个合法值、P12 = 7。证人 = P9/P9b（Long 字段不许被卷进新闸）、
    # P10（Boolean 归一）、P15（同名属性仍走 prop_let = 否决生效）。
    $b184Needles = @("C3ProbeB184-P0-seed=12345|200|7", "C3ProbeB184-P1-me-raised=6",
        "C3ProbeB184-P2-ci-kept=12345", "C3ProbeB184-P5-with-raised=6",
        "C3ProbeB184-P6-ci-kept2=12345", "C3ProbeB184-P3-mebyte-raised=6",
        "C3ProbeB184-P4-cb-kept=200", "C3ProbeB184-P7-param-raised=6",
        "C3ProbeB184-P8-ci-kept3=12345", "C3ProbeB184-P12-float-round=7",
        "C3ProbeB184-P13-local-raised=6|1111", "C3ProbeB184-P15-prop=7",
        "C3ProbeB184-P9-long-noerr", "C3ProbeB184-P9b-cl=40000",
        "C3ProbeB184-P10-bool-noerr", "C3ProbeB184-DONE")
    Test-Vbp 'b184_field_narrow' "$Tests\b184_fieldw\B184.vbp" $b184Needles
    Test-Vbp 'b184_field_narrow_x86' "$Tests\b184_fieldw\B184.vbp" $b184Needles -Arch "x86"
    # 发码针：前六枚 = 四条病形（Me. / With / 类形参 / 局部对象变量）+ COM 写回 + 浮点那一路
    # 都上了表里那枚检查；后三枚 = 证人形状（Long、Boolean 字段仍是裸存，同名属性仍走 prop_let），
    # 这两类在 BASE 与 NEW 都在场（钉「本刀不许把它们卷进来」的发码那一半）。
    Test-EmitcShape 'b184_fieldw_shape' @(
        "$Tests\b184_fieldw\B184Main.bas",
        "$Tests\b184_fieldw\B184Holder.cls",
        "$Tests\b184_fieldw\B184Peer.cls") @(
        'me->ci  /* class var .ci field */ = vb6_ChkInt(40000);',
        '_vb6_with_0->ci = vb6_ChkInt(40000);  /* With class field write */',
        '(*h)->ci  /* class var .ci field */ = vb6_ChkInt(t);',
        'k->ci  /* class var .ci field */ = vb6_ChkInt(40000);',
        'me->ci = vb6_ChkInt(value.lVal);',
        'me->ci  /* class var .ci field */ = vb6_ChkInt(vb6_FltToLng(d));',
        'me->cl  /* class var .cl field */ = 40000;',
        'me->bl  /* class var .bl field */ = 300;',
        'vb6_B184Holder_prop_let_Pi(k, 7);'
    )
    # 反针：前六枚 = 病形本体（BASE 上各命中一次，NEW 全 0）；后两枚 = 过度形状的闸
    # （Long 字段不许被挪进 ChkInt，Byte 字段那一档的答案也不许改成 ChkInt —— 那是把别的
    # 宽度答案改嫁过来）。
    Test-EmitcAbsent 'b184_fieldw_lesion' @(
        "$Tests\b184_fieldw\B184Main.bas",
        "$Tests\b184_fieldw\B184Holder.cls",
        "$Tests\b184_fieldw\B184Peer.cls") @(
        'me->ci  /* class var .ci field */ = 40000;',
        'me->cb  /* class var .cb field */ = 300;',
        '_vb6_with_0->ci = 40000;',
        '(*h)->ci  /* class var .ci field */ = t;',
        'k->ci  /* class var .ci field */ = 40000;',
        'me->ci = (int16_t)value.lVal;',
        'vb6_ChkInt(me->cl',
        'me->cb = vb6_ChkInt'
    )

    # <vbeclipse> 账 #305 §B154（第四十二刀）：ReDim 重建一枚动态数组时，元素档**问声明**，不是问 ReDim 自己
    # 的 As 子句。修前 cgen_redim.cpp 只问 asType，没写 As 就交 vb6_sa_variant，而访问侧（VB6_SA_AT /
    # VB6_SA_ND_AT2）问的是声明表 arrayElemTypes_ —— 同一枚描述符两个答案：造出来 24 字节一步（x64），
    # 写进去 8 字节一步，于是直接读写自己一致（看着是好的），而凡信描述符自己那一档的消费方（Destroy /
    # Erase / 装箱后的元素读）全走错步长。R3/R4 那两枚 box-cell 就是这个的读数：修前 `v = a` 再 `v(2, 3)`
    # 与 `v = b` 再 `v(2, 3)` 都读回**空串**（BASE 真跑 .build/b1373_fix/rnb6.txt），修后交 X 与 200。
    # 负控两形：① 同一份夹具去掉 R8 那一对（BASE 编不过的那条）在 BASE 上真跑 ⇒ 两枚 box-cell 红；
    # ② 整份夹具在 BASE 上压根编不过（R8 那条 `ReDim x(1, 2)` 打到装箱外的强转 ⇒ cl C2440，
    # .build/b1373_fix/b6.log）。多维的 Variant 槽那一支（R8）在 BASE 上是**响的**缺陷、在修前从未编过，
    # 所以它的读数只有 NEW 一台能给 —— 两台（x64/x86）修后逐行相同（.build/b1373_fix/{rf6,rf3}.txt）。
    # 三枚 *-label-* 在第四十二刀钉的是**当时**的 VarType/TypeName（8204 / "Variant"）：装箱那一句
    # vb6_VariantArray 把 vt 写死成 vb6_vtArray | vb6_vtVariant、从不问描述符，而 vb6_TypeName 没有
    # 数组分支（§B155 格①②）。第四十六刀把这两处改成问那张新档表，于是这三枚翻成声明那一档
    # （String 数组 8200/"String()"、Long 数组 8195/"Long()"）—— 当时的红就是本刀的判据。
    # 同一段落的第四十三刀（§B155 格④）在末尾接上 R10..R14：多维数组**首次分配就走 Preserve** 那一形。
    # vb6_SafeArrayReDimPreserveND 的形参表里原本压根没有 elemType，arr==NULL 时只能按 vb6_sa_empty 建
    # （尺寸表对 empty 答 default 4 字节），而访问侧按声明档走步长（x64：String 8、Variant 24）⇒ 写出去
    # 就在块外。这一族是**响**的：只含这一形的探针 .build/b1395_k43/pr2.bas 两台并排跑，修前那台
    # 0xC0000005 且一个字都没打印（rpb2.txt = 0 字节），修后 exit 0 并把 Y11-box-cell=six 打出来；
    # 更早那份 z.bas 探针在修前还见过 0xC0000374（堆损坏）与一次侥幸跑完 —— 三种死法同族，不钉死数。
    # **R10/R11/R12/R14 这四枚直接读写不是分辨针**：修前那边写与读用的是同一枚错步长，自己一致，
    # 实测在修前的编译器上照样打出同样的值（drive3.log 的 BASE 段）；它们钉的是「本刀不许把已对的形状
    # 改坏」，分辨只靠 R13-box-c23 那一枚（装箱后的元素读问的是描述符自己的档）。
    # 同一段落的第四十四刀（§B156）把上面那句「绕开」取消了。那枚界临时量以前按**数组名**拼，
    # 于是同一过程里对同一枚数组发第二条多维 ReDim 就把同一个 C 标识符声明两遍 ⇒ cl C2374
    # 「重定义」（两台同形，.build/b1395_k43/n6/c3-error.log；独立探针 pr3.bas 在修前的编译器上
    # 也压根编不过，.build/b1403_k44probe/pb3/c3-error.log）。修法 = 按**语句**唯一化：两个发码点
    # （plain 与 complex target）都问同一枚出口 nextNDBoundsTemp（cgen_redim.cpp），序号跟
    # tempCounter_ 一起在过程头复位。R15 就是这一形 —— 修前编不过、修后两台真跑。
    # 第四十五刀（§B158）是 R14/R15 都看不见的那一格：两枚多维 Preserve 搬旧元素用的下标算术跟
    # 访问侧那两套**反着**（它按「最后一维最快」，而 vb6_SaNdElemPtr 与 vb6_SafeArrayND_Offset 按
    # 「第 0 维最快」），于是「长一格」把两套算术不同意的那些格搬到别处去。R14/R15 只读 (1, 1) 或
    # 只读增长**之后**才写下的那一格 —— 恰好落在两套算术一致的地方，所以它们在修前也全绿、什么
    # 都没测。分辨针是 R16：六格全在增长之前写、之后逐格读回来。同一形状的单发探针 pr4.bas 给两头
    # 读数（修前 .build/b1403_k44probe/rpn4_pre45.txt：POST-1-3 是空的、r2c2 跑到 POST-1-4、r2c3 跑到
    # POST-1-5、r1c3 跑到 POST-2-4；修后 .build/b1405_k45build/{rk5b6,rk5b3}.txt 两台一致，且与 BASE
    # 那台 rpb4.txt 逐行相同）。负控 = 一枚只差第四十五刀 RTL 的编译器：整份夹具只有 R16 那三行改
    # 色（R16-keep=a11/a12/ 与 R16-keep2=b21// 与 R16-new=b22| ub2=6），其余 26 行逐字不动，
    # 读数 .build/b1405_k45build/rng6.txt；两台修后读数 .build/b1405_k45build/{rk5n6,rk5n3}.txt。
    $reNeedles = @("R1-cell=A",
        "R1-label-vt=8200 tn=String()",
        "R2-preserve-cell=A ub=6",
        "R3-cell=X", "R3-ub2=4 lb2=1", "R3-box-cell=X", "R3-label-vt=8200 tn=String()",
        "R4-cell=200", "R4-box-cell=200",
        "R5-cell=77", "R5-ub1=2 ub2=2", "R5-label-vt=8195 tn=Long()",
        "R6-ub2=2", "R7-cell=V vt=8204", "R8-cell=S", "R9-cell=Z",
        # 第四十三刀 R10..R14 的读数是 .build/b1395_k43/{rn6,rn3}.txt 两台逐行量出来的
        # (两架构输出 diff 为空)；只有 R13-box-c23 在修前的编译器上红，其余四枚是防改坏的钉。
        "R10-c11=one c23=six", "R10-ub2=3 lb2=1",
        "R11-c11=v11 c22=v22", "R12-c12=7 c23=200",
        "R13-box-c23=six", "R14-kept=keep grown=later", "R14-ub2=6",
        # 第四十四/四十五刀接上 R15..R16：读数同样是两台逐行量出来的（上面那段的工件路径），
        # 两架构 diff 为空。R15 在修前的编译器上是硬错误（编不过），R16 在只差第四十五刀的那台
        # 上是唯一会红的三枚 —— R14/R15 在那台上照样绿。
        "R15-kept=g11 ub2=5", "R15-cell=g24",
        "R16-keep=a11/a12/a13", "R16-keep2=b21/b22/b23", "R16-new=| ub2=6",
        # 第四十六刀（§B155 格①②）把上面三枚 *-label-* 从 8204/"Variant" 翻成声明那一档
        # （读数 .build/k46run_both.txt，两台 42 行逐行相同）。R17 一族是新针：一张表每一档
        # 都要有人读，没人读的那一档下次改表时没人拦。R17-date 交 8199/"Date()"（§11.181
        # 第一百九十八刀 补了 vb6_sa_date 那一档）、R17-udt 回落 8204/"Variant()" —— 这一格
        # 刻意不假装对，记在 §B159。R17-boxed 是「标签与描述符必须同一张表」的那枚证人。
        # R17-undim（§11.182 第一百九十九刀）：未分配的 String 数组以前走谓词实参站，答
        # 8204/"Variant()"；现在按声明档答 8200/"String()"（真机 P238 的 L3 与 P237 的 L1/L2，
        # 两架构逐行相同）。
        "R17-bool-vt=8203 tn=Boolean()", "R17-byte-vt=8209 tn=Byte()",
        "R17-int-vt=8194 tn=Integer()", "R17-long-vt=8195 tn=Long()",
        "R17-sing-vt=8196 tn=Single()", "R17-dbl-vt=8197 tn=Double()",
        "R17-cur-vt=8198 tn=Currency()", "R17-date-vt=8199 tn=Date()",
        "R17-obj-vt=8201 tn=Object()", "R17-udt-vt=8204 tn=Variant()",
        "R17-boxed-vt=8195 tn=Long() cell=4242", "R17-boxw=99", "R17-undim-vt=8200 tn=String()",
        "RE-DONE")
    Add-BasTest "test_redim_elem" "$Tests\test_redim_elem.bas" $reNeedles
    Add-BasTest "test_redim_elem_x86" "$Tests\test_redim_elem.bas" $reNeedles -Arch "x86"
    # <vbeclipse>: vbTextCompare 六个入口对表 (InStr 两形/InStrRev/Replace/Split/Filter/
    # StrComp)。修复前 RTL 5 处 (void)compare + InStr 第 4 参被截、三参"字符串优先"形
    # 错接槽位 (实测段错误)；另修 Debug.Print StrComp(...) 被 "vb6_Str" 前缀误判成 BSTR
    # (把返回值 1 当指针 → 段错误)。读数全 ASCII, 两架构应一致。
    Add-BasTest "test_text_compare" "$Tests\test_text_compare.bas" @("TC-instr-b=0", "TC-instr-t=7", "TC-instr4-t=20", "TC-instr4-b=0", "TC-rep-b=[-A-A]", "TC-rep-t=[----]", "TC-split-b-ub=0", "TC-split-t-ub=2 [a|b|c]", "TC-filter-b-ub=0", "TC-filter-t-ub=1 [abc|ABD]", "TC-sc-b=1", "TC-sc-t=-1", "TC-sc-eq=0", "TC-DONE")
    Add-BasTest "test_fileio" "$Tests\test_fileio.bas"
    # <vbeclipse> 账 #608 (第329刀): 模块级 Public String 交进 Print # / Write # 的那一格。
    # 修前实测回读是 -884158216 (BSTR 指针被 (int32_t) 折成数)；判据一律从文件回读拿，
    # 608-num 是负控 (数值兜底那条口径不许被带动)，608-local / 608-concat 是存在性正控。
    # Print # 数值按 VB6 Str 语义写盘 (前导/尾空格), 见 .temp/m4/vb6num/p05_long_var.txt
    # = " 123456 " —— 故回读显示行是 [ 4242 ] (断言内用 Trim, 原意「数值不变」仍守住)。
    Add-BasTest "test_fileio_modstr" "$Tests\test_fileio_modstr.bas" @("608-modstr=[ModLevel-String-608] ok=True", "608-local=[Local-String-608] ok=True", "608-num=[ 4242 ] ok=True", "608-concat=[ModLevel-String-608!] ok=True", "608-fixstr-not-digits ok=True", "608-write-quoted ok=True", "608-DONE")
    # <vbeclipse> 账 #609 (第331刀 / 台账 §B11): Print # / Write # 的**非 BSTR 那半**改走窗体面
    # Print 早已在用的那位主人 (wrapToBSTR 按档分诊)。修前那半自留一条 `vb6_Str((int32_t)(val))`，
    # 一次塌三档 —— 返回 String 的工程函数打成指针数 (§B11 那一格)、返回 Variant 的**整棵工程编不过**
    # (实测 C2440: 无法从 vb6_VARIANT 转换到 int32_t)、Date/Double/Boolean 被折成整数。判据两头：
    # 夹具真跑按**文件回读**拿读数 (611-num 是数值档中立性证人，带动它就算回归)，发码形状针钉分诊
    # 结果 + 那条兜底不许回潮。
    # 776d20ef 把出口从 vb6_Print+vb6_CStr* 换成「按 VB6 Str 语义产文本」的
    # vb6_PrintText + vb6_File*Text, 但这两组期望停在 09be08f0 的形状/读数上没跟着走:
    #   读数 —— Print # 数值在 VB6 里是 " 4242 " (Str 语义), 故 [ 7 ] / [ 4242 ];
    #   形状 —— 分诊仍按档钉住 (Variant/Long/Double/Bool/Date 各走 File*Text, 串走 WriteText)。
    Add-BasTest "b611_printfn" "$Tests\b611_printfn.bas" @("611-strfn=[StrFn-611] ok=True", "611-strfn-bare ok=True", "611-varfn=[ 7 ] ok=True", "611-num=[ 4242 ] neutral=True", "611-dbl-not-truncated ok=True", "611-bool=[True] ok=True", "611-date-in-year ok=True", "611-date-not-serial ok=True", "611-write-quoted ok=True", "611-DONE")
    Test-EmitcShape 'b611_printfn_shape' @("$Tests\b611_printfn.bas") @(
        'vb6_PrintText(fn, vb6_FileVariantText(vb6_VarFn(), 0), 0);',
        'vb6_PrintText(fn, vb6_FileLongText((int64_t)(vb6_NumFn()), 0), 0);',
        'vb6_PrintText(fn, vb6_FileNumText((double)(vb6_DblFn()), 0, 0), 0);',
        'vb6_PrintText(fn, vb6_FileBoolText((int32_t)(vb6_BoolFn()), 0), 0);',
        'vb6_PrintText(fn, vb6_FileDateText((double)(vb6_DateFn()), 0), 0);',
        'vb6_WriteText(fn, vb6_StrFn(), 1, 0);'
    )
    Test-EmitcAbsent 'b611_printfn_no_int32_fallback' @("$Tests\b611_printfn.bas") @(
        'vb6_Str((int32_t)('
    )
    # --- Fix 197: RTL 文件 I/O 在非 ASCII 路径下必须工作 ---
    # 源码纯 ASCII, 中文文件名在运行时用 ChrW 拼出, 检查 9 项 MkDir/Print#/Line Input/
    # Write#/FileCopy/Kill/Name/ChDir/RmDir 全过 (缺一即 FAIL: 断言 needle 缺失)。
    Add-BasTest "test_nonascii_fileio" "$Tests\test_nonascii_fileio.bas" @("NA1-MKDIR=Y", "NA2-PRINT-SIZE=Y", "NA3-ROUNDTRIP=Y", "NA4-WRITE=Y", "NA5-FILECOPY=Y", "NA6-KILL=Y", "NA7-NAME=Y", "NA8-CHDIR=Y", "NA9-RMDIR=Y", "NONASCII-FILEIO-DONE")
    Add-BasTest "test_error" "$Tests\test_error.bas"
    Add-BasTest "test_now" "$Tests\test_now.bas"
    Add-BasTest "test_getput" "$Tests\test_getput.bas" @("PASS1a", "PASS1b", "PASS1c", "PASS2", "PASS3", "PASS4")
    Add-BasTest "test_onerror" "$Tests\test_onerror.bas" @("PASS1", "PASS2", "PASS3a", "PASS3b", "Done")
    Add-BasTest "test_ndarray" "$Tests\test_ndarray.bas" @("2D sum=270", "P8.1 ALL TESTS DONE")
    Add-BasTest "test_foreach" "$Tests\test_foreach4.bas" @("Long For Each: 150", "String For Each: Hello World")
    Add-BasTest "test_softkeyword" "$Tests\test_softkeyword.bas" @("Get=42", "Step=5", "Name=test")
    Add-BasTest "test_date" "$Tests\test_date.bas" @("PASS_Year", "PASS_Month", "PASS_Day", "PASS_NowYear", "Done")
    Add-BasTest "test_colon" "$Tests\test_colon.bas" @("PASS1", "PASS2", "PASS3", "Done")
    Add-BasTest "test_goto" "$GHTests\test_goto.bas" @("GOTO-PASS1", "GOTO-PASS2", "GOTO-PASS3", "GOTO-PASS4", "GOTO-PASS5", "GOTO-PASS6", "GOTO-PASS7", "GOTO DONE")
    Add-BasTest "test_gosub" "$GHTests\test_gosub.bas" @("GOSUB-PASS1", "GOSUB-PASS2", "GOSUB-PASS3", "GOSUB DONE")
    Add-BasTest "test_nested_udt_array" "$Tests\test_nested_udt_array.bas" @("NA1=1;NB1=D0;NC1=1.2", "NA5=5;NB5=D4;NC5=5.2", "HDR@ABC", "NESTED-DONE")
    Add-BasTest "test_udt_assign" "$Tests\test_udt_assign.bas" @("A1=1;S1=hello;N1=42", "A2=99;S2=world;N2=7", "H1=11;HS1=alpha", "E1=5;ES1=five", "L1=2;LS1=hello", "UDT-ASSIGN-DONE")
    Add-BasTest "test_date_display" "$Tests\test_date_display.bas" @("D1-noserial=Y", "D2-year=Y", "D2b-notime=Y", "D3-nextday=Y", "D4-nextyear=Y", "D5-diff0=Y", "D6-param=Y", "D7-longparam=Y", "D8-cstr=Y", "D9-format=Y", "DATE-DONE")
    # 账 #172: 日期**字面量** #...# 的编译期折算。改前 parser 只挂原文、发码读没写过的联合体槽
    # (Debug 恰好 0、Release / /RTCu 是垃圾)，所以针面两头钉：与 DateSerial 的运行期算法同值、
    # 带 PM 的那条只比整日期多出不到一天。负控 = 旧编译器上 A/B/C/E/F/G/H/I/J/K 全 False、
    # L-serial=-6.27743597849989e+66。
    Add-BasTest "test_datelit" "$Tests\test_datelit.bas" @("A-eq2=True", "B-epoch=True", "C-maxday=True", "D-plus31=True", "E-pm-after=True", "F-pm-in-day=True", "M-pm-not-next=True", "G-leap=True", "H-y99=True", "I-y49=True", "J-dash-dmy=True", "K-case-hit=True", "L-serial=43832", "DL-DONE")
    Add-BasTest "test_variant" "$Tests\test_variant.bas" @("PASS1a", "PASS1c", "PASS5", "Done")
    # ai/022 W1: Boolean 的类型可见性 + 装箱口径。32 条读数逐条钉: 转字符串的四条路
    # (B1-B8)、类型标记 (B9-B14)、落进 Variant 的那一半 (B15-B20)、反向护栏 —— Integer /
    # Long / Byte 的装箱读数一个都不许跟着动 (B21-B27)、判定语义 (B28-B29)、插值 (B30)、
    # 裸值 Debug.Print (B31-B32)。
    $boolNeedles = @("BOOL-DONE") + (1..30 | ForEach-Object { "B$_=Y" }) + @("B31-rawTrue", "B32-rawFalse")
    Add-BasTest "test_bool_display" "$Tests\test_bool_display.bas" $boolNeedles
    # 账 #238: 与 Variant 比较的那个标量操作数以前**按地址交出去** (`&d`, d 是 double) ——
    # vb6_VarCmp* 于是把一个 8 字节标量当 vb6_VARIANT 的布局读: 相等的两个数答 False (改前
    # 两架构实测 VC01..VC05 / VC10 / VC15 七条全 False), 而且读过头。现在取址只问一处判据
    # (CCodeGen::cmpOperandMayTakeAddr → 声明那几张表 + 符号表)。两头都钉: 每条相等都有
    # 一条近似不等必须 False (否则"恒真"也算修好了); Long / String 那两条本来就走快捷通道与
    # vb6_StrCmp, 一起钉住 —— 把它们改道到 VarCmp 也会红。
    $varcmpNeedles = @("VC01-var-eq-double=True", "VC02-double-eq-var=True", "VC03-var-eq-single=True",
        "VC04-var-eq-currency=True", "VC05-module-var-eq-double=True",
        "VC06-var-ne-double-true=True", "VC07-var-eq-double-false=True",
        "VC08-var-gt-double=True", "VC09-double-lt-var=True", "VC10-rel-reverse-false=True",
        "VC11-var-eq-long=True", "VC12-var-eq-long-false=True",
        "VC13-var-eq-string=True", "VC14-var-eq-string-false=True",
        "VC15-var-eq-date=True", "VC16-var-eq-date-false=True", "VC-DONE")
    Add-BasTest "test_varcmp_scalar" "$Tests\test_varcmp_scalar.bas" $varcmpNeedles
    # 账 #248: 浮点交给整数目标以前是**截断** (发码把 double 直接递进 vb6_ChkLong(int64_t),
    # C 在调用边界上截)，而同一句写成 CLng 走 round() ⇒ 一个决定两个答案 (#234/#235/#239/#247
    # 那一族)。现在两边都只问 vb6_FltToLng。改前那台跑**同一份夹具**：F2L01..04/06..10 九条 False
    # (6.73→6、7/2→3、-2.6→-2、.5 那两条 parity 也 False)，F2L05/11/12/13 两边同 True
    # —— 后三条是"没动的东西不许动"的护栏 (整除、Double 目标、越界仍报 6)。
    # F2L08 那一环特意用 x.75 (截断与舍入永远不同) —— 第一版写成 k/(2k+1) 恒小于 .5，
    # 在坏编译器上照样绿，这条教训记在夹具头注释里。
    $f2lngNeedles = @("F2L-01-dbl-round-up=True", "F2L-02-dbl-round-neg=True",
        "F2L-03-div-half-up=True", "F2L-04-div-third=True",
        "F2L-05-single-down=True", "F2L-06-single-neg-up=True", "F2L-07-integer-target=True",
        "F2L-08-rounds-not-truncates=True", "F2L-09-parity-clng-ties=True",
        "F2L-10-parity-cint=True", "F2L-11-overflow-still-6=True",
        "F2L-12-intdiv-untouched=True", "F2L-13-double-untouched=True",
        "F2L-14-member-long=True", "F2L-15-member-integer=True", "F2L-16-member-byte=True",
        "F2L-17-member-from-double-expr=True", "F2L-18-module-udt-member=True",
        "F2L-19-static-array-long=True", "F2L-20-static-array-byte=True", "F2L-21-dyn-array-long=True",
        "F2L-22-array-of-udt-member=True", "F2L-23-parity-member-ties=True",
        "F2L-24-member-intdiv-untouched=True", "F2L-25-array-int-source-untouched=True",
        "F2L-26-member-double-untouched=True",
        "F2L-27-whole-array-assign-untouched=True", "F2L-28-member-array-elem-rounded=True",
        "F2L-29-member-array-whole-assign=True", "F2L-30-member-array-whole-assign-parens=True",
        "F2L-31-member-2d-elem-rounded=True", "F2L-32-member-2d-elem-neighbour=True",
        "F2L-DONE")
    Add-BasTest "test_f2lng" "$Tests\test_f2lng.bas" $f2lngNeedles
    # 账 #262（+ 顺手抓到的 #265）：UDT 成员的**多维**定长数组。旧折法把第 2..N 维在 parser
    # 里"解析并丢弃"，于是 `M(3, 3) As Long` 只发出 `int32_t M[4]`，`m.M(0, 1)` / `.M(0, 2)` /
    # `.M(0, 3)` 三格并成一格 —— 不响不崩，静默错值（真流量 = Charts LabelPlus 的 GDI+ 色彩矩阵，
    # GDI+ 从一枚 20 字节的结构体里读 100 字节）。每条读数写的都是**第一维相同、第二维不同**的格子，
    # 就是旧折法会撞进同一格的那一族；MD-LEN 钉布局（64/64 而不是 16/16），MD-ALIAS=N 钉不变式。
    # #265 是这份夹具顺手量出来的另一条：带定长 String/Variant 数组成员、又会被整体赋值的 UDT，
    # 自动深拷贝助手在**声明 _i 的那句里**就用 `_i` ⇒ C2065，工程编不过（语料里 0 处，所以从没响过）。
    # 负控：BASE（本刀父提交那台）编同一份夹具 ⇒ BUILD-RC=1，一条 error C2065(_i)；把 String 成员
    # 摘掉再比（探针 .build/p262/m262b.bas）⇒ BASE 答 33/33/33、222/222、3/3、LEN=16/16，改后逐条对上。
    $memdimNeedles = @("MD-LONG=11/22/33", "MD-SINGLE=111/222", "MD-R3=1/3/40",
        "MD-ONE=9", "MD-WITH=11/77", "MD-MODULE=44/55",
        "MD-STR=ab/cd", "MD-STR-COPY=ab/cd", "MD-LEN=64/64/16",
        "MD-ALIAS=N", "MD-DONE")
    Add-BasTest "test_memdim" "$Tests\test_memdim.bas" $memdimNeedles
    Write-Host ""

        # --- P5.5 数据类型兼容性测试 ---
    Write-Host "--- Compat Tests (P5.5) ---" -ForegroundColor Yellow

    # Replace 回归: 结果是完整 BSTR，且 start 之前的字符不属于返回值。
    # 原实现用手工 malloc + 字符数长度前缀构造结果，成功替换会被截成一半并破坏堆；
    # R9 同时钉住 VB6 的后缀语义（start=2 得 "bb"，不是 "abb"）。
    Add-BasTest "test_replace" "$Tests\test_replace.bas" @(
        "R1=OK", "R2=OK", "R3=OK", "R4=OK", "R5=OK",
        "R6=OK", "R7=OK", "R8=OK", "R9=OK", "R10=OK", "REPLACE-DONE")
    Add-BasTest "test_compat" "$Tests\test_compat.bas"
    Add-BasTest "test_types" "$Tests\test_types.bas"
    Add-BasTest "test_control" "$Tests\test_control.bas"
    Add-BasTest "test_declare" "$Tests\test_declare.bas"
    # --- Fix 161b-decl-out: Declare A 版 API 的 String 出参回写 + SDK A/W 宏抢占 ---
    # ByVal String 当可写缓冲 (GetUserName/GetModuleFileName 形态) 必须能回读;
    # VB 名恰是 SDK A/W 宏名 (GetUserName→#define GetUserName GetUserNameW) 时,
    # 必须有显式 Alias 才走 vb6_di_ 桩绕开宏; CreateWindowExA 类名不得乱码。
    # 期望挂在本批自己的夹具上 (避免"期望挂错夹具"的假红)。
    # 判据匹配现在由 Test-NeedleHit 做字面比 (方括号不再是通配符), 故此不必再用无括号的替代标记行。
    #   不得出现方括号 (夹具因此额外打印无括号的稳定标记行)。
    Add-BasTest "test_declare_byval_string_out" "$Tests\declare_out\declare_byval_string_out.bas" @("byval-name-ok=Y")
    Add-BasTest "test_declare_gmn_path_out" "$Tests\declare_out\declare_gmn_path_out.bas" @("gmn-path-ok=Y", "gmn-fixed-ok=Y")
    Add-BasTest "test_declare_byref_string_out" "$Tests\declare_out\declare_byref_string_out.bas" @("byref-name-ok=Y")
    # 对照: ByRef UDT 路径本来就正常 (证明"出参读法不通"不适用于 UDT)
    Add-BasTest "test_declare_byref_udt_out" "$Tests\declare_out\declare_byref_udt_out.bas" @("hr=0")
    Add-BasTest "test_declare_cwex_ansi" "$Tests\declare_out\declare_cwex_ansi.bas" @("hwnd-ok=Y")
    # Fix 161c: Declare A 版 ByVal String 实参是**字面量 / 内联 COM 属性读**。
    # 修复前出参回写只按 AST 种类判左值, MemberAccessExpr 判 true 但生成的是
    # vb6_VariantToString(...) 右值 → &(右值) → C2102, 真实工程 Charts 2020 编译失败。
    Add-BasTest "test_declare_cwex_lit_com" "$Tests\declare_out\declare_cwex_lit_com.bas" @("lit-com-hwnd-ok=Y", "lit-only-hwnd-ok=Y")

    # ai/029:429 那条"未登记的控件属性按数值读漏裸指针"（Fix 161d）。
    # 两条路: Select Case (cgen_select.cpp 无参 resolveComValue ⇒ 默认 BSTR, 而
    # tempType 是 int32_t) 与 Not (cgen_expr.cpp 的 UnaryOp::Not 落 (int32_t)(operand);
    # Fix 092r 当时只补了 Negate)。同族的 Fix 092n(For)/092r(Negate) 早修过。
    # 只有**未登记**属性中招 —— 已登记的走 getControlPropReadFn 专属 getter。
    # 靶子选 TreeView.Caption: 未登记 **且宿主答得出值**(GetWindowTextW ⇒ 真 BSTR,
    # 非 NULL) ⇒ 基线截出的指针低位非 0, 判据能红。(用 Style 会假绿: 宿主答 Empty
    # ⇒ StringProp 给 NULL ⇒ 截成 0, 与修复后同值 —— 实测踩过。)
    # 判据一律取**值**: 基线 `~(指针低位)` 也是非 0, `If Not x` 的真假分不出来。
    $cpNeedles = @("P-SEL0=Y", "P-NOT=Y", "P-NOTVAL=-1",
                   "P-REG-SEL=Y", "P-REG-NOT=Y", "P-GEN-SEL=Y", "CTRLPROP-DONE")
    Add-BasTest "test_ctrlprop" "$Tests\ctrlprop\PropApp.vbp" $cpNeedles
    Add-BasTest "test_ctrlprop_x86" "$Tests\ctrlprop\PropApp.vbp" $cpNeedles -Arch "x86"
    Write-Host ""

    # --- P5.7 语法/语义检查用例组 ---
    Write-Host "--- Bugfix Tests (P5.7) ---" -ForegroundColor Yellow

    Add-BasTest "test_fixes" "$Tests\test_fixes.bas" @("FIX1:OK", "FIX2:OK", "FIX3:OK", "All fixes passed!")
    Write-Host ""

    # --- P6 预处理器/冒烟测试用例组 ---
    Write-Host "--- COM Tests (P6) ---" -ForegroundColor Yellow

    Add-BasTest "test_com" "$Tests\test_com.bas" @("COM-1:OK", "COM-2:OK", "COM-3:OK", "COM:3/3")
    Add-BasTest "test_com2" "$Tests\test_com2.bas" @("Users")
    Add-BasTest "test_com3" "$Tests\test_com3.bas" @("COM3-1:OK", "COM3-2:OK", "COM3-3:OK", "COM3-4:OK", "COM3:4/4")
    Add-BasTest "test_earlybound" "$Tests\test_earlybound.bas" @("EB-1:OK", "EB-2:OK", "EB:2/2")
    Add-BasTest "test_p1324" "$Tests\test_p1324.bas" @("P13-1:OK", "P13-3:OK", "P13-5:OK", "P13:8/8")

    # --- P24 COM 测试用例 ---
    Write-Host "--- P24 COM Optimization Tests ---" -ForegroundColor Yellow

    Add-BasTest "test_p24" "$Tests\test_p24.bas" @("P24-01a:OK", "P24-01b:OK", "P24-01c:OK", "P24-03a:OK", "P24-03b:OK", "P24:5/5")
    Add-BasTest "test_earlybound2" "$Tests\test_earlybound2.bas" @("EB2-1:OK", "EB2-7:DriveType=2", "EB2-8:OK", "EB2-10:OK", "EB2:10/10") -Arch "x86"
    Add-BasTest "test_not_com" "$Tests\test_not_com.bas" @("NOT-COM:OK", "NOT-COM2:OK", "NOT-COM:PASS") -Arch "x86"
    Add-BasTest "test_err_obj" "$Tests\test_err_obj.bas" @("ERR-1:OK", "ERR-6:OK", "ERR-7:OK", "ERR-8:OK", "ERR-9:OK", "ERR:9/9")
    Add-BasTest "test_late_cond" "$Tests\test_late_cond.bas" @("COND-1:COUNT ok=16/16", "COND:16/16")
    Add-BasTest "test_variant_cmp" "$Tests\test_variant_cmp.bas" @("VC-1:OK", "VC-4:OK", "VC:4/4")
    Add-BasTest "test_com_default_prop" "$Tests\test_com_default_prop.bas" @("DP-1:OK", "DP-4:OK", "P24-10: 4/4")
    # P24-10b: 后期绑定 COM 默认属性 obj(args) — Dim o As Object (无类型库签名) 走
    # vb6_ComCallByDispid(o, 0, ...) 的 DISPID_VALUE 路径。与 test_com_default_prop
    # (前期绑定 CLSID 签名路径) 互补。断言蒸馏自真实输出 (首次红 = 编译期 C2440)。
    # 账 #305 §B159 (第五十刀): 数组本体过 COM 的往返。判据读的是「写进 Scripting.Dictionary 再读回来」
    # 那一枚 Variant 槽 (vt/元素名/UBound/元素值四段), 两台实读数逐字对上 (x64/x86 同形, 见 k50ft_fix_*)。
    # ml/mb/mx/bl/sg = 模块级数组五档; loc = 过程内动态数组 (改前那一档答 0/Empty, 缺的是运行期的臂);
    # mu 从没 ReDim (NULL 载体), ms 是 String() —— 两条都是刻意留在门上的「还没答」: 前者不许崩、
    # 后者是白名单外的档, 改前实测 8/String (描述符指针被当 BSTR 交出去 = 越界读), 现在交空值;
    # va 是同一枚数组**先赋给 Variant 槽**再递出去的那一形（§B163）：第五十一刀之前两台都答
    # 3/"Long"（描述符指针被折进标量档），现在与 ml 同形 8195/"Long()"。两条负控都跑过：
    # 把那条秩数护栏从 <= 1 改成 <= 0（等于关掉这一问）⇒ 这一条退回 3/"Long"；
    # 把这一问挪到那张 inferExprType 表之后 ⇒ 哨兵 A18 新加的「赋值站顺序」那条报红。
    Add-BasTest "test_com_latebound" "$Tests\test_com_latebound.bas" @("LB-1:OK", "LB-2:OK", "LB-3:OK", "LB-4:OK", "LB-5:OK", "P24-10b: 5/5", "VB-b159-ml=8195/Long()/3/7002", "VB-b159-mb=8209/Byte()/2/66", "VB-b159-mx=8195/Long()/3/7022", "VB-b159-bl=8203/Boolean()/1/True", "VB-b159-sg=8196/Single()/1/1.25", "VB-b159-loc=8195/Long()/1/7100", "VB-b159-mu=0/Empty(e13)(e13)", "VB-b159-ms=0/Empty(e13)(e13)", "VB-b159-va=8195/Long()/3/7002")
    # 账 #611: `On Error GoTo 0` 只关本过程 —— 之后的 Err.Raise 必须落到调用方的
    # On Error GoTo label。修前 C3 清的是全局 jmp 标志, 外层 setjmp 一并作废 ⇒
    # vb6_ErrRaise 走 "Unhandled error" → ExitProcess (JSonFast 第 5 按钮一点就死)。
    Add-BasTest "jsonfast_onerror_goto_zero" "$Tests\jsonfast_611\OnErrorGotoZero.bas" @("A=no-error", "B=caught=5011")
    # 账 #611: VB6 TypeName(CreateObject("Scripting.Dictionary")) 答 "Dictionary"。
    # 修前一律答 "Object" ⇒ JSonWrite.Serialize 抛 5020 (JSonFast 第 7 按钮)。
    Add-BasTest "jsonfast_created_typename" "$Tests\jsonfast_611\CreatedObjectTypeName.bas" @("tn=Dictionary", "item=v")
    # 账 #611 (#7 保真): ① UBound/LBound 首参是 Variant 槽时报文里的秩是运行期属性, 必须
    # 保留派发型 (被"按名字猜秩"改道成 ND 版 ⇒ 1D 按 ND 布局读 ⇒ UBound 交 0 ⇒ 只走一枚);
    # ② Variant() 元素交给 ByRef Variant 形参要整枚过去 ⇒ Boolean 交 vt11、嵌套数组交 vt8204
    # (修前一律压成 VT_BSTR ⇒ 全 vt8)。读数取自真 VB6 口径。
    Add-BasTest "jsonfast_variant_slot_elem" "$Tests\jsonfast_611\VariantSlotElement.bas" @("ub=2 d2=", "vt11 | vt8 | vt8204")
    # 账 #611 第348刀: Array() 元素档保真 —— 非 Long/Double/BSTR 的字面量与嵌套 Array()
    # 原本一律压成 SetLong (VT_I4), Nothing/嵌套数组还把指针塞进 int32 形参。
    # 读数来自真 VB6 口径: bool=11 / null=1 / empty=0 / nothing=9 / nested=8204 / date=7;
    # 末尾三枚是零回归护栏 (普通 Long/BSTR/Double 元素档必须逐字不动)。
    Add-BasTest "jsonfast_array_literal_variants" "$Tests\jsonfast_611\ArrayLiteralVariants.bas" @("AL-bt=11", "AL-bf=11", "AL-null=1", "AL-empty=0", "AL-nothing=9", "AL-nested=8204", "AL-nested-val=2", "AL-long=2", "AL-date=7", "AL-i4=2", "AL-bstr=8", "AL-r8=5", "AL-obj=9", "AL-obj-is=True", "AL-nothing-is=True", "AL-byte=17", "AL-cy=6", "AL-sng=4", "AL-date2=7", "AL-DONE")
    # 账 #611 第349刀: 多维数组经真外部 COM (Scripting.Dictionary) 往返。修前出站
    # vb6_ComPackArrayOut 的 ND 支只收 blittable 元素档, vb6_sa_variant 直接 return
    # => VT_EMPTY; 入站两条臂又只认 cDims==1。读数: 2D 维界/列主序/混合元素档、
    # 3D 秩数泛化; 首尾两枚是 1D 与 2D Long (既有 blittable memcpy 支) 零回归护栏。
    Add-BasTest "jsonfast_nd_variant_com_roundtrip" "$Tests\jsonfast_611\NDVariantComRoundTrip.bas" @("NC-1d=8204/1", "NC-vt=8204", "NC-b1=0/1", "NC-b2=0/2", "NC-e00=k1", "NC-e10=v1", "NC-e01=2/42", "NC-e11=11", "NC-e02=1", "NC-e12=v3", "NC-3vt=8204", "NC-3b3=0/1", "NC-3e=ah", "NC-lvt=8195", "NC-le=44", "NC-DONE")

    Add-BasTest "test_com_optional" "$Tests\test_com_optional.bas" @("OP-1:OK", "OP-4:OK", "P24-11: 4/4")
    # 账 #245/§B94 的行为针（夹具 tests/test_com_variant_prop.bas）。类型库属性 Get 的返回档落在
    # mapType 的「未知」桶（这里是 VARIANT）时，唯一合法读法是 Variant 兜底 —— 不许按右值上下文猜成
    # GetStringProp：那会把 BSTR* 交进 VARIANT 的槽，正是 #245 那一族未初始化读。四行各写进各自的
    # 变量，于是每行发码唯一，四枚消费点被分开钉：v=（resolveComValue）、s1=（同上但目标是 String，
    # 就是「猜档」那一刀唯一会红的一行）、s2 = at.value()（com_bind 的零实参支）、n = Len(...)（实参
    # 打包那条）。s1 与 s2 只差变量名 —— 两支必须交回同一个读数：拼法不选档。
    Test-EmitcShape "cvp_emitc_variant_fallback" @("$Tests\test_com_variant_prop.bas") @(
        'v = vb6_VariantFromComResult(vb6_ComGetProp(at, L"value"));',
        # 第七十三刀 (§B221): 这两格从宽松口改到**严格出口** —— Variant 右值进 String 槽时
        # Null 在 VB6 里是 94 且目标不变, 不再先折成 vb6_VariantToString("")
        'vb6_BSTR_AssignFromVariant(&s1, vb6_VariantFromComResult(vb6_ComGetProp(at, L"value")));',
        'vb6_BSTR_AssignFromVariant(&s2, vb6_VariantFromComResult(vb6_ComGetProp(at, L"value")));',
        # 账 #464 §B164: 那一格 (Len 的实参) 现在是**一枚具名带权临时量** ——
        # 转换本身没变, 只是它落进了临时量的声明里, 语句末按档收回。
        'BSTR _own_1 = vb6_CStrStrict(vb6_VariantFromComResult(vb6_ComGetProp(at, L"value")));',
        'n = vb6_Len(_own_1);'
    )
    # 两面钉：证人（同一次读取里 nodeName 是真 BSTR 档，必须仍走 GetStringProp）+ 反面 —— 一旦有人
    # 让上下文或成员名去猜档，这两种形状就会进场。
    Test-EmitcShape "cvp_emitc_bstr_witness" @("$Tests\test_com_variant_prop.bas") @(
        'vb6_BSTR_Assign(&s3, vb6_ComGetStringProp(at, L"nodeName"));'
    )
    Test-EmitcAbsent "cvp_emitc_no_context_guess" @("$Tests\test_com_variant_prop.bas") @(
        'vb6_ComGetStringProp(at, L"value")',
        'vb6_ComGetIntProp(at, L"value")'
    )
    # 账 #245 最后一刀的「不许响」那半边：写侧那声 COMSIG-AMBIG 只在读形真的变了、又不是 blessed 那一向时响。
    # 语料实测分界 —— blessed put->get 21930 次、同类 put->put 994 次 (put_Item 与 putref_Item 折成同一个小写
    # 键，读形三项全同)，两种都不许响 ⇒ 拿真绑 Dictionary 的输入断 stderr 里一条都没有。谁把条件放宽 (去掉
    # !blessed，或让助手无条件 return true)，这一格当场在 CI 上点名。
    Test-EmitcAbsent "csa_emitc_no_ambig_noise" @("$Tests\test_com_default_prop.bas") @(
        'C3: COMSIG-AMBIG'
    )
    # 账 #218 第三刀的行为针（夹具 tests/test_intrinsic_consts.bas，**故意不带 Option Explicit**
    # —— 那才是缺陷现形的那一形）。BASE 上：赋值那三条交出 0,0,0；拼串那几条交出空串（隐式
    # Variant 变量是 Empty）；`Const vbUseSystem` 交出 -1，而同一份文件里直接读交出 0 ——
    # 一枚名字两个答案。NEW 上 40 枚全按表里的值交出，并且原先只在折叠里那 26 枚的读数一字
    # 未动（IC-FOLD-* 两台相同），那是「只改数从哪来、不改数」的半边证据。
    Add-BasTest "test_intrinsic_consts" "$Tests\test_intrinsic_consts.bas" @(
        "IC-ASSIGN=1,2,2", "IC-RTL-PT=0,1,2,3,4", "IC-RTL-HR=0,1,2", "IC-RTL-AT=0,1,2",
        "IC-RTL-AR=0,2,4", "IC-RTL-CONST=1", "IC-FOLD-CALL=1,2,3,13,14",
        "IC-FOLD-ROP=13369376,8913094,15597702,5588696,66,16711782",
        "IC-FOLD-LOG=1,2,3,4", "IC-FOLD-DFM=0,1,2,3,4", "IC-FOLD-WK=1,1,0",
        "IC-FOLD-MISC=256,-1,-2", "IC-VS-CONST=0", "IC-VS-VAR=0", "IC-VS-DIRECT=0",
        "IC-CF-FILES=15", "IC-ASYNC-END=6",
        "IC PASS")
    # 发码那一面：名字必须落成字面量（值来自表），隐式变量那一套自救行一条都不许在场。
    Test-EmitcShape "ic_emitc_reads_are_literals" @("$Tests\test_intrinsic_consts.bas") @(
        "p1 = 1;", "p2 = 2;", "p3 = 2;", "#define C_VS (0)", "#define C_PIC (1)")
    Test-EmitcAbsent "ic_emitc_no_implicit_var" @("$Tests\test_intrinsic_consts.bas") @(
        "#pragma push_macro(""vbPicTypeBitmap"")",
        "#undef vbPicTypeBitmap",
        "vb6_VARIANT vbPicTypeBitmap",
        "vb6_ChkLong(vbPicTypeBitmap)")
    # 内建常量表补项（PhotoDemon 剩余 VB3001 里的 8 条）：这两枚原先不在表里，Option Explicit
    # 下每处引用各报一条 VB3001 并落成隐式 Variant（读 0）。修后按表值折成字面量。
    Add-BasTest "test_builtin_const_ext" "$Tests\test_builtin_const_ext.bas" @(
        "BCE-CF=15", "BCE-ASYNC=6", "BCE PASS")
    Test-EmitcShape "bce_emitc_reads_are_literals" @("$Tests\test_builtin_const_ext.bas") @(
        "f = 15;", "s = 6;")
    # Randomize 语句 + Rnd 序列（PhotoDemon pdPaletteChild.cls: `Randomize -1`）。
    # 修前：`-` 被绑成中缀减法 ⇒ 假 VB3001 + `(vb6_Randomize - 1)`；`Rnd(x)` 发出
    # `vb6_Rnd(1, x)`（C2064）；`Randomize v`（Variant）把结构体塞进 double（C2440）；
    # 更糟的是 RTL 的播种规则与 VB6 不符（取整截断 vs 折半 XOR、Randomize 0 当 Timer）。
    # 下面每一行都是真 VB6 6.00.9782 同一段代码打出的 24-bit state 序列（oracle）：
    #   Hex$(CLng(Rnd() * 2^24)) —— 逐值对齐，不是"能编译"。
    Add-BasTest "test_randomize_stmt" "$Tests\test_randomize_stmt.bas" @(
        "BASELINE= B49EC3 888E7A 945B55 4A20C4 4D4C77 C6555E",
        "RZ-0= C295A9 41C1C8 1F796B 649E82 2A4B3D 89F10C",
        "RZ-1= A2FE9F 9FDEE6 671A11 47D490 B26113 3C878A",
        "RZ-2= 8A4525 13A354 EF04C7 E66C6E 939179 420E58",
        "RZ-5= 62C1BB E00592 E8560D BF109C 1BDCEF 5283F6",
        "RZ-42= B624E1 C9F420 DE4263 A2239A 841BF5 C55EE4",
        "RZ-100= 372117 A3577E 9D1049 64D1E8 9EC90B 2D2FA2",
        "RZ-42.5= 5BD5DD E7D12C 17DB3F FBC906 23DBB1 A00FB0",
        "RZ-42.25= 158DB3 D81AA E41C5 C22D74 33E667 26478E",
        "RZ-0.5= FFB519 942378 B145B F98DB2 643DAD F1D9BC",
        "RZ-NEG1= 41BC8F 676516 254781 CF0C40 D77A03 9CFCBA",
        "RZ-NEG2= 870495 A72504 973FB7 C57B9E 6F23E9 451708",
        "RZ-NEG1.5= 4DD6AB DE86C2 AD927D 2D1B4C 987CDF 886426",
        "RZ-VAR42= EEE751 756CD0 DA9853 B0E1CA 4CA165 8D8E94",
        "RZ-2P24= 2A9D07 E4A3AE 85EBB9 A3FF98 F3FFFB F54AD2",
        "RZ-2P24P1= 81144D BDD5DC C48D2F 697336 7F9D21 9E8B60",
        "RZ-VAR-SGL= 104EA3 8CFEDA 408A35 191424 65F257 EBE3BE",
        "RZ-VAR-DBL= EF4589 D33228 24A84B 2891E2 63F11D 4C7F6C",
        "RZ-VAR-INT= 4BF97F A86E46 42EBF1 D3DEF0 AFC1F3 5FE4EA",
        "RZ-VAR-LNG= D6F505 4513B4 1433A7 4A5FCE ED3759 A49CB8",
        "RZ-VAR-VAR= 58139B 1F8FF2 CB36ED 31EDFC 70C4CF 4B4C56",
        "RND-NEG1= 92D31 161B30 2A0D33 2E032A 92BD45 82BAF4",
        "RND-NEG1-AGAIN= 92D31 161B30 2A0D33 2E032A 92BD45 82BAF4",
        "RND-0=82BAF4",
        "RND-POS=83DE7",
        "RND-BARE=67410E",
        "RZ-5-A= 2D1A99 81F2F8 DFA5DB A1D932 F95B2D 88813C",
        "RZ-5-B= AF520F 54A496 BB8901 F247C0 BBC783 6143A",
        "RZ-BARE-RANGE=True", "RZ PASS")
    Test-EmitcShape "rz_emitc_forms" @("$Tests\test_randomize_stmt.bas") @(
        "vb6_Randomize(5);", "vb6_Randomize((-1));", "vb6_RandomizeTimer();",
        "vb6_Rnd(0)", "vb6_Rnd((-1))")
    Test-EmitcAbsent "rz_emitc_no_binary_sub" @("$Tests\test_randomize_stmt.bas") @(
        "(vb6_Randomize - 1)", "vb6_Rnd(1, ", "vb6_Randomize(0.0)")
    # VBA.Math（VB6 自带 VBA 类型库里的真实模块，不是 tB 专有；PhotoDemon 剩余 VB3001
    # 的 18 条就是 Math.Log/Abs/Cos/Sin/Sqr/Round 的限定写法）。成员折叠到同一批内建函数。
    Add-BasTest "test_vbamath" "$Tests\test_vbamath.bas" @(
        "VM-LOG=0", "VM-ABS=4.5", "VM-COS=1", "VM-SIN=0", "VM-SQR=3", "VM-ROUND=3", "VM PASS")
    Test-EmitcShape "vbamath_emitc_folds_to_builtins" @("$Tests\test_vbamath.bas") @(
        "vb6_Log(1.0)", "vb6_Abs((-4.5))", "vb6_Cos(0.0)", "vb6_Sqr(9.0)")
    Test-EmitcAbsent "vbamath_no_module_symbol" @("$Tests\test_vbamath.bas") @("vb6_Math_")
    # 负控: 值位的裸 `Math` 不是合法名字，必须照旧报 VB3001（只放限定符位）。
    Test-CodegenNote "vbamath_bare_is_undeclared" @("$Tests\test_vbamath_bad.bas") @(
        "未声明的标识符: 'Math'")
    # 收紧①（PhotoDemon Math 定案 §10.4）: Fix/Int 是全局内建函数，不是 VBA.Math 的成员。
    # 真 VB6 在这里是**编译期**「未找到方法或数据成员」。判据钉阶段 + 错误码 + 不发码：
    #   ① --syntax-only 就报 VB3045（退码非 0）—— 证明诊断落在语义阶段，不是发码期；
    #   ② --emit-c 同样报 VB3045（错误级），两处成员各一条；
    #   ③ --emit-c 的输出里不得出现修前的坏形状 vb6_vb6_Fix / vb6_vb6_Int（否则就是发了 C
    #      再去链接期 LNK2019 收场）。
    Test-SyntaxFail "vbamath_fixint_semantic_stage" "$Tests\test_vbamath_members_bad.bas" "VB3045"
    Test-CompileFail "vbamath_fixint_not_found" @("$Tests\test_vbamath_members_bad.bas") @(
        "VB3045", "未找到方法或数据成员: 'Math.Fix'", "未找到方法或数据成员: 'Math.Int'") @(
        "vb6_vb6_Fix", "vb6_vb6_Int")
    # 收紧②（同一定案）: 标准模块不能当类型用。真 VB6 对 `Dim m As VBA.Math` / `Dim m As Math`
    # 报「Visual Basic 中不支持自动化类型」，修前 C3 静默当 Variant 编过。
    # 正向对照（test_vbamath.bas）: `Dim x As Form` 与 `Dim e As VBA.ErrObject` 必须照旧通过
    # —— 判据是"标准模块"，不是整个 VBA.* 前缀。
    Test-SyntaxFail "vbamath_typeuse_semantic_stage" "$Tests\test_vbamath_typeuse_bad.bas" "VB3046"
    Test-CompileFail "vbamath_typeuse_module_as_type" @("$Tests\test_vbamath_typeuse_bad.bas") @(
        "VB3046", "Visual Basic 中不支持自动化类型: 'VBA.Math'",
        "Visual Basic 中不支持自动化类型: 'Math'") @()
    # 账 #478: `VBA.Int` / `VBA.Fix` 是内建函数的限定写法, 必须发**裸 RTL 名**。
    # 修前 `VBA.Int` 发 `vb6_vb6_Int` (Int 是 C 关键字, cIdent 先转 vb6_Int, 发码点又拼
    # 一次 vb6_) ⇒ LNK2019; `VBA.Fix` 只是恰好因为 "Fix" 非关键字才名对。
    # 取值是真 VB6 6.00.9782 探针读数 (.temp/vbaint/vb6_readings.txt):
    #   Int(1.7)=1 Int(-1.7)=-2 | Fix(1.7)=1 Fix(-1.7)=-1
    # 正数方向 Int 与 Fix **相同**, 分界只在负数 —— 断言必须落负例。
    Add-BasTest "test_vbaint_qual" "$Tests\test_vbaint_qual.bas" @(
        "VI-POS=1", "VI-NEG=-2", "VF-POS=1", "VF-NEG=-1",
        "BI-NEG=-2", "BF-NEG=-1", "VA-ABS=3", "VA-PASS")
    Test-EmitcShape "vbaint_emitc_rtl_names" @("$Tests\test_vbaint_qual.bas") @(
        "vb6_Int(1.7)", "vb6_Int((-1.7))", "vb6_Fix((-1.7))")
    Test-EmitcAbsent "vbaint_no_double_prefix" @("$Tests\test_vbaint_qual.bas") @(
        "vb6_vb6_Int", "vb6_vb6_Fix")
    # 过程级作用域：Do 体里的 Dim/Const 可以在 `Loop While` 条件里用（VB6 的 Dim/Const
    # 是整个过程级的）。修前语义层先分析条件再分析体 ⇒ 假 VB3001。PhotoDemon
    # pdXCF.cls / UserControl_Support.bas 的 4 条都是这一形。
    Add-BasTest "test_procscope_loopdim" "$Tests\test_procscope_loopdim.bas" @(
        "PS-LOOP=3,6,6")
    Test-EmitcAbsent "procscope_loopdim_no_vb3001" @("$Tests\test_procscope_loopdim.bas") @(
        "VB3001", "未声明的标识符")
    # 上一格只钉了「回边条件可以引用体内声明」。反过来那半边同样要钉死：VB6 是单遍文本序，
    # `Do While <条件>` 是**前置**条件（文本上先于体），条件里引用体内声明真 VB6 报
    # 「变量未定义」。`d680b4d2` 当时是无条件换序 ⇒ 这一形被一起放宽（调查里的 D1）。
    # 现在按 loopKind 分流：只有 DoLoopWhile/DoLoopUntil 先体后条件。
    # 只钉"有没有报"，warning/error 的等级差异不在判据内。
    Test-CodegenNote "procscope_dowhile_cond_bad" @("$Tests\test_procscope_dowhile_bad.bas") @(
        "VB3001", "'stopFlag'")
    # 同一条文本序的另外两处：While ... Wend 与 If ... Then 的条件都在体之前。
    Test-CodegenNote "procscope_condref_bad" @("$Tests\test_procscope_condref_bad.bas") @(
        "VB3001", "'LIMIT_WEND'", "'ON_VAL_IF'", "'DONE_FLAG'")
    # 注释行以「空白 + _」结尾时延续到下一物理行（PhotoDemon 的 `'Public Declare ... ( _`
    # 紧跟 `ByVal x As Long) As Long` 就是这一形）。修前那第二行会被当成代码 ⇒ VB2002。
    Add-BasTest "test_comment_continuation" "$Tests\test_comment_continuation.bas" @("CC=1")
    # `Option Compare Binary`：词法把 "binary" 统一归 TokenKind::Binary，parseOption 修前只认
    # Binary2 ⇒ VB2001。真 VB6 在 Binary 下 "abc" = "ABC" 为 False，读数同钉。
    Add-BasTest "test_opt_compare_binary" "$Tests\test_opt_compare_binary.bas" @("OCB=False,3")
    # 定长字符串常量（PhotoDemon PublicConstants.bas:28）：长度表达式必须停在算术级，
    # 否则 `3 = "pdm"` 被当相等比较吃掉 ⇒ VB2001 expected '=' in Const declaration。
    Add-BasTest "test_fixed_string_const" "$Tests\test_fixed_string_const.bas" @("FSC=3,pdm")
    # ReDim 的两种形态：多数组 (`ReDim a(...), b(...)`) 与无括号成员链
    # (`ReDim m.lMask.cProps(0 To 3)`，pdXCF.cls 1028 行的真实形态)。修前后者
    # 在 `.lMask` 处断 ⇒ VB2003，导致整个 pdXCF.cls 不可解析。
    Add-BasTest "test_redim_shapes" "$Tests\test_redim_shapes.bas" @("RS=7,9,42")
    Add-BasTest "test_bstr_concat_scalar" "$Tests\test_bstr_concat_scalar.bas" @("BCS:16/16")
    # 账 #115: Len() 的"存储宽度"兜底桶把模块级 String 也吞了 (knownBstrVars_ 每过程入口 clear,
    # 只有局部声明/形参进表) => `Len(gS)` 发成 sizeof(gS): x64 读 8、x86 读 4。两条架构各真跑一次,
    # 因为**修复前的读数本身随架构变** —— 只跑默认架构就看不见这半个症状。
    Add-BasTest "test_len_width" "$Tests\test_len_width.bas" @("LW1=7", "LW2=5", "LW3=5", "LW4=2", "LW5=5", "LW6=5", "LW7=4", "LW8=2", "LW9=1", "LW10=10", "LW11=0", "LW12=5")
    Add-BasTest "test_len_width_x86" "$Tests\test_len_width.bas" @("LW1=7", "LW2=5", "LW3=5", "LW4=2", "LW5=5", "LW6=5", "LW7=4", "LW8=2", "LW9=1", "LW10=10", "LW11=0", "LW12=5") -Arch "x86"
    # 账 #113: String 形参/局部变量存进**模块变量**必须是拷贝。
    # 修复前 `gS = s;` 存的是调用方那只 BSTR 的地址，调用方一改写自己的变量
    # 就悬垂 —— 本例先用 Churn 把那块已释放的堆块盖掉，不扰动的话悬垂也会"读对"。
    # BASE 实测：S113-A 读回的是扰动串（0123456789ABCDEF）、S113-C 为空；NEW 两处都对。
    Add-BasTest "test_str_alias" "$Tests\test_str_alias.bas" @("S113-A=PAYLOAD-0123456789", "S113-B=18", "S113-C=SECOND-ONE", "S113-D=36", "S113-E=LITERAL-OK", "S113-F=ABC", "S113-G=FROM-FUNC", "S113-DONE")
    Add-BasTest "test_str_alias_x86" "$Tests\test_str_alias.bas" @("S113-A=PAYLOAD-0123456789", "S113-B=18", "S113-C=SECOND-ONE", "S113-D=36", "S113-E=LITERAL-OK", "S113-F=ABC", "S113-G=FROM-FUNC", "S113-DONE") -Arch "x86"
    # 账 #119: 局部/形参 String 目标的临时串泄漏。判据 = K32GetProcessMemoryInfo 的
    # PagefileUsage **增量**(10 万次 `s = Left(gBig, 64)`, 阈值 2MB; 修复前那 10 万只是纯漏,
    # 量级 15MB), 加上五条所有权语义护栏 (借用/别名/ByRef 写穿/拼接链/反复赋值不互踩)。
    # api1/api2 两条是自带的失效负控: 读不到内存就把判据打成 N, 免得"自己减自己"假绿。
    Add-BasTest "test_str_leak" "$Tests\test_str_leak.bas" @("S119-api1=1", "S119-api2=1", "S119-leak-ok=Y", "S119-borrow=SHARED-ME", "S119-func-len=5", "S119-concat=ABC", "S119-byref-len=3 head=C", "S119-chain=AAABBB", "S119-DONE")
    Add-BasTest "test_str_leak_x86" "$Tests\test_str_leak.bas" @("S119-api1=1", "S119-api2=1", "S119-leak-ok=Y", "S119-borrow=SHARED-ME", "S119-func-len=5", "S119-concat=ABC", "S119-byref-len=3 head=C", "S119-chain=AAABBB", "S119-DONE") -Arch "x86"
    # 账 #122: String 目标赋值的隐式 CStr。修复前整型那半是**静默**把数字当 BSTR 指针存
    # (实测 BASE 二进制 `s = n` 编得过、跑起来 SIGSEGV), 浮点/日期那半才是响的 cl C2440。
    # 19 条读数全部取自真实输出; 针面不带方括号 (原因见 test_str_leak 上面那条注释)。
    # date 那条不比字面文本 (随区域设置变), 只比"同一折算路的两个来源"是否一致。
    $cnumNeedles = @("S122-lit=123", "S122-long=42", "S122-dbl=2.5", "S122-byte=65", "S122-cbyte=65", "S122-asc=65", "S122-bool=True", "S122-expr=43", "S122-len=4", "S122-ubound=3", "S122-date-ok=Y", "S122-str-left=ABC", "S122-str-ucase=XY", "S122-str-func=MMMM", "S122-func-num=21", "S122-concat=n=42 d=2.5", "S122-borrow=SHARED", "S122-loop=20042", "S122-DONE")
    Add-BasTest "test_str_cnum_assign" "$Tests\test_str_cnum_assign.bas" $cnumNeedles
    Add-BasTest "test_str_cnum_assign_x86" "$Tests\test_str_cnum_assign.bas" $cnumNeedles -Arch "x86"
    # 账 #123: 局部/形参/局部Const 的 As Byte 在类型推断里以前完全不可见 (C 型 uint8_t 不匹配
    # 任何登记分支)。三件后果: 赋给 String 崩 (SIGSEGV)、等值比较**静默给错答案**
    # (vb6_VarCmpLongEq(&bt,…) 拿 1 字节地址当 vb6_VARIANT*)、装箱 VT_I4 而非 VT_UI1。
    # 26 条读数全取自真实输出, x64 与 x86 逐字相同; 针面不带方括号。
    $byteNeedles = @("B1-cmp-eq-true=True", "B2-cmp-eq-false=False", "B3-cmp-lt=True", "B4-cmp-module-eq=True", "B5-cmp-const-eq=True", "B6-str-local=65", "B7-str-module=66", "B8-str-const=70", "B9-str-len=2", "B10-pack-local=17", "B11-pack-module=17", "B12-pack-const=17", "B13-pack-cbyte=17", "B14-pack-param=17", "B15-packed-val=67", "B16-param-byval-eq=EQ200", "B17-param-byval-ne=NE200", "B18-byref-writethru=201", "B19-byref-cmp=True", "B20-arith=204", "B21-print=66", "B22-mixed-lt=True", "B23-mixed-sum=1066", "B24-loop-pack=3", "B25-loop-val=202", "B26-DONE")
    Add-BasTest "test_byte_visible" "$Tests\test_byte_visible.bas" $byteNeedles
    Add-BasTest "test_byte_visible_x86" "$Tests\test_byte_visible.bas" $byteNeedles -Arch "x86"
    # Fix 190: Declare "As Any" ByRef 的下标链实参必须取地址, 不能把元素值当指针
    Add-BasTest "test_asany_subscript" "$Tests\test_asany_subscript.bas" @("WITH-SUB=Y", "EXPR-SUB=Y", "SCALAR=Y", "CHAIN=Y", "ASANY-DONE")
    # Delegate (tB extension): typed function pointers, stdcall/cdecl thunks, both arches
    Add-BasTest "test_delegate" "$Tests\test_delegate.bas" @("CALL=Y", "INIT=Y", "REASSIGN=Y", "BITCMP=Y", "APICB=Y", "QSORT=Y", "MODVAR=Y", "DELEGATE-DONE")
    Add-BasTest "test_delegate_x86" "$Tests\test_delegate.bas" @("CALL=Y", "INIT=Y", "REASSIGN=Y", "BITCMP=Y", "APICB=Y", "QSORT=Y", "MODVAR=Y", "DELEGATE-DONE") -Arch "x86"
    # 账 #184: `AddressOf` 取址的过程 = Win32/COM 回调, 交出去的必须是 __stdcall **桩**的地址
    # (VB6 的 AddressOf 给的就是桩, 不是本体)。x86 下本体是 __cdecl ⇒ 每次回调把栈少弹 N*4 字节:
    # VBFlexGrid 的 SUBCLASSPROC 有 6 个形参 (漏弹 24 字节) ⇒ 起窗即堆损坏 0xC0000374, 本地 3/4 复现。
    # 这里钉"回调语义照旧"那半边: 两遍枚举计数相同 / lParam 逐字送到 / hWnd 非 0 / 返回 0 就停 /
    # 没被取址的过程不受影响。判据不依赖"桌面上有几枚窗口"(全用自洽式), 所以两片不会因环境抖。
    # "桩存在"那半边由 addrof_cb_shape 钉 —— 它的负控就是 BASE 的发码: 里面一个 aoThunk_ 都没有。
    $aoNeedles = @("AC1-tag=Y", "AC2-echo=Y", "AC3-hwnd=Y", "AC4-stop=Y", "AC5-ret=Y", "AC6-plain=Y", "AC-DONE")
    Add-BasTest "test_addrof_cb" "$Tests\test_addrof_cb.bas" $aoNeedles
    Add-BasTest "test_addrof_cb_x86" "$Tests\test_addrof_cb.bas" $aoNeedles -Arch "x86"
    # Overloading (tB extension): same-name by-type/arity resolution, Optional span, Variant tier
    Add-BasTest "test_overload" "$Tests\test_overload.bas" @("F-L5", "F-Shi", "F-L6", "3", "5", "O0", "O17", "21", "OVERLOAD-DONE")
    Add-BasTest "test_overload_x86" "$Tests\test_overload.bas" @("F-L5", "F-Shi", "F-L6", "3", "5", "O0", "O17", "21", "OVERLOAD-DONE") -Arch "x86"
    # Generics (tB extension): monomorphizing prepass — generic UDT (nested/multi-arity),
    # generic Function/Sub with explicit instantiation + call-site type inference.
    Add-BasTest "test_generics" "$Tests\test_generics.bas" @("G-A=12", "G-B=hi", "G-C=21 abc!", "G-D=10", "G-E=10", "G-F=ab", "G-G=20", "LEN=2", "G-H=0", "G-I=20", "GENERICS-DONE")
    Add-BasTest "test_generics_x86" "$Tests\test_generics.bas" @("G-A=12", "G-B=hi", "G-C=21 abc!", "G-D=10", "G-E=10", "G-F=ab", "G-G=20", "LEN=2", "G-H=0", "G-I=20", "GENERICS-DONE") -Arch "x86"
    # --- ai/028 V1: 反引号原始多行串 (C3 扩展; 词法出口归一, 计划书 R4) ---
    # 18 条读数逐字比掉「与手写的 VB6 串相等」。其中 RS14 = Const 落点、RS15 = Declare 的
    # Lib 名落点 (DI 桩所属家族按 Lib 串选, 折错就 LNK2019)、RS16/17/18 = 定界计数。
    $rsNeedles = @("RS01=OK", "RS02=OK", "RS03=OK", "RS04=OK", "RS05=OK", "RS06=OK",
                   "RS07=OK", "RS08=OK", "RS09=OK", "RS10=OK", "RS11=OK", "RS12=OK",
                   "RS13=OK", "RS14=OK", "RS15=OK", "RS16=OK", "RS17=OK", "RS18=OK",
                   "RAWSTR-DONE")
    Add-BasTest "test_rawstr" "$Tests\test_rawstr.bas" $rsNeedles
    Add-BasTest "test_rawstr_x86" "$Tests\test_rawstr.bas" $rsNeedles -Arch "x86"    # ai/028 V2: 串内插值 (美元花括号开孔)。21 条读数逐条钉"与手写的 & CStr() / Format$
    # 同读数" —— 展开在词法出口, 编译器下游看到的就是手写形 (计划书 R2/R4)。
    $riNeedles = @("RI01=OK", "RI02=OK", "RI03=OK", "RI04=OK", "RI05=OK", "RI06=OK",
                   "RI07=OK", "RI08=OK", "RI09=OK", "RI10=OK", "RI11=OK", "RI12=OK",
                   "RI13=OK", "RI14=OK", "RI15=OK", "RI16=OK", "RI17=OK", "RI18=OK",
                   "RI19=OK", "RI20=OK", "RI21=OK", "p=1234", "INTERP-DONE")
    Add-BasTest "test_interp" "$Tests\test_interp.bas" $riNeedles
    Add-BasTest "test_interp_x86" "$Tests\test_interp.bas" $riNeedles -Arch "x86"

    # 同一份内容存成 4 种 (编码 x 行尾): 前一对量解码, 后一对量「行界归一成 CRLF」这条口径。
    foreach ($v in @("rs_utf8bom_crlf", "rs_utf8bom_lf", "rs_gbk_crlf", "rs_gbk_lf")) {
        # 参数位置上不能直接写 "..." + $v + "...": PowerShell 会把 + 当独立实参传进来
        # (实测四份变体全成 FAIL (compile)，因为 $Source 只拿到目录)。$($v) 显式界定变量名。
        Add-BasTest ("rs_var_" + $v) "$Tests\rawstr_var\$($v).bas" @("RV1=OK", "RV2=OK", "RV3=OK", "RV-DONE")
    }

    # Interface (tB extension, ai/022 B01): contract-block syntax layer - the blocks
    # parse, the new keywords stay soft, and the codegen path is still untouched.
    Add-BasTest "test_interface" "$Tests\test_interface.bas" @("ITF-SOFT:12", "ITF-1:OK", "ITF-2:OK", "INTERFACE-DONE")
    Add-BasTest "test_interface_x86" "$Tests\test_interface.bas" @("ITF-SOFT:12", "ITF-1:OK", "ITF-2:OK", "INTERFACE-DONE") -Arch "x86"
    Add-BasTest "test_varcmp_scalar_x86" "$Tests\test_varcmp_scalar.bas" $varcmpNeedles -Arch "x86"
    Add-BasTest "test_f2lng_x86" "$Tests\test_f2lng.bas" $f2lngNeedles -Arch "x86"
    Add-BasTest "test_memdim_x86" "$Tests\test_memdim.bas" $memdimNeedles -Arch "x86"
    Add-BasTest "test_bool_display_x86" "$Tests\test_bool_display.bas" $boolNeedles -Arch "x86"

    # ai/009 5.10 (P3, 溢出检查): 窄整型收窄赋值越界必须报 Error 6, 边界值 (255 /
    # -32768 / 32767 / 2147483647) 必须**不**报 —— 两个方向都锁, 后者防"把合法
    # 程序改成编不过"这种比不检查更糟的回归。
    $ovfNeedles = @(
        "OVF-OK b-1 err=6", "OVF-OK b-256 err=6", "OVF-OK b-255 err=0", "OVF-OK b-0 err=0",
        "OVF-OK i-40000 err=6", "OVF-OK i-i32max err=6", "OVF-OK i-min err=0", "OVF-OK i-max err=0",
        "OVF-OK l-5e9 err=6", "OVF-OK l-min err=0", "OVF-OK l-max err=0",
        "OVF-OK cb-300 err=6", "OVF-OK cb-200 err=0",
        "OVF-OK ci-40000 err=6", "OVF-OK ci-30000 err=0",
        "OVF-VAL b=255 i=-32768 l=2147483647", "OVF-VAL2 b=0 i=32767",
        "OVF-GOTO err=6", "OVERFLOW-DONE")
    Add-BasTest "test_overflow" "$Tests\test_overflow.bas" $ovfNeedles
    Add-BasTest "test_overflow_x86" "$Tests\test_overflow.bas" $ovfNeedles -Arch "x86"

    # 账 #475 §B220 (第一百七十九刀) 归位: 下面这七份运行期夹具的注册原先被写在 vbp 分类块里,
    #   而纯 .bas 队列在本块末尾就已消费 ⇒ 门上一次都没跑 (只有它们各自的 EMITC 形状侧在 vbp
    #   分片上验过)。搬进本块后 x64 / x86 各钉一头。七份 = 定长串收口 (账 #118) / 整数组赋值
    #   (第一百五十八刀) / Static 局部数组 (第一百六十刀) / Static 过程存储 (第一百六十一刀) /
    #   带权临时量 (账 #464) / 嵌套载体提升 (账 #305 甲·第一百六十四刀) / UDT 成员动态数组元素档
    #   (账 #475)。第八份 test_local_array_carrier 见下面它的专属说明 (x86 腿在 CI 上测不实)。
    $fsSemNeedles = @(
        "FS-a-len=5", "FS-a=[ab   ]",                   # 模块级: 短→右补空格
        "FS-b-len=5", "FS-b=[abcde]",                   # 模块级: 长→截右
        "FS-c-len=5", "FS-c=[cd   ]",                   # 局部: 短
        "FS-d-len=5", "FS-d=[cdefg]",                   # 局部: 长
        "FS-e-len=8", "FS-e=[ef      ]",                # UDT 定长成员: 短
        "FS-f-len=8", "FS-f=[efghijkl]",                # UDT 定长成员: 长
        "FS-g-len=5", "FS-g=[ab   ]",                   # Function 返回值槽
        "FS-h-len=4", "FS-h=[z   ]",                    # Property Get 返回值槽
        "FS-i-len=4",                                   # ByVal 定长形参: Len=声明长度 (旧: sizeof=8)
        "FS-j-len=5", "FS-j=[zz   ]", "FS-j2=[zz   ]",  # 借用侧: 收口 + 深拷贝 (改 v 不改 l)
        "FS-k-len=5", "FS-k=[200  ]",                   # 循环内反复收口
        "FIXEDSTR-DONE")
    Add-BasTest "test_fixedstr_sem" "$Tests\test_fixedstr_sem.bas" $fsSemNeedles
    Add-BasTest "test_fixedstr_sem_x86" "$Tests\test_fixedstr_sem.bas" $fsSemNeedles -Arch "x86"
    # test_local_array_carrier (账 #305 甲·第一百五十六刀) **没搬**: 门 #860 实测它的 x86 腿
    #   `B218-fix-ok` 在 CI 上读 N (本机 x86/x64 都读 Y) —— 那是 PagefileUsage 每调用增量尺
    #   (N=20000, 阈 4 B/call) 的机台敏感格, 与发码无关 (该夹具的清单行本机复算一字未动)。
    #   本刀不把它带进门, 留待单开一条账查 x86 那台分配器的行为; 它原在 vbp 块里的位置照旧。
    $b158Needles = @("B259-copy=123456 ubound=5 src=999", "B260-fix=234567 ubound=6",
                     "B261-locfix=345678", "B262-var=22 copy=44",
                     "B263-hold=5 own=6", "B264-DONE=1")
    Add-BasTest "test_whole_array_copy" "$Tests\test_whole_array_copy.bas" $b158Needles
    Add-BasTest "test_whole_array_copy_x86" "$Tests\test_whole_array_copy.bas" $b158Needles -Arch "x86"
    $b160Needles = @("K160-fix=42 fresh=0", "K160-dyn=7 ub=2 nd=9 freshnd=0",
                     "K160-copy=123456", "K160-erase=0 ub=3", "K160-ptr=Y", "K160-DONE=1")
    Add-BasTest "test_static_array" "$Tests\test_static_array.bas" $b160Needles
    Add-BasTest "test_static_array_x86" "$Tests\test_static_array.bas" $b160Needles -Arch "x86"
    $b161Needles = @("K161-cnt=1 fa2=77", "K161-cnt=2 fa2=77", "K161-cnt=3 fa2=77",
                     "K161-a1=3", "K161-a2=6", "K161-a3=9",
                     "K161-plain=1", "K161-mg=5", "K161-DONE=1")
    Add-BasTest "test_static_proc" "$Tests\test_static_proc.bas" $b161Needles
    Add-BasTest "test_static_proc_x86" "$Tests\test_static_proc.bas" $b161Needles -Arch "x86"
    $b164Needles = @("T1-len=4", "T2-right=ab42", "T3-strcmp=0", "T4-left=ab",
                      "T5-trap=4!", "T6-assign=abcd", "T7-chain=abcd!42",
                      "T8-mix=6", "T9-concatleft=abcd", "T10-addright=ab42",
                      "T10-loop-bad=0", "T11-value=A7", "T11-log=21",
                      "T12-both=abcd42", "T12-loop-bad=0", "B164-DONE")
    Add-BasTest "test_b164_owned_temp" "$Tests\test_b164_owned_temp.bas" $b164Needles
    Add-BasTest "test_b164_owned_temp_x86" "$Tests\test_b164_owned_temp.bas" $b164Needles -Arch "x86"
    $b164Needles = @("K164-twice=14/2", "K164-nd=10", "K164-dyn=2", "K164-never=1",
                     "K164-multi=4/6", "K164-top=8", "K164-esc=2", "K164-DONE=1")
    Add-BasTest "test_nested_array" "$Tests\test_nested_array.bas" $b164Needles
    Add-BasTest "test_nested_array_x86" "$Tests\test_nested_array.bas" $b164Needles -Arch "x86"
    $k483Needles = @("K483-long-vt=8195", "K483-long=11,22,33",
                      "K483-long-preserve=11,22,33,44", "K483-int-vt=8194/5,6",
                      "K483-dbl-vt=8197/2,3", "K483-str-vt=8200/A,B",
                      "K483-udt-vt=8204/7,8", "K483-complex-vt=8195/9,10", "K483-DONE")
    Add-BasTest "k483_redim_member_elem" "$Tests\k483_redim_member_elem.bas" $k483Needles
    Add-BasTest "k483_redim_member_elem_x86" "$Tests\k483_redim_member_elem.bas" $k483Needles -Arch "x86"
    # 账 #305 第二百五十三刀: ByRef 形参吃「数组元素」那一形从前落进复合字面量 (元素当前值的副本),
    # 被调方那句"先退旧再存新"退掉的就是元素自己那一枚串 ⇒ 写回丢失 + 元素悬空。现在由唯一主人
    # byRefElementAddressExpr 直递那一格的地址。**行为面只能真跑** (改前 W1=OLD / W3=10 / W5=bad 2000,
    # 见 .local/k253_probe/base_x64.out.txt), 而且 W5 那 2000 次就是反面证人: 同一格每放一次旧串
    # 就多悬空一次。两台各钉一头 (x64 默认 + x86)。
    $b253Needles = @("W1=FILLED", "W2=FILLED", "W3=17", "W4=FILLED",
                     "W5=bad 0", "W6=AGAIN", "BRW-1:COUNT ok=6/6", "BRW:6/6")
    Add-BasTest "test_byref_elem" "$Tests\test_byref_elem.bas" $b253Needles
    Add-BasTest "test_byref_elem_x86" "$Tests\test_byref_elem.bas" $b253Needles -Arch "x86"

    # Fix 431: 隐式 String → 数值实参 (工程内过程 ByVal 数值形参)。VB6 允许
    # `Echo "123"` / 把 String 变量交给 ByVal Long; 改前 C 侧把 BSTR 指针直接
    # 截断成 int32_t (实测 Echo(s)= -911689592), Double 形参更是 C2440 编不过。
    # ucTreeView 的徽标底色 (BadgeBackColor 声明为 String → RGBtoARGB(Long))
    # 就是这条的受害者。两台各钉一头。
    $b431Needles = @("S2L-1=5485649", "S2L-2=321", "S2L-3=12",
                     "S2L-4=5354579", "S2L-DONE")
    Add-BasTest "test_arg_string_to_long" "$Tests\test_arg_string_to_long.bas" $b431Needles
    Add-BasTest "test_arg_string_to_long_x86" "$Tests\test_arg_string_to_long.bas" $b431Needles -Arch "x86"

    # Fix 431 (RTL 侧): VB6 的浮点→整数是**银行家舍入** (四舍六入五取偶)。
    # 改前 vb6_FltToLng 用 round() (半值远离零), 2.5→3 / -2.5→-3; 真 VB6 是
    # 2 / -2。靶工程里 34*1.25=42.5、10*1.25=12.5 被取成 43/13, 树线整列偏 2~4px
    # (参考 x=80/122/164, C3 旧为 82/125/168)。两台各钉一头。
    $b431bNeedles = @("RB-1=2", "RB-2=4", "RB-3=2", "RB-4=4",
                      "RB-5=-2", "RB-6=-4", "RB-7=2", "RB-8=4", "RB-DONE")
    Add-BasTest "test_round_banker" "$Tests\test_round_banker.bas" $b431bNeedles
    Add-BasTest "test_round_banker_x86" "$Tests\test_round_banker.bas" $b431bNeedles -Arch "x86"

    # ---- 注册表自检 (2026-09-30, 门 #233 的教训) --------------------------------
    # 为什么单开一道: `test_variant_boxing` 那条注册里 `\t` 被写成了**真 TAB**
    # (`"$Tests<TAB>est_variant_boxing.bas"`), PowerShell 把它原样传给了 C3 ⇒ 门里读到
    # `error VB1006: 无法打开文件: …tests<TAB>est_variant_boxing.bas`, 而本机
    # `Get-ChildItem tests\*.bas` 一定看得到这个文件 —— 两边看到的世界不一样, 于是这条红
    # 只在 GA 上出现、本地怎么点都点不出来。自检放在**分片与执行之前**: 路径不成立就整条
    # 用例队列都不许跑, 而不是等某个分片跑到它才红。
    # 判据两条: ① 路径里不许有控制字符 (`\t`/`\n`/`\r`) —— 这类字符在控制台看起来就是空白;
    #          ② 文件必须真的存在 (相对 $Tests)。
    $regErrors = @()
    foreach ($t in $basQueue) {
        $src = [string]$t.Source
        if ($src -match '[\x00-\x1F]') {
            $shown = $src -replace '[\x00-\x1F]', { '<0x{0:X2}>' -f [int][char]$_.Value }
            $regErrors += "Add-BasTest '$($t.Name)': 路径里有控制字符 (看起来像空白): $shown"
        } elseif (-not (Test-Path -LiteralPath $src)) {
            $regErrors += "Add-BasTest '$($t.Name)': 源文件不存在: $src"
        }
    }
    if ($regErrors.Count -gt 0) {
        Write-Host ""
        Write-Host "  [FATAL] bas 用例注册表自检不通过 ($($regErrors.Count) 条):" -ForegroundColor Red
        foreach ($e in $regErrors) { Write-Host "    - $e" -ForegroundColor Red }
        $script:fail += $regErrors.Count
        exit 1
    }

    # 分片: CI 用多 runner 并行跑 bas 用例时, 各 runner 只取第 BasShard 片
    if ($BasShardTotal -gt 1) {
        if ($BasShard -lt 1 -or $BasShard -gt $BasShardTotal) {
            Write-Host "[ERROR] BasShard 需在 1..BasShardTotal" -ForegroundColor Red
            exit 1
        }
        $shardLen = [Math]::Ceiling($basQueue.Count / $BasShardTotal)
        $shardStart = ($BasShard - 1) * $shardLen
        $basQueue = @($basQueue[$shardStart..([Math]::Min($shardStart + $shardLen - 1, $basQueue.Count - 1))])
        Write-Host "  (bas shard ${BasShard}/${BasShardTotal}: $($basQueue.Count) tests)" -ForegroundColor Cyan
    }

    # 执行纯 .bas 用例 (串行或并行)
    $basSw = [Diagnostics.Stopwatch]::StartNew()
    if ($Jobs -gt 1 -and $PSVersionTable.PSVersion.Major -ge 7) {
        Write-Host "--- Bas Tests (parallel, jobs=$Jobs) ---" -ForegroundColor Yellow
        Invoke-BasSetParallel -Items $basQueue -Jobs $Jobs
    } else {
        if ($Jobs -gt 1) {
            Write-Host "[WARN] -Jobs>1 需要 PowerShell 7+, 当前 $($PSVersionTable.PSVersion) 回退串行" -ForegroundColor Yellow
        }
        Invoke-BasSetSerial -Items $basQueue
    }
    $basSw.Stop()
    Write-Host "  (bas tests took $([Math]::Round($basSw.Elapsed.TotalSeconds))s)"

    # 账 #417: URL 图片加载链 —— 本地 loopback 真跑 (必须 PASS), 外网带 asset/network 门控。
    # 读数钉到每一站: 对象 / readyState / Status / responseBody VarType / Byte() 边界 / 首 4 字节。
    Write-Host "--- URL Picture Chain (账 #417) ---" -ForegroundColor Yellow
    Test-UrlPicture "urlpic_local" "http://127.0.0.1:8765/probe.png" @(
        "S1 create obj=1 err=0",
        "S4 readyState=4",
        "S5 status=200 err=0",
        "S6a responseBody VarType=8209 e0=137 e1=80",
        "S6b assign err=0 lb=0 ub=634",
        "S7 b0=137 b1=80 b2=78 b3=71",
        "S8 DONE"
    ) -LocalServer
    Test-UrlPicture "urlpic_net" "https://randomuser.me/api/portraits/women/3.jpg" @(
        "S1 create obj=1 err=0",
        "S4 readyState=4",
        "S5 status=200 err=0",
        "S6a responseBody VarType=8209 e0=255 e1=216",
        "S6b assign err=0 lb=0",
        "S7 b0=255 b1=216 b2=255 b3=224",
        "S8 DONE"
    )
}

# --- VBP 工程测试 (串行; GUI 窗口效果无法通过自动校验并行确认) ---
# === ai/022 B13a: ActiveX DLL 工程测试 (产物 + 生成的 COM 服务器入口) ==============
# A DLL has no stdout, so the observable surface is: (1) the project links into a .dll
# at all, (2) the def file exports the COM entry points, (3) the generated COM server
# table (dll_entry.c) carries the identity the project declared. The compiler writes
# those C files to a temp dir and deletes it unless --keep-for-debug is passed, and
# prints "intermediates kept at: <dir>" on stderr -- that line is the only handle.
function Test-VbpDll {
    param(
        [string]$Name,
        [string]$VbpFile,
        [string[]]$Needles = @(),      # asserted against dll_entry.c + activex_dll.def
        [string[]]$Absent = @(),
        [string[]]$LogNeedles = @(),   # asserted against the compiler's own output
        [string]$Arch = ""
    )
    # vbp 分片: 本片不跑这例 —— 闸门必须在任何副作用之前 (建目录/起进程)。
    if (-not (Enter-VbpShard)) { return }
    $script:total++
    Write-Host -NoNewline "  [VBP-DLL] $Name ... "

    if ($Arch) {
        $out = & $C3 $VbpFile --arch $Arch --output-dir $OutDir --keep-for-debug @IncArg 2>&1
    } else {
        $out = & $C3 $VbpFile --output-dir $OutDir --keep-for-debug @IncArg 2>&1
    }
    $exitCode = $LASTEXITCODE
    $logText = (($out | Out-String) -replace '\s+', ' ')

    if ($exitCode -ne 0) {
        $script:fail++
        Write-Host "FAIL (compile)" -ForegroundColor Red
        if ($Verbose) { Write-Host $logText }
        return
    }

    # 账 #166: DLL 那侧同理 —— 驱动命名用的还是 ExeName32，这里以前只认文件名。
    $baseName = Resolve-VbpExeBase -VbpFile $VbpFile
    $dllPath = Join-Path $OutDir "$baseName.dll"
    if (-not (Test-Path $dllPath)) {
        $script:fail++
        Write-Host "FAIL (no dll)" -ForegroundColor Red
        return
    }

    $genDir = $null
    foreach ($line in $out) {
        $t = "$line"
        $at = $t.IndexOf("intermediates kept at: ")
        if ($at -ge 0) { $genDir = $t.Substring($at + 23).Trim(); break }
    }
    if (-not $genDir -or -not (Test-Path $genDir)) {
        $script:fail++
        Write-Host "FAIL (no intermediates)" -ForegroundColor Red
        return
    }
    $gen = ""
    foreach ($f in @("dll_entry.c", "activex_dll.def")) {
        $p = Join-Path $genDir $f
        if (Test-Path $p) { $gen += ((Get-Content $p -Raw) -replace '\s+', ' ') }
    }
    if ($gen.Length -lt 40) {
        $script:fail++
        Write-Host "FAIL (no generated entry)" -ForegroundColor Red
        return
    }

    $detail = @()
    foreach ($n in $Needles)     { if (-not $gen.Contains($n))     { $detail += "missing: $n" } }
    foreach ($a in $Absent)      { if ($gen.Contains($a))          { $detail += "unexpected: $a" } }
    foreach ($n in $LogNeedles)  { if (-not $logText.Contains($n)) { $detail += "log missing: $n" } }
    if ($detail.Count -gt 0) {
        $script:fail++
        Write-Host "FAIL (assert)" -ForegroundColor Red
        foreach ($d in $detail) { Write-Host "    $d" -ForegroundColor DarkGray }
        return
    }
    $script:pass++
    Write-Host "PASS" -ForegroundColor Green
}

# M2: GUI 表的独立入口 (-Category gui)。CI 仍按 vbp 分片覆盖 (那段会调用同一个
# Invoke-GuiVbpTable)，这里只是给本地一个"只跑 GUI 表"的快捷方式, 不另起测试体系。
if ($Category -eq "gui") {
    Write-Host "--- GUI VBP Tests (M2) ---" -ForegroundColor Yellow
    Invoke-GuiVbpTable
}

# GUISample 的本机验收夹具 (-Category guisample): 真编 + 真跑。
# **不进 CI 判据** —— CI 那格 (vbp#7) 只做"编得过", 缺 Codejock 资产时 SKIP (见 Test-VbpBuild
# -RequiresCodejock); 本机有 OCX/注册, 才跑这条把"能起窗、控件建得出来、关得掉、退出码 0"验完。
# 断言沿用 GUI 表的三条: 窗口确认起来过 (20ms 采样, 连续 3 次可见) / 检查点齐全 / 退出码 0。
# 检查点 = 窗口标题 "Visual Studio Sample" + 子窗口数 >= 10 (Codejock 控件树真建出来了);
# RequiresFiles 同时钉 6 个 OCX 在工程目录, 缺一个就 SKIP 并写明文件名 (不冒充 PASS)。
# Arch=x86 是必须的: 这批 Codejock 是 32 位 OCX, 64 位宿主加载不了。
if ($Category -eq "guisample") {
    Write-Host "--- GUISample 本机验收 (真编 + 真跑) ---" -ForegroundColor Yellow
    Test-GuiVbpCase @{
        Name = "guisample"
        Vbp = "$Tests\guisample\GUISample.vbp"
        Arch = "x86"
        Mode = "close"
        WindowTitle = "Visual Studio Sample"
        HoldWindowMs = 2000
        MinChildWindows = 10
        DataFiles = @("SampleFrm.txt", "StartPageSample.xaml", "GUISample.exe.manifest")
        # 图标判据 (改前读数: 图标列 20x380 内黑像素 11 = 4.45%; 改后 0)
        # 编辑器右/底缘判据 (改前: 右 2px/底 2px 纯黑黑线 + 两枚滚动条被编辑器整块盖住;
        # 改后: 文档窗 1403x814@259,154 = VB6 vs2015 逐像素同, 滚动条 21px 在 Z 序顶层, 黑像素 0)
        PixelAssert = @("guisample\tree_icons_px.ps1", "guisample\editor_scroll_px.ps1")
        RequiresFiles = @(
            "Codejock.CommandBars.v20.3.ocx"
            "Codejock.DockingPane.v20.3.ocx"
            "Codejock.PropertyGrid.v20.3.ocx"
            "Codejock.Controls.v20.3.ocx"
            "Codejock.TaskPanel.v20.3.ocx"
            "Codejock.SyntaxEdit.v20.3.ocx"
        )
    }
}

if ($Category -in @("all", "run", "vbp")) {
    # --- VBP 工程测试 (P5) --- (串行)
    Write-Host "--- VBP Project Tests (P5) ---" -ForegroundColor Yellow
    $vbpSw = [Diagnostics.Stopwatch]::StartNew()

    Test-Vbp "test_class" "$Tests\test_class.vbp" @("3", "0")
    # 账 #612 (第350刀): 类实例的一维动态数组成员从类外 ReDim / ReDim Preserve / Erase ——
    #   改前目标左值被 cIdent 折成从没声明的 o_Digits / n_Digits / mo_Digits / o_Tags
    #   (修复前那台 12×C2065、无 exe; 反面针在场数 9/2/2/2 → 0/0/0/0), 改后问同一位主人
    #   classFieldReadExpr, 档位与秩问 resolveMemberArrayDecl (与分配侧/访问侧同一枚出口)。
    #   读数取自真跑工件 .local/k613/b612fix_run.log; 两枚对照组 (模块级数组 / UDT 成员数组)
    #   钉「没改过头」, 两枚 VarType 同值 8195 = 类成员与模块级同档。
    $b612Needles = @("612-redim=[400]", "612-preserve=[400]", "612-preserve-new=[600]",
                     "612-erase-reuse=[77]", "612-tags=[T612]", "612-formal=[50]",
                     "612-sum=[50]", "612-module=[33]", "612-vartype=[8195]",
                     "612-with=[55]", "612-ctl-mod=[77]", "612-ctl-vartype=[8195]",
                     "612-ctl-udt=[88]", "612-DONE")
    Test-Vbp 'b612_redim_clsmem' "$Tests\b612_redim_clsmem\B612.vbp" $b612Needles
    Test-Vbp 'b612_redim_clsmem_x86' "$Tests\b612_redim_clsmem\B612.vbp" $b612Needles -Arch "x86"
    # 账 #613 (第351刀): With 块里 `ReDim .Member` 的元素档 —— 修前回落 variant:
    #   ① 元素档错 ⇒ 分配 24 字节一步、访问按声明档走 (元素是 UDT 那一族 ⇒ **越界写**)
    #   ② 整数组读进 Variant 的 VarType 答 8204 (vbArray|vbVariant) 而不是 8195 (vbArray|vbLong)
    # 修法 = 点号链 (With 成员 / 类实例 owner / UDT owner) 收成一枚出口 resolveDottedMemberDecl,
    #   它问 resolveMemberArrayDecl (成员表的唯一主人) ⇒ 分配侧与访问侧从此同档 (§B190 的口径)。
    # 负控 = git archive HEAD 冷编那台对**同一份夹具**重发 ⇒ with-cls-vt 答 8204 (与期望 8195 不符)。
    # 三枚对照组钉「没改过头」: 模块级数组 / 第350刀那一档的类外 ReDim / UDT owner 的 With 成员。
    $b613Needles = @("613-ctl-mod=[8195]", "613-with-cls=[7]", "613-with-cls-vt=[8195]",
                     "613-with-udt=[5]",
                     "613-udtelem=[111,222,333,444,555,666,777,888]",
                     "613-plain-cls-vt=[8195]", "613-DONE")
    Test-Vbp 'b613_with_redim' "$Tests\b613_with_redim\B613.vbp" $b613Needles
    Test-Vbp 'b613_with_redim_x86' "$Tests\b613_with_redim\B613.vbp" $b613Needles -Arch "x86"
    Test-EmitcShape 'b613_with_redim_flavour' @("$Tests\b613_with_redim\B613.vbp") @(
        '_vb6_with_0->L = vb6_SafeArrayReDim1D(vb6_sa_long, 1, 3);',
        '_vb6_with_1->Items = vb6_SafeArrayReDim1D(vb6_sa_long, 1, 2);',
        '_vb6_with_2->Big = vb6_SafeArrayReDim1D_Udt((int32_t)sizeof(vb6_type_TBig), 1, 2);',
        'o->L  /* class var .L field */ = vb6_SafeArrayReDim1D(vb6_sa_long, 1, 4);'
    )
    Test-EmitcAbsent 'b613_with_redim_no_variant_flavour' @("$Tests\b613_with_redim\B613.vbp") @(
        '_vb6_with_0->L = vb6_SafeArrayReDim1D(vb6_sa_variant, 1, 3);',
        '_vb6_with_1->Items = vb6_SafeArrayReDim1D(vb6_sa_variant, 1, 2);',
        '_vb6_with_2->Big = vb6_SafeArrayReDim1D(vb6_sa_variant, 1, 2);'
    # 账 #614 (第352刀): 台账 §B190 剩下的两格 ——
    #   ① 多维**类成员**的元素访问 `o.M2(1, 2)`: 修前那一臂只接一维 ⇒ 落底层通用路,
    #      发成 `o->M2(1, 2)` = **调用 vb6_SafeArray1D* 这个指针** ⇒ cl C2064, 整台 exe 编不出来
    #      (UDT owner 那一臂早走 udtDynMemberIndex ⇒ VB6_SA_ND_AT2, 是对照组)。
    #   ② UDT 成员的**整数组读** `w = h.Items` 的装箱档: 修前落进 inferExprType 那张表, 它答的是
    #      **元素**档 (Long) ⇒ 发 `vb6_VariantLong(h.Items)` = 指针截进 int32 ⇒ cl C2444/C2440、无 exe。
    # 负控 = git archive HEAD 冷编那台对**同一份夹具**重发 ⇒ 2 × C2064 + 1 × C2440、无 exe。
    # 三枚对照组钉「没改过头」: UDT owner 的多维 / 类实例的整数组读 / 模块级数组。
    $b614Needles = @("614-cls-nd=[42]", "614-udt-nd=[43]", "614-udt-arr-vt=[8195]",
                     "614-cls-arr-vt=[8195]", "614-cls-1d=[45]", "614-ctl-mod=[8195]",
                     "614-DONE")
    Test-Vbp 'b614_nd_member' "$Tests\b614_nd_member\B614.vbp" $b614Needles
    Test-Vbp 'b614_nd_member_x86' "$Tests\b614_nd_member\B614.vbp" $b614Needles -Arch "x86"
    Test-EmitcShape 'b614_nd_member_shapes' @("$Tests\b614_nd_member\B614.vbp") @(
        'VB6_SA_ND_AT2(int32_t, (vb6_SafeArrayND*)o->M2  /* class var .M2 field */, 1, 2) = 42;',
        'w = vb6_VariantFromValue(h.Items);'
    )
    Test-EmitcAbsent 'b614_nd_member_no_broken_shapes' @("$Tests\b614_nd_member\B614.vbp") @(
        'o->M2  /* class var .M2 field */(1, 2) = 42;',
        'w = vb6_VariantLong(h.Items);'
    )
    )
    Test-EmitcShape 'b612_redim_clsmem_lvalue' @("$Tests\b612_redim_clsmem\B612.vbp") @(
        'o->Digits  /* class var .Digits field */ = vb6_SafeArrayReDim1D(vb6_sa_long, 1, 4);',
        'vb6_SafeArrayReDimPreserve1D_T(vb6_sa_long, o->Digits  /* class var .Digits field */, 1, 6);',
        'vb6_EraseArrayVar(&o->Digits  /* class var .Digits field */);',
        'n->Digits  /* class var .Digits field */ = vb6_SafeArrayReDim1D(vb6_sa_long, 1, k);',
        'mo->Digits  /* class var .Digits field */ = vb6_SafeArrayReDim1D(vb6_sa_long, 1, 3);',
        'o->Tags  /* class var .Tags field */ = vb6_SafeArrayReDim1D(vb6_sa_bstr, 1, 2);'
    )
    Test-EmitcAbsent 'b612_redim_clsmem_no_folded_name' @("$Tests\b612_redim_clsmem\B612.vbp") @(
        'o_Digits',
        'n_Digits',
        'mo_Digits',
        'o_Tags'
    )

    # ai/032 §6.9 收口: 四档类型 (ULong/UInteger/ULongLong/SByte) 的**类模块字段**位 ——
    # 字段不在 knownNarrowIntVars_, CStr/装箱/混算/整除四条路靠"权威装箱 + 读取侧全表"。
    Test-Vbp "test_uintfields" "$Tests\test_uintfields.vbp" @("UF-u=4294967295", "UF-ui=65535",
        "UF-u3=78187493530", "UF-sb=-128", "UF-u-add=4294967296", "UF-u-idiv=2147483647",
        "UF-u3-idiv=39093746765", "UF-u-box=4294967295", "UF-u-box-tn=ULong",
        "UF-u3-box=78187493530", "UF-ui-box=65535",
        # ai/032 §6.9: 后三格钉的是**类型身份**(SByte / UInteger 的 TypeName)。
        # 改前这两档没有自己的出口, 被 _Generic 的 `char:` / `wchar_t:` 档装成 VT_I4 ⇒
        # 值对(65535 / -128)而 TypeName 答 "Long"。补上真出口后答各自的类型名。
        "UF-ui-box-tn=UInteger", "UF-sb-box=-128", "UF-sb-box-tn=SByte", "UF-DONE")

    # Cross-module overload resolution (O3): modA exports Sub/Function overload
    # groups; modB Main calls them. Deferred re-resolution must pick variants.
    Test-Vbp "ovl_xmod" "$Tests\ovl_xmod\test_ovl_xmod.vbp" @("XM1=105", "XM2=203", "XM3=SUB7", "XM3=STRhi", "XMOD-DONE")

    # Cross-module generics (G3): generic UDT + Function/Sub exported from mod A,
    # consumed in mod B via explicit instantiation and bare-call inference.
    Test-Vbp "gen_xmod" "$Tests\gen_xmod\gen_xmod.vbp" @("XM1=35", "XM2=ab", "XM3=12", "XM4=hi", "XM5=7", "XM6=99", "XLEN=2", "XM7=34", "XMOD-DONE")
    # Generic classes (G4): .cls `Class Name(Of T)` header template + whole-module
    # specialization clone (two specializations coexist; self-referential LNode).
    Test-Vbp "gen_cls" "$Tests\gen_cls\gen_cls.vbp" @("GC1=42", "GC2=box:42", "GC3=hey", "GC4=box:hey", "GC5=33", "GC6=y", "GCLS-DONE")

    # Fix 194: 控件属性的字符串写入值必须转 BSTR (控件数组元素具名属性曾生成
    # `vb6_SetControlText(hwnd, (BSTR)ListCount)` 直接段错误), 且 List(j) 参与
    # 字符串相等比较要按 BSTR 处理 (RTL 声明是 void* → 曾判成 VariantObject, 比较恒假)。
    Test-Vbp "ctrlprop" "$Tests\ctrlprop\CtrlProp.vbp" @("CP1=2", "CP2=2", "CP3=1", "CP4=2", "CP5=2", "CP6=1", "CP7=2", "CP8=0", "CP9=0", "CP10=1", "CP11=0", "CTRLPROP-DONE",
        "CP12=ltt/String", "CP13=xtt/String", "CP14=yes", "CP15=/end",
        "CP16=dtagL/ltt", "CP17=dtxt/xtt", "CP18=/2")
    # ai/029 C29-1a: 接上 Shape / Line 的"创建那一刀" —— 改之前 controlTypeToWin32Class 对
    # 这两个类型返回 nullptr, 控件被当"不可见控件"跳过, 句柄永远是 NULL, 屏幕上什么都没有 (029 §二-2)。
    # 21 条读数: 设计期几何落位 (CS1-CS4)、设计期整数属性落位 (CS5-CS7)、运行期读写回路 (CS8-CS10)、Line 改端点连窗口一起搬 (CS11-CS14)、手册那条"笔宽不是 1 就强制实线"的规则 (CS15-CS16)、容器 (Frame) 内的那条创建路 (CS17-CS19)、控件数组按槽位走 (CS20-CS21)。
    # 窗体自己 Unload Me 退出 => 走 Test-Vbp 拿 stdout 针,
    # 不需要 Test-GuiVbp 那套"起窗不崩"的弱判据。负控: 喂 BASE 二进制 14 条全翻红。
    $csNeedles = @("CTRLSHAPE-DONE") + (1..21 | ForEach-Object { "CS$_=Y" })
    Test-Vbp "ctrlshape" "$Tests\ctrlshape\CsApp.vbp" $csNeedles
    Test-Vbp "ctrlshape_x86" "$Tests\ctrlshape\CsApp.vbp" $csNeedles -Arch "x86"
    # ai/029 C29-1b: 文件系统三控件 (Drive/Dir/File ListBox) 接上"创建那一刀"。
    # 改之前这三类在 controlTypeToWin32Class 里缺格 => 句柄永远 NULL, RTL 那套 P20-37
    # 的填充 helper 从来没被喂过句柄; 而且这些 RTL 入口没有任何头声明, 生成代码按
    # "返回 int" 的隐式原型编译, 字符串句柄被截成 32 位 (真编译真跑才暴露的段错误)。
    # 14 条读数: 三控件都有窗口且填进去过 (CF1-CF3)、Dir 的 [名字] 约定 (CF4)、
    # 设计期 Path/Pattern 落位 (CF5-CF7)、改 Pattern 立刻重刷 (CF8-CF9)、
    # ListIndex/FileName 回路 (CF10-CF11)、目录->文件与盘->目录两条联动 (CF12-CF13)、
    # 与原生 ListBox 的读数口径一致 (CF14)。负控: 喂 BASE 二进制 CF1-CF10/12/13 翻红。
    # 账 #68: CF15/CF16 = 窗体模块里裸 Left(...) / Right(...) 走内置函数 (窗体的 Left 属性要写 Me.Left);
    # 修复前 Left 被属性抢走 (发成 vb6_GetControlLeft(hwnd) 再拼实参), 同一棵树上这两条当场红。
    $cfNeedles = @("CTRLFILES-DONE") + (1..16 | ForEach-Object { "CF$_=Y" })
    Test-Vbp "ctrlfiles" "$Tests\ctrlfiles\CfApp.vbp" $cfNeedles
    Test-Vbp "ctrlfiles_x86" "$Tests\ctrlfiles\CfApp.vbp" $cfNeedles -Arch "x86"
    # ai/029 C29-9 / 决策 D6：CommonDialog 换成原生 comdlg32，不再经 MSComDlg.OCX。
    # 为什么必须换（实测）：那个 OCX 只有 32 位，x64 里 CoCreateInstance 直接失败，于是改之前
    # 这枚控件是静默空转的 —— 探针六条属性读数全空、六个 Show* 一个都不出现，而程序照旧打完
    # 尾针、退出码 0。10 条读数：设计期四行落位（DL1-DL4）/ Filter 竖线原样读回（DL5）/
    # 另一枚不被继承（DL6-DL7）/ 运行期读写回路（DL8）/ 两枚不串（DL9）/ 六个 Show* 的发码形状（DL10）。
    # DL10 用恒假守卫把调用留在源码里：真弹框的判据要一套"起窗 + 自关"的探针（下一小批 C29-9b），
    # 否则用例会在没人点"取消"的地方把门卡死。负控：喂 BASE 二进制直接编不过
    # （C2065: vb6_hwnd_dl2 未声明 —— 那条路上压根没有属性宿主）。
    $dlNeedles = @("CTRLDLG-DONE") + (1..10 | ForEach-Object { "DL$_=Y" })
    Test-Vbp "ctrldlg" "$Tests\ctrldlg\DlApp.vbp" $dlNeedles
    Test-Vbp "ctrldlg_x86" "$Tests\ctrldlg\DlApp.vbp" $dlNeedles -Arch "x86"
    # 发码两面都要钉：原生入口在场，OCX 那一族形状不许还在场（D6：摘一类少一类）。
    Test-EmitcShape "dl_emitc_shape" @("$Tests\ctrldlg\DlApp.vbp") @(
        'vb6_RegisterCommDialogClass((void*)hInstance);',
        '"VB6_COMMONDIALOG", "",',
        'vb6_CdShowOpen((void*)vb6_hwnd_dl1);',
        'vb6_CdShowFont((void*)vb6_hwnd_dl1);',
        'vb6_CdSetFlags((void*)vb6_hwnd_dl1, 528);'
    )
    # 反面断言走新助手 Test-EmitcAbsent：只断原生入口在不够 —— 两条路并存时读数目视全绿、
    # 发码却还在 CoCreateInstance，正是本批要拆掉的东西。
    Test-EmitcAbsent "dl_emitc_no_ocx" @("$Tests\ctrldlg\DlApp.vbp") @(
        'vb6_com_dl1',
        'CLSIDFromProgID',
        'CoCreateInstance'
    )
    # 通知接线这一刀没法在无头环境里真点一下, 所以断的是发码形状: 三条 WM_COMMAND 派发
    # (含 Dir 下钻的前置判定) + 设计期 Path/Pattern 落到初值。少了任何一条, 控件就是
    # "能显示、不联动" —— 而 CF12/CF13 是手工调 Sub 证明的, 不看这里就没人盯接线。
    # ai/029 C29-T + Fix <c3-menu3d-click>: VB.Timer 的运行期**机制**判据 (夹具 tests/c29timer)。
    # 节拍口径 2026-10-08 改过: 走 Win32 SetTimer, 也就是**系统计时 tick** 那一档 (本机与 CI 实测
    # ~15.6 ms; Interval 不足一个 tick 就往上取整, 另有一条 10 ms 钳位) —— 与 VB6 Timer 控件同形。
    # 中间一度走 winmm timeSetEvent 把精度提到 ms 级 (Interval=20 实得 ~50 拍/秒), 那条路自发出去
    # 的 WM_TIMER 是**真实待处理消息**、会长期占住线程队列, 把鼠标键盘饿死 (3DMenu 实测点一下就不
    # 动, 而 VB6 编的同一份代码正常), 所以现在只留作派发窗无效时的兜底 (门 #407 的那六条红就是这
    # 次换机制带来的读数变化, 不是产品回归)。
    # ⇒ 判据因此**不钉绝对拍号** (那等于在钉这台机器的 tick), 只钉机制: 开了要跑 (T1/T2)、改
    # Interval 两个方向都要重排 (T3/T4)、关掉要停 (T5)、每格自己的周期互不串 (T9/T10/T11/T12)、
    # 小 Interval 到地板为止 (T6: 下限证明地板确实在跳, 上限 <=150 证明没人绕过 10 ms 钳位 ——
    # winmm 那条路实测 199~200 拍/秒, 一超就红)。名义间隔取 100/200/500 ms 这一档, 所以系统 tick
    # 是 15.6 ms 还是被别的进程用 timeBeginPeriod 提到 1 ms, 读数都落在同一条带 (取整误差 <=7%)。
    # 负控 (换机制之前那一批的 BASE 读数): T2=0 开不起来 / T3=32 改了不生效 / T5=16 关掉还在烧 /
    # 账 #156 的 id 撞车 => T11=0、T12 翻 5 倍。
    $tmNeedles = @("TIMERPROG-DONE") + (1..12 | ForEach-Object { "T$_=Y" })
    Test-Vbp "tmtimer" "$Tests\c29timer\TmApp.vbp" $tmNeedles
    # Fix <vbeclipse> 2026-10-06: LoadRes* 实装回归 — .res 资源段加载
    # (字符串表/裸 DIB/组图标/PNG·WebP 字节签名/CUSTOM 数据/错误 326)。
    $resNeedles = @("STR=ResString-OK|Y", "BMP=Y/0", "ICO=Y/0", "PNG=Y/0", "WEBP=Y/0", "BIN=8/222", "MISS=326")
    Test-Vbp "resload" "$Tests\resload\ResLoad.vbp" $resNeedles
    # 账 #301 第二十六刀：非 Stretch 那一支的行为面。imgN 的盒子 96 x 64 px，装的是 alpha.png
    # (48 x 48，左半红)。不拉伸 ⇒ 红段必须停在图的天然宽 (~23)，而不是盒子边 (95)；
    # 红段之外还得透出 BackColor（蓝），white 计数必须为 0 —— 白底填充满盒是另一条支路，
    # 用它当证人的第一版探针读到的 95 就是填充而不是画出来的图（读法教训写进夹具注释）。
    $resAlphaNeedles = @("PICSET=True", "PAINTED=True", "NS01-NATURAL=True", "NS01-RAW red=")
    Test-Vbp "resalpha" "$Tests\resload\ResAlpha.vbp" $resAlphaNeedles
    Test-Vbp "tmtimer_x86" "$Tests\c29timer\TmApp.vbp" $tmNeedles -Arch "x86"
    # 账 #157: 窗体显示时把焦点交给**这枚窗体里 TabIndex 最小的那枚拿得到焦点的控件**（VB6 口径）。
    # 改之前的实测读数（029 的「s-0 第 2 条改口径」）：窗体确实是活动/前台窗、SetFocus 本身也能落地，
    # 缺的就是"显示时没人给焦点"那一步 —— 焦点停在**窗体自己**那一层。负控读数：M1=N、D1=N，
    # D2..D7 在 BASE 上也是 Y（那六条是防伪证的：把选择改成"第一枚创建的/最后的/Label/禁用的/藏起来的"
    # 都会让其中某枚翻红，而它们不证明本批那一刀）。夹具 ModalDlg 里 cmdA 的 TabIndex=4 却是赢家 ——
    # 前面压着 TabIndex 0(Label)/1(TabStop=False)/2(Enabled=False)/3(Visible=False) 四枚排除，
    # 而且 cmdA 是 .frm 里**最后声明**的那枚 ⇒ "照创建顺序挑"给出的是 cmdB，与正确答案不同。
    # 读数全走 LongPtr 形参（HexEq/NotEq 两个助手）：控件 `.hwnd` 的装箱那条路是坏的（账 #159），
    # 直接写 GetFocus() = ctl.hwnd 会恒假 —— 又一次判据自伤，绕开它才叫测到东西。
    # 账 #83(b) 的第一半（主泵走 IsDialogMessage）用同一个夹具的 MW* 那一相来断：
    # 每拍读一次焦点、再往它 post 一对 VK_TAB。判据**故意不问跳的顺序** —— `IsDialogMessage`
    # 按 z-order（≈创建顺序）走，不是 VB6 的 TabIndex 顺序（实测站点序列
    # txtMain → cmdY → cmdX → txtSecond → 回头），顺序那一刀另记账 #163。这里钉三件事：
    # 四枚可聚焦的**都走到**（MW-new=4）、**回头落在起点**（MW-repeat=txtMain）、
    # 回到起点前走过 3 枚新站（MW-hops=3）。改之前焦点压根不动 ⇒ MW-new=1。
    # 开关侧负控只剩一条还活着：`C3_OCX_NO_TABNAV=1` 退回 z-order ⇒ 红 `MW-seq`。
    # `C3_OCX_NO_DLGMSG=1` 对这一相**已无效**（2026-10-07 实测：设与不设，MW-new/MW-seq 一字不差）——
    # 账 #163 之后主泵里 `vb6_TabNavKey` 排在 `IsDialogMessageW` 之前，VK_TAB 已被自研导航器吃掉，
    # 那个开关只剩非 Tab 的几条对话框键。旧文案「MW-new 回到 1」是接管前的行为（账 #253 第二半清的就是这条）。
    $mdNeedles = @("MODAL-DONE", "M1-startup=Y", "M2-returned=Y", "D1-first=Y",
                    "D2-notB=Y", "D3-notLbl=Y", "D4-notOff=Y", "D5-notDis=Y",
                    "D6-notHidden=Y", "D7-ticks=Y",
"MW-new=4/repeat=txtMain/hops=3",
                    "MW-seq=txtMain,txtSecond,cmdX,cmdY,")
    Test-Vbp "modal" "$Tests\modal\ModalApp.vbp" $mdNeedles
    Test-Vbp "modal_x86" "$Tests\modal\ModalApp.vbp" $mdNeedles -Arch "x86"
    Test-EmitcShape "md_emitc_focus" @("$Tests\modal\ModalApp.vbp") @(
        'vb6_Form_SetInitialFocus((void*)hwnd, (void*)vb6_hwnd_cmdA);',    # 模态窗体：四枚排除之后那枚
        'vb6_Form_SetInitialFocus((void*)hwnd, (void*)vb6_hwnd_txtMain);'  # 启动窗体：跳过 TabIndex=0 的 Label
    )
    Test-EmitcAbsent "md_emitc_skip" @("$Tests\modal\ModalApp.vbp") @(
        'vb6_Form_SetInitialFocus((void*)hwnd, (void*)vb6_hwnd_lblHead',   # Label 拿不到焦点
        'vb6_Form_SetInitialFocus((void*)hwnd, (void*)vb6_hwnd_cmdOff',    # 显式 TabStop=False
        'vb6_Form_SetInitialFocus((void*)hwnd, (void*)vb6_hwnd_cmdDis',    # 设计期禁用
        'vb6_Form_SetInitialFocus((void*)hwnd, (void*)vb6_hwnd_txtHidden', # 设计期藏起来
        'vb6_Form_SetInitialFocus((void*)hwnd, (void*)vb6_hwnd_cmdB',      # 它是第一个声明的，不是 tab 序里的目标
        'vb6_Form_SetInitialFocus((void*)hwnd, (void*)vb6_hwnd_lblMain',   # 启动窗体那枚 Label 同理
        'vb6_Form_SetInitialFocus((void*)hwnd, (void*)vb6_hwnd_t2',        # Timer 不配当焦点目标
        'vb6_Form_SetInitialFocus((void*)hwnd, (void*)vb6_hwnd_tMain'
    )
    # 账 #83(b2) + 账 #165: 容器的扩展样式位 `WS_EX_CONTROLPARENT`(**65536**) 两条创建路都接上 ——
    # 正面四条 = 顶层 Frame（两处）/ 顶层 PictureBox / **容器里的容器**（Frame2 在 Frame1 里，走的
    # 正是第二条创建路）/ 容器里的 PictureBox。反面四条 = 容器里的按钮、顶层按钮、以及账 #164 那两枚
    # 「又立回 WS_TABSTOP 的 PictureBox」——都不许挂这一位（它只属于容器）。
    # ⚠ 这一位**以前抄错了数**：`controlContainerExStyleBit` 里手写的是 0x00040000，那是
    #   `WS_EX_APPWINDOW`；CONTROLPARENT 在 SDK 头（winuser.h:2855）里是 0x00010000=65536。
    #   抄错的那两轮里，运行期读数 `EX-fr / EX-f2 / EX-pic` 打印的是**发码想发的数落到窗口上了**，
    #   证不了「那是对话框管理器认的那一位」⇒ 样式绿、行为坏，没人看出根因 = **账 #165 的根因**。
    #   现在两头都通：`in2 / deep / inpic` 三条**已从缺陷读数翻成判据**（容器里的兄弟真被走到了）。
    # ⚠ 另一课（为什么这三条以前恒 N）：相 2 原来只给 9 拍，而这一圈要 7 站 ⇒ 走不完就被裁掉，
    #   「走不到」其实是「没走到」。现在相 2 的出口改成「七站齐了就收」，拍号只当保险丝（40 拍）。
    # 账 #163 落地之后这一格开始**钉次序**：`TW-order` 钉的是首次访问的次序（不是逐拍读数，
    #   所以某一拍没动不会假红 —— 与「条数是时序不是不变量」那一族分开）。导航器口径下的六站 =
    #   父窗内 `TabIndex` 深度优先：cmdTop1(1) → Frame1(2){cmdIn1(0) cmdIn2(1) Frame2(2){cmdShy 禁用、
    #   cmdDeep(1)、picDeep 不进站}} → optFrame(4){两枚 TabStop=0 ⇒ 一站都不出} → cmdTop2(5) →
    #   Pic1(6){cmdInPic(0)}。起点是夹具自己 SetFocus 到 cmdIn1 ⇒ 读到的圈 =
    #   `cmdIn1,cmdIn2,cmdDeep,cmdTop2,cmdInPic,cmdTop1`。
    # `TW-orenter=N` 钉的是「`TabStop = 0` 的单选组不再占站」—— 那一站本是 OS 把 `WS_TABSTOP`
    #   自己挪到勾选那枚上造成的（探针 `.build/cp2` 八份读数），导航器改读创建时存的 `VB6_TabStop`。
    #   两条负控各红各的针（本地实测）：`C3_OCX_NO_TABNAV=1` ⇒ `TW-order` 退回
    #   `cmdIn1,cmdTop2,optA,cmdTop1,cmdInPic,cmdDeep,cmdIn2` 且 `TW-orenter=Y`；`C3_OCX_NO_DLGMSG=1`
    #   把泵里那一句关掉 ⇒ 一跳都不走。
    # 账 #168 的方向键那一半也在这条夹具上：`AK-pre / down / wrap / up` 四证人 = 同容器同型单选钮
    #   按 `TabIndex` 走（optA→optB）、到尾回绕（optB 再 VK_DOWN 回 optA）、VK_UP 反向回绕；
    #   `optA=N/optB=Y` 钉的是勾选真的交接过去了（走 `BM_CLICK`，组里别人被自动取消）。
    #   `clicks=` 从账 #171 起**钉数值 3**（三步方向键 = 三声，先前实测是 6）：那多出来的三条是
    #   **焦点进入组内另一枚时单选钮自己替父窗发的那条 `BN_CLICKED`**（六轮量到底：两条 SetFocus 路
    #   同形、关掉 `IsDialogMessage` 一字不变、这两枚单选钮一次子类化都没挂 ⇒ 不是 #161 那一族的
    #   「子类重发」，是 OS 按焦点移动发的通知）。口径 = 「来这条通知时它自己勾上了没有」，
    #   落在 RTL 唯一一处 `vb6_RadioClickCounts`，发码侧只对 OptionButton 的 arm 加这一道筛。
    #   负控两头都在：**BASE 编译器**读出 `clicks=6` 且 `BF-noclick=False`（`btnfocus` 的 optA 计数），
    #   自家改动若把筛选过头（真点击也不发了）则 `clicks=0` —— 两个方向都会当场红，不是单侧的绿灯。
    # ⚠ 夹具自己的坑，先写在这条路上别踩第二次：`TabWalkApp.vbp` 的 `ExeName32` **必须等于 vbp 文件名**，
    #   否则 `Test-Vbp` 按 vbp 名去找 exe ⇒ 本地怎么都过（我手动跑的是 TabWalk.exe）、CI 两条架构一起
    #   `FAIL (no exe)`（门 #218 就是这么红的）。要么改名一致，要么显式传 `-ExeName`。
    $twNeedles = @("TABWALK-DONE", "TW-walked=Y", "TW-top=Y", "TW-shy=Y",
                    "TW-in1=Y/in2=Y", "TW-deep=Y/inpic=Y", "TW-picstop=Y",
                    "TW-orenter=N",
                    "TW-order=cmdIn1,cmdIn2,cmdDeep,cmdTop2,cmdInPic,cmdTop1,",
                    "AK-pre=optA/down=optB/wrap=optA/up=optB/optA=N/optB=Y/clicks=3",
                    "TW-SETTLE late=0")
    Test-Vbp "tabwalk" "$Tests\tabwalk\TabWalkApp.vbp" $twNeedles
    Test-Vbp "tabwalk_x86" "$Tests\tabwalk\TabWalkApp.vbp" $twNeedles -Arch "x86"
    # 账 #278 §B112: 夹具以前只声明了 WM_KEYDOWN / WM_KEYUP / VK_TAB / VK_DOWN，`AK-*` 那一路用的
    #   VK_UP 没声明。发码把裸名交出去，<windows.h> 里同名宏（winuser.h: VK_UP 0x26）**恰好**接着了
    #   —— 值一样所以两条架构真跑都绿，而 VB6 会直接拒源（Option Explicit + 未声明标识符）。
    #   补 `Private Const VK_UP As Long = &H26` 之后两头钉：折成的字面量必须在、裸名不许回来。
    Test-EmitcShape "tw_emitc_vkup_folded" @("$Tests\tabwalk\TabWalkApp.vbp") @(', 38, 40));')
    Test-EmitcAbsent "tw_emitc_vkup_bare" @("$Tests\tabwalk\TabWalkApp.vbp") @(', VK_UP, 40)')
    Test-EmitcShape "tw_emitc_cparent" @("$Tests\tabwalk\TabWalkApp.vbp") @(
        '1409286151L, 65536L,',           # 顶层 Frame（Frame1 与 optFrame 两处）
        '1417675534L, 65536L,',           # 顶层 PictureBox（#164 不含 WS_TABSTOP；FIX-010 补 SS_NOTIFY）
        '1350566670L, 65536L,',           # 容器里的 PictureBox（picDeep）—— 第二条创建路同口径
        '1342177287L, 65536L,'            # 容器里的容器 —— 第二条创建路也给了这一位
    )
    Test-EmitcAbsent "tw_emitc_notplain" @("$Tests\tabwalk\TabWalkApp.vbp") @(
        '1342259200L, 65536L,',           # 容器里的普通按钮不该挂这一位
        '1409368064L, 65536L,',           # 顶层按钮同样不该挂
        '1417741070L, 65536L,',           # 账 #164: 顶层 PictureBox 又立回 WS_TABSTOP（FIX-010 口径）
        '1350632206L, 65536L,'            # 容器里那枚又立回来（第二条创建路）
    )
    # 账 #166: 这条用例**本身就是那条红的固化** —— 工程文件叫 `NameProbe.vbp`，而产物叫
    # `RenamedProbe.exe`（`.vbp` 里 `ExeName32="RenamedProbe.exe"`，故意与文件名不同、还带后缀）。
    # 改之前 `Test-Vbp` 按文件名去找 `NameProbe.exe` ⇒ `FAIL (no exe)`；改之后走单一权威
    # `Resolve-VbpExeBase`（读 .vbp 现值，缺键才回落文件名）⇒ 正常。
    # ⇒ **这是一条能红的针**：把 resolver 摘掉/改回文件名口径，它立刻红回去，不用等门。
    Test-Vbp "exename" "$Tests\exename\NameProbe.vbp" @("EXENAME-DONE", "NP-ok=Y")
    # 账 #160 = C29-TI: 设计期 `TabIndex` 下发到窗口。RTL 那一对 (`vb6_GetTabIndex`/`vb6_SetTabIndex`，
    # 存窗口属性 `VB6_TabIndex`，没存过时 getter 答 0) 早就在，缺的只有"创建时没人发"这一刀
    # ⇒ 改之前 `.frm` 写着 `TabIndex = 5`、运行期读回 0。四档判据各管一件事：
    #   TI-explicit = 写了的照发（5/2/1，故意与声明顺序相反 ⇒ "照创建顺序编号"会全读成别的数）
    #   TI-in       = **每个父窗自己从 0 编号**（框架里那两枚读 0/9，不占窗体那一串的号）
    #   TI-fallback = 没写的用同一父窗内的声明序号兜底（picBox=3、lblIn=1、cmdSix=5）——
    #                 兜成 0 会让好几枚同时声称自己是 0，所以这一档必须钉在"能分辨"的位置上
    #   TI-runtime  = 运行期赋值照样生效（setter 那条路没被发码期那一句盖死）
    # 发码面：正面三条（顶层显式值 / 顶层兜底值 / **第二条创建路**容器里那枚），
    # 反面两条（Timer 那类无窗口的不发；窗体自己那枚 `hwnd` 也不该被发）。
    $tiNeedles = @("TABINDEX-DONE", "TI-explicit=5/2/1", "TI-in=0/9",
                    "TI-fallback=3/1/5", "TI-runtime=40/Y")
    Test-Vbp "ctrltabindex" "$Tests\ctrltabindex\TiApp.vbp" $tiNeedles
    Test-Vbp "ctrltabindex_x86" "$Tests\ctrltabindex\TiApp.vbp" $tiNeedles -Arch "x86"
    Test-EmitcShape "ti_emitc_design" @("$Tests\ctrltabindex\TiApp.vbp") @(
        'vb6_SetTabIndex((void*)vb6_hwnd_cmdFive, 5);',   # 显式值（它其实是第 2 个声明的）
        'vb6_SetTabIndex((void*)vb6_hwnd_cmdSix, 5);',    # 没写 ⇒ 兜同一父窗内的声明序号
        'vb6_SetTabIndex((void*)vb6_hwnd_cmdIn9, 9);'      # 容器里那枚 —— 走的正是第二条创建路
    )
    Test-EmitcAbsent "ti_emitc_nowindow" @("$Tests\ctrltabindex\TiApp.vbp") @(
        'vb6_SetTabIndex((void*)vb6_hwnd_t1',             # Timer 没有窗口，号没地方存
        'vb6_SetTabIndex((void*)hwnd,'                     # 窗体自己那枚句柄不该被发号
    )
    # 账 #158 的 Combo 那一半：`_GotFocus` / `_LostFocus` 以前**永远不触发** —— 发码那两支撑的是
    # `code == 1024 / 2048`，而那是 CBEM_*（发给 ComboBoxEx 的消息号），不是 WM_COMMAND 的
    # notification code；真码是 `CBN_SETFOCUS=3` / `CBN_KILLFOCUS=4`。同一段里 EN_=256/512、
    # LBN_=4/5、BN_=6/7 三张表本来就是对的，只有 Combo 这一格抄错。
    # A/B 实测（同一份夹具，两份编译器）：BASE 是 `CF-cb1=0/0`、`CF-cb2=0/0/1`（**Validate 一直是活的**，
    # 它走另一条派发），NEW 是 `1/1` 与 `1/1/1`；两份里 `CF-lb` / `CF-tx` 都是 `1/1` ⇒ 邻座那两张表
    # 没被带坏。`CF-cross` 是串台检查：LBN_SETFOCUS 与 CBN_KILLFOCUS **同为 4**，全靠 `id ==` 过滤
    # 分开 —— 谁把那道过滤挪走，这一条当场红。
    $cbNeedles = @("COMBOFOCUS-DONE", "CF-cb1=1/1", "CF-cb2=1/1/1", "CF-lb=1/1",
                    "CF-tx=1/1", "CF-each=Y", "CF-cross=Y")
    Test-Vbp "combofocus" "$Tests\combofocus\CbApp.vbp" $cbNeedles
    Test-Vbp "combofocus_x86" "$Tests\combofocus\CbApp.vbp" $cbNeedles -Arch "x86"
    # 259：最后一个窗体卸载时那条 WM_QUIT 全进程只有一份，谁抽走谁负责投回去。内层泵
    # （DoEvents / 模态 Show 的循环）把它抄走的后果是外层主循环再也等不到退出信号 ——
    # 门 #395 唯一红就是这一族在 CI 上的样子（combofocus_x86 七行判据全打完、进程 60s 不退、
    # CPU 62ms、窗口一个不剩）。夹具把「卸载发生在内层泵里」这个形状做成确定性的：t1 每拍 Sleep 80
    # 再 DoEvents，而**卸载归另一枚计时器 t2**（Interval=20 ⇒ 那 80ms 里 t2 一定已经到期，
    # DoEvents 起手就把它派发进来）。门 #405 唯一真红就是这一格：原来只用一枚 t1、让「卸载那一拍」
    # 在 t1 自己的泵里重进 —— 90fb8069 按 VB6 语义把 Timer 事件过程改成不可重入（同一枚的下一拍丢弃），
    # 于是读成 Q-ORDER=unload-outside。守卫是对的，过时的是夹具形状；换成第二枚计时器之后**洞里那条
    # 路一点没少走**（卸载仍在内层泵里、那条唯一的 WM_QUIT 仍被内层泵抽走），两台各三连跑稳定。
    # 判据两层：Q-ORDER 钉「形状真到了那一格」（少了它，一个从没进过洞的编译也照样绿），
    # 而**进程自己退**才是这一账的本体 —— run_tests.ps1 对 run timeout 直接判 FAIL，
    # 所以这一格不需要往夹具里加「等一等再断言」那种拍号（#213 那条教训）。
    $qNeedles = @("Q-DONE", "Q-ORDER=unload-inside-doevents")
    Test-Vbp "appqquit" "$Tests\appqquit\QApp.vbp" $qNeedles
    Test-Vbp "appqquit_x86" "$Tests\appqquit\QApp.vbp" $qNeedles -Arch "x86"

    Test-EmitcShape "cb_emitc_codes" @("$Tests\combofocus\CbApp.vbp") @(
        'if (id == 104 && code == 3) { extern void vb6_cb2_GotFocus();',              # CBN_SETFOCUS
        'if (id == 105 && code == 4) { extern void vb6_cb1_LostFocus();',             # CBN_KILLFOCUS
        'if (id == 104 && code == 4 && !GetPropW((HWND)lParam, L"VB6_ValidateCancel")) {'  # 带 Validate 的那一份发码
    )
    Test-EmitcAbsent "cb_emitc_wrongtable" @("$Tests\combofocus\CbApp.vbp") @(
        'code == 1024',     # CBEM_SETTBILLOS（或 RTB 的 EN_UPDATE）—— 本工程里没有这些控件
        'code == 2048'
    )

    # C29-BN-a: CommandButton / CheckBox / OptionButton `_GotFocus` / `_LostFocus` never fired
    # -- but the code table they use (BN_SETFOCUS=6 / BN_KILLFOCUS=7) was always right.  What was
    # missing is the creation-time style bit BS_NOTIFY: a BUTTON without it never reports focus
    # changes to its parent (bare-Win32 probe .build/bnnotify/bnnotify.c: two buttons differing
    # only in that bit).  BN_CLICKED does not need it, which is why button _Click always worked.
    # Same measurement found a second gap: the focus code table only walked top-level children
    # (IDs 100+), so controls inside a Frame/PictureBox (IDs 200+) got no arm at all -- now one
    # lambda serves both creation roads.  And because the same id now also carries code=6/7,
    # the _Click arm must filter on code == 0 -- BF-noclick pins exactly that.
    # A/B (same fixture, two compilers; x64 and x86 logs cmp byte-for-byte identical):
    #   BASE: BF-cmd=0/0 BF-chk=0/0 BF-opt=0/0 BF-tx=1/1 BF-in=0/0 BF-intx=0/0 BF-each=N
    #   NEW : all six counters 1/1, BF-both=Y (both roads read the same numbers), BF-noclick=Y,
    #         BF-each=Y
    $bfNeedles = @("BTNFOCUS-DONE", "BF-cmd=1/1", "BF-chk=1/1", "BF-opt=1/1", "BF-tx=1/1",
                    "BF-in=1/1", "BF-intx=1/1", "BF-both=Y", "BF-noclick=Y", "BF-each=Y")
    Test-Vbp "btnfocus" "$Tests\btnfocus\BfApp.vbp" $bfNeedles
    Test-Vbp "btnfocus_x86" "$Tests\btnfocus\BfApp.vbp" $bfNeedles -Arch "x86"
    # 账 #612: 枚举成员引用**模块级 Const** 时必须真求值。回落成声明序号时
    # 这里会是 ENUM=0/1/1, 连带 LVStyles 的 FullRowSelect(32) 被当成 GridLines(1)
    # → 勾 HighlightRow 后整行选中永不生效。
    $lvFrameNeedles = @("LVFRAME-DONE", "ENUM=32/8/40", "ENUM.X=32/8/40", "CB=0",
                        "AFTER_BMCLICK chk=1", "AFTER_PROG chk=1", "CMDIN", "CMDOUT")
    Test-Vbp "lvframecb" "$Tests\lvframecb\LvFrame.vbp" $lvFrameNeedles
    Test-Vbp "lvframecb_x86" "$Tests\lvframecb\LvFrame.vbp" $lvFrameNeedles -Arch "x86"
    Test-EmitcShape "bf_emitc_bothroads" @("$Tests\btnfocus\BfApp.vbp") @(
        'if (id == 106 && code == 6) { extern void vb6_cmdA_GotFocus();',
        'if (id == 200 && code == 6) { extern void vb6_cmdIn_GotFocus();',
        'if (id == 201 && code == 256) { extern void vb6_txtIn_GotFocus();',
        'if (id == 106 && code == 0) {',
        'vb6_CreateControl("BUTTON", "IN",1342259200L',
        '1409368064L, 0L,'
    )
    Test-EmitcAbsent "bf_emitc_oldshape" @("$Tests\btnfocus\BfApp.vbp") @(
        'if (id == 106) {',
        'vb6_CreateControl("BUTTON", "IN",1342242816L',
        '1409351680L, 0L,'
    )
    # ai/030 T30-A: 内容寻址 obj store —— 命中/解耦/不改产物三条一起断 (用例自带隔离 store)
    Test-ObjCache "objcache" "$Tests\hello.bas"
    # ai/030 §九 欠账①②: 默认化 --incremental 前的最后两件 —— store 淘汰 (压 1MB 上限) 与
    # 失效负控 (改公开面 ⇒ 自身+include 依赖者失效, RTL 不动, 复编回全命中)。
    Test-ObjCacheEvict "objcache_cap" "$Tests\hello.bas"
    Test-ObjCacheInvalidate "objcache_neg"
    Test-EmitcShape "cf_emitc_shape" @("$Tests\ctrlfiles\CfApp.vbp") @(
        'extern void vb6_drvList_Change(); vb6_drvList_Change();',
        'extern void vb6_dirList_Change(); vb6_dirList_Change();',
        'extern void vb6_fileList_Click(); vb6_fileList_Click();',
        'if (vb6_DirListBoxDescendSelected((void*)vb6_hwnd_dirList)) {',
        'vb6_DirListBoxSetPath((void*)vb6_hwnd_dirList, vb6_BSTR_FromStr(L"C:\\Windows\\System32"));',
        'vb6_FileListBoxSetPattern((void*)vb6_hwnd_fileList, vb6_BSTR_FromStr(L"*.dll"));',
        'vb6_Left(vb6_GetListItem((void*)vb6_hwnd_auxList, 0)'      # 账 #68: 裸 Left 是函数, 不是窗体属性
    )
    Test-EmitcAbsent "cf_emitc_no_stolen_left" @("$Tests\ctrlfiles\CfApp.vbp") @(
        'vb6_GetControlLeft(vb6_hwnd_CfForm, ',
        # C29-SL-d: fileList 的 Click 只有 WM_COMMAND/SELCHANGE 那一条来源。子类化那一路
        # 补上 Click 档之后必须把它排除掉（见 controlClickFromNativeNotify），否则一次点击
        # 双发；这条针钉的就是「那一路没有替它再挂一条」。
        'if (msg == WM_LBUTTONUP) { extern void vb6_fileList_Click();'
    )
    # ai/029 C29-8a: TreeView 的标量属性面换原生 SysTreeView32（D6：不碰 MSCOMCTL.OCX）。
    # 改之前的实测（029 §九 前置测量）：这枚控件**窗口本来就建得出来**（controlTypeToWin32Class
    # 早就有格，几何读数对），缺的是属性面 —— cgen 读写表里 TreeView 零格，属性一律落到
    # "未知属性"的通用兜底 vb6_ComGetObjectProp(裸 HWND, "…")，于是 tv1.CheckBoxes 读回空串、
    # 写进去静默丢，而 .frm 里的 CheckBoxes/LineStyle/Indentation 一个字节都不发。
    # 12 条读数：设计期五值落位（TV1-TV5）/ 没写过就是 VB6 默认（TV6）/ 默认缩进是从真窗口
    # 问出来的（TV7，句柄为空只会读到 0）/ 运行期赋值 + 反向可逆（TV8-TV9）/
    # Indentation 的缇值往返与超界（TV10-TV11）/ 通用属性面没被抢走（TV12）。
    # 负控：把 tv1 的五行设计期值整体取反（CheckBoxes/HotTracking 0、LineStyle 0、
    # Indentation 500、HideSelection -1）后 TV1-TV5 全翻 N，而 tv2 那七条纹丝不动 ——
    # 读数问的是那五个值，不是一句常绿。
    #
    # ai/029 C29-8b: 同一个工程再加 15 条 Nodes/Node 读数（TV13-TV27），复用 C29-3 那套
    # 真 IDispatch 成员对象机制（vb6forms_memberobj.c），**结构一律现问原生树**：
    #   TV13 Count / TV14 Add 返回对象的 Index / TV15 下标取与按 Key 取（同一条 Item 两种实参）
    #   TV16 Child+Children / TV17 Parent+Next+Previous / TV18 Root（顶层返回自己、非顶层返回根祖先）
    #   TV19 Text/Tag 写回后换一枚对象再读（证同步进了控件，不是变量里存的串）
    #   TV20 Checked（原生 state image：TVM_SETITEMW 写、TVM_GETITEMSTATE 问）
    #   TV21-TV23 Expanded 开-关-以及 EnsureVisible 把父节点撑开（TVM_ENSUREVISIBLE 的真行为）
    #   TV24 For Each 走 _NewEnum，且顺序 == 集合序 == 插入序（口径见 029 §九）
    #   TV25 Remove "a" 带走整棵子树（原生删父即删子，表要跟住）/ TV26 Clear / TV27 集合这条路
    #   没把标量属性面抢走（CheckBoxes 读数与另一枚空表控件的 Count）
    # 负控两条，**都实测过各自红在哪几条**（不是推的）：
    #   ① `tv1.Nodes.Remove "a"` 换成一个不存在的 Key "zz" → 只红 **TV25**。TV26 常绿是
    #      设计上就该这样：后面那句 Clear 照样把表清空，Count 仍是 0 —— 别把它算进负控。
    #   ② .frm 里 tv1 的 `CheckBoxes = -1` 取反成 0 → 红 **TV1 与 TV27**，而 **TV20 不红**。
    #      TV20 不红正是这条读数的价值：勾选态是节点的 state image 位，**没开 TVS_CHECKBOXES
    #      也照样写得进、读得出**（只是屏幕上不画方框）—— 与 VB6 "先设 CheckBoxes=True 才
    #      看得到" 的次序口径一致，实测就是这么钉住的。
    # ai/029 C29-8c: 再加 6 条事件读数 (TV28-TV33)。NodeClick / Expand / Collapse 走父窗的
    # WM_NOTIFY (P20-42 那条通道，C29-7/C29-4 已各自接过一半)，通知里的 itemNew.hItem 由 RTL
    # 折成 1 基节点序号，再交 vb6_TreeView_NodeAt 造对象回调 —— 处理器参数就是 Node 对象。
    # 触发用 RTL 的 Sim* 助手 (C29-4 的 SimClick 同一先例，判据专用、不对应 VB6 语义)，
    # 且必须放 Timer: Form_Load 阶段被 block events during form init 拦掉、Form_Activate 无头不来。
    # TV33 是把一件"意外"钉成读数: 光 Form_Load 自己改 Expanded / EnsureVisible 就真发出过
    # 两条 TVN_ITEMEXPANDEDW (实测到这里 gExpands 已是 2) —— 真控件发的通知与 Sim 发的走同一条链。
    # 因此 TV28/TV31 一律问**增量**，不问绝对值 (拿绝对值比会把两件事混在一起，踩过)。
    # 负控两条 (红在哪几条量过): ① Sim 的节点下标换成一个不存在的 (99/98) => 红 TV28、TV29，
    #   其余纹丝不动 (证派发真去表里查过节点)；② 摘掉 tv1_Expand 处理器 => 红 TV33、TV31、TV32，
    #   NodeClick 那几条照旧 Y (分支是按处理器存在性建的)。
    $tvNeedles = @("TREEVIEW-DONE") + (1..33 | ForEach-Object { "TV$_=Y" })
    # 账 #88 (比较上下文里字符串成员被按数值解包): TV34-TV37 四条。分工 ——
    #   TV15 从"先取进局部变量"改回**直接**比 (`ndIx.Text = "子乙"`) ⇒ BASE 上它是 N (红)，
    #   TV35 同理钉链式形态 (`tv1.Nodes(2).Text` / `.Key`)；TV36 是"必须仍然 N"的负向闸
    #   (拿另一个节点的字面量比，防上面那两条变成恒真)；TV37 钉**选择性** —— 同一条链上的
    #   数值成员 (Index/Children) 照旧走 int 档，两档一起改是错的。TV34 保留旧的局部变量
    #   形态，两版都 Y，证升级没把那条路径弄丢。
    $tvNeedles += @("TV34=Y", "TV35=Y", "TV36=N", "TV37=Y")
    # 128-a: CheckBoxes / HideSelection / HotTracking 归 Boolean 档之后的三个面
    $tvNeedles += @("TV38=True/False/Boolean")
    Test-Vbp "ctrltreeview" "$Tests\ctrltreeview\TvfApp.vbp" $tvNeedles
    Test-Vbp "ctrltreeview_x86" "$Tests\ctrltreeview\TvfApp.vbp" $tvNeedles -Arch "x86"
    # 账 #305 第三百五十一刀 (M3 首批 OCX 宿主属性): 晚绑定宿主通道的属性/方法面。
    # 靶子 = 宿主模型 SetProp/Call 那三份 .inc (uc_hostmodel_{getprop,setprop,call}.inc),
    # 夹具对每条属性都问**两个证人**: 晚绑定读回 (o.X) 与原生窗口读数
    # (GetWindowLongW 的样式位 / EM_GETMARGINS / GetWindowTextW) —— 两条一致才算过。
    # -MaxHostMiss 0 钉的是"认得之后不再报 C3_HOST_MEMBER_MISS"; 同值重写那条
    # (HM6) 以前只在样式位没变时掉进 reportUnknown ⇒ stdout 看不出来, 必须数 stderr。
    $hmNeedles = @("HM-LOAD-DONE", "HM-DONE") + (1..21 | ForEach-Object { "HM$_=Y" })
    Test-Vbp "ctlhostm3" "$Tests\ctlhostm3\HmApp.vbp" $hmNeedles -MaxHostMiss 0
    Test-Vbp "ctlhostm3_x86" "$Tests\ctlhostm3\HmApp.vbp" $hmNeedles -Arch "x86" -MaxHostMiss 0
    # 发码面两面都钉：设计期 Init 逐参数钉（含 -999 那条哨兵：VB6 的 True 就是 -1，
    # 用 -1 当"未写"等于设计期永远勾不上复选框），创建样式位钉 TVS_HASLINES|WS_BORDER，
    # 反面断这枚控件的属性不许再走 COM 兜底、工程里不许再出现 CoCreateInstance。
    Test-EmitcShape "tv_emitc_shape" @("$Tests\ctrltreeview\TvfApp.vbp") @(
        'vb6_TreeView_Init((void*)vb6_hwnd_tv1, 1, 300, -1, -1, 0);',
        'vb6_TreeView_Init((void*)vb6_hwnd_tv2, -999, -999, -999, -999, -999);',
        '1417740290L, 0L,',
        # C29-8b: `tv1.Nodes` 必须立成**真 IDispatch 集合对象** (vb6forms_memberobj.c 的
        # NODES 族)。这三条钉的是发码形状里最容易退回的三处: 宿主槽 (真窗口 = vb6_hwnd_
        # 而非 vb6_com_)、Add 的 Missing 打包 (省略实参不能编成 0，否则 relationship 静默
        # 变成 tvwFirst)、以及"下标/Key 都发同一条 Item"。
        'vb6_ComCallObject(vb6_TreeView_Nodes((void*)vb6_hwnd_tv1), L"Item", (void*[]){vb6_ComPackInt(2)}, 1)',
        'L"Add", (void*[]){vb6_ComPackMissing(), vb6_ComPackMissing(), vb6_ComPackBSTR(vb6_BSTR_FromStr(L"a"))',
        'vb6_ComSetProp(ndA, L"Checked", vb6_ComPackBool((-1)))',
        # C29-8c: 派发面的三条针 —— Sim 助手发的是 RTL 直调 (不是 COM 派发)、WM_NOTIFY 分支
        # 按码值 + hwndFrom 双条件建、展开/折回靠 action 三态分流 (999 = 认不出，两边都不接)。
        'vb6_TreeView_SimNodeClick((void*)vb6_hwnd_tv1, 2);',
        'if (pNM42->code == -451 && (void*)pNM42->hwndFrom == vb6_hwnd_tv1) {',
        'vb6_TreeView_NotifyExpanded((void*)lParam) == -1',
        # 账 #88: 比较上下文里字符串成员必须按 BSTR 解包 (TV35 那条链式形态)。
        # 账 #305 §11.132: 接收者（ Nodes(i) 交回的那一枚）现在落成 `_rrvN` 再递一层，
        # 语句末收回 —— 文本不再是嵌套调用；这两条钉的是「接收者=临时量」与它的来源。
        'void* _rrv',
        '= vb6_ComCallObject(vb6_TreeView_Nodes((void*)vb6_hwnd_tv1), L"Item", (void*[]){vb6_ComPackInt(2)}, 1);',
        # 账 #305 §11.137 (第一百五十六刀): 字符串成员在**比较**上下文里的形状换成了
        # `vb6_StrCmp(vb6_ComGetStringProp(_rrv…)` —— 以前是先把已验证的 BSTR 重新包成
        # VARIANT 再 `vb6_CStr(...)` 折回串 (`vb6_CStr(vb6_VariantFromValue(...))`)。
        # 现在 `vb6_ComGetStringProp(` 登记在 isBstrReturningCall 那张表里，直通给 StrCmp：
        # 值仍是 RTL 内部 VariantChangeType(…, VT_BSTR) 的产物，一次多余的折叠没有了。
        # §11.233 (第二百五十一刀): 二元比较改名 vb6_StrCmpL —— 按真实长度逐字符比
        # (不再 wcscmp 截到内嵌 NUL)。形状针跟着换成 `L` 的入口，比较那一站没有别的变化。
        'vb6_StrCmpL(vb6_ComGetStringProp(_rrv',
        # 同一条判据的选择性那一半: 数值成员走**数值档**，不许被改成 BSTR 档 ——
        # 它的作用是挡住"为了修字符串把两档一起改成 BSTR"那种反向过度修正。
        # C30-11 后记（遗留问题②）: 关系比较的晚绑定属性改按 Double 解封 ——
        # 真引擎读数 `drv.TotalSize > 0` = True（TypeName=Double/VarType=5），
        # 旧口径发 IntProp 会把 254 GB 截成 0 答 False。所以这里钉的是 DoubleProp，
        # int 档不再出现于关系比较（算术运算仍按 Long，未变）。
        'vb6_ComGetDoubleProp(_rrv',
        'vb6_CStrBool(vb6_TreeView_GetCheckBoxes('
    )
    Test-EmitcAbsent "tv_emitc_no_com_fallback" @("$Tests\ctrltreeview\TvfApp.vbp") @(
        'vb6_ComGetObjectProp(vb6_hwnd_tv1',
        # C29-8b: 更具体的一条 —— Nodes 这一格一旦被摘掉，就会退回"拿 HWND 当 IDispatch
        # 问它要 Nodes 属性"的假路径 (链接过、运行期整棵树一句话都读不出来)。
        'vb6_ComGetObjectProp(vb6_hwnd_tv1, L"Nodes")',
        # C29-8c: Sim* 这类判据方法一旦被下面那条 axSlotObj 分支先吃掉，就会编成
        # 「取 SimNodeClick 属性 + Item 下标」—— 编得过、跑起来什么都不发 (实测踩过，
        # 修法是把钩子抢在那条分支之前)。这条断言就是别让那个形状再回来。
        'vb6_ComGetObjectProp(vb6_hwnd_tv1, L"SimNodeClick")',
        # 账 #88: 这条是 BASE 上 TV15/TV35/TV36 三处的实际发码形状 —— 字符串成员被按数值
        # 解包后再 CStrLong (拿 BSTR 指针当数字与字面量比，恒 False)。它一回来判据就得红。
        'vb6_CStrLong(vb6_ComGetIntProp(vb6_ComCallObject(vb6_TreeView_Nodes(',
        'CoCreateInstance',
        'vb6_CStrLong(vb6_TreeView_GetCheckBoxes('
    )

    # 账 #125 (设计期 Enabled / Visible / CheckBox·OptionButton 的 Value): 两条创建路各一份 ——
    #   Frame 里的子控件 (cbIn/cbDisIn/cbHidIn) 与顶层同形状 (cbOut/cbDisOut/cbHidOut)。
    #   **判据纪律**: Visible 只能在窗体真显示之后问 —— Form_Load 里父窗还没 Show，
    #   IsWindowVisible 对任何控件都返回假 (第一版探针就这么假绿过)，所以读数在 Timer 里。
    #   DS4/DS5 是**选择性**那一半: 没写过这三项的控件 (cbDef/obDef) 必须照旧 —— 不勾、
    #   不藏、不灰，Frame 仍可见；少了它，把"每个控件都设一遍"的写错了也照样绿。
    #   DS2/DS3 是账 #124 的**主判据**: 控件布尔属性归 Boolean 之后 CStr 打 False/True
    #   （修复前是 -1/0）；DS8/DS9 钉另两个消费面 —— TypeName 给出 "Boolean"、装箱 VarType
    #   是 **11 (VT_BOOL)**（修复前 TypeName=Long、VarType=3）。DS5 仍是数字档：OptionButton
    #   的 Value 在 VB6 也是 Boolean，今天还没登记（记在 029 §九，另格）。
    $cstNeedles = @("CTRLSTATE-DONE", "DS1=11", "DS2=FalseFalse", "DS3=FalseFalse",
                    "DS4=0TrueTrue", "DS5=FalseTrue", "DS6=YYY", "DS7=True",
                    "DS8=Boolean11False", "DS9=11True", "DS10=11False", "DS11=False/Boolean/11", "DS12=Y",
                    # 账 #83(a)（C29-SL-r）: VB6 的 TabStop 默认 True，而两条创建路以前都不立
                    # WS_TABSTOP ⇒ BASE 上 ST1 整条是 `0/0/0/0`、ST2 是 `3/Long`（读数见 029 的
                    # C29-SL-r-0）。四格分别是 顶层 / 容器里 / 容器里那枚 Label（拿不到焦点，不该立）/
                    # 显式写了 `TabStop = 0` 的那枚。读的是窗口 GWL_STYLE，没有自存 ⇒ 不是自洽假绿。
                    "ST1-tab=True/True/False/False", "ST2-bool=11/Boolean")
    Test-Vbp "ctrlstate" "$Tests\ctrlstate\CtrlState.vbp" $cstNeedles
    Test-Vbp "ctrlstate_x86" "$Tests\ctrlstate\CtrlState.vbp" $cstNeedles -Arch "x86"
    Test-EmitcShape "cs_emitc_state" @("$Tests\ctrlstate\CtrlState.vbp") @(
        'vb6_SetCheckValue((void*)vb6_hwnd_cbIn, 1);',    # 子控件 Value=1
        'vb6_SetCheckValue((void*)vb6_hwnd_cbOut, 1);',   # 顶层 Value=1
        'vb6_SetControlEnabled((void*)vb6_hwnd_cbDisIn, 0);',
        'vb6_SetControlEnabled((void*)vb6_hwnd_cbDisOut, 0);',
        'vb6_SetControlVisible((void*)vb6_hwnd_cbHidIn, 0);',
        'vb6_SetControlVisible((void*)vb6_hwnd_cbHidOut, 0);',
        'vb6_SetOptionValue((void*)vb6_hwnd_obOn, 1);',   # OptionButton 的 Value=-1 折成 BST_CHECKED
        # 账 #124: 控件布尔属性按 Boolean 解封 —— CStr 折成 vb6_CStrBool，装箱走 vb6_VariantBool。
        # 修复前这两处分别是 vb6_CStrLong 与 vb6_VariantFromValue（TypeName 也就跟着给 Long）。
        # 2026-09-30: 两条装箱都带 `(int16_t)` 收窄了 —— 以前"赋值点不窄化"是**两份表**的产物
        # (wrapVariantValue 自己的 Boolean 档 vs boxToVariant 的 Boolean 档), 而那正是账 #123/
        # Fix 198 那条"同一类型两条路两种结果"的老坑。现在字面量与属性读都落到 boxToVariant
        # 这一处权威 ⇒ 两形合并; 断言跟着改成实际形状 (收窄在 C 侧也是必需的: vb6_VariantBool
        # 形参是 int16_t, 而属性 getter 返回 int)。
        'vb6_CStrBool(vb6_GetControlEnabled(',
        'vb6_VariantBool((int16_t)(vb6_GetControlEnabled(',
        'v = vb6_VariantBool((int16_t)(vb6_GetControlVisible(',
        'vb6_CStrBool(vb6_GetOptionValue('
    )
    Test-EmitcShape "cs_emitc_tabstop" @("$Tests\ctrlstate\CtrlState.vbp") @(
        # 账 #83(a): 立位是**进创建参数**的（不是建好再 SetWindowLong），所以两条创建路各钉一枚。
        # BASE 上这两串一个都没有（那一趟所有控件都不立位）⇒ 能红。
        '1409368067L, 0L,',        # 顶层 CheckBox：1409286147 + WS_TABSTOP(65536) + BS_NOTIFY(16384)
        '1342259203L, 0L,',        # Frame 里的 CheckBox：同两条 —— 第二条创建路
        # 显式写了 `TabStop = 0` 的那枚**保持不立**（1409286144+3+16384，只挂 BS_NOTIFY、不挂 WS_TABSTOP）。
        # 账 #158 之后这一格的数字也跟着挪了一格 ⇒ 它现在**能红**；防的还是同一件事："默认立"被写成"一律立"。
        '1409302531L, 0L,',
        'vb6_CStrBool(vb6_GetTabStop('      # 读侧归到 Boolean 档（#124 同族）
    )
    Test-EmitcAbsent "cs_emitc_selectivity" @("$Tests\ctrlstate\CtrlState.vbp") @(
        'vb6_SetCheckValue((void*)vb6_hwnd_cbDef',      # 没写 Value 的复选框不许被设
        'vb6_SetControlVisible((void*)vb6_hwnd_lbOut',  # 没写 Visible 的标签不许被藏
        'vb6_SetControlVisible((void*)vb6_hwnd_fr',     # Frame 自己也不许被藏
        # 账 #124: 这两条是修复前的形状（布尔属性被当 Long）—— 一回来判据就得红。
        'vb6_CStrLong(vb6_GetControlEnabled(',
        'vb6_CStrLong(vb6_GetControlVisible(',
        'vb6_SetCheckValue((void*)vb6_hwnd_obOn'
    )
    Test-EmitcAbsent "cs_emitc_tabstop_off" @("$Tests\ctrlstate\CtrlState.vbp") @(
        # 账 #83(a) 的反面：拿不到焦点的这两类**不许**被立上 WS_TABSTOP
        # （Label = 1409286400、Frame = 1409286151，各自 +65536 那两串如果出现就说明排除表被改坏）。
        '1409351936L, 0L,',        # Label 立了位 —— 不该出现
        '1409351687L, 0L,'         # Frame 立了位 —— 不该出现
        # 账 #158: `BS_NOTIFY` 只给 BUTTON 族那三型 —— 拿不到焦点的这两类**不许**被带上那一位
        # （Frame = 1409286151+16384、Label = 1409286400+16384；这两串是排除表的红线）
        '1409302535L, 0L,',        # Frame 挂了 BS_NOTIFY —— 不该出现
        '1409302784L, 0L,'         # Label 挂了 BS_NOTIFY —— 不该出现
    )

    # ai/029 C29-SL-a: Slider (原生 msctls_trackbar32)。登记之前这枚控件**连窗口都没建**
    # (探针 .build/slprobe 实测: CreateControls 里没有它、vb6_hwnd_sld1 恒 NULL,
    #  属性读回全空、写进去静默丢、退出码照旧 0)。
    # 读数取自真跑输出。三枚控件的分工 ——
    #   sld1 (TickFrequency=10, 横): SL1 窗口真在、SL2+SL4 属性与**证人**一致、SL3+SL5 频率与"有没有刻度";
    #   sld2 (Orientation=1, 竖):   SL6=11 —— 创建时那一档样式位与控件自己的滑块形状对上;
    #   sld3 (什么都没写):          SL7=00 ⇒ TickFrequency 自存 0 **且控件确实没画刻度**
    #                               (实测: 光挂 TBS_AUTOTICKS 不给 TBM_SETTICFREQ 是不画刻度的);
    #   SL9=11 / SL10=00:           运行期翻向**真的生效** (第一发探针拿 TBM_GETCHANNELRECT
    #                               判方向, 得出过"改不动"的错结论 —— 那条消息的 rect 永远把
    #                               行程长度放在 x 分量, 横竖答同一组数; 订正见 029 §九 C29-SL-0);
    #   SL11-en=FalseTrue:          #124 的布尔面 + 选择性 (另一枚没动的仍可读回 True)。
    $slidNeedles = @("SLIDER-DONE", "SL1-vis=True", "SL2-ori=0", "SL3-freq=10",
                     "SL4-travel=0", "SL5-tick=-1", "SL6-vertori=11", "SL7-nofreq=00",
                     "SL8-freqset=5", "SL9-flip=11", "SL10-flipback=00", "SL11-en=FalseTrue",
                     # C29-SL-b 值面（读数取自本机真跑; SB3 是 Init 参数顺序的证人,
                     # SB9 是「什么都没写就照原生答」的证人 —— LargeChange 原生默认 20,
                     # VB6 文档那条 5 本机拿不到真值, 所以**不自作主张折成 5**, 见 029）
                     "SB1-range=10/100", "SB2-value=42", "SB3-changes=2/8", "SB4-sel=20/60/True",
                     "SB5-clampmax=100", "SB6-clampmin=10", "SB7-shrink=10/40/10",
                     "SB8-selrange-off=False", "SB9-defaults=0/100/1/20/0/0", "SB10-push=80/80",
                     # C29-SL-c 事件面（SC0 是原始证人行、不进针；分法与理由见 029 §C29-SL-c）。
                     # SC2/SC11 是「Change 按值比、不按码表枚举」的两条鉴别针 —— 拿码表硬枚举
                     # 会在同值的第二条 5 与 SetValue 之后那条上各多发一次。
                     "SC1-track=Y", "SC2-same=Y", "SC3-next=Y", "SC4-posit=Y", "SC5-endtrk=Y",
                     "SC6-line=Y", "SC7-value=54", "SC8-vert=Y", "SC9-isolate=Y",
                     "SC10-setval=Y", "SC11-baseline=Y",
                     # C29-SL-d 常规事件面（SD0 是原始证人行、不进针）。四条各自的
                     # 分法由读数钉住：SD1 钉「抬起只点 Click、不牵连 Change」，SD2 钉
                     # 「双击是单独一档、不顺带再点一次 Click」，SD3 钉「按键那条真的
                     # 动了控件」（KeyCode=37 与 Change 各一次），SD5 钉「抬键不再动值」，
                     # SD6 是认来源那条（没挂 handler 的那枚被点，别人一条都不许涨）。
                     "SD1-click=Y", "SD2-dbl=Y", "SD3-keydown=Y", "SD4-value=49",
                     "SD5-keyup=Y", "SD6-isolate=Y",
                     # SD7 是「装不装那一趟」的证人：sld2 除 Change（走父窗那条通道）外
                     # 只有 Click 一条，改之前它压根不会被子类化 ⇒ 处理器编得出来、没人送消息。
                     "SD7-install=Y",
                     # C29-SL-e 通用字符串属性面。SE1/SE2/SE3/SE4/SE6/SE11 六条是改之前
                     # 就能翻红的（两条 getter 声明成 `void*`，而装箱那张 _Generic 表把
                     # "其他指针"送去 VariantObject：CStr 打空、TypeName 答 Object、
                     # VarType 答 9、Tag 的比较答假）；SE5/SE7/SE8/SE9 四条本来就直接拿
                     # 指针、改之前也对，留着当形状证人。SE10（.frm 里设计期那一条）不登记
                     # —— 它现在读回来是空的，登记等于把错的口径钉死，另记账 #142。
                     "SE1-tip=abc", "SE2-tag=t9", "SE3-tn=String", "SE4-vt=8",
                     "SE5-len=3", "SE6-eqtag=Y", "SE7-eqtip=Y", "SE8-assign=3/abc",
                     "SE9-unset=/", "SE11-cat=v=t9",
                     # 账 #142: 设计期写了非空值就要到窗口上。SE10/SE12/SE13 三条在改之前
                     # 全是空（BASE 实测 `SE13-over=/`），SE14 是"显式写了空串 = 与默认同、
                     # 且不发 setter"那一面的运行时半边（它在 BASE 上也是 /end，只当证人）。
                     "SE10-dt=dtip", "SE12-dttag=dtag", "SE13-over=rt/",
                     "SE14-emptytag=/end",
                     # C29-SL-g 焦点面。改之前 SG1/SG2/SG3/SG4 四条在 BASE 上逐条是 N
                     # （四类白名单不含 Slider，处理器编得出来没人送消息）。SG0 是原始证人行。
                     "SG1-got=Y", "SG2-move=Y", "SG3-back=Y", "SG4-isolate=Y",
                     # C29-SL-h TickStyle 四档（枚举真值读自 OCX 自带的类型库）。
                     # SH2/SH3/SH6 钉的是「控件几何真的跟着那一档动」—— chan.top 与
                     # ts=0 基线比高低；1 与 2 之间不写几何断言（本机两处读数顺序相反，
                     # 探针 40px 答 20/19、夹具 400 缇答 18/19），两档只靠样式位读回区分。
                     # SH4 是 ts=3 唯一的证人（GetNumTicks=0；TickPresent 在那一档照旧答有）。
                     # SH7 钉越界归 0，SH8 钉类型档（Long / VT_I4，与 Orientation 同档）。
                     # SH0-geom 那行是绝对像素，只做证人、不登记 —— 登记等于把本机钉进判据。
                     "SH1-base=0/Y", "SH2-top=1/Y", "SH3-both=2/Y", "SH4-none=3/0/Y",
                     "SH5-back=0/Y/Y", "SH6-dt=2/Y", "SH7-oob=0", "SH8-type=Long/3",
                     # SH9 是**第二条创建路**（容器子控件）的证人：sld7 挂在 Frame 里，
                     # 那条路以前对 Slider 一格样式都不挂（BASE 实测创建参数 1342177280 =
                     # 只有 WS_CHILD|WS_VISIBLE，连 TBS_AUTOTICKS 都没有）。
                     "SH9-child=1/Y",
                     # C29-SL-i 选区面（类型库：SelStart 0x0007 + SelLength 0x0008 + 方法
                     # ClearSel 0x000e；VB6 那一面没有 SelEnd 这个名字）。SI2 钉「写长度时起点
                     # 不动」，SI3 钉「远端由控件夹进量程」，SI4+SI4b 钉「清空之后两端是 0，
                     # 而紧接着写长度不该静默什么都不发生」（空态锚量程下限，与控件自己那一态一致），
                     # SI5/SI6 钉「没挂 SelectRange 就是写不进去，我们不伪造」，SI9 钉设计期那一对
                     # （.frm 只写 SelStart+SelLength 时由 cgen 折成 (起, 止) 下发）。
                     "SI1-len=40", "SI2-set=20/30/10", "SI3-clamp=20/100/80",
                     "SI4-clear=0/0/0", "SI4b-reafter=10/5", "SI5-nobit=0/False",
                     "SI6-nobit2=0", "SI7-neg=0", "SI8-type=Long/3", "SI9-dt=25/40/15",
                     # SJ1 是**账 #148** 那条疑点的答案：ToolTipText 的"存回来"早有判据，
                     # "注册进宿主"这一步以前没人验过。裸编探针（无 v6 manifest ⇒ comctl v5）
                     # 里 TTM_ADDTOOLW 直接返回失败，但那不能定罪产品 —— 产物里问宿主
                     # TTM_GETTEXT 读回来：运行期设过的 sld3、设计期设过的 sld5 都是 Y，
                     # 从没设过的 sld1 是 N（第三格是负控：三条齐 Y 就说明证人问不出东西）。
                     # BASE 上整条是 N/N/N —— 未登记时读回来是对象、折成数值恒假。
                     "SJ1-reg=Y/Y/N",
                     # C29-SL-k 的 Text 气泡。SK3 是这格的心脏：拖一档之后**宿主自己**答
                     # "可见"并且把 "VOL" 原样读回来（TTM_GETTEXT 问的是 tooltip 控件，
                     # 不是我们的窗口属性）；SK4 钉 ENDTRACK 收回去；SK5 钉 TextPosition
                     # 两档摆的位置不同（只比高低、不钉绝对像素 —— 与 TickStyle 同一教训）；
                     # SK6 钉 Text 空着时气泡里就是当前的值；SK7 钉收尾之后一切都归位。
                     # SK1 刻意只当证人不当红针：BASE 上 Text 走的是"拿 HWND 当 IDispatch 问
                     # 它要 Text 属性"那支，串照样回得来，所以这一条两边都是 VOL/String/8。
                     "SK1-text=VOL/String/8", "SK2-off=N/N", "SK3-show=Y/VOL/Y",
                     "SK4-hide=N", "SK5-pos=1/Y", "SK6-num=33/33/Y", "SK7-end=N/0",
                     # C29-SL-l（账 #143）: 控件的**零实参方法**两形。证人问的是焦点自己 ——
                     # sld6 那对 GotFocus/LostFocus 只有 WM_SETFOCUS 真到才涨（每步先把焦点
                     # 挪到没挂处理器的 sld1，再问增量：SetFocus 落在已有焦点的窗口上不重发）。
                     # SN3 钉不带括号的 ClearSel：以前那一形掉 vb6_ComCall(裸 HWND, L"ClearSel")，
                     # 编得过、跑起来一声不响，区段一点没动。
                     "SN1-bare=Y/0", "SN2-paren=Y/Y", "SN3-clearsel=0/0",
                     # C29-SL-m（账 #150）: With 块里的控件方法三形。这一形在 BASE 上是**编译不过**
                     # （不是读数差），所以三条都是整件工程级的红。
                     "SN4-with-bare=Y", "SN5-with-paren=Y/Y", "SN6-with-clearsel=0/0",
                     # C29-SL-n（账 #141）: 一枚**只挂 `_DblClick`** 的滑杆（sld8）。
                     # 第二格钉 arm 传进来的 Cancel —— VB6 的签名是 `Sub X_DblClick(Cancel As Integer)`,
                     # 以前 arm 写死无参调用, 按标准签名写的处理器直接编不过（C2198）。
                     "SN7-dblone=1/0",
                     # C29-SL-o（账 #83 的 Slider 半边）: sld7 在 .frm 里写的这批值面属性，
                     # BASE 那条容器路**一条都不下发** ⇒ 整段读出原生默认档
                     # （BASE 实测 SO1=0/100/0/1 / SO2=20/0 / SO3=0/0/N，与 SB9-defaults 逐字同）。
                     # 判据不是"看着非零"：同一批属性在顶层那枚 sld4 上是 SB1=10/100 / SB2=42 /
                     # SB3=2/8 / SI9=25/40/15，两条路现在必须给出同一串数（SelLength 那格还顺带
                     # 钉住折叠后的 SelectRange 真立起来了）。
                     "SO1-child=10/100/42/2", "SO2-child-page=8/5", "SO3-child-sel=20/15/Y",
                     # C29-SL-p（说明 §4 那条例子量出来的）: FontSize 以前从窗口的整数像素高度**反算**
                     # 点号回来 ⇒ 写 8 读回 8.25、写 10 读回 9.75、写 14 读回 14.25（96 DPI 下 1pt =
                     # 1.3333px，往返必然落格）。现在请求值按窗口自存。SP1 那两条刻意**只钉前半**
                     # （`SP1b-round14=14/` 是个前缀）：后半那枚 txtG 从没设过字体、走的是反算那一支，
                     # 它的数是 DPI 的函数（本机 8.25 = 系统默认 11px），钉死等于把本机写进判据。
                     # SP2 第一格问的是**窗口**（证人 FontPixelHeight，只比相对高低）—— 自存的数
                     # 读回来当然还是自存的数，光问它就是 #148 那条自洽假绿。
                     # SP3 老实标成**行为钉**（BASE 也读 0）：0pt 折算成 lfHeight=0，反算也是 0，
                     # 两边同数 —— 它防的是「SetPropW(0) 等于删属性」那一条（账 #107）被人改回去。
                     "SP1-round=10", "SP1b-round14=14/", "SP2-real=Y", "SP3-zero=0",
                     # C29-SL-q（账 #154）: `.frm` 里写的设计期 `FontName` / `FontSize` 以前整条丢掉
                     # （BASE 同夹具：SQ1=`/8.25`、SQ2=`8.25`、SQ3=`N`），两条创建路现在都发
                     # （txtH 在窗体上、txtI 在 Frame 里 —— 这一族栽过几次"只接一头"）。
                     # SQ1 那格还顺带钉住**读侧**的一条旧坏：`FontName` 没登记成 String 档时
                     # `Print ... & ctl.FontName` 打的是空串，而 `Len(...)` 直接拿指针、答得对
                     # （探针里 "Consolas" 读成 8）—— 同一枚属性两种答案，就是没登记的证状。
                     # SQ3 问的是窗口（证人只比相对高低），BASE 那枚即使字体真换了也读不出名字。
                     "SQ1-dt=Arial/20", "SQ2-child-dt=20", "SQ3-real=Y")
    Test-Vbp "ctrlslider" "$Tests\ctrlslider\SlidApp.vbp" $slidNeedles
    Test-Vbp "ctrlslider_x86" "$Tests\ctrlslider\SlidApp.vbp" $slidNeedles -Arch "x86"

    # ---- C30-UD-a / UD-b: UpDown（原生 msctls_updown32 复刻）----
    # UD-a 钉属性面（值面四条 + 行为面四条 + 越界钳位 + 类型）；UD-b 把事件面接上：
    # 夹具用 `SimDelta(格数)` 造一条**真** UDN_DELTAPOS 递到父窗，所以 UE* 那几行钉的
    # 不只是值，而是「认来源 → 分流 → 调用」整段派发有没有把三个处理器真调到
    # （处理器缺一枚，cgen 那条 -722 的 arm 根本不会生成）。UB* 钉 buddy 文本联动：
    # ud3 是设计期挂的 buddy（BuddyControl="txtB" + SyncBuddy=-1），写值那一路与
    # SimDelta 那一路各钉一次。
    # UD5 是这一批最贵的一条：改之前 `alignment` 被 form_pseudo 那张通用表抢去，
    # 读回 0/2 这种根本不是我们答的数；同时那些通用写路径还会拿旧样式重写 GWL_STYLE，
    # 把刚立上的 UDS_WRAP 抹掉（UD10 第一格就是那条红的证人）。两处都补了排除。
    $udNeedles = @(
        "UD1-range=5/25", "UD2-value=10", "UD3-inc=3",
        "UD4-wrap=False/True", "UD5-align=1/0", "UD6-ori=0/1",
        "UD7-clampmax=25", "UD8-clampmin=5",
        "UD9-rt=7/4/12", "UD10-rtstyle=True/0/1",
        "UD11-sync=True/False", "UD12-type=Long/3",
        # UD-b: 事件面（值 + 三个计数）。UE5 一次两格：iDelta 的大小不进处理器（VB6 那三条
        # 本来就不带参数）只进值，所以上计数从 1 涨到 2、值 10→16。
        "UE1-up=13", "UE2-cnt=1/0/1",
        "UE3-dn=10", "UE4-cnt=1/1/2",
        "UE5-two=16", "UE6-cnt=2/1/3",
        # UD-c：同一串合成通知里的两条时间线。Change 处理器里读到的必须是**新值**（16），
        # UpClick 里读到的必须是**旧值**（10）—— 前者改之前是 10（真实业务代码会差一格）。
        "UE7-chgval=16", "UE8-upval=10",
        # UD-b: buddy 文本联动（设计期 buddy + UDS_SETBUDDYINT）。
        "UB1-buddy=20", "UB2-buddy=25/25",
        "UPDOWN-DONE")
    Test-Vbp "ctrlupdown" "$Tests\ctrlupdown\UpApp.vbp" $udNeedles
    Test-Vbp "ctrlupdown_x86" "$Tests\ctrlupdown\UpApp.vbp" $udNeedles -Arch "x86"
    # 发码形状：窗口类 + Init 参数序（-999 哨兵）+ 设计期那两枚各发一次 Init。
    # 这三条不跑界面，因此在大批量回归里最便宜 —— 大批量一律放 GA，本地只跑单点。
    Test-EmitcShape "ud_emitc_native" @("$Tests\ctrlupdown\UpApp.vbp") @(
        '"msctls_updown32", "",',
        'vb6_UpDown_Init((void*)vb6_hwnd_ud1, 5L, 25L, 10L, 3L, -999, -999, -999, -999, NULL);',
        'vb6_UpDown_Init((void*)vb6_hwnd_ud2, -999, -999, -999, -999, -1L, 0L, 1L, -999, NULL);',
        # UD-b: buddy 在 .frm 里写的是**名字**，cgen 折成那枚控件的句柄槽 —— 所以这一针
        # 同时钉住「名字→槽」的折法与参数序（buddy 是第 9 枚实参）。
        'vb6_UpDown_Init((void*)vb6_hwnd_ud3, 0L, 50L, -999, 5L, -999, -999, -999, -1L, (void*)vb6_hwnd_txtB);',
        'vb6_UpDown_SimDelta((void*)vb6_hwnd_ud1, 1)',
        # 事件号的形状门: **-722** 不是 -721。UDN_FIRST = 0U-721U、UDN_DELTAPOS = UDN_FIRST-1;
        # 第一版两边都写成 -721 所以合成判据全绿, 真鼠标点击才露(值变、事件不到)。
        # 这一针钉的就是“比对的号”本身 —— 右侧那个句柄名证明它落在 ud1 的 arm 上。
        'pNM42->code == -722 && (void*)pNM42->hwndFrom == vb6_hwnd_ud1',
        'vb6_UpDown_SetAlignment(vb6_hwnd_ud1, 0);')

    # ---- C30-4: MSComm（Win32 串口 API + 读线程）----
    # 本机无串口硬件 ⇒ 用 C3 的测试钩子 C3_MSCOMM_DEVICE=\\.\NUL 走“开-写-计数-EOF-关”这一路。
    # 钩子只给夹具用（不是 VB6 API），也只在“\\.\COM<n> 打不开”时才会被看到 —— 这一行同时
    # 证明“主路径是 \\.\COM<n>”（真串口机器上把钩子去掉照样跑）。
    # 判据刻意全是 ASCII：Debug.Print 出去的是 GBK 控制台字节，中文 needle 换个 locale 必红。
    $msNeedles = @(
        'MC1-prop=1|9600,N,8,1|0',    # 设计期属性回读（CommPort / Settings / InputLen）
        'MC2-open=True',              # PortOpen=True 真开了句柄
        'MC3-tx=2',                   # Output="AT" 真写出 2 字节（TxTotal 是 C3 证人）
        'MC4-in=0|0',                 # 没回包：InBufferCount=0、Input 空串
        'MC5-ev=7',                   # NUL 读到 0 字节 ⇒ comEvEOF(7)
        'MC6-cnt=True',               # OnComm 至少到过一次（事件面接上了）
        'MC7-close=False',            # PortOpen=False 真关
        'MC8-reopen=True',            # 关掉再开：句柄/线程没漏
        'MC9-tx2=5',                  # 累计：2 + 3 = 5
        # C30-4b 五项扩展：超时 / 任意设备名 / 端口枚举 / 二进制 / 运行期信号线
        'MC10-close2=False',          # 改设备名前先关（开着改无效，与 CommPort 同口径）
        'MC11-dev=True',              # CommDevice 属性往返（不经环境变量钩子）
        'MC12-reopen=True|True',      # 用 CommDevice 重开；PortCount 不炸
        'MC13-to=20|2000',            # ReadIntervalTimeout 往返；WriteTimeout 默认值
        'MC14-bin=8',                  # OutputBytes 每字节一个字符：5 + 3
        'MC15-inb=0',                  # InputBytes 空缓冲 → 空串
        'MC16-ports=True',            # PortList 形状（空串或以 COM 开头）
        'MS-DONE')
    $env:C3_MSCOMM_DEVICE = '\.\NUL'
    try {
        Test-Vbp "ctrlmscomm" "$Tests\ctrlmscomm\MsCommApp.vbp" $msNeedles -ExpectExitCode 0
        Test-Vbp "ctrlmscomm_x86" "$Tests\ctrlmscomm\MsCommApp.vbp" $msNeedles -Arch "x86" -ExpectExitCode 0
    } finally {
        Remove-Item Env:\C3_MSCOMM_DEVICE -ErrorAction SilentlyContinue
    }

    # ---- C30-5: Adodc + DataGrid（ACE 底座）----
    # 底座 = Microsoft Access Database Engine：本机实测 ACE 的 **ODBC** 驱动（Access/Text）64 位正常，
    # 而 ACE 的 OLEDB 路径在 adodb Recordset.Open 上报 0x80040154（Office C2R 虚拟注册，见
    # vb6forms_adodc.c 文件头）。32 位没有 ACE ∷ 靠 RequiresCom 打 SKIP。
    # 数据：ACE Text 驱动读 tests\ctrlado\data\people.csv。夹具优先读环境变量 C3_ADO_DATA
    # （绝对路径，下面给），不依赖“拷到输出目录”那一步；拷一份只是兑底 —— 有人手工跑 exe 时
    # App.Path\data 那条也能用。
    $adoData = Join-Path $OutDir "data"
    if (-not (Test-Path $adoData)) { New-Item -ItemType Directory -Force $adoData | Out-Null }
    Copy-Item "$Tests\ctrlado\data\people.csv" $adoData -Force
    $adoSrc = Join-Path $Tests "ctrlado\data"
    $adoNeedles = @(
        'AD1-conn=True',              # ConnectionString 原样回读（含 ACE.OLEDB）
        'AD2-src=True',               # RecordSource 回读
        'AD3-open=-1',                # Refresh 真开（VB6 的 True 是 -1）
        'AD4-rows=3',                 # Recordset.RecordCount（memberobj 晚绑定链）
        'AD5-grid=3|3',               # DataGrid 绑定后的 RowCount|ColCount
        'AD6-cell=Alice',             # 第 1 行第 2 列（ORDER BY id ⇒ 1|Alice|Eng）
        'AD7-cell=Sales',             # 第 3 行第 3 列
        'AD8-rs=Alice',               # Recordset.Fields("name").Value
        'AD9-filter=1',               # 换 RecordSource 再 Refresh ⇒ 真重开
        'AD10-grid2=1|3',             # DataGrid.ReBind 跟着换
        'AD11-val=Bob',               # 过滤后只剩 Ops 那条
        'AD-DONE')
    # 驱动闸：ACE 是外装组件。本机装了 ⇒ 真跑；GA runner 没装 ⇒ SKIP（见 Test-OdbcDriver 注释）。
    $aceText = 'Microsoft Access Text Driver (*.txt, *.csv)'
    $env:C3_ADO_DATA = $adoSrc
    try {
        if (Test-OdbcDriver $aceText) {
            Test-Vbp "ctrlado" "$Tests\ctrlado\ADoApp.vbp" $adoNeedles -ExpectExitCode 0
        } else {
            $script:total++
            $script:skip++
            Write-Host "  [VBP] ctrlado ... SKIP (未安装 ACE ODBC Text 驱动)" -ForegroundColor Yellow
        }
        if (Test-OdbcDriver $aceText "x86") {
            Test-Vbp "ctrlado_x86" "$Tests\ctrlado\ADoApp.vbp" $adoNeedles -Arch "x86" `
                -RequiresCom "Microsoft.ACE.OLEDB.12.0" -ExpectExitCode 0
        } else {
            $script:total++
            $script:skip++
            Write-Host "  [VBP] ctrlado_x86 ... SKIP (32 位视图未安装 ACE ODBC Text 驱动)" -ForegroundColor Yellow
        }
    } finally {
        Remove-Item Env:\C3_ADO_DATA -ErrorAction SilentlyContinue
    }

    # ---- C30-6: MSHFlexGrid / MSFlexGrid（字符串矩阵表格）----
    # 与 C30-5 的 DataGrid 分界：DataGrid 是记录集的视图（底座 ACE，没装就 SKIP），
    # 而本控件的数据就在 Rows×Cols 单元格里（TextMatrix 直接读写）⇒ **不依赖 ACE/ODBC**，
    # GA runner 上也是真跑。判据全部 ASCII。
    $mfgNeedles = @(
        'FG1-shape=6|3|1|1',        # 设计期 Rows/Cols/FixedRows/FixedCols
        'FG2-tm=Alice',             # TextMatrix(r,c) 写→读（两参索引属性）
        'FG3-grow=8|Alice',         # 改 Rows 必须保留内容
        'FG4-text=2,2|Qty7',        # Row/Col/Text（当前格）
        'FG5-add=Bob|Sales',        # AddItem 按 Tab 拆列
        'FG6-col=2400|1',           # ColWidth(i)/ColAlignment(i)
        'FG7-sort=a1|c3',           # Sort 是属性（写 1 立即按当前列排）
        'FG8-arr=a1',               # TextArray(i) 线性下标
        'FG9-clear=6|0',            # Clear 只清内容
        'FG10-cs=1|1',              # ClearStructure 收回冻结区
        'FG11-misc=1|3|-1|False',   # GridLines|ScrollBars|MouseRow|Editable
        'FG12-fmt=True',            # FormatString 设计期回读
        'FG13-rm=4|keep3',          # RemoveItem 真删行
        'FG14-cols=5|keep1',        # 改 Cols 保留内容
        'FG-DONE'
    )
    Test-Vbp "ctrlmshflexgrid" "$Tests\ctrlmshflexgrid\MfgApp.vbp" $mfgNeedles -ExpectExitCode 0

    # C30-10: 内置 TeeChart（不加载 TeeChart5.ocx）。
    # 本刀验的是「控件建得出窗口 + 画得出一遍 + 成员链路通」：RTL 的 C3_TCHART_TRACE
    # 在 WM_PAINT 里往 stderr 打 [TCHART] paint=N series=M；TC-SERIES=1 则是
    # `TChart1.AddSeries 5` 经通用晚绑定链（ComGetObjectProp → 方法对象 → Invoke）
    # 真落到图表状态上的读数（SeriesCount 读回 1）。
    # ⚠ 两档架构都跑：OCX 只有 32 位，x64 这条是内置实现独有的一面（宿主路线下链不上）。
    $tcChartNeedles = @("TC-BUILTIN-START", "TC-WIDTH=3600",
                        "TC-HEADER0LEN=21", "TC-DESIGNSER=2", "TC-SER0TYPE=1",
                        "TC-SER0COLOR=255", "TC-SER1COLOR=32768", "TC-SERIES=3",
                        "TC-FOREACH=3", "TC-MARKS=0", "TC-MARKS2=-1", "TC-PEN=16711680",
                        "TC-BRUSH=197121", "TC-SLICE=15", "TC-ROT=0",
                        "TC-ED=ok", "TC-PR=793", "TC-EX=ok", "TC-ZM=0",
                        "TC-PANEL=15790335", "TC-HEADERLEN=4", "TC-AXTITLELEN=2",
                        "TC-MARGINR=12")
    Test-Vbp "ctrlteechart" "$Tests\ctrlteechart\TcApp.vbp" $tcChartNeedles -ExpectExitCode 0
    Test-Vbp "ctrlteechart_x86" "$Tests\ctrlteechart\TcApp.vbp" $tcChartNeedles -Arch "x86" -ExpectExitCode 0
    Test-Vbp "ctrlmshflexgrid_x86" "$Tests\ctrlmshflexgrid\MfgApp.vbp" $mfgNeedles -Arch "x86" -ExpectExitCode 0    # 发码形状：窗口类是 RTL 自注册的 VB6_MSCOMM（不是 OCX 宿主）、设计期 Init 一把带齐、
    # 事件是“注册回调”那一形（没有 WM_COMMAND 那条路可走）。
    Test-EmitcShape "ms_emitc_native" @("$Tests\ctrlmscomm\MsCommApp.vbp") @(
        '"VB6_MSCOMM", "",',
        'vb6_RegisterMsCommClass((void*)hInstance);',
        'vb6_MsComm_Create((void*)vb6_hwnd_MSComm1);',
        'vb6_MsComm_SetSettings((void*)vb6_hwnd_MSComm1, L"9600,N,8,1");',
        'vb6_MsComm_SetEventHandler((void*)vb6_hwnd_MSComm1, 0, (void*)vb6_MSComm1_OnComm); }')

    # ---- C30-3: MaskEdBox（原生 EDIT + RTL 掩码引擎）----
    # 这一件钉的是**每一种掩码字符**至少一条断言（计划书 C30-3 那一格的口径）：
    #   MK1  Text 带固定符 / ClipText 只数字 / Mask 原样回读
    #   MK2  非法字符不落盘（字母进不了数字位）
    #   MK3  固定符（括号 / 空格 / 连字符）与可选位 9
    #   MK4  >  强制大写      MK5  <  强制小写
    #   MK6  ?  可选字母（收不了的字符继续找后面的输入位）
    #   MK7  #  接受正负号    MK8  \  转义固定符
    #   MK9  &  任意字符必填  MK10 PromptChar / MK11 PromptInclude
    #   MK12 ClipText 赋值回灌成带格式的 Text；MK13 SelStart/SelLength/SelText（显示坐标）
    # 判据刻意全是 ASCII：Debug.Print 出去的是 GBK 控制台字节，中文 needle 换个 locale 必红。
    $mkNeedles = @(
        "MK1-date=31/12/2025|31122025|00/00/0000",
        "MK2-bad=12/34/____|1234",
        "MK3-phone=(010) 123-4567",
        "MK4-upper=ABC-123456",
        "MK5-lower=ab",
        "MK6-opt=_5",
        "MK7-sign=+7",
        "MK8-esc=A7",
        "MK9-any=a#",
        "MK10-prompt=**",
        "MK11-noincl=|0",
        "MK12-clip=01/01/2026",
        "MK13-sel=31|0",
        # MK14 = Change 事件面：MaskEdBox 是 EDIT 类窗口，EN_CHANGE(768) 走 WM_COMMAND。
        # 计数在 mDate 被反复赋值后必然 > 0；漏登枚举/派发两处表时这一行是 False。
        "MK14-chg=True",
        "MASKED-DONE")
    Test-Vbp "ctrlmaskedbox" "$Tests\ctrlmaskedbox\MaskApp.vbp" $mkNeedles -ExpectExitCode 0
    Test-Vbp "ctrlmaskedbox_x86" "$Tests\ctrlmaskedbox\MaskApp.vbp" $mkNeedles -Arch "x86" -ExpectExitCode 0
    # 发码形状：窗口类是 Win32 的 EDIT（不是 OCX 宿主）、设计期 Init 一把带齐四参、
    # Text 读写都走掩码引擎（直接 GetWindowText 拿到的是带提示符的显示串）。
    Test-EmitcShape "mk_emitc_native" @("$Tests\ctrlmaskedbox\MaskApp.vbp") @(
        '"EDIT", "",',
        'vb6_MaskEd_Init((void*)vb6_hwnd_mDate, (void*)L"00/00/0000", (void*)L"_", 1, NULL);',
        'vb6_MaskEd_SetText(vb6_hwnd_mDate, vb6_BSTR_FromStr(L"31122025"));',
        'vb6_MaskEd_GetClipText(vb6_hwnd_mDate)  /* ctrl prop read */')

    # ---- C30-2: TabStrip（原生 SysTabControl32 复刻）----
    # 这一件钉三面：
    #   ① Tabs 集合（Add/Remove/Clear、1 基下标、Key 与 Caption 回读）——TS1..TS6/TS10；
    #   ② 类型与几何面（Count/Index 是 Long、Caption 是 String；Client* 是**页区**不是整窗）
    #      ——TS7/TS8；
    #   ③ 三条行为位（MultiRow/HotTracking/ShowTips）的运行期回读 ——TS9。
    # 不钉事件：TabStrip.Click 走通用子类（WM_LBUTTONUP），要真鼠标 —— 那一面在
    # tools/tabstrip_manual + .build/probe/verify_tab.ps1，读数见 README。
    # 判据刻意全是 ASCII：Debug.Print 出去的是 GBK 控制台字节，中文 needle 换个 locale 必红。
    # TS3/TS5/TS6 因此钉“相等”（True/False）+ 长度，而不是“出现过”。
    $tsNeedles = @(
        "TS1-tabs=3", "TS2-sel=1",
        "TS3-cap=True/True/True", "TS3-len=2/2/2",
        "TS4-key=k1",
        "TS5-add=4/True",
        "TS6-rm=3/True/True",
        "TS7-type=Long/String",
        "TS8-client=300x176",
        "TS9-flags=False/True/True",
        # C30-2 收尾三面（不补全就无法按 VB 语法跑）：
        #   TS11/TS12 = 集合链**当内建函数实参 / 子过程实参**（改前 438）；
        #   TS13/TS14/TS15 = 写侧 Caption/Key/Image/Selected/SelectedItem.Index；
        #   TS16/TS17 = Remove 的选中项语义（删前面的不跳页、删当前的选下一位）。
        "TS11-arg=3/1", "TS12-sub=1",
        "TS13-wcap=True/True/0",
        "TS14-wsel=2/2", "TS15-selset=1",
        "TS16-rmkeep=2/2/True", "TS17-rmcur=1/1",
        # 控件数组元素上的链式读/写（句柄走 vb6_CtrlArr_GetAt）+ ToolTipText 往返
        "TS18-arr=1/True/True", "TS19-tip=True/True",
        "TS10-clear=0/0",
        "TABSTRIP-DONE")
    # ExpectExitCode 0 是这一批的硬刑：TS10 第一版就死在 438 —— 输出前九行全在、
    # 只少最后两行，光看 needle 会以为是“少一行”。退出码第 438 那一下才是一耳光的。
    Test-Vbp "ctrltabstrip" "$Tests\ctrltabstrip\TabApp.vbp" $tsNeedles -ExpectExitCode 0
    Test-Vbp "ctrltabstrip_x86" "$Tests\ctrltabstrip\TabApp.vbp" $tsNeedles -Arch "x86" -ExpectExitCode 0
    Test-EmitcShape "ts_emitc_native" @("$Tests\ctrltabstrip\TabApp.vbp") @(
        '"SysTabControl32", "",',
        'vb6_TabStrip_Init((void*)vb6_hwnd_TabStrip1, 0, 1, 1);',
        # Add 的八枚形参序：(hwnd, index, key, cap, image, hasIdx, hasKey, hasImg)。
        # 第一格 `0, …, -1, 0, 1, 0` 就是「index 与 image 省略」的编码，不是“默认值 0”。
        'vb6_TabStrip_TabsAdd((void*)vb6_hwnd_TabStrip1, 0, (void*)(vb6_BSTR_FromStr(L"k1")), (void*)(vb6_BSTR_FromStr(L"\u5E38\u89C4")), -1, 0, 1, 0);',
        'vb6_TabStrip_TabsRemove((void*)vb6_hwnd_TabStrip1, (int32_t)(2));',
        # 无实参的 Tabs.Clear 走**语句码头**（cgen_call.cpp），不是表达式码头 ——
        # 这一针钉的就是“那条码头真的接上了”否则钉会回到 vb6_ComCall(…, L"Clear")
        'vb6_TabStrip_TabsClear((void*)vb6_hwnd_TabStrip1);',
        'vb6_TabStrip_GetSelectedIndex((void*)vb6_hwnd_TabStrip1)')
    # C30-2 收尾：链当实参 + 写侧五形（改前这两族分别是 438 与静默无效）。
    # 读侧这一针钉「子过程实参」那条路：形参位直接是 RTL 调用，没有任何
    # vb6_ComGetProp / vb6_ComCallObject 残渣。
    Test-EmitcShape "ts_emitc_chainarg" @("$Tests\ctrltabstrip\TabApp.vbp") @(
        'vb6_ShowIdx(vb6_TabStrip_GetSelectedIndex((void*)vb6_hwnd_TabStrip1));',
        'vb6_CStrLong(vb6_TabStrip_TabsCount((void*)vb6_hwnd_TabStrip1))',
        # 写侧：三枚 Set + Selected 那道真值门（False 不发，VB6 没有“全不选”状态）。
        'vb6_TabStrip_SetTabCaption((void*)vb6_hwnd_TabStrip1, ((int32_t)(1)), (void*)(vb6_BSTR_FromStr(L"\u65391")));',
        'vb6_TabStrip_SetTabKey((void*)vb6_hwnd_TabStrip1, ((int32_t)(1)), (void*)(vb6_BSTR_FromStr(L"kk1")));',
        'vb6_TabStrip_SetTabImage((void*)vb6_hwnd_TabStrip1, ((int32_t)(1)), (int32_t)(0));',
        'vb6_TabStrip_SetSelectedIndex((void*)vb6_hwnd_TabStrip1, (int32_t)(1));  /* TabStrip.SelectedItem.Index */')
    # C30-2 收尾之二：控件数组元素（句柄 = vb6_CtrlArr_GetAt）+ ToolTipText 往返。
    # 这两针钉的是“方法调用那条**文本**通道也认数组元素”—— 它曾经只认 vb6_hwnd_
    # ⇒ arrTab(0).Tabs.Add 直接发成 vb6_ComCall(HWND, …) → 真跑 438。
    Test-EmitcShape "ts_emitc_arr" @("$Tests\ctrltabstrip\TabApp.vbp") @(
        'vb6_TabStrip_TabsAdd((void*)vb6_CtrlArr_GetAt(&vb6_arr_arrTab, 0), 0, (void*)(vb6_BSTR_FromStr(L"a0")), (void*)(vb6_BSTR_FromStr(L"A0")), -1, 0, 1, 0);',
        'vb6_TabStrip_SetTabCaption((void*)vb6_CtrlArr_GetAt(&vb6_arr_arrTab, 1), ((int32_t)(1)), (void*)(vb6_BSTR_FromStr(L"B1")));',
        'vb6_TabStrip_SetTabToolTipText((void*)vb6_CtrlArr_GetAt(&vb6_arr_arrTab, 1), ((int32_t)(2)), (void*)(vb6_BSTR_FromStr(L"tip2")));',
        'vb6_BSTR_Assign(&c1, vb6_TabStrip_GetTabToolTipText((void*)vb6_CtrlArr_GetAt(&vb6_arr_arrTab, 1), ((int32_t)(2))));')
    # 账 #468 §B164: 拼接站**自己**放掉左操作数（那一枚左操作数是「整枚就是一个 owned BSTR 档的 mint」
    #   ⇒ 那一站的发法从 Concat 变成 ConcatFree：值一个字没变，只是那一枚终于有人放了）⇒ 这几针随刀改钉。
    Test-EmitcShape "sl_emitc_native" @("$Tests\ctrlslider\SlidApp.vbp") @(
        '"msctls_trackbar32", "",',
        '1409351681L, 0L,',                                        # 横杆: TBS_AUTOTICKS, 无 TBS_VERT
        '1409351683L, 0L,',                                        # 竖杆: 多挂 TBS_VERT(0x2)
        'vb6_Slider_Init((void*)vb6_hwnd_sld1, -999, -999, -999, -999, -999, 10L, -999, -999, -999);',
        'vb6_Slider_Init((void*)vb6_hwnd_sld4, 10L, 100L, 42L, 2L, 8L, 5L, 20L, 60L, -1L);',
        'vb6_Slider_Init((void*)vb6_hwnd_sld5, -999, -999, -999, -999, -999, -999, -999, -999, -999);',
        'vb6_Slider_SetOrientation(vb6_hwnd_sld1, 1);',
        'vb6_Slider_TravelIsVert(vb6_hwnd_sld2',
        # SL-b: 运行期值面 setter/getter 直发控件, 没有一格自存
        'vb6_Slider_SetMax(vb6_hwnd_sld4, 40);',
        'vb6_Slider_SetSelectRange(vb6_hwnd_sld4, 0);',
        'vb6_CStrLong(vb6_Slider_GetMin(vb6_hwnd_sld4',
        'vb6_CStrBool(vb6_Slider_GetSelectRange(',
        # C29-SL-e: 归到 String 档之后 CStr 被折掉，两条读侧直接用 getter
        'vb6_BSTR_ConcatFree(vb6_BSTR_FromStr(L"SE1-tip="), vb6_GetToolTipText(vb6_hwnd_sld3)',
        'vb6_BSTR_ConcatFree(vb6_BSTR_FromStr(L"SE2-tag="), vb6_GetControlTag(vb6_hwnd_sld3)',
        'vb6_SetToolTipText((void*)vb6_hwnd_sld5, L"dtip");',
        'vb6_SetControlTag((void*)vb6_hwnd_sld5, L"dtag");'                  # #124 那条布尔口径
        # C29-SL-h: 设计期那一条 TickStyle=2 必须出现在**创建参数**里（1409286145 那枚是
        # TBS_AUTOTICKS，多挂 TBS_BOTH=0x8 才是 1409286153）—— 只写自存不算下发到窗口。
        # 读侧走 CStrLong（登记成 Long 档 ⇒ CStr 不再被折成 Variant 那一趟）；写侧直接 setter。
        '1409351689L, 0L,',
        'vb6_Slider_SetTickStyle(vb6_hwnd_sld3, 2);',
        'vb6_Slider_SetTickStyle(vb6_hwnd_sld3, 9);',
        'vb6_CStrLong(vb6_Slider_GetTickStyle(vb6_hwnd_sld3',
        'vb6_intrSlider_GetNumTicks(vb6_hwnd_sld3',
        'vb6_Slider_ChannelTop(vb6_hwnd_sld3',
        # 容器里那枚滑杆的创建参数: 1342177280(BASE, 一位不挂) + 0x5 = TBS_AUTOTICKS|TBS_TOP
        '1342242821L, 0L,',
        # C29-SL-i: 三条 Sel 面各钉一枚形状，外加设计期那一对折出来的 Init 参数
        # （BASE 上那一条第 9 参是 -999 —— SelLength 整条被丢，读回来是空区段）。
        'vb6_intrSlider_ClearSel((void*)vb6_hwnd_sld4)',
        'vb6_Slider_SetSelLength(vb6_hwnd_sld4, 10)',
        'vb6_CStrLong(vb6_Slider_GetSelLength(vb6_hwnd_sld4',
        'vb6_Slider_Init((void*)vb6_hwnd_sld6, -999, -999, -999, 1L, -999, -999, 25L, 40L, -1L);',
        # SJ-j: 证人走登记过的那条 getter（不再被折成「装箱 + 转数值」那一趟）。
        'vb6_ToolTipRegistered(vb6_hwnd_sld3',
        # C29-SL-k: 派发里那一条**只发一次、不按控件展开**（RTL 里按类名筛掉 ScrollBar），
        # 再加 Text / TextPosition 的读写与一条证人。
        'vb6_Slider_BubbleNotify(scrollHwnd, scrollCode, HIWORD(wParam));',
        'vb6_Slider_SetText(vb6_hwnd_sld3',
        'vb6_Slider_SetTextPosition(vb6_hwnd_sld3, 1);',
        'vb6_Slider_BubbleVisible(vb6_hwnd_sld3',
        'vb6_Slider_BubbleText(vb6_hwnd_sld3',
        # C29-SL-l: 两条码头共用一张表 ⇒ 带括号与不带括号都发同一条专桩（裸形多一条注释）。
        'vb6_SetControlFocus((void*)vb6_hwnd_sld5);  /* setfocus */',
        'vb6_SetControlFocus((void*)vb6_hwnd_sld6);',
        'vb6_intrSlider_ClearSel((void*)vb6_hwnd_sld4);  /* clearsel */',
        # C29-SL-m: With 那一帧的接收者就是入口那枚 HWND（两形都走 pendingChainObj_ 协议）。
        'vb6_SetControlFocus((void*)_vb6_with_0);',
        'vb6_intrSlider_ClearSel((void*)_vb6_with_2);',
        # C29-SL-o（账 #83 的 Slider 半边）: 容器子控件那条创建路以前**压根不发这一条**
        # ⇒ 这里没有可禁的反面形状（BASE 的 emit 里 sld7 只有 CreateControl 那一行），
        # 红的是这一条正向针 + 三条真跑读数（A/B 实测见 029 那格）。第 9 参是 35L：
        # .frm 只写 SelStart=20 + SelLength=15，终点由同一处出口折出来。
        'vb6_Slider_Init((void*)vb6_hwnd_sld7, 10L, 100L, 42L, 2L, 8L, 5L, 20L, 35L, -1L);',
        # C29-SL-p: 写侧形状没动（发码面看不出这次改的是**读侧自存**），钉这一条是防有人把
        # 请求值又改成按窗口反算的那一支；证人那条读侧必须是登记过的专桩。
        'vb6_SetControlFontSize(vb6_hwnd_txtF, 26);',
        'vb6_ControlFontPixelHeight(vb6_hwnd_txtF',
        # C29-SL-q（账 #154）: 设计期字体三条形状 —— 顶层两条（Size + Name）、容器那一条（Size）。
        # Name 走新的 W 支（`.frm` 里的字体名在生成码里是 C 字面量，不是 BSTR，喂给上面那支
        # 会让 SysStringLen 去量字面量之后的内存）；发序是先 Size 后 Name（Name 那支在窗口没有
        # 字体时先造 -13 的底子，反过来会把字号盖掉）。
        'vb6_SetControlFontSize((void*)vb6_hwnd_txtH, 20.000000f);  /* design FontSize */',
        'vb6_SetControlFontNameW((void*)vb6_hwnd_txtH, L"Arial");  /* design FontName */',
        'vb6_SetControlFontSize((void*)vb6_hwnd_txtI, 20.000000f);  /* design FontSize */',
        # 读侧 String 档：与 ToolTipText / Tag 同一形状（直接进 Concat，不再装箱）。
        'vb6_BSTR_ConcatFree(vb6_BSTR_FromStr(L"SQ1-dt="), vb6_GetControlFontName(vb6_hwnd_txtH)'
    )
    # C29-SL-c: 事件派发那一段的形状。钉的是"认来源的那枚句柄 + 分流那一档"这一整对 ——
    # Slider 与 ScrollBar 共用一扇 case WM_HSCROLL/WM_VSCROLL 的门，写错句柄比对比就是静默不派发。
    Test-EmitcShape "sl_emitc_events" @("$Tests\ctrlslider\SlidApp.vbp") @(
        # C29-SL-n（账 #141）: 「装不装」三份表共用一处判据之后, 只挂 `_DblClick` 的控件
        # 也会被子类化并在退出时拆掉（以前 arm 生成了却没人 install = 处理器永不触发）。
        # 两形各钉一条: 带 Cancel 的按声明签名发 `fn(&vb6_dblcancel)`, 无参声明仍发 `fn()`。
        'vb6_InstallControlSubclass((void*)vb6_hwnd_sld8, (void*)vb6_ctrl_subproc_sld8);',
        'vb6_RemoveControlSubclass((void*)vb6_hwnd_sld8);',
        'int16_t vb6_dblcancel = 0; extern void vb6_sld8_DblClick(int16_t*); vb6_sld8_DblClick(&vb6_dblcancel);',
        'extern void vb6_sld6_DblClick(); vb6_sld6_DblClick();',
        'case WM_HSCROLL:',
        'if (scrollHwnd == (void*)vb6_hwnd_sld1) {',
        'if (scrollHwnd == (void*)vb6_hwnd_sld2) {',   # 竖杆接的是同一扇门（发的是 WM_VSCROLL）
        'vb6_Slider_FireChange((void*)vb6_hwnd_sld1)',
        'if (scrollCode == 4 || scrollCode == 5)',
        'vb6_Slider_SimNotify((void*)vb6_hwnd_sld1, 5, 40)',
        'vb6_Slider_SimNotify((void*)vb6_hwnd_sld2, 5, 30)',
        # C29-SL-d: 常规事件那三档 arm + 「只有 Click 处理器也照样装子类化」那一步。
        # 装不装是第二份判据（frame_menu 那一趟），原先漏了 _Click ⇒ arm 发出来没人送消息。
        'if (msg == WM_LBUTTONUP) { extern void vb6_sld6_Click(); vb6_sld6_Click(); }',
        'if (msg == WM_LBUTTONDBLCLK) { extern void vb6_sld6_DblClick(); vb6_sld6_DblClick(); }',
        'if (msg == WM_KEYDOWN) {',
        'vb6_InstallControlSubclass((void*)vb6_hwnd_sld6, (void*)vb6_ctrl_subproc_sld6);',
        'vb6_Slider_SimStdEvent((void*)vb6_hwnd_sld6, 2, 37)',
        'if (msg == WM_SETFOCUS) { extern void vb6_sld6_GotFocus(); vb6_sld6_GotFocus(); }',
        'if (msg == WM_KILLFOCUS) { extern void vb6_sld6_LostFocus(); vb6_sld6_LostFocus(); }',
        # sld3 只挂着 GotFocus 一条处理器 —— 装与拆那两份表也得认它（同一句判据有三份）
        'if (msg == WM_SETFOCUS) { extern void vb6_sld3_GotFocus(); vb6_sld3_GotFocus(); }',
        'vb6_InstallControlSubclass((void*)vb6_hwnd_sld3, (void*)vb6_ctrl_subproc_sld3);',
        'vb6_RemoveControlSubclass((void*)vb6_hwnd_sld3);',
        'vb6_Slider_SimStdEvent((void*)vb6_hwnd_sld6, 4, 0)',
        'if (msg == WM_LBUTTONUP) { extern void vb6_sld2_Click(); vb6_sld2_Click(); }',
        'vb6_InstallControlSubclass((void*)vb6_hwnd_sld2, (void*)vb6_ctrl_subproc_sld2);'
    )
    Test-EmitcAbsent "sl_emitc_no_com_fallback" @("$Tests\ctrlslider\SlidApp.vbp") @(
        'vb6_ComGetProp(vb6_hwnd_sld1',      # 兜底那条"拿 HWND 当 IDispatch"不许回来
        'vb6_ComSetProp(vb6_hwnd_sld1',
        'vb6_ComGetProp(vb6_hwnd_sld4',      # 值面同样不许回来
        # SL-c: 判据方法一旦被 axSlotObj 那支先吃掉，就编成「取 SimNotify 属性 + Item 下标」
        # —— 编得过、跑起来什么都不发（C29-8c 实测踩过）。
        'vb6_ComGetObjectProp(vb6_hwnd_sld1, L"SimNotify")',
        'vb6_ComCall(vb6_hwnd_sld1, L"SimNotify"',
        # C29-SL-d: 同一条坑的第二枚判据方法（SimStdEvent）。
        'vb6_ComGetObjectProp(vb6_hwnd_sld6, L"SimStdEvent")',
        # C29-SL-e: 改之前的两条形状（BASE 上逐条命中，所以这两条反向针能红）
        'vb6_CStr(vb6_VariantFromValue(vb6_GetToolTipText',
        'vb6_CStr(vb6_VariantFromValue(vb6_GetControlTag',
        'vb6_SetControlTag((void*)vb6_hwnd_sld1',   # 账 #142: Tag="" 不发
        'vb6_ComCall(vb6_hwnd_sld6, L"SimStdEvent"',
        # C29-SL-h: TickStyle / GetNumTicks / ChannelTop 三条登记之前全部落到那扇兜底门
        # —— 拿裸 HWND 当 IDispatch：编得过、跑得动、什么都不发生（BASE 实测逐条命中）。
        'vb6_ComGetProp(vb6_hwnd_sld3, L"TickStyle")',
        'vb6_ComSetProp(vb6_hwnd_sld3, L"TickStyle"',
        'vb6_ComGetIntProp(vb6_hwnd_sld3, L"GetNumTicks")',
        'vb6_ComGetIntProp(vb6_hwnd_sld3, L"ChannelTop")',
        # C29-SL-i: 没登记之前 SelLength 走属性兜底、ClearSel 走方法兜底 —— 三条在 BASE 上
        # 逐条命中，在 NEW 上归零。（第四条候选 vb6_ComGetObjectProp(..., L"ClearSel") 在
        # BASE 上本来就不出现，方法那一形落的是 vb6_ComCall，所以不拿来当针。）
        'vb6_ComGetProp(vb6_hwnd_sld4, L"SelLength")',
        'vb6_ComSetProp(vb6_hwnd_sld4, L"SelLength"',
        'vb6_ComCall(vb6_hwnd_sld4, L"ClearSel"',
        'vb6_ComGetProp(vb6_hwnd_sld3, L"ToolTipRegistered")',
        'vb6_ComGetProp(vb6_hwnd_sld7, L"TickStyle")',
        # C29-SL-k: Text / TextPosition / 三条证人在登记之前全落那扇兜底门（BASE 逐条命中）。
        # 注意 Text 那支在 BASE 上回的是**字符串属性读**，串照样拿得到 —— 所以红的是气泡
        # 那三条，不是 SK1。
        'vb6_ComGetStringProp(vb6_hwnd_sld3, L"Text")',
        'vb6_ComSetProp(vb6_hwnd_sld3, L"Text"',
        'vb6_ComGetProp(vb6_hwnd_sld3, L"BubbleVisible")',
        'vb6_ComGetStringProp(vb6_hwnd_sld1, L"BubbleText")',
        # C29-SL-l: SetFocus 两形在登记之前**都**落这扇兜底门（BASE 逐条命中，NEW 归零）。
        # 不带括号那一形落的是语句路那条，带括号那一形落的是表达式路那条 —— 只接一头
        # 就会留一条「编得过、跑了、什么都没发生」，本线踩过三次。
        'vb6_ComCall(vb6_hwnd_sld5, L"SetFocus"',
        'vb6_ComCall(vb6_hwnd_sld6, L"SetFocus"',
        # C29-SL-q: `FontName` 归到 String 档之前的那支装箱 —— 打印面先装箱再 CStr，打出来是空串，
        # 而 `Len(...)` 那一面直接拿指针、答得对（"Consolas" 读出 8），所以这条旧坏一直没被看见。
        'vb6_CStr(vb6_VariantFromValue(vb6_GetControlFontName(',
        # C29-SL-p: 证人没登记之前，`txtF.FontPixelHeight` 落的就是这扇兜底门 —— 拿裸 HWND 当
        # IDispatch 问它要一个不存在的属性（BASE 实测逐字命中，NEW 归零 ⇒ 这条反向针能红）。
        'vb6_ComGetIntProp(vb6_hwnd_txtF, L"FontPixelHeight")',
        'CoCreateInstance'
    )

    # ai/029:429 + Fix 161d —— 源码面双保险: 生成串里不得再出现"指针返回函数被当数值"。
    # (这一条原先被放在 bas 段, 现挪到 vbp 段与其余 Test-Emitc* 同段 —— 它一直在 PASS,
    #  只是归属类别与惯例不一致; 挪动后由 vbp job 执行。)
    Test-EmitcAbsent "cp_emitc_no_ptr_as_num" @("$Tests\ctrlprop\PropApp.vbp") @(
        '(int32_t)(vb6_ComGetStringProp(',        # Not / 取负那条的 cast
        '(int32_t)(vb6_ComGetObjectProp(',
        '_vb6_select_0 = vb6_ComGetStringProp(',  # Select Case 的 int32_t temp 那条
        '_vb6_select_0 = vb6_ComGetObjectProp('
    )

    # Fix 161e: MsgBox 首参是**数值**时必须转字符串 (VB6 隐式转换: MsgBox 7 就显示 "7")。
    # 此前 cgen_expr_call_conv_output.inc 只包装了 COM 读 / Variant 两类形态，纯数值
    # (Len(...) 返回值 / 数值变量 / 字面量 / 算术表达式 / 浮点 / 布尔) 一条都没包
    # ⇒ int32_t(double/bool) 直接当 BSTR 指针传给 vb6_MsgBox1 ⇒ **弹窗是空的**
    # (地址 7、123 不可读; 真读得到时显示的也是垃圾)。修复: 未被认领的形态统一过
    # wrapToBSTR (cgen_expr_binary_util.cpp:81)，它按 inferExprType 分流且 String 原样返回。
    # ⚠ 判据走**源码面**而非运行时: MsgBox 是模态 MessageBoxW，无头环境会阻塞线程
    #   (见本文件上面那条注释「运行中弹 MsgBox 的用例需获得前台焦点」)。
    #   所以 tests/msgbox_num.bas 只喂 --emit-c，不登记为运行用例。
    Test-EmitcShape "mb_emitc_num_wrapped" @("$Tests\msgbox_num.bas") @(
        # 账 #465 §B164: MsgBox 那一格现造的带权临时量现在**提了名**（BSTR _own_N = ...; 实参换成
        # _own_N; 语句末按档收回）—— 转换本身（vb6_CStrLong / vb6_CStrDbl / vb6_CStrBool）没变，
        # 只是落进了临时量的声明里 ⇒ 钉的形状改成「声明 + 引用」两枚。
        'if (_eg0 == vb6_ErrSerial()) { _ag1 = vb6_CStrLong(vb6_Len(_own_1)); }',   # Len 整数值: 实参可 raise ⇒ 先提 _ag1
        'vb6_MsgBox1(_ag1)',
        'BSTR _own_2 = vb6_CStrLong(n);',         # 整值变量
        'vb6_MsgBox1(_own_2)',
        'BSTR _own_3 = vb6_CStrLong(123);',       # 整值字面量
        'vb6_MsgBox1(_own_3)',
        'BSTR _own_4 = vb6_CStrLong((n + 1));',   # 整值表达式
        'vb6_MsgBox1(_own_4)',
        'BSTR _own_5 = vb6_CStrDbl(d);',          # 浮点
        'vb6_MsgBox1(_own_5)',
        'BSTR _own_6 = vb6_CStrBool(b);',         # 布尔
        'vb6_MsgBox1(_own_6)',
        'vb6_MsgBox1(s)'                        # 标识符: 保持原样, 不多包装
    )
    Test-EmitcAbsent "mb_emitc_no_bare_num" @("$Tests\msgbox_num.bas") @(
        'vb6_MsgBox1(vb6_Len(',    # 裸数值函数返回值
        'vb6_MsgBox1(n)',          # 裸数值变量
        'vb6_MsgBox1(123)',        # 裸字面量
        'vb6_MsgBox1((n + 1))',    # 裸算术表达式
        'vb6_MsgBox1(d)',          # 裸浮点
        'vb6_MsgBox1(b)'           # 裸布尔
    )
    # 账 #490 §B178: MsgBox 的 RTL 原型此前只有三参 (prompt, buttons, title), 而 VB6 全签名是
    #   五参 (多 helpfile / context) —— 四/五参形 (语料 10 处真调用) 递进去是**静默多递**
    #   (本机 cl 不报), 且第 4/5 位没有形参类型 ⇒ Variant 直接进 BSTR 槽。原型扩到五参之后,
    #   两/三/四参的**缺位要补齐** (NULL/0), 五参原样。判据仍是源码面 (见上面那条注释)。
    Test-EmitcShape "mb_emitc_full_arity" @("$Tests\msgbox_num.bas") @(
        'vb6_MsgBox(s, sty, NULL, NULL, 0)',      # 两参 → 补到五参
        'vb6_MsgBox(s, sty, ttl, NULL, 0)',       # 三参 → 补到五参
        'vb6_MsgBox(s, sty, ttl, hlp, 0)',        # 四参 → 补到五参
        'vb6_MsgBox(s, sty, ttl, hlp, ctx)',      # 五参 → 原样
        'BSTR _own_7 = vb6_VariantToString(v);'   # helpfile 位是 Variant ⇒ 走转换, 不裸进 BSTR 槽
    )
    Test-EmitcAbsent "mb_emitc_no_overpass" @("$Tests\msgbox_num.bas") @(
        'vb6_MsgBox(s, sty, NULL)',        # 改前: 两参只补到三参
        'vb6_MsgBox(s, sty, ttl)',         # 改前: 三参 (原型刚好三参, 但四/五参就多递)
        'vb6_MsgBox(s, sty, ttl, hlp)',    # 改前: 四枚实参进三参原型 = 多递
        'vb6_MsgBox(s, sty, ttl, v, ctx)'  # 改前: Variant 裸进 BSTR 槽
    )
    # 富贵竹合并 FIX-002: Lexer 的 isAlpha/isAlphaNumeric 只认 ASCII, UTF-8 中文标识符
    #   首字节落进 default 分支 ⇒ VB1005「意外字符」(最小夹具修前 60 个错)。
    #   钉两枚: 中文过程名能进 vb6_Main 的调用点 + 中文串字面量按 Unicode 转义落地。
    Test-EmitcShape "fgz_fix002_cn_ident" @("$Tests\fgz_fix002\fgz_cn_ident.bas") @(
        'void vb6_Main(void)',
        '\u4E2D\u6587\u503C'
    )
    # 富贵竹合并 FIX-003: expectEndOfStatement 只消费第一个冒号, `A = 1:: B = 2`
    #   的第二个冒号残留给 parseStatement 命中 default ⇒ VB2002 (修前 2 个错)。
    #   正例钉「两条赋值都落地」, 负控钉「单冒号语义不变」。
    Test-EmitcShape "fgz_fix003_colon_empty_stmt" @("$Tests\fgz_fix003\fgz_colon.bas") @(
        'vb6_BSTR_AssignMove(&Ms, vb6_BSTR_FromStr(L""));',
        'Ms_Save = (-9999);'
    )
    Test-EmitcShape "fgz_fix003_colon_control" @("$Tests\fgz_fix003\fgz_colon_control.bas") @(
        'void vb6_Main(void)'
    )
    # 富贵竹合并 ICE-001: .frm 属性里的 frx 引用名是 UTF-8 窄串, 直接喂给
    #   path::operator/(std::string) 被 MSVC STL 按 ACP(936) 解释, 中文序列非法 ⇒
    #   filesystem_error 无人接 ⇒ 编译器 ICE。修法是走 utf8ToPath 转宽路径再拼。
    #   夹具用文档点名的「创」(E5 88 9B, 88 不是合法 CP936 trail byte) 作文件名。
    Test-EmitcShape "fgz_ice001_frx_utf8_name" @("$Tests\fgz_ice001\FgzIce001.vbp") @(
        '#include <stdint.h>',
        'vb6_mod_FrmCnU_init'
    )
    # 富贵竹合并 FIX-007: frx 图片数组是 C 文件作用域 const, 默认外链接全局符号
    #   (刻意不用 static —— 见 bytesToHexArray 注释, 否则会被每个 include .h 的 TU
    #   各物化一份)。旧命名只带控件名, 两个窗体各放一个同名 Image1 就发两份
    #   vb6_frx_pic_Image1 定义 ⇒ LNK2005。夹具 = 双窗体 + 同名 Image1 + 合法 frx
    #   Picture, 钉两枚带窗体名前缀的定义/引用; 反面钉旧裸名连声明都不许残留。
    Test-EmitcShape "fgz_fix007_frx_form_prefix" @("$Tests\fgz_fix007\FgzFrx7.vbp") @(
        'vb6_frx_pic_FrxFormA_Image1',
        'vb6_frx_pic_FrxFormB_Image1'
    )
    Test-EmitcAbsent "fgz_fix007_frx_no_bare_name" @("$Tests\fgz_fix007\FgzFrx7.vbp") @(
        'vb6_frx_pic_Image1[]',
        'vb6_frx_pic_Image1_size'
    )
    # 富贵竹合并 FIX-010: PictureBox / Image 建的是 STATIC 类窗口，不带 SS_NOTIFY 时
    #   在 WM_NCHITTEST 上答 HTTRANSPARENT，鼠标消息交给父窗口 ⇒ 挂在控件上的子类化
    #   WndProc 一条 WM_LBUTTONDOWN/UP 都收不到。两张样式表（顶层 ctrl_style_apply.inc
    #   与容器子控件的 cgen_util_ctrl.cpp::controlTypeStyleBits）必须同口径，故正例
    #   覆盖两条创建路，反面钉三枚旧裸常量。
    #   注: 富贵竹原补丁还把设计期颜色发射搬进 emitDesignerStyleProps，本分支已由
    #   「两条创建路各发一份」解决（容器内 Label 的 design BackColor 实测在），照搬
    #   只会重复发码 ⇒ 只移植样式位与 Timer 晚绑定两半。
    Test-EmitcShape "fgz_fix010_picture_ssnotify" @("$Tests\fgz_fix010\FgzFix010.vbp") @(
        '1417675534L, 65536L,',    # 顶层 PictureBox（picTop / picBox 两处）
        '1409286926L, 0L,',        # 顶层 Image（imgTop）
        '1342178062L'              # 容器子控件 Image（imgIn，第二条创建路）
    )
    Test-EmitcAbsent "fgz_fix010_no_old_style" @("$Tests\fgz_fix010\FgzFix010.vbp") @(
        '1417675278L',
        '1409286670L',
        '1342177806L'
    )
    # FIX-010 后半: Timer 的晚绑定 Enabled / Interval。裸名 `Timer1.Enabled = True`
    #   如今直接发 vb6_SetTimerEnabled，测不到 RTL；夹具用 Object 变量强制
    #   vb6_ComSetProp(t, L"Enabled"/L"Interval") → vb6_Host_SetProp。
    Test-EmitcShape "fgz_fix010_timer_latebound" @("$Tests\fgz_fix010\FgzFix010.vbp") @(
        'vb6_ComSetProp(t, L"Interval", vb6_ComPackInt(50))',
        'vb6_ComSetProp(t, L"Enabled", vb6_ComPackBool((-1)))'
    )
    # 运行判据（能红）: 钉「晚绑定写入能读回」这一对，不经过消息循环。
    #   t.Interval=50 / t.Enabled=False 走 vb6_ComSetProp → vb6_Host_SetProp 的
    #   VB6_TIMER 分派 → vb6_SetTimerInterval / vb6_SetTimerEnabled（写窗口属性）；
    #   裸名 Timer1.Interval / Timer1.Enabled 读侧读的正是那两枚属性。
    #   A/B 实测（同一枚 C3.exe，只换 RTL 分派）:
    #     修前 F10-IVAL=0  F10-EN0=True  （且报 C3_HOST_MEMBER_MISS site=SetProp
    #                                     name="Interval" cls=VB6_TIMER）
    #     修后 F10-IVAL=50 F10-EN0=False
    #   ⚠ 不用 F10-TICKS=3 当 GA 判据：CI 上生成的 Timer 事件不投递（loaded=1 ticks=0），
    #   而同一枚 CI 构建的 C3.exe 拿到本机跑就是 F10-TICKS=3。
    #   历史：前三轮 GA 这两针恒读修前值 (IVAL=0/EN0=True)，真因是 CI 带 -Incremental 而
    #   objcache 的 collectLocalIncludes 只收 .h 结尾的本地 include ⇒ 函数体片段
    #   uc_hostmodel_setprop.inc 不进键 ⇒ 复用旧 uc_hostmodel.obj。当时在此处临时
    #   $IncArg = @() 关增量绕过；objcache 依赖跟踪修好后 guard 已撤，两针重新与 CI 其余
    #   用例同走 -Incremental，本身就是「.inc 进键」的运行期回归针（另见 Test-ObjCache 的
    #   frag 读数判据）。同源三坑：ninja 不跟踪函数体 .inc、富贵竹 T4 要 touch cgen_form.cpp、
    #   objcache 不认 .inc —— 前两条属构建系统，第三条已在编译器侧修好。
    Test-Vbp "fgz_fix010_timer_run" "$Tests\fgz_fix010\FgzFix010.vbp" @("F10-IVAL=50", "F10-EN0=False")
    Test-Vbp "fgz_fix010_timer_run_x86" "$Tests\fgz_fix010\FgzFix010.vbp" @("F10-IVAL=50", "F10-EN0=False") -Arch "x86"
    # 富贵竹 FIX-009 R2: 控件数组事件下标改走运行时窗口属性 (VB6_CtrlArrIndex,
    # 存 si+1); MouseMove 按处理器形参数决定 4/5 实参; 容器子控件数组逐元素装卸。
    # 旧发码的 WM_DESTROY 引用未声明的 vb6_hwnd_<数组名> ⇒ C2065, 由下面的
    # Test-VbpBuild 真编译针钉住。R1 (容器不答 WM_CTLCOLORSTATIC) 当前 dev 已由
    # vb6forms_picture_prop.c:686 修好、T2 (GA_ROOT 转发) 会打回另一会话的
    # TeeChart 活线 ⇒ 两者都不移植。labPlain 是非数组逐字不变的护栏。
    Test-EmitcShape "fgz_fix009_array_runtime_index" @("$Tests\fgz_fix009\FgzFix009.vbp") @(
        'SetPropW((HWND)vb6_sub_hwnd, L"VB6_CtrlArrIndex", (HANDLE)(INT_PTR)(vb6_si + 1))',
        'int16_t vb6_evindex = (int16_t)((INT_PTR)GetPropW(hwnd, L"VB6_CtrlArrIndex") - 1);',
        'vb6_lblItem_MouseMove(&vb6_evindex, &vb6_button, &vb6_shift, &vb6_x, &vb6_y); }',
        'if (vb6_sub_hwnd) vb6_RemoveControlSubclass(vb6_sub_hwnd); } }'
    )
    Test-EmitcAbsent "fgz_fix009_no_compiletime_index" @("$Tests\fgz_fix009\FgzFix009.vbp") @(
        'int16_t vb6_evindex = 0;',
        'vb6_InstallControlSubclass((void*)vb6_CtrlArr_GetAt(&vb6_arr_lblItem, 0),',
        'vb6_RemoveControlSubclass((void*)vb6_hwnd_lblItem);',
        'extern void vb6_lblItem_MouseMove(int16_t*, int16_t*, float*, float*);'
    )
    Test-EmitcShape "fgz_fix009_nonarray_guard" @("$Tests\fgz_fix009\FgzFix009.vbp") @(
        'extern void vb6_labPlain_MouseMove(int16_t*, int16_t*, float*, float*);',
        'if (msg == WM_LBUTTONUP) { extern void vb6_labPlain_Click(); vb6_labPlain_Click(); }'
    )
    Test-VbpBuild "fgz_fix009_array_build" "$Tests\fgz_fix009\FgzFix009.vbp"
    # C30-10 内置正则引擎夹具：判据是**文本 diff**（tests\regexp_native\run_compare.ps1
    # 拿 cscript 跑的真 VBScript.RegExp 逐行对），不进像素/窗口体系；这里只钉"编得过"。
    # 它的第二个作用是 RTL 整体编译面探针 —— RTL 里一个 .c 编不过（比如 CL 版本差异下的
    # 宏/隐式声明），就是所有用户工程全线红，而 C3.exe 自己的构建与 smoke 依然是绿的。
    Test-VbpBuild "regexp_native_build" "$Tests\regexp_native\ReApp.vbp"
    # 富贵竹 FIX-009 §7: 剩下六条转发臂的数组 Index 与 evCallMouseMove 同口径补齐。
    # 判据 = 数组控件 + 处理器首形参名 Index + 形参数够数组版完整签名；
    # 命中时首参传运行时下标 (安装侧 SetPropW(si+1) 读回 -1)。
    # _DblClick 单形参既可能是数组 Index、也可能是非数组 UC/OCX 的 Cancel 出参，
    # 所以必须按首形参名分开；labPlain 六臂是非数组逐字不变的护栏。
    Test-EmitcShape "fgz_fix009_s7_array_index_arms" @("$Tests\fgz_fix009\FgzFix009.vbp") @(
        'extern void vb6_lblItem_MouseDown(int16_t*, int16_t*, int16_t*, float*, float*); vb6_lblItem_MouseDown(&vb6_evindex, &vb6_button, &vb6_shift, &vb6_x, &vb6_y); }',
        'extern void vb6_lblItem_MouseUp(int16_t*, int16_t*, int16_t*, float*, float*); vb6_lblItem_MouseUp(&vb6_evindex, &vb6_button, &vb6_shift, &vb6_x, &vb6_y); }',
        'extern void vb6_lblItem_KeyPress(int16_t*, int16_t*); vb6_lblItem_KeyPress(&vb6_evindex, &vb6_keyascii); }',
        'extern void vb6_lblItem_KeyDown(int16_t*, int16_t*, int16_t*); vb6_lblItem_KeyDown(&vb6_evindex, &vb6_keycode, &vb6_shift); }',
        'extern void vb6_lblItem_KeyUp(int16_t*, int16_t*, int16_t*); vb6_lblItem_KeyUp(&vb6_evindex, &vb6_keycode, &vb6_shift); }',
        'int16_t vb6_evindex = (int16_t)((INT_PTR)GetPropW(hwnd, L"VB6_CtrlArrIndex") - 1); extern void vb6_lblItem_DblClick(int16_t*);',
        'vb6_lblItem_DblClick(&vb6_evindex); }'
    )
    Test-EmitcAbsent "fgz_fix009_s7_no_old_arms" @("$Tests\fgz_fix009\FgzFix009.vbp") @(
        'vb6_lblItem_MouseDown(&vb6_button,',
        'vb6_lblItem_MouseUp(&vb6_button,',
        'vb6_lblItem_KeyPress(&vb6_keyascii); }',
        'vb6_lblItem_KeyDown(&vb6_keycode,',
        'vb6_lblItem_KeyUp(&vb6_keycode,',
        'vb6_lblItem_DblClick(&vb6_dblcancel)',
        'vb6_labPlain_MouseDown(&vb6_evindex,',
        'vb6_labPlain_DblClick(&vb6_evindex'
    )
    Test-EmitcShape "fgz_fix009_s7_nonarray_guard" @("$Tests\fgz_fix009\FgzFix009.vbp") @(
        'extern void vb6_labPlain_MouseDown(int16_t*, int16_t*, float*, float*); vb6_labPlain_MouseDown(&vb6_button, &vb6_shift, &vb6_x, &vb6_y); }',
        'extern void vb6_labPlain_MouseUp(int16_t*, int16_t*, float*, float*); vb6_labPlain_MouseUp(&vb6_button, &vb6_shift, &vb6_x, &vb6_y); }',
        'extern void vb6_labPlain_KeyPress(int16_t*); vb6_labPlain_KeyPress(&vb6_keyascii); }',
        'extern void vb6_labPlain_KeyDown(int16_t*, int16_t*); vb6_labPlain_KeyDown(&vb6_keycode, &vb6_shift); }',
        'extern void vb6_labPlain_KeyUp(int16_t*, int16_t*); vb6_labPlain_KeyUp(&vb6_keycode, &vb6_shift); }',
        'if (msg == WM_LBUTTONDBLCLK) { extern void vb6_labPlain_DblClick(); vb6_labPlain_DblClick(); }'
    )
    # 富贵竹 FIX-004 (账 #610 第340刀): 模块级裸 Dim 改落 AccessLevel::Implicit (= 模块私有)。
    # 修前撞名统计不分 access, 「ModG 的 Public gShared + FrmMain 的 Dim gShared」把唯一
    # 真全局连坐成 static 且无 extern ⇒ ModU 裸名引用 C2065 (本地探针
    # .local/fgz-probes/fix004 实锤)。判据三面:
    #   ① 形状正面: 真 .bas 全局发 extern (ModG.h 段) + 窗体 Dim 副本走影子名宏;
    #   ② 形状反面: 双真 Public 撞名 (ModP/ModQ 的 gDuo) 仍各自 static —— Fix 093b 原意图
    #      (防 LNK2005) 不回退, 两枚定义行都在;
    #   ③ 运行针: F4-GLOBAL=41 (跨模块裸名读真全局) / F4-SHADOW=99 (窗体私有副本不被
    #      全局污染) / F4-LOCAL=5 (局部同名遮蔽且不 #undef 影子宏) / F4-DUO=7 (093b 护栏)。
    Test-EmitcShape "fgz_fix004_public_extern_shadow_macro" @("$Tests\fgz_fix004\FgzFix004.vbp") @(
        'extern int32_t gShared;',
        '#define gShared vb6_shadow_gShared__FrmMain',
        'static int32_t gDuo = 0;'
    )
    Test-Vbp "fgz_fix004_run" "$Tests\fgz_fix004\FgzFix004.vbp" @("F4-GLOBAL=41", "F4-SHADOW=99", "F4-LOCAL=5", "F4-DUO=7")
    Test-Vbp "fgz_fix004_run_x86" "$Tests\fgz_fix004\FgzFix004.vbp" @("F4-GLOBAL=41", "F4-SHADOW=99", "F4-LOCAL=5", "F4-DUO=7") -Arch "x86"
    # 富贵竹 FIX-006 末节 + FIX-005a (账 #610 第342刀): di 桩两枚 (AttachThreadInput /
    # IsIconic) + 后期绑定默认成员的解包防回归。
    #
    # ① di 桩两枚 (上游 FIX-006 §6 末节: "链接报 vb6_di_AttachThreadInput、
    #    vb6_di_IsIconic 未解析")。di 桩是**声明式**的 —— C3 把用户的
    #    `Declare ... Lib "user32"` 名字动态拼成 `vb6_di_<name>`, 静态清单扫不出来,
    #    只有真链一次才以 LNK2019 现形 ⇒ 判据 = **能链出 exe**。
    #    修前实测(本机): LNK2019 vb6_di_AttachThreadInput / vb6_di_IsIconic + LNK1120。
    # ② 形状针钉住 C3 侧生成头的**逐字原型**: Boolean 档是 int16_t
    #    (src/backend/cgen_base_type.cpp 的 Boolean 档), **不是**上游 FIX-006 文档给的
    #    intptr_t 全形 —— 照抄上游会让桩与生成头分处两个 TU 而链接期不查类型,
    #    x86 stdcall 下第三个参数的栈槽宽度对不上。scripts/check_di_stub_boolean_map.ps1
    #    钉住"两侧逐字一致"(C3 映射变了就红)。
    Test-EmitcShape "fgz_fix006di_extern_stubs" @("$Tests\fgz_fix006di\FgzFix006Di.vbp") @(
        'extern int16_t __stdcall vb6_di_AttachThreadInput(intptr_t idAttach, intptr_t idAttachTo, int16_t fAttach);',
        'extern int16_t __stdcall vb6_di_IsIconic(intptr_t hWnd);'
    )
    Test-VbpBuild "fgz_fix006di_build" "$Tests\fgz_fix006di\FgzFix006Di.vbp"
    Test-Vbp "fgz_fix006di_run" "$Tests\fgz_fix006di\FgzFix006Di.vbp" @("DI-OK")
    Test-Vbp "fgz_fix006di_run_x86" "$Tests\fgz_fix006di\FgzFix006Di.vbp" @("DI-OK") -Arch "x86"
    # ③ 后期绑定默认成员 (DISPID_VALUE) 的结果赋给标量槽, **必须**先拆箱:
    #    `v = d("k")` (d 是 As Object) ⇒ vb6_ComCallByDispid 交回的是堆上 VARIANT*,
    #    不拆就 void* 直接进 int32_t/BSTR 形参 ⇒ C2440。
    #    ⚠ 这一格本地**本来就走另一条正确的路**(赋值站那张内联名单在当前路径上是死代码,
    #    调用点早已被包过) ⇒ 本针是**防回归**, 不是修前红; 上游 FIX-005a 那族
    #    (名单长度写错 ⇒ 恒假) 在本地度量 697 份语料后确认无暴露面 ⇒ 按"无判据不改"不修。
    # 第七十七刀 (§B225) 换掉第三条针: String 槽那一支不再发 `vb6_VariantToString(...)`
    # (那一步把 Null 提前折成空串, 真机 W6 是 94 且目标不变), 改建 `vb6_BSTR_AssignFromVariant`。
    # 针的意思不变: 默认成员的结果**必须先拆成整只变体**再落槽, 不许拿 void* 直拼。
    Test-EmitcShape "fgz_fix005a_default_member_unwrapped" @("$Tests\fgz_fix005a\FgzFix005a.vbp") @(
        'vb6_VariantToLong(vb6_VariantFromComResult(vb6_ComCallByDispid(',
        'vb6_VariantToDouble(vb6_VariantFromComResult(vb6_ComCallByDispid(',
        'vb6_BSTR_AssignFromVariant(&s, vb6_VariantFromComResult(vb6_ComCallByDispid('
    )
    Test-Vbp "fgz_fix005a_run" "$Tests\fgz_fix005a\FgzFix005a.vbp" @("DICT-L=7", "DICT-S=hello", "DICT-X=2.5")
    Test-Vbp "fgz_fix005a_run_x86" "$Tests\fgz_fix005a\FgzFix005a.vbp" @("DICT-L=7", "DICT-S=hello", "DICT-X=2.5") -Arch "x86"
    # 富贵竹 FIX-012 续 (账 #610 第343刀): ByVal String 形参的**副本泄漏**。
    # 修前: 第341刀让被调方先拷副本 (VB6 语义: 被调方拿到自己的副本), 但副本
    # **在过程退出时不释放** ⇒ 每调用泄一枚 BSTR (本地量化探针 .temp/tools/
    # probe_343.c 实测: 修前每调用净漏 1.000 枚 ⇒ 20 万次 ≈ 6 MB)。
    # 修法: 副本**另立一个变量** (vb6_byvalcopy_<形参>), 形参指向它; 过程出口
    # (统一出口段, 标签**之后** ⇒ Exit Sub 的 goto 也走到) 只在「形参仍是那枚
    # 副本」时才 free ⇒ 体里赋值过的形参自动跳过 ⇒ 不双重释放。
    # 形状针钉住三处逐字形态 (形状门只看 stdout, 跑不出堆 ⇒ 必须有形状针兜底)。
    Test-EmitcShape "fgz_fix013_byval_copy_var" @("$Tests\fgz_fix013\FgzFix013.vbp") @(
        'BSTR vb6_byvalcopy_s = vb6_BSTR_FromBSTR(s);  /* FIX-012: ByVal 串副本 */',
        's = vb6_byvalcopy_s;  /* FIX-012: 形参指向自己的副本 */'
    )
    # 出口释放: 必须带**判等** (无条件 free 会双释放 —— 体里赋值时副本已被 free 过)。
    Test-EmitcShape "fgz_fix013_exit_conditional_free" @("$Tests\fgz_fix013\FgzFix013.vbp") @(
        'if (s == vb6_byvalcopy_s) { vb6_BSTR_Free(s); }  /* FIX-012: 副本释放 */'
    )
    # 反面针: 出口**不得**出现无条件 free 的形态 (双释放)。
    Test-EmitcAbsent "fgz_fix013_exit_no_unconditional_free" @("$Tests\fgz_fix013\FgzFix013.vbp") @(
        'vb6_BSTR_Free(s);  /* FIX-012: 副本释放 */'
    )
    # Exit Sub 那一档: goto 落在标签上 ⇒ 标签**之后**的释放段仍执行 ⇒
    # 副本仍被释放 (若释放段被挪到标签之前, 这一档就会漏)。
    Test-EmitcShape "fgz_fix013_exit_sub_label_order" @("$Tests\fgz_fix013\FgzFix013.vbp") @(
        "    vb6_proc_exit:;`r`n    if (s == vb6_byvalcopy_s) { vb6_BSTR_Free(s); }  /* FIX-012: 副本释放 */"
    )
    # Function 侧**零回归**: 返回值可能就是该形参 ⇒ 本刀不发 free。
    # ⚠ 这一格**不能**用整文件 grep 判: 同一份产物里 Sub 侧**必须**有那枚副本变量,
    #   整文件找它必然命中 ⇒ 恒红 (假阳性)。按**过程作用域**判 ⇒ 落在
    #   scripts/check_byval_str_copy.ps1 的 R5 (切函数体后 Function 体内不得有
    #   副本变量 / 不得有 vb6_BSTR_Free)。
    Test-VbpBuild "fgz_fix013_build" "$Tests\fgz_fix013\FgzFix013.vbp"
    Test-Vbp "fgz_fix013_run" "$Tests\fgz_fix013\FgzFix013.vbp" @("LEAK13-OK=hello")
    Test-Vbp "fgz_fix013_run_x86" "$Tests\fgz_fix013\FgzFix013.vbp" @("LEAK13-OK=hello") -Arch "x86"
    # 账 #610 第345刀: MouseEnter / MouseLeave 的**数组档**派发必须与处理器的定义侧同源。
    # 修前 (ucSlider_2022 本机实测):
    #   定义 static void vb6_ucSlider1_MouseEnter(int16_t* INDEX);            <- ByRef 指针
    #   派发 { extern void vb6_ucSlider1_MouseEnter(int16_t); ..._MouseEnter(3); }  <- 传值 + 编译期常量
    # 两种形参表 => MSVC 只给 C4133 警告、链接照过 => **运行期**把整数 3 当指针解引用 => 崩。
    # 修后: 派发按第一形参的真实 ByVal/ByRef 递 (ByRef => 传址), 且下标从
    # GetPropW(hwnd, "VB6_CtrlArrIndex") - 1 读**运行时**值 (不再是设计期常量 40 个 Label 答 39)。
    # ⚠ 处理器名带 Form 前缀 (vb6_Form1_xxx) —— .vbp 工程里 Form 模块的过程都带前缀;
    #   单文件 .frm emit 没有这层前缀 (那是**另一条**路径, 门禁语料里没有 .frm)。
    # ⚠ 反面针必须**整段**钉: 产物里另有 6 行 `evtThunk_..._MouseEnter_N(...)` (UC 事件
    #   thunk, 编译期元素号) 与旧派发形态**同形** ⇒ 只钉 `..._MouseEnter(3);` 会误命中它们。
    Test-EmitcShape "fgz_ucslider_mouseenter_index_dispatch" @("$Tests\ucSlider_2022\Proyecto1.vbp") @(
        'static void vb6_Form1_ucSlider1_MouseEnter(int16_t INDEX);',
        'extern void vb6_Form1_ucSlider1_MouseEnter(int16_t);',
        'vb6_Form1_ucSlider1_MouseEnter(vb6_evindex);',
        'GetPropW(hwnd, L"VB6_CtrlArrIndex") - 1'
    )
    Test-EmitcAbsent "fgz_ucslider_mouseenter_index_lesion" @("$Tests\ucSlider_2022\Proyecto1.vbp") @(
        'extern void vb6_Form1_ucSlider1_MouseEnter(int16_t); vb6_Form1_ucSlider1_MouseEnter(3);',
        'vb6_Form1_ucSlider1_MouseEnter(int16_t* INDEX);'
    )
    # 富贵竹 FIX-012 (账 #610 第341刀): ByVal 串形参先进函数先拷副本。修前 C 签名
    # BSTR p 别名调用方的串, 体里 vb6_BSTR_Assign/AssignMove 先 free 旧值 = 把调用
    # 方的串放了 → 悬垂 (上游实测 AddText 画出 "*Model_Space")。运行针修前实测红:
    # 被调方 free "AAA"(12B) 后, 同桶下一笔分配按释放序复用 ⇒ S=Q1; 修后副本语义
    # ⇒ S=AAA。形状针钉序言行 (运行针若在 CI 堆上侥幸绿, 形状针兜底)。
    Test-EmitcShape "fgz_fix012_byval_str_copy" @("$Tests\fgz_fix012\FgzFix012.vbp") @(
        's = vb6_BSTR_FromBSTR(s);'
    )
    # 零回归对照: ByRef 串形参**不**拷副本 (ByRef 语义本就是别名, 拷了就断链)。
    # 判据按**签名**分辨, 不能拿 `'s = vb6_BSTR_FromBSTR(s);'` 当反面针 ——
    # ByVal 那处形参名也叫 s, 那枚串两边都出现 ⇒ 那样写会恒红 (真阳性但无意义)。
    # ByRef 的 C 签名是**指针形** `BSTR* s`, 序言**不得**有副本行。
    # ⚠ 生成 C 是 **CRLF** 行尾 ⇒ 跨行 needle 用双引号串 + `r`n 转义
    #   (单引号串里 `n 是字面量, 不是换行)。
    Test-EmitcAbsent "fgz_fix012_byref_str_no_copy" @("$Tests\fgz_fix012\FgzFix012.vbp") @(
        "void vb6_ModMain_ByRefEat(BSTR* s) {`r`n    s = vb6_BSTR_FromBSTR(s);"
    )
    # 正向: ByRef 那处必须是指针形签名 (写回链路还在)。
    Test-EmitcShape "fgz_fix012_byref_str_ptr_form" @("$Tests\fgz_fix012\FgzFix012.vbp") @(
        'void vb6_ModMain_ByRefEat(BSTR* s)'
    )
    Test-Vbp "fgz_fix012_run" "$Tests\fgz_fix012\FgzFix012.vbp" @("S=AAA", "R=BBB!")
    Test-Vbp "fgz_fix012_run_x86" "$Tests\fgz_fix012\FgzFix012.vbp" @("S=AAA", "R=BBB!") -Arch "x86"
    # 富贵竹 FIX-011 (账 #610 第341刀): [out] Variant 出参按引用打包 + 收尾归一化。
    # 修前 comByRefArgExpr 对 knownVariantVars_ 直接放弃 → 按值 vb6_ComPackValue →
    # 服务端写副本, 调用方 MinPt/MaxPt 仍是 Empty (GetBoundingBox/GetXData 一族
    # 92 处同根因; 上游语料 "多段线只画到第 3 个点位")。探针类型库 FgzOutTlb.tlb
    # (MIDL 自 FgzOutTlb.odl 造, 入库先例 OLEGuids.tlb): 一枚 [in,out] VARIANT* 方法。
    # 判据 = 上游 §6.3 的目标形状逐字; RTL 往返 (真 SAFEARRAY→描述符→递出前换回,
    # 含服务端 VariantClear 不炸描述符) 由 .local/fgz-probes/fix011/rtl_probe.c
    # 两轮 ALL GREEN 证 (本地探针, CI 无该 COM 服务, 不做运行判据)。
    Test-EmitcShape "fgz_fix011_variant_out_ref" @("$Tests\fgz_fix011\FgzFix011.vbp") @(
        'vb6_ComVariantOuts(vb6_ComCallObject(b, L"GetBox", (void*[]){vb6_ComPackVariantRef(&MinPt), vb6_ComPackVariantRef(&MaxPt)}, 2), 2, &MinPt, &MaxPt)',
        'vb6_ComVariantOuts(vb6_ComCallObject(b, L"GetScalar", (void*[]){vb6_ComPackVariantRef(&V)}, 1), 1, &V)'
    )
    # 零回归对照: 标量五档 ByRef 打包器必须**一字未动** (修前修后发码只差 2 行,
    # 这五处逐字节相同)。修前 comByRefArgExpr 的档位表是 Long/Integer/Boolean/
    # Single/Double —— FIX-011 只补了第六档 (Variant), 前五档不许动。
    Test-EmitcShape "fgz_fix011_scalar_byref_unchanged" @("$Tests\fgz_fix011\FgzFix011.vbp") @(
        'vb6_ComPackIntRef(&nL)',
        'vb6_ComPackIntegerRef(&nI)',
        'vb6_ComPackBoolRef(&bB)',
        'vb6_ComPackSingleRef(&nS)',
        'vb6_ComPackDoubleRef(&nD)'
    )
    # 反面针: 标量那五处**不得**被 vb6_ComVariantOuts 包住 (VariantRef 档专属)。
    Test-EmitcAbsent "fgz_fix011_scalar_not_variantouts" @("$Tests\fgz_fix011\FgzFix011.vbp") @(
        'vb6_ComVariantOuts(vb6_ComCallInt(b, L"PutLong"'
    )
    # PARAMFLAG 对照臂 (账 #610 第341刀): 纯 [in] 形参**不得**被递成可写。
    # 链路: wParamFlags -> ComParamDir(In/Out/InOut/RetVal) [typelib_parser_desc.cpp:319]
    #        -> pi.isByVal = (direction == In) [driver_semantics.cpp 五处]
    # => [in] ⇒ isByVal=true ⇒ 不进按引用档 ⇒ 按值打包, 且**不**被 ComVariantOuts 包住。
    # (纯入参被递成 VT_BYREF|VT_VARIANT = 服务端往调用方纯入参槽里写东西 = 静默破坏。)
    Test-EmitcShape "fgz_fix011_in_param_by_value" @("$Tests\fgz_fix011\FgzFix011.vbp") @(
        'vb6_ComCallInt(b, L"GetInOnly", (void*[]){vb6_ComPackValue(Vin)}, 1)'
    )
    # 反面针: [in] 那条调用点上**不得**出现按引用打包/收尾。
    Test-EmitcAbsent "fgz_fix011_in_param_not_byref" @("$Tests\fgz_fix011\FgzFix011.vbp") @(
        'L"GetInOnly", (void*[]){vb6_ComPackVariantRef('
    )
    Test-VbpBuild "fgz_fix011_build" "$Tests\fgz_fix011\FgzFix011.vbp"
    # 账 #305 §B224 第二半 (第二百三十九刀): 晚绑定实参按引用打包。
    # 真 VB6 对带型变量递 VT_BYREF|T (ai/probes bool_string B4: `Dim o As Object` + `o.Bump(x)` ⇒ x=11);
    # 这里钉五档 Ref 取址 (Long/Integer/Single/Double/Boolean 各按 C 存储宽度选标签)，
    # 同时钉两枚反面: 字面量与表达式不是 lvalue, 仍按值。
    # 账 #305 第二百四十一刀 (甲): 折叠内置那一族的 named 实参按**名字**落位 (VB6 的命名实参绑形参名)。
    # 判据取真语料里唯一成规模的那一发 Err.Raise Number:= + Description:= —— 改前文案交进 RTL 的第 2 档
    # (source)、Err.Description 留空 (第二百四十刀 A1 的真跑证人)；书写序反着写则两档互换 (ERR-9 那一发)。
    # §11.219 (第二百三十六刀): 出口名换成五参的 vb6_ErrRaiseEx, 后两档由表补缺省 ((BSTR)0 / 0)。
    Test-EmitcShape "b241_named_arg_slot" @("$Tests\test_err_obj.bas") @(
        'vb6_ErrRaiseEx(7001, (BSTR)0, vb6_BSTR_FromStr(L"DESC7"), (BSTR)0, 0)',   # 跳过 source 那一档 = 补它的缺省档
        'vb6_ErrRaiseEx(7003, vb6_BSTR_FromStr(L"SRC9"), vb6_BSTR_FromStr(L"DESC9"), (BSTR)0, 0)',  # 书写序与声明序相反也要归位
        'vb6_ErrRaiseEx(7002, vb6_BSTR_FromStr(L"SRC8"), vb6_BSTR_FromStr(L"DESC8"), (BSTR)0, 0)'   # 按声明序写: 不许被这刀改坏
    )
    Test-EmitcAbsent "b241_named_arg_lesion" @("$Tests\test_err_obj.bas") @(
        'vb6_ErrRaiseEx(7001, vb6_BSTR_FromStr(L"DESC7"), (BSTR)0,',   # 改前: 按书写序把文案塞进 source
        'vb6_ErrRaiseEx(7003, vb6_BSTR_FromStr(L"DESC9"), vb6_BSTR_FromStr(L"SRC9"),'   # 改前: 两档整个互换
    )
    # 账 #305 第二百四十四刀: 「把一条 C 表达式折成 VB6 的真值」收成唯一主人 conditionTruthExpr。
    # 改前裸 `If <晚绑定调用> Then` 发成 if (vb6_ComCall(...)) —— 测的是堆上 VARIANT 的指针 => 恒真
    # (真语料按产物 82 处 / 27 份文件, 最响的一族是 Do While Not rs.EOF = 死循环; 读数见第二百四十三刀)。
    # 七站各一枚正针: If / ElseIf / Do While / Do Until / Loop While / Loop Until / While Wend。
    Test-EmitcShape "b244_cond_truth_shape" @("$Tests\test_late_cond.bas") @(
        'if (vb6_CondIfErr(_c0, (vb6_ComResultToBool(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-IF"))}, 1))))) {',
        'if (vb6_CondIfErr(_c4, (vb6_ComResultToBool(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-ELSEIF"))}, 1))))) {',
        'if (!(vb6_CondIfErr(_c5, (vb6_ComResultToBool(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-DOWHILE"))}, 1)))))) goto vb6_loop_exit_0;',
        'if (vb6_CondIfNoErr(_c7, (vb6_ComResultToBool(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-DOUNTIL"))}, 1))))) goto vb6_loop_exit_4;',
        'if (!(vb6_CondIfNoErr(_c8, (vb6_ComResultToBool(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-LOOPWHILE"))}, 1)))))) break;',
        'if (vb6_CondIfErr(_c11, (vb6_ComResultToBool(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-LOOPUNTIL"))}, 1))))) break;',
        'if (!(vb6_CondIfErr(_c12, (vb6_ComResultToBool(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-WHILE"))}, 1)))))) goto vb6_loop_exit_10;'
    )
    # 反面针: 改前那七形一形都不许再出现 (同一枚夹具、同一台编译器)。
    Test-EmitcAbsent "b244_cond_truth_lesion" @("$Tests\test_late_cond.bas") @(
        'if (vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-IF"))}, 1)) {',
        'if (vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-ELSEIF"))}, 1)) {',
        'if (!(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-DOWHILE"))}, 1))) goto vb6_loop_exit_0;',
        'if (vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-DOUNTIL"))}, 1)) goto vb6_loop_exit_4;',
        '} while (vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-LOOPWHILE"))}, 1));',
        '} while (!(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-LOOPUNTIL"))}, 1)));',
        'if (!(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-WHILE"))}, 1))) goto vb6_loop_exit_10;'
    )

    # 账 #305 第二百四十七刀: `Not <晚绑定调用>` 那一支从前发成 ~(int32_t)(裸调用) —— 拿堆上一枚
    # VARIANT 的指针截成 int32 再逐位取反 = 恒非零, 于是「在场的键」那一头全答反 (真语料按产物
    # 46 处 / 20 份文件, 是 82 处里最大一族; 最响的书写式就是 `Do While Not rs.EOF`)。
    # 现在真值位与值位同走 vb6_ComResultToNot (解引用 + 按档取值 + 收回那枚堆块)。
    Test-EmitcShape "b247_not_fold_shape" @("$Tests\test_late_cond.bas") @(
        'if (vb6_CondIfErr(_c2, (vb6_ComResultToNot(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-NOT"))}, 1))))) {',
        'if (vb6_CondIfErr(_c13, (vb6_ComResultToNot(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"A"))}, 1))))) {',
        # 第一百刀 (§11.78): `x = Not d.Exists(...)` 是**值位置**的晚绑定读 —— 真机 G1/G2/G3/G6
        # 都是「整句中止」，所以这两句现在套上守卫+临时量。钉的是**折叠那一截**（仍走
        # vb6_ComResultToNot + vb6_ChkLong）与时状那一截（`? (<折叠>) : (int32_t)0;`），
        # 不钉 _e/_av 的序号（那两枚会随同文件的其他语句漂）。
        '? (vb6_ChkLong(vb6_ComResultToNot(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"A"))}, 1)))) : (int32_t)0;',
        '? (vb6_ChkLong(vb6_ComResultToNot(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-VAL"))}, 1)))) : (int32_t)0;',
        'if (!(vb6_CondIfErr(_c16, (vb6_ComResultToNot(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"A"))}, 1)))))) goto vb6_loop_exit_12;'
    )
    # 第一百零二刀 (§11.80): 实参位上的归来绑定缺成员读。真机 I 族量到「命中即整句中止」:
    # I1 `Call GTouch2(o.Bad, GFn())` = gHit=0 gN=0（坏实参之后的不再求值）,
    # I2 `Call GTouch2(GFn(), o.Bad)` = gHit=0 gN=1（前面的照常求值）. C 的实参求值顺序
    # **未定义**（MSVC 从右向左），所以得逐枚提升成临时量 + 每枚求值前比一次序号，
    # 调用本身包在同一个守卫里。下面钉的就是这个形。
    # 第一百零五刀 (§11.83): 聚合体（Variant）实参位。真机 K 族与 Long 槽（I 族）同一条规则:
    # K1 gHit=0 / K2 gN=1 gHit=0 / K5 gHit=0 —— 命中即整句中止。聚合体不能 `= 0` 起手，
    # 但 C 里 `vb6_VARIANT` 是可声明的: Empty 起手 + 深拷贝 + 调用后 Clear。
    Test-EmitcShape "b250_vararg_guard_shape" @("$Tests\test_late_vararg.bas") @(
        'if (_eg0 == vb6_ErrSerial()) { vb6_VARIANT _as2 = vb6_VariantFromValue(vb6_VariantFromComResult(vb6_ComGetProp(o, L"NoSuchProperty"))); vb6_VariantCopy(&_ag1, &_as2); }',
        'vb6_GVar(_ag1);',
        'vb6_VariantClear(&_ag1);',
        'if (_eg3 == vb6_ErrSerial()) { _ag4 = vb6_GFn(); }',
        'vb6_GVar2(_ag4, _ag5);',
        'if (_eg7 == vb6_ErrSerial()) { vb6_VariantCopy(&_ag8, (&(vb6_VARIANT){.vt=VT_BSTR, .bstrVal=vb6_VariantToString(vb6_VariantFromComResult(vb6_ComGetProp(o, L"NoSuchProperty")))})); }',
        'vb6_GVarRef(&_ag8);'
    )
    # 反面针: 修复前那两形原样（来自未接提升时的逐字发射，不是照形推的）。
    Test-EmitcAbsent "b250_vararg_guard_lesion" @("$Tests\test_late_vararg.bas") @(
        'vb6_GVar(vb6_VariantFromValue(vb6_VariantFromComResult(vb6_ComGetProp(o, L"NoSuchProperty"))));',
        'vb6_GVarRef((&(vb6_VARIANT){.vt=VT_BSTR, .bstrVal=vb6_VariantToString(vb6_VariantFromComResult(vb6_ComGetProp(o, L"NoSuchProperty")))}));'
    )
    # 第一百零六刀 (§11.84): Variant 槽的**赋值位** —— 真机 K4 `v = 111 : v = o.NoSuchProperty`
    # 答 `v=111` / `err=438`（目标一个字都不写）。守卫机制原先只认 Int/Double/String 目标，
    # Variant 目标直接发 `v = vb6_VariantFromComResult(...)` ⇒ 438 之后照样把值写进 v。
    # 形：序号先抓、右值进 `_av`（Empty 起手）、同一枚序号决定写不写；控制格（Count/Item）钉住
    # “正常赋值不许被守卫挡掉”。
    Test-EmitcShape "b251_varslot_guard_shape" @("$Tests\test_late_varslot.bas") @(
        'vb6_VARIANT _vs0 = vb6_VariantEmpty();',
        'if (vb6_ErrSame(_e0)) { _vs0 = vb6_VariantFromComResult(vb6_ComCall(o, L"NoSuchProperty", NULL, 0)); }',
        'if (vb6_ErrSame(_e0)) { vb6_VariantClear(&v); v = _vs0; }',
        'if (vb6_ErrSame(_e1)) { _vs1 = vb6_VariantFromComResult(vb6_ComCall(o, L"Count", NULL, 0)); }',
        'if (vb6_ErrSame(_e3)) { vb6_VariantClear(&v); v = _vs3; }'
    )
    # 反面针：修复前那一形（逐字取自未接守卫时的发射）。
    Test-EmitcAbsent "b251_varslot_guard_lesion" @("$Tests\test_late_varslot.bas") @(
        'v = vb6_VariantFromComResult(vb6_ComCall(o, L"NoSuchProperty", NULL, 0));'
    )
    # 第一百零七刀 (§11.85): 真机 L6/L7/L8/L9 —— 表达式**内部**的晚绑定读、Variant
    # 数组元素目标、UDT 的 Variant 字段目标, 也都是「目标一个字都不写」(111/438)。
    # 形: 判据换成 exprHasLateBoundComRead; 槽形 (数组元素/UDT 字段/解引用) 一律
    # vb6_VariantAssign (Clear + 深拷贝) 再把临时量自己放掉 (它自有才放)。
    Test-EmitcShape "b252_varslot2_shape" @("$Tests\test_late_varslot2.bas") @(
        'vb6_VARIANT _vs0 = vb6_VariantEmpty();',
        'if (vb6_ErrSame(_e0)) { _vs0 = vb6_VariantFromValue((1 + vb6_ComGetIntProp(o, L"NoSuchProperty"))); }',
        'if (vb6_ErrSame(_e2)) { vb6_VariantAssign(&VB6_SA_AT(vb6_VARIANT, va, 0), _vs10); }',
        'vb6_VariantClear(&_vs10);',
        'if (vb6_ErrSame(_e3)) { vb6_VariantAssign(&uv.f, _vs15); }',
        'vb6_VariantClear(&_vs15);',
        'if (vb6_ErrSame(_e4)) { vb6_VariantClear(&v); v = _vs20; }'
    )
    # 反面针: 修复前那一形 (表达式内部/数组元素目标都直接写目标)。
    Test-EmitcAbsent "b252_varslot2_lesion" @("$Tests\test_late_varslot2.bas") @(
        'v = vb6_VariantFromValue((1 + vb6_ComGetIntProp(o, L"NoSuchProperty")));',
        'vb6_VariantAssign(&VB6_SA_AT(vb6_VARIANT, va, 0), vb6_VariantFromValue(vb6_ComGetStringProp(o, L"NoSuchProperty")));'
    )
    # 第一百零八刀 (§11.87): 真机 M2 `Set v = o.NoSuchProperty` 与 M4（ByRef Variant 形参做目标，
    # C 里是 `(*w)`）也都是 111 / 438 —— 目标一个字都不写。
    # M2 补在 Set 站（裸变量目标）；M4 的根因是 lateBoundComReadExpr 只认 knownLocalVars_，
    # 形参 `ByVal o As Object` 不在那张表里 ⇒ 守卫没接上，目标被清空。
    Test-EmitcShape "b253_setvar_shape" @("$Tests\test_late_setvar.bas") @(
        'if (vb6_ErrSame(_e0)) { _vs0 = vb6_VariantFromComResult(vb6_ComCall(o, L"NoSuchProperty", NULL, 0)); }',
        'if (vb6_ErrSame(_e0)) { vb6_VariantAssign(&(*w), _vs0); }',
        'vb6_VariantClear(&_vs0);',
        'if (vb6_ErrSame(_e1)) { _vs5 = vb6_VariantFromValue(vb6_ComGetObjectProp(o, L"NoSuchProperty")); }',
        'if (vb6_ErrSame(_e1)) { vb6_VariantClear(&v); v = _vs5; }'
    )
    # 反面针: 修复前那两形（Set 直接写目标 / ByRef 形参目标被清后裸赋）。
    Test-EmitcAbsent "b253_setvar_lesion" @("$Tests\test_late_setvar.bas") @(
        'v = vb6_VariantFromValue(vb6_ComGetObjectProp(o, L"NoSuchProperty"));  /* Set */',
        '(*w) = vb6_VariantFromComResult(vb6_ComCall(o, L"NoSuchProperty", NULL, 0));'
    )
    # 第一百零九刀 (§11.89): 真机 N1 `Set va(0) = o.NoSuchProperty` ⇒ `va(0)=111` / 438。
    # Set 到 Variant 数组元素以前直接发 `vb6_VariantAssign(&<slot>, <boxed>);  /* Set */`，
    # 438 之后照样把槽清成空。槽仍走 VariantAssign（深拷贝），临时量自有才收回。
    Test-EmitcShape "b254_setslot_shape" @("$Tests\test_late_setslot.bas") @(
        'vb6_VARIANT _vs0 = vb6_VariantEmpty();',
        'if (vb6_ErrSame(_e0)) { _vs0 = vb6_VariantFromValue(vb6_ComGetObjectProp(o, L"NoSuchProperty")); }',
        'if (vb6_ErrSame(_e0)) { vb6_VariantAssign(&VB6_SA_AT(vb6_VARIANT, va, 0), _vs0); }',
        'vb6_VariantClear(&_vs0);'
    )
    # 反面针: 修复前那一形（Set 直接写数组元素）。
    Test-EmitcAbsent "b254_setslot_lesion" @("$Tests\test_late_setslot.bas") @(
        'vb6_VariantAssign(&VB6_SA_AT(vb6_VARIANT, va, 0), vb6_VariantFromValue(vb6_ComGetObjectProp(o, L"NoSuchProperty")));  /* Set */'
    )
    # 第一百一十刀 (§11.91): 真机 P 族 —— Set 到**工程类 Variant 字段槽**。
    #   P1 `Set c.f = o.NoSuchProperty`（类外, C: c->f）  = c.f=111 err=438
    #   P2 `Set f = o.NoSuchProperty`（类内, C: me->f）  = c.f=111 err=438
    #   P3/P4 控制格 = isobj=True err=0
    # 类外那一形带尾注 `/* class var .f field variant */`，以前没被认成 Variant 容器 ⇒
    # 不装箱（C2440）。类内那一形以前装箱但不守卫、也不退旧值。
    $setclsExpected = @(
        "P1-lateoutside c.f=111 err=438",
        "P2-lateinside c.f=111 err=438",
        "P3-ctloutside isobj=True err=0",
        "P4-ctlinside isobj=True err=0",
        "P-DONE")
    Test-Vbp "setcls" "$Tests\setcls\SetCls.vbp" $setclsExpected
    Test-Vbp "setcls_x86" "$Tests\setcls\SetCls.vbp" $setclsExpected -Arch "x86"
    Test-EmitcShape "b255_setclsslot_shape" @("$Tests\setcls\SetCls.vbp") @(
        'if (vb6_ErrSame(_e0)) { vb6_VariantClear(&c->f  /* class var .f field variant */); c->f  /* class var .f field variant */ = _vs0; }',
        '_vs0 = vb6_VariantFromValue(vb6_ComGetObjectProp(o, L"NoSuchProperty")); }',
        'if (vb6_ErrSame(_e0)) { vb6_VariantClear(&me->f); me->f = _vs0; }',
        'vb6_VariantClear(&me->f);',
        'c->f  /* class var .f field variant */ = vb6_VariantFromValue(o);',
        'me->f = vb6_VariantFromValue(o);'
    )
    # 反面针: 修复前那两形（类外目标不装箱裸写 / 类内装箱但不守卫）。
    Test-EmitcAbsent "b255_setclsslot_lesion" @("$Tests\setcls\SetCls.vbp") @(
        'field variant */ = vb6_ComGetObjectProp(o, L"NoSuchProperty");',
        'me->f = vb6_VariantFromValue(vb6_ComGetObjectProp(o, L"NoSuchProperty"));'
    )
    # 第一百一十一刀 (§11.93): 真机 Q 族 —— Set 的目标还剩两形:
    #   Q1 `Set w = …`（ByRef Variant 形参, C `(*w)`）      = v=111 err=438
    #   Q3 `With uv: Set .f = …`（UDT Variant 字段）        = uv.f=111 err=438
    # 旧判据把「含 ( 或 ->」的目标一律排到裸赋那条路: Q3 槽被清、Q1 连装箱都没有 (C2440)。
    Test-EmitcShape "b256_setslot2_shape" @("$Tests\test_late_setslot2.bas") @(
        'vb6_VariantClear(&(*w)); (*w) = _vs',
        '->f); _vb6_with_',
        '_vb6_with_',
        '= vb6_VariantFromValue(vb6_ComGetObjectProp(o, L"NoSuchProperty")); }',
        'vb6_VariantClear(&uv.f); uv.f = _vs',
        '(*w) = vb6_VariantFromValue(o);  /* Set */',
        '->f = vb6_VariantFromValue(o);  /* Set */'
    )
    # 反面针: 修复前那两形（解引用槽不装箱裸写 / With 字段裸赋、438 后清空）。
    Test-EmitcAbsent "b256_setslot2_lesion" @("$Tests\test_late_setslot2.bas") @(
        '(*w) = vb6_ComGetObjectProp(o, L"NoSuchProperty");',
        '->f = vb6_VariantFromValue(vb6_ComGetObjectProp(o, L"NoSuchProperty"));'
    )
    # 第一百一十二刀 (§11.94): 模块级 UDT 变量的静态初始化
    # `Public uv As UV`（UV 含 Variant 成员）原先发 `vb6_type_UV uv = 0;` —— 结构体不能用
    # `= 0` 初始化, cl 直接 C2074, 整个工程编不过。根因: UDT 判定只问 lookupDotted, 而
    # `Public Type` 只登记在**模块作用域**。修法: 模块作用域兜底 + `vb6_type_` 前缀兜底。
    Test-EmitcShape "b257_udtmod_shape" @("$Tests\test_udtmod.bas") @(
        'vb6_type_UV uv = {0};',
        'vb6_type_Nest nst = {0};',
        'vb6_type_UV pv = {0};',
        'vb6_VariantClear(&uv.f); uv.f = _vs'
    )
    # 反面针: 修前三行（Public / 嵌套 / Private 三形）都是 `= 0`。
    Test-EmitcAbsent "b257_udtmod_lesion" @("$Tests\test_udtmod.bas") @(
        'vb6_type_UV uv = 0;',
        'vb6_type_Nest nst = 0;',
        'vb6_type_UV pv = 0;'
    )
    # 第一百零四刀 (§11.82): 裸成员做循环条件 —— 与 If / Do While 同一收口
    # (`if (isComMarker_) resolveComValue("Int")`)。没收口时 COM 取值标记会悬到
    # 循环体首条语句上收尾：`gN = gN + 1` 被改写成 `o.NoSuchProperty = gN + 1`，
    # 读变写、那条语句消失。量到的四站形如下（真机 J9/J10 = 4 / 1，err=438）。
    Test-EmitcShape "b248_bare_cond_shape" @("$Tests\test_late_barecond.bas") @(
        'if (vb6_CondIfNoErr(_c0, (vb6_ComGetIntProp(o, L"NoSuchProperty")))) goto vb6_loop_exit_0;',
        'if (!(vb6_CondIfErr(_c1, (vb6_ComGetIntProp(o, L"NoSuchProperty"))))) goto vb6_loop_exit_2;',
        'if (vb6_CondIfErr(_c2, (vb6_ComGetIntProp(o, L"NoSuchProperty")))) break;',
        'if (!(vb6_CondIfNoErr(_c3, (vb6_ComGetIntProp(o, L"NoSuchProperty"))))) break;'
    )
    # 反面针: 修复前那五行原样（同一夹具、同一台编译器，只差这一臂）。
    # 这五行是从**撤掉修复的构建**逐字取回的，不是照形推的。
    Test-EmitcAbsent "b248_bare_cond_lesion" @("$Tests\test_late_barecond.bas") @(
        'if (vb6_CondIfNoErr(_c0, (o))) goto vb6_loop_exit_0;',
        'if (!(vb6_CondIfErr(_c1, (o)))) goto vb6_loop_exit_2;',
        'if (vb6_CondIfErr(_c2, (o))) break;',
        'if (!(vb6_CondIfNoErr(_c3, (o)))) break;',
        'vb6_ComSetProp(o, L"NoSuchProperty", vb6_ComPackInt((gN + 1)));  /* COM SetProp */'
    )
    Test-EmitcShape "b102_late_arg_guard_shape" @("$Tests\test_late_arg.bas") @(
        'const int32_t _eg0 = vb6_ErrSerial();',
        'if (_eg0 == vb6_ErrSerial()) { _ag1 = vb6_VariantToLong(vb6_VariantFromComResult(vb6_ComGetProp(o, L"NoSuchProperty"))); }',
        'vb6_GTouch(_ag1);',
        'if (_eg2 == vb6_ErrSerial()) { _ag3 = vb6_VariantToLong(vb6_VariantFromComResult(vb6_ComGetProp(o, L"NoSuchProperty"))); }',
        'if (_eg2 == vb6_ErrSerial()) { _ag4 = vb6_GFn(); }',
        'vb6_GTouch2(_ag3, _ag4);'
    )
    # 反面针: 修复前那三行原样（实参直接内联、报错后照旧把 0 喂给被调）
    Test-EmitcAbsent "b102_late_arg_lesion" @("$Tests\test_late_arg.bas") @(
        'vb6_GTouch(vb6_VariantToLong(vb6_VariantFromComResult(vb6_ComGetProp(o, L"NoSuchProperty"))));',
        'vb6_GTouch2(vb6_VariantToLong(vb6_VariantFromComResult(vb6_ComGetProp(o, L"NoSuchProperty"))), vb6_GFn());',
        'vb6_GTouch2(vb6_GFn(), vb6_VariantToLong(vb6_VariantFromComResult(vb6_ComGetProp(o, L"NoSuchProperty"))));'
    )
    # 反面针: 修复前那五行原样 (同一枚夹具、同一台编译器, 只差这一臂 —— 读数 12/16 也是这一发量的)。
    Test-EmitcAbsent "b247_not_fold_lesion" @("$Tests\test_late_cond.bas") @(
        'if ((~(int32_t)(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-NOT"))}, 1)))) {',
        'if ((~(int32_t)(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"A"))}, 1)))) {',
        'x = vb6_ChkLong((~(int32_t)(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"A"))}, 1))));',
        'x = vb6_ChkLong((~(int32_t)(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"K-VAL"))}, 1))));',
        'if (!((~(int32_t)(vb6_ComCall(d, L"Exists", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"A"))}, 1))))) goto vb6_loop_exit_12;'
    )
    # 账 #305 第二百四十九刀: 值语境 (Declare 的数值/LongPtr 形参) 吃到「交回对象的那一枚出口」时,
    # 从前发的是 vb6_ComGetObjectProp —— 那枚出口对非对象档压根交回 NULL (IFont.hFont 运行期是 VT_I4,
    # 而 VariantChangeType(VT_I4 -> VT_DISPATCH) 实测 0x80020005, 见 .local/k249_probe/vtprobe.c) ⇒ 句柄恒 0,
    # 字体度量整条落空。现在由唯一主人 comValueTwinForObjectReadExpr 先换成同元的通用出口 vb6_ComGetProp,
    # 再由这一站按形参档提取。靶 = 真工程 VBFlexGridDemo (整工程发码实测 2 秒), 两处病灶在 Common.bas:1012
    # 与 VisualStyles.bas:462。**为什么这里只钉反面**: 整工程产物里有 28 行带 vb6_BSTR_FromStr 的奇引号行
    # (改前改后同数, 全是注释里的 VB 原文), 而 Test-EmitcShape 那条「奇引号行 = 0」的守护对**单份文件**才成立
    # ⇒ 正向那一头由哨兵 check_com_value_twin_authority + 台账读数 (对象读 47→45 / 通用读 106→108) 钉。
    # 反面针: 修复前那两行原样 —— 同一份工程、同一台编译器的其余部分, 只差这一问有没有主人。
    Test-EmitcAbsent "b249_value_twin_lesion" @("$Tests\VBFlexGridDemo\VBFlexGridDemo.vbp") @(
        'vb6_lwa_GetObjectW(vb6_VariantToLongPtr(vb6_VariantFromComResult(vb6_ComGetObjectProp(Font, L"hFont"))), (int32_t)sizeof(vb6_type_LOGFONT), (void*)&(LF));',
        'hFontOld = SelectObject(hDC, vb6_VariantToLongPtr(vb6_VariantFromComResult(vb6_ComGetObjectProp(ButtonFont, L"hFont"))));'
    )

    # 账 #305 第二百五十三刀: ByRef 形参吃「数组元素」那一形收成一处主人 byRefElementAddressExpr。
    # 正针 = 单文件夹具 (test_byref_elem.bas) 里三形都交出**那一格自己的地址**: 一维 String 元素、
    # 二维 String 元素 (靶工程 VBFlexGrid.ctl 那一形)、以及数值档 (int32_t 元素交给 ByRef Long 形参)
    # —— 第三枚同时钉住「元素档逐字等于形参那一档才许答是」这条闸 (档不合就还是副本)。
    Test-EmitcShape "b253_elem_ref_shape" @("$Tests\test_byref_elem.bas") @(
        'vb6_FillStr(&(VB6_SA_AT(BSTR, arrS, 1)));',
        'vb6_FillStr(&(VB6_SA_ND_AT2(BSTR, (vb6_SafeArrayND*)arrM, 0, 1)));',
        'vb6_FillNum(&(VB6_SA_AT(int32_t, arrN, 1)));'
    )
    # 反面针 = 真工程 VBFlexGridDemo 整工程产物里那 48 处原样 (BSTR 档 24 + 二维 24, 逐行归因见
    # .local/k253_probe/diff_stations.txt 与本轮的多重集差)。为什么反面打在工程上而不是夹具上:
    # 夹具那份产物改前改后只有这几行, 工程那一份才有「同一个被调方收着元素指针去退旧」的真实承面;
    # 而工程产物带 28 行奇引号 ⇒ Test-EmitcShape 那条守护对它不成立, 只许用反面 (与 b249 同理)。
    Test-EmitcAbsent "b253_elem_ref_lesion" @("$Tests\VBFlexGridDemo\VBFlexGridDemo.vbp") @(
        'vb6_VBFlexGrid_GetCellText((void*)me, iRow, iCol, (&(BSTR){VB6_SA_AT(BSTR, StrArr, OneDimIdx)}));',
        'vb6_VBFlexGrid_GetCellText((void*)me, iRow, iCol, (&(BSTR){VB6_SA_ND_AT2(BSTR, (vb6_SafeArrayND*)StrArr, iColArr, iRowArr)}));'
    )

    Test-EmitcShape "b239_byref_arg_shape" @("$Tests\b239_byrefarg\B239k.vbp") @(
        'vb6_ComPackIntRef(&n)',
        'vb6_ComPackIntegerRef(&i)',
        'vb6_ComPackDoubleRef(&d)',
        'vb6_ComPackSingleRef(&s)',
        'vb6_ComPackBoolRef(&b)',
        'vb6_ComPackInt(7)',          # 字面量仍按值 (反面证人)
        'vb6_ComPackInt((n + 1))'     # 表达式仍按值 (反面证人)
    )
    Test-EmitcAbsent "b239_byref_arg_lesion" @("$Tests\b239_byrefarg\B239k.vbp") @(
        'vb6_ComPackInt(&n)',         # 改前: 带型 Long 变量按值打包
        'vb6_ComPackIntegerRef(7)',   # 字面量不许取址
        'vb6_ComPackIntRef(&('        # 表达式不许取址 (只能 lvalue)
    )

    # 账 #115: `Len(<裸标识符>)` 的"stor-宽度兜底桶"把**模块级 String**也吞了(knownBstrVars_ 每过程入口 clear，
    # 只有局部声明/形参进表) ⇒ 发成 (int32_t)sizeof(gS)。发码面钉两边：模块级 String 必须走 vb6_Len，
    # 而**数值型变量照旧走 sizeof**(Task #44 的 SSTabEx/ChooseColor 堆越界就是靠它救回来的，别把那一半改坏)。
    Test-EmitcShape "len_emitc_width" @("$Tests\test_len_width.bas") @(
        'vb6_CStrLong(vb6_Len(gS))',                    # 模块级 String：字符数
        'vb6_CStrLong(vb6_Len(gE))',                    # 模块级空串：0
        'vb6_CStrLong(vb6_Len(lS))',                    # 局部 String
        'vb6_CStrLong(((int16_t)sizeof(gL))))',         # Long：存储宽度（第八十刀：档收成 Integer）
        'vb6_CStrLong(((int16_t)sizeof(gI))))',         # Integer：存储宽度
        'vb6_CStrLong(((int16_t)sizeof(gB))))'          # Byte：存储宽度(LEN-BYTE 那条崩溃的反证)
    )
    Test-EmitcAbsent "len_emitc_no_ptr_width" @("$Tests\test_len_width.bas") @(
        '((int32_t)sizeof(gS))',                        # 修复前的形状：x64 读 8、x86 读 4
        '((int32_t)sizeof(gE))'
    )
    Test-EmitcByteCaliber "emitc_artifact_bytes" "$Tests\acc\acc_main.bas" "AccMain"

    # 账 #116: `Dim X As String * N` 的 typeRef 是 FixedStringTypeRef，而三处发码点
    # (cgen_decl_var.cpp / cgen_decl_func.cpp / cgen_decl_prop.cpp) 把它按 SimpleTypeRef 读 ->name
    # —— 读到的其实是节点里的 `ExprPtr length`，那个"长度"是个堆指针 ⇒ 拷字符串时张口要几十 GB
    # ⇒ std::bad_alloc 没人接 → abort()：退出码 3、零诊断，调试版 CRT 还弹一个前台模态框
    # (把跑夹具的人的会话整个卡住)。BASE 上这个文件**一行 C 都不发**，所以下面每条形状读数
    # 本身就是修复前的红点；再补一条 ICE 文案的缺席断言，防这一族以后换个形态回来。
    # 口径：本用例只钉"六个定长串落点都能正常发码"。VB6 那套收口语义 (补空格/截断/Len≡N)
    # 已由账 #118 补齐, 运行侧判据在 test_fixedstr_sem.bas (下面 5 行是它的**发码形状**侧)。
    Test-EmitcShape "fixedstr_emitc_decl" @("$Tests\test_fixedstr_decl.bas") @(
        'BSTR gT = NULL;',                              # 模块级：崩溃就崩在这一行发不出来
        'BSTR vb6_F(void) {',                           # Function 返回类型那一处
        'void vb6_S(BSTR x);',                          # 形参那一处
        'char f[8];',                                   # UDT 成员 (VB6 ABI: 内联 ANSI char[N])
        'BSTR lT = vb6_BSTR_FixedSTR(4);',              # 局部定长串初始化 (NUL 填充, 见 RTL 注释)
        # 账 #118: 赋值收口 —— 补/截都收在这一条上 (目标定长 8, 右侧补到 8)。
        # 用 LSetFree 而不是 LSet: RHS 是自有临时串 (字面量) 那一侧顺手释放, 否则每次赋值漏一块。
        'vb6_BSTR_AssignMove(&gT, vb6_LSetFree(vb6_BSTR_FromStr(L"ab"), 8));',
        # UDT 定长字段是 char[N] (不是 BSTR 槽): 赋值走 FixedStrAssignFree (右补/截断 + 放右侧临时),
        # 读回 BSTR 上下文走 FixedStrToBSTR (整幅 ANSI→UTF-16, 含尾部 NUL)。
        'vb6_FixedStrAssignFree(r.f, 8, vb6_BSTR_FromStr(L"ef"));',
        'vb6_DebugWriteBSTR(vb6_FixedStrToBSTR(r.f, 8));',
        'vb6_BSTR_AssignMove(&vb6_ret_F, vb6_LSetFree(vb6_BSTR_FromStr(L"ab"), 5));',  # 返回值槽
        'vb6_DebugWriteBSTR(x);',                       # 形参按**字符串**打 (账 #118 ③)
        'vb6_DebugWriteLong((int32_t)(((int32_t)(8))));'  # Len(模块级定长串) ≡ 声明长度 N
    )
    Test-EmitcAbsent "fixedstr_emitc_no_ice" @("$Tests\test_fixedstr_decl.bas") @(
        '(ICE)',                                        # ICE 兜底文案: 出现即本批又崩了
        '((int32_t)sizeof(gT))',                        # 别把定长串的 Len 折成指针宽
        'vb6_Len(gT)',                                  # 更别退回"值长度"那条 (账 #118 就是它)
        'vb6_DebugWriteLong((int32_t)x)'                # 形参按数值打的旧形状, 不许回来
    )
    # 账 #118 运行侧判据: 七个落点的补空格/截断/Len≡N, 双架构。
    # 「初始化用 0 填充」那一条**不在这里钉** —— NUL 在 Debug.Print 上不可见, 见用例头注释;
    # 第 ⑦ 段 `FS-i=[...]` 也**不做判据**: 调用点实参侧的收口本批没做 (用例头写了原因与修法)。
    # (注册已归位到 bas 块的「七份运行期夹具」段 —— 账 #475 第一百七十九刀。)
    # 账 #119: AssignMove 铺到局部/形参/ByRef 写穿三类目标 (以前只有模块级目标走这条)。
    # 这四行是"机制本体"的直接断言 —— 真跑那只 S119-leak-ok 只说结果, 这里钉的是发码形状:
    #   136 行那条循环体 (Left 的自有临时) / 定长串 String$ / ByRef 形参解引用目标
    #   / 借用侧 (变量赋给变量) 必须**留在**深拷贝 —— 它错了就是悬垂, 不是泄漏。
    Test-EmitcShape "strleak_emitc_move" @("$Tests\test_str_leak.bas") @(
        # 第八十六刀: Left 进了守卫白名单 ⇒ 这行变成“先算进 BSTR 临时量、再移动”，
        # 针拆两截：取值那一行原样在场 + 目标吃临时量。
        '? (vb6_Left(gBig, 64)) : NULL;',
        'vb6_BSTR_AssignMove(&s, _av',
        'vb6_BSTR_AssignMove(&t, vb6_String((*n), 67));',
        # 第一百九十二刀 (§11.175): MakeTag 自身没有 On Error ⇒ 这行进了语句级守卫
        # （目标吃临时量: 先算进 _avN, 序号没变才移动、变了就释放 —— 真机 D1 那族）。
        # 钉“守卫后仍走移动”这个形状，不钉 _avN 的编号（它随 stmtAbortSeq_ 走）。
        # 第二百六十三刀 (§11.245): 守卫改问 vb6_ErrSame（callee 里被接住的错误不算本语句 raise），
        # 形状不变，只是判据那一截换了名字 —— 针跟着换，仍不钉 _avN 的编号。
        'if (vb6_ErrSame(_e0)) vb6_BSTR_AssignMove(&(*o), _av',
        'vb6_BSTR_Assign(&d, s);'
    )
    Test-EmitcAbsent "strleak_emitc_no_move_borrowed" @("$Tests\test_str_leak.bas") @(
        'vb6_BSTR_AssignMove(&d, s);',                  # 借来的值绝不能被"移动"走
        'vb6_BSTR_AssignMove(&vb6_ret_MakeTag, t);'     # 返回变量同理 (t 是局部, 还要用)
    )
    # 账 #122: 赋值那一刻的隐式 CStr。四条钉"该折的折了" (字面量/变量/浮点/内置标量函数),
    # 三条钉"不该折的一条都没动": 返回串的工程函数、返回串的内置函数、以及 Fix 140 那条
    # Byte() 数组还原 —— 最后这条是本轮护栏抓出来的真回归 (Charts 2020 的 Caption 那一行
    # 一度被发成 vb6_CStrByte(vb6_ByteArrayToString(..))), 出现即复发。
    Test-EmitcShape "cnum_emitc_wrapped" @("$Tests\test_str_cnum_assign.bas") @(
        'vb6_BSTR_AssignMove(&s, vb6_CStrLong(123));',
        'vb6_BSTR_AssignMove(&s, vb6_CStrDbl(d));',
        'vb6_BSTR_AssignMove(&s, vb6_CStrBool(bo));',
        # 账 #465 §B164: 里层那一枚现造的带权临时量现在**提了名** —— 转换（vb6_CStrLong(vb6_Len(..))）
        # 没变, 只是落进了临时量的声明里 ⇒ 钉的形状改成「声明 + 引用」两枚。
        'BSTR _own_2 = vb6_BSTR_FromStr(L"abcd");',
        'vb6_BSTR_AssignMove(&s, vb6_CStrLong(vb6_Len(_own_2)));'
    )
    Test-EmitcAbsent "cnum_emitc_no_overwrap" @("$Tests\test_str_cnum_assign.bas") @(
        'vb6_CStrLong(vb6_MakeStr(',                    # 返回 String 的工程函数不许当数值折
        'vb6_CStrLong(vb6_Left(',                       # 返回 String 的内置函数同理
        'vb6_CStrByte(vb6_ByteArrayToString('           # Fix 140 那支转完就是字符串了
    )
    # 账 #123: 发码面钉"Byte 可见"。四条钉该出现的形状 (装箱带收窄、赋 String 走 CStrByte、
    # 比较走直接 C 比较而不是取地址), 三条钉那两种**修复前**的形状不许再出现 —— 尤其
    # vb6_VarCmpLongEq(&bt,…) 这一族: 助手签名是 (vb6_VARIANT*, int32_t), 拿 1 字节对象的
    # 地址当 16 字节 VARIANT 传, 它一出现就是"读邻居栈当 vt"的静默错答案回来了。
    Test-EmitcShape "byte_emitc_visible" @("$Tests\test_byte_visible.bas") @(
        'v = vb6_VariantByte((uint8_t)(bt));',
        'v = vb6_VariantByte((uint8_t)(gb));',
        'vb6_BSTR_AssignMove(&s, vb6_CStrByte(bt));',
        'vb6_CStrBool((-(bt == 65)))'
    )
    Test-EmitcAbsent "byte_emitc_no_variant_addr" @("$Tests\test_byte_visible.bas") @(
        'vb6_VarCmpLongEq(&bt,',                        # 局部 Byte 不许再被当 VARIANT 取地址
        'vb6_VarCmpLongEq(&b,',                         # 形参同 (B16 那形修复前就是这条)
        'vb6_VariantLong(bt)'                           # 装箱不许退成 VT_I4
    )
    # ai/029 C29-DT-a: DTPicker 换成原生 SysDateTimePick32（D6：不碰 MSCOMCT2.OCX，32 位进不了 x64）。
    # 改之前这枚控件走的是"第三方 OCX 按 COM 后期绑定"那一组 => 工程没引用类型库时连符号都查不到，
    # 属性读回空、写进去静默丢，而编译与退出码全都好看。24 条读数的分工：
    #   DT1-DT5  创建样式进窗口（三枚各一种设计期组合：长日期+CheckBox / 全默认 / 时间+UpDown）
    #   DT6-DT8  控件侧读数 DTM_GETIDEALSIZE：长日期明显比时间宽，且三枚各自算各自的
    #   DT9-DT11 运行期切档时"样式位"与"控件自己算的宽度"**一起**跟着改（只动一边就是假绿）
    #   DT12-DT14 CustomFormat 与 dtpCustom 那一位（原生只有 DTM_SETFORMATW、没有 Get 对称项 ⇒ 串自存）
    #   DT15-DT21 下拉月历五色：逐格读回 + 改一格其余四格不动（序号撞车的负控）+ 两枚控件各自一格
    #   DT22-DT24 设计期 CustomFormat 那条字符串路（.frm 里带引号 → 去引号 → 当 C 字面量发）
    #   DT25-DT36（C29-DT-b）Date 值面：Value/MinDate/MaxDate 往返、改一端不动另一端、越界被控件拒绝
    #     （值保持原样，不是钳到边界）、以及未勾那一态（原生仍回填内部日期 ⇒ GetValue 认返回标志回 0）
    #   DT37-DT42（C29-DT-c）DTN_* 事件面：三条各派发一次（Change/DropDown/CloseUp 码值 -759/-754/-753，
    #     两两撞车的负控就是"发 DropDown 时 Change 计数不许动"）、Sim 从 dt2 发而 dt1 的 handler 不许动
    #     （hwndFrom 认来源）、以及**控件自己**发的通知也走同一条链（DT41 拨日期看得见增量、DT42 那条
    #     空转的 CheckBox 写一下都不许加）。计数一律比增量：Form_Load 半截就写过好几回值。
    # 两条量出来的口径（原文写在夹具头注释里）：① CheckBox / UpDown 只能在**创建时**给（子窗口
    # 的创建参数，事后写 GWL_STYLE 会被控件抹回 —— DT11 就是钉这条边界的针，做成真运行期切换时
    # 它必须翻红）；Format 切档运行期倒是有效（DT9/DT10）。② 光读 GWL_STYLE 会自洽地假绿（SDK 的
    # DTS_TIMEFORMAT=0x9 自带 bit0=UPDOWN），所以格式类判据一律配一条 DTM_GETIDEALSIZE 控件侧读数。
    # 本机读数：x64 与 x86 各 42/42（宽度 143/64/95/121 与事件计数两架构逐字相同）；
    # 拿 DT-a 之前的编译器（c298c_base_C3.exe，那时无原生 DTPicker）跑同一件夹具 = 37 红 / 5 绿，
    # 绿的正是五条"负向"读数 (DT11/DT21/DT33/DT35/DT42 —— 都成立在"什么都没发生"上)。
    # DT-c 还有一条更紧的负控：Sim 钩子接上前（同一件夹具、同一个新编译器，只是调用点少写
    # 一对括号 ⇒ 整条语句被当属性读丢掉），DT37-DT40 四条当场红、接上就绿。
    # ⚠ 判据方法的写法有讲究：`dt1.SimChange`（不带括号）在语义层是**属性读**，发码一条都不发；
    # 必须写 `dt1.SimChange()` 才走调用路。这条由上面那条针 (vb6_DTP_SimChange…) 钉住。
    $dtNeedles = @("CTRLDATETIME-DONE") + (1..42 | ForEach-Object { "DT$_=Y" })
    # 128-a: CheckBox 的 CStr / TypeName / VarType 三个面 (VB6 要 True/Boolean/11)
    $dtNeedles += @("DT43=True/Boolean/11")
    Test-Vbp "ctrldatetime" "$Tests\ctrldatetime\DtfApp.vbp" $dtNeedles
    Test-Vbp "ctrldatetime_x86" "$Tests\ctrldatetime\DtfApp.vbp" $dtNeedles -Arch "x86"
    # 发码面两面都钉：创建样式位逐枚钉（1409286150 = 长日期+复选框；1409286153 = 时间位+UpDown 位，
    # 合起来恰好就是 SDK 的 DTS_TIMEFORMAT 0x9 —— 那条撞车在发码里留个可见的痕迹），
    # 反面断这枚控件的属性不许再走 COM 兜底、工程里不许再出现 CoCreateInstance。
    Test-EmitcShape "dt_emitc_shape" @("$Tests\ctrldatetime\DtfApp.vbp") @(
        '"SysDateTimePick32", "",',
        '1409351686L, 0L,',
        '1409351689L, 0L,',
        'vb6_DTP_Init((void*)vb6_hwnd_dt4, L"yyyy-MM-dd HH:mm");',
        'vb6_DTP_SetCheckBox(vb6_hwnd_dt2, (-1));',
        'vb6_DTP_SetCustomFormat(vb6_hwnd_dt2, vb6_BSTR_FromStr(L"yyyy-MM-dd"));',
        # C29-DT-b：Date 走的是**裸 double 变量**（`Dim d As Date` 发成 `double d`），
        # 不经过任何装箱 —— 这条针就是别让值面哪天退回 VARIANT 形状而没人察觉。
        'vb6_DTP_SetValue(vb6_hwnd_dt2, dReq);',
        'vb6_DTP_GetValue(vb6_hwnd_dt2',
        'vb6_DTP_SetHasDate(vb6_hwnd_dt1, 0);',
        # C29-DT-c：派发那三分支的形状（码值撞在同一个负数段里，写错一位就静默不派发，
        # 所以三条各钉一条，且钉的是"码值 + 认来源的那枚句柄"这一整对）。
        'pNM42->code == -759 && (void*)pNM42->hwndFrom == vb6_hwnd_dt1',
        'pNM42->code == -754 && (void*)pNM42->hwndFrom == vb6_hwnd_dt1',
        'pNM42->code == -753 && (void*)pNM42->hwndFrom == vb6_hwnd_dt1',
        'pNM42->code == -759 && (void*)pNM42->hwndFrom == vb6_hwnd_dt2',
        'vb6_DTP_SimChange((void*)vb6_hwnd_dt1)',
        'vb6_DTP_SimCloseUp((void*)vb6_hwnd_dt1)',
        # 处理器调用名的解析也钉一条：形参表必须是空的（VB6 这三条都没有参数），
        # 写错成带参就会在链接期 LNK2019、而编 C 阶段看不出任何异常。
        'extern void vb6_dt1_Change();',
        'vb6_CStrBool(vb6_DTP_GetCheckBox('
    )
    Test-EmitcAbsent "dt_emitc_no_com_fallback" @("$Tests\ctrldatetime\DtfApp.vbp") @(
        'vb6_ComGetObjectProp(vb6_hwnd_dt1',
        'vb6_ComSetObjectProp(vb6_hwnd_dt1',
        # DT-b 的 Value 也不许再走 COM 兜底（那正是它改之前整枚控件的默认下场）
        'vb6_ComGetObjectProp(vb6_hwnd_dt2, L"Value")',
        # DT-c 的三条判据方法一旦被下面那条 axSlotObj 分支先吃掉，就会编成
        # 「取 SimChange 属性 + Item 下标」—— 编得过、跑起来什么都不发（C29-8c 实测踩过）。
        'vb6_ComGetObjectProp(vb6_hwnd_dt1, L"SimChange")',
        'CoCreateInstance',
        'vb6_CStrLong(vb6_DTP_GetCheckBox('
    )
    # ai/029 C29-MV-a: MonthView 换成原生 SysMonthCal32（D6：不碰 MSCOMCT2.OCX，32 位进不了 x64）。
    # 22 条读数的分工：
    #   MV1-MV4   创建样式进窗口（四枚各一种设计期组合：MultiSelect+MaxSelCount+多月 / 全默认 /
    #             周号 / 不要今天），mv2 那条同时是"没写的不被继承"的对照
    #   MV5-MV6   多月平铺问**控件自己**：MCM_GETCALENDARCOUNT 说 mv1 眼下画了 2 个月、mv2 画 1 个
    #   MV7-MV10  MCM_GETMINREQRECT 的控件侧尺寸：周号加宽、今天那一行加高、多月不改单月的最小尺寸
    #   MV11-MV17 六色逐格读写 + 改一格其余五格不动（MCSC_ 序号撞车的负控）+ 两枚控件各自一格
    #   MV18-MV20 MaxSelCount 真往返过控件；**没挂 MCS_MULTISELECT 的那枚写不进去**（写完读回还是
    #             原生默认的 1）—— 这一条比 GWL_STYLE 硬，问的是控件按没按那位办事
    #   MV21      运行期改 ShowToday：样式位落得下**且**控件的最小尺寸跟着变（与 DTPicker 那两位
    #             被抹回去相反，MV 这一族运行期是有效的 —— 两枚控件的边界各量各的，不互相外推）
    #   MV22      通用属性面 + 两枚不串台
    #   MV23-MV31（C29-MV-b）Date 值面。两条量出来的硬边界决定了这一批的形状：
    #     ① **两张表互斥** —— 没挂 MCS_MULTISELECT 时 MCM_GET/SETCURSEL 有效而 GET/SELRANGE
    #        一律失败，挂了正好反过来 ⇒ MV28 钉非多选那侧读不出范围、MV31 钉多选那侧读不出
    #        Value（两条合起来才是这条互斥，单钉一条会放过"只实现了一半"的改动）；
    #     ② SETSELRANGE 收的是**闭区间**、控件内部存成半开、GETSELRANGE 原样吐内部值 ⇒
    #        不折回来止端恒比写入值多一天（GetSelEnd 折一天；MV26/MV27 钉往返与"改一端不动
    #        另一端"）；MV32/MV33 钉 MaxSelCount 真夹得住范围、而且夹的是"往里扩"那头、
    #        不挤掉已经选好的那端。
    #     判据一律以"本月 1 号"为基准推日期，不写死 —— 原生只让在**当前显示的那一个月**里选，
    #     写死就会在 CI 的未知日期上于月初/月末随机红（同一条纪律见 022 账 #79）。
    #   MV33-MV37（C29-MV-c）DateClick（原生 MCN_SELCHANGE = -749）：MV34 走完整派发链**且参数
    #     就是负载里那一天**（这条同时是 ABI 针 —— ByVal 参数按值传，写成指针形状时 x64 侥幸对、
    #     x86 当场错值，实测踩过）；MV35 认来源（从 mv2 发的不许叫 mv1）；MV36 钉"程序化改选
    #     不叫 DateClick"（原生只由用户交互驱动，与 DT-c 的 Change 同型口径）；MV37 钉没写
    #     处理器的那枚控件发了通知也不许把别人的 handler 顺带叫起来。
    # 本机读数：x64 与 x86 各 37/37；原始读数两架构逐字相同
    # （`R=1/1 218/242/178/159` = 默认上限/写后仍、单月最小尺寸 218×178、带周号 242 宽、
    #   去掉今天那一行 159 高；`E=2/1/46271` = 两条事件计数 + 最后收到的日期序列）。
    # 负控 = 拿 DT/MV 之前的二进制（.build/c298c_base_C3.exe）跑同一件夹具 = 32 红 / 5 绿。
    # 留绿的五条（MV4/MV9/MV17/MV28/MV31）全是"应当为 0 / 应当相等"那类**边界针** ——
    # 什么都不实现的空控件也满足它们，所以这几条不承担"验货"，只承担"别把边界改回去"；
    # 真正盘货的是另外 28 条。（记下来是免得下一个人把"BASE 有 5 绿"读成判据松。）
    $mvNeedles = @("CTRLMONTHVIEW-DONE") + (1..40 | ForEach-Object { "MV$_=Y" })
    # 128-a: MultiSelect / ShowToday 的 CStr 与 TypeName (ShowToday 此时已被 MV21 打开)
    $mvNeedles += @("MV41=True/True/Boolean")
    Test-Vbp "ctrlmonthview" "$Tests\ctrlmonthview\MvfApp.vbp" $mvNeedles
    Test-Vbp "ctrlmonthview_x86" "$Tests\ctrlmonthview\MvfApp.vbp" $mvNeedles -Arch "x86"
    # 发码两面都钉：类名 + 四条创建样式位逐枚钉（1409286146 = 基+MULTISELECT / 1409286148 = 基+
    # WEEKNUMBERS / 1409286160 = 基+NOTODAY，注意 ShowToday 与原生那位是**反**的：.frm 写 False
    # 才挂上去），设计期 Init 连多月与 MaxSelCount 一起钉；反面断这枚控件不许再走 COM 兜底。
    Test-EmitcShape "mv_emitc_shape" @("$Tests\ctrlmonthview\MvfApp.vbp") @(
        '"SysMonthCal32", "",',
        '1409351682L, 0L,',
        '1409351684L, 0L,',
        '1409351696L, 0L,',
        'vb6_MV_Init((void*)vb6_hwnd_mv1, 1, 2, 7);',
        'vb6_MV_Init((void*)vb6_hwnd_mv2, 1, 1, -999);',
        'vb6_MV_SetMaxSelCount(vb6_hwnd_mv1, 3);',
        'vb6_MV_SetShowToday(vb6_hwnd_mv4, (-1));',
        'vb6_MV_GetMonthCount(vb6_hwnd_mv2',
        # MV-b：Date 走**裸 double / 裸算术式**，一个装箱都不过（同 DT-b 那条纪律）。
        'vb6_MV_SetValue(vb6_hwnd_mv2, 44562.75);',
        'vb6_MV_SetSelStart(vb6_hwnd_mv1, (d0 + 1))',
        'vb6_MV_GetSelEnd(vb6_hwnd_mv1',
        # MV-c：派发那一条钉"码值 + 认来源的那枚句柄"这一整对，处理器签名钉**按值收 Date**
        # （ByVal 的 ABI；写成指针形状时 x64 侥幸能跑、x86 错值，所以两头都得钉）。
        'pNM42->code == -749 && (void*)pNM42->hwndFrom == vb6_hwnd_mv1',
        'extern void vb6_mv1_DateClick(double);',
        'vb6_mv1_DateClick(vb6_MV_NotifyDate((void*)lParam));',
        'vb6_MV_SimDateClick((void*)vb6_hwnd_mv1, (d0 + 4))',
        'vb6_CStrBool(vb6_MV_GetMultiSelect('
    )
    Test-EmitcAbsent "mv_emitc_no_com_fallback" @("$Tests\ctrlmonthview\MvfApp.vbp") @(
        'vb6_ComGetObjectProp(vb6_hwnd_mv1',
        'vb6_ComSetObjectProp(vb6_hwnd_mv2',
        'vb6_ComGetObjectProp(vb6_hwnd_mv3, L"MaxSelCount")',
        # 值面那三格也不许退回 COM 兜底
        'vb6_ComSetObjectProp(vb6_hwnd_mv2, L"Value"',
        'vb6_ComGetObjectProp(vb6_hwnd_mv1, L"SelEnd")',
        # MV-c：判据方法一旦被 axSlotObj 那条分支先吃掉，就编成「取 SimDateClick 属性 +
        # Item 下标」—— 编得过、跑起来什么都不发（C29-8c / DT-c 各踩过一次）。
        'vb6_ComGetObjectProp(vb6_hwnd_mv1, L"SimDateClick")',
        'CoCreateInstance',
        'vb6_CStrLong(vb6_MV_GetMultiSelect('
    )
    # ai/029 C29-RT-a: RichTextBox 换成原生 Msftedit.dll 的 RICHEDIT50W（D6：不碰 RICHTX32.OCX）。
    # 改之前这枚控件同样**连窗口都没有**（controlTypeToWin32Class 缺格）⇒ 属性读全靠"什么都不写
    # 也满足"的那副样子：负控（.build/c298c_base_C3.exe，DT/MV 之前的二进制）跑同一件夹具
    # = **22 红 / 10 绿**，留绿的十条（RT2/4/6/7/12/15/16/21/26/27）全是"读回 0 / 空 / 反向判断"
    # 那一类；其中 rt1.VScrollRange 在 BASE 下**连数都没打出来**（原始行 `S=0/0//0/0` 那个空位
    # = 账 #82 那条既有缺陷：未登记的控件属性按数值读会漏裸指针）。真跑：x64 与 x86 各 32/32。
    #
    # 三条量出来的口径决定了这一批为什么长这样（三轮 C 探针 `.build/rtprobe3.c`，读数在 029 §九）：
    #   ① **滚动条归控件管，样式位会被它自己抹掉** —— 创建时给了 WS_VSCROLL，空文本下 GWL_STYLE
    #      那两位就没了（不需要滚动就把 bar 连样式位一起拆），灌 60 行才自己回来。所以 cgen 一并挂
    #      ES_DISABLENOSCROLL(0x2000) 让位稳定；而**事后** SetWindowLong 加那两位只有外观、量程停在
    #      默认 0..100（内容真高 0..1281）⇒ 这四位刻意**没有写口**，判据除样式位还配一条控件自己的
    #      读数 VScrollRange/HScrollRange（RT11-RT15：挂 bar 的两枚随内容长过 100、没挂的那枚不动）。
    #   ② ReadOnly 走 EM_SETREADONLY 事后有效 —— 与 ① 正相反，同一枚控件里两种属性各有各的
    #      "事后行不行"，不许互相外推。
    #   ③ WordWrap 的原生方向与网上那段经典片段**相反**：EM_SETTARGETDEVICE 的 lParam 才是目标 DC，
    #      NULL = 折到本窗客户区宽（= VB6 的 True），传 GetDC(本窗) = 目标宽变成整屏（不折）。
    #      原生从没调过这条时是"不折"，与 VB6 默认相反 ⇒ 设计期没写也要显式下发一次 True。
    #      EM_SET/GETWRAPMODE 在这枚上问不出也设不动（mode 恒读 0）⇒ 只能自存窗口属性。
    # 顺带修了一条同族既有缺陷：vb6_Get/SetBorderStyle 只认 "Edit" 类，RICHEDIT50W 落到"存属性"
    # 那条兜底分支，而 SetPropW(0) 等于**删属性**（GetPropW 回 NULL ⇒ 恒读默认 1）⇒ BorderStyle=None
    # 永远设不上（RT5/RT6 就是它的正负两面）。
    # ---- C29-RT-b（同一件夹具往后接 RT33..RT58）= Sel* 的格式面 ----
    # 三态问法（第三/四轮探针）：EM_GETCHARFORMAT / EM_GETPARAFORMAT 把"选区内不一致"那一位从返回的
    # dwMask 里清掉（只问 italic：全一致 0xFFFFFFFF、跨界 0xFFFFFFFD；字符面连返回值都等于那张掩码）。
    # 本项目没有 Null 可回 ⇒ 混合一律按"没有"那一头（False / 0 / 空串）—— 与 VB6 教的 `= True` 等价。
    # 两条折算也是这格量出来的：字号原生单位 1/20 磅（RT46 读回 14）、对齐 VB6 0左/1中/2右 对原生
    # 1/3/2（不折算就会把"居中"读成"右对齐"，RT49/RT50 钉住）；悬挂缩进用 PFM_OFFSET 取负，
    # PFM_OFFSETINDENT 会把整段推走（实测 720 → 960），不是悬挂。
    # BASE（本批之前的编译器）同一件夹具 = 20 绿 / 38 红：RT33-RT58 里 16 条当场红，剩下 10 条是
    # "应当为 0 / 应当相等"那类反向针（什么都不实现也满足它们）—— 与 DT/MV 每次的分布同型。
    $rtNeedles = @("CTRLRICHTEXT-DONE") + (1..89 | ForEach-Object { "RT$_=Y" })
    # 128-a: ReadOnly / WordWrap 的 CStr 与 TypeName (rt1 设计期就没开换行)
    $rtNeedles += @("RT90=True/False/Boolean")
    # 账 #161: 只动选区不该发 Change (RT91) / 一次赋值恰好一条 (RT92)
    $rtNeedles += @("RT91=Y", "RT92=Y")
    Test-Vbp "ctrlrichtextbox" "$Tests\ctrlrichtextbox\RtfApp.vbp" $rtNeedles
    Test-Vbp "ctrlrichtextbox_x86" "$Tests\ctrlrichtextbox\RtfApp.vbp" $rtNeedles -Arch "x86"
    # 发码正面：类名 + 四位创建样式逐枚钉（1409286148 = 基+ES_MULTILINE，rt2 全默认；
    # 1411391492 = 基+VSCROLL+DISABLENOSCROLL / 1410342916 = 基+HSCROLL+DISABLENOSCROLL /
    # 1412440068 = 基+两个+DISABLENOSCROLL），设计期 Init 连 WordWrap/ReadOnly 一起钉（-999 = 没写），
    # 初值文本钉"句柄赋值之后才发"那一条，选区/上限/量程读数钉走的是原生 getter 而不是 COM 兜底。
    Test-EmitcShape "rt_emitc_shape" @("$Tests\ctrlrichtextbox\RtfApp.vbp") @(
        '"RICHEDIT50W", "",',
        '1412505604L, 0L,',
        '1409351684L, 0L,',
        '1411457028L, 0L,',
        '1410408452L, 0L,',
        'vb6_RTB_Init((void*)vb6_hwnd_rt1, 0, -999);',
        'vb6_RTB_Init((void*)vb6_hwnd_rt2, -999, -999);',
        'vb6_RTB_Init((void*)vb6_hwnd_rt3, -999, 1);',
        'vb6_SetBorderStyle((void*)vb6_hwnd_rt1, 1);',
        'SendMessageW((HWND)vb6_hwnd_rt1, WM_SETTEXT, 0, (LPARAM)L"DesignText-Alpha");',
        'vb6_RTB_SetSelText(vb6_hwnd_rt2, vb6_BSTR_FromStr(L"XY"));',
        'vb6_RTB_SetWordWrap(vb6_hwnd_rt3, (-1));',
        'vb6_RTB_SetMaxLength(vb6_hwnd_rt2, 20);',
        'vb6_RTB_GetVScrollRange(vb6_hwnd_rt3',
        # C29-RT-c: TextRTF 读写两面 + 三条方法的发码形状（含两个可选实参缺省填什么）
        'vb6_RTB_GetTextRTF(vb6_hwnd_rt4)',
        'vb6_RTB_SetTextRTF(vb6_hwnd_rt3, sRtf);',
        'vb6_RTB_SaveFile((void*)vb6_hwnd_rt4, sPath, 0);',
        'vb6_RTB_LoadFile((void*)vb6_hwnd_rt3, sPath, 0);',
        'vb6_RTB_SaveFile((void*)vb6_hwnd_rt4, sPath2, 1);',
        'vb6_RTB_LoadFile((void*)vb6_hwnd_rt3, sPath2, 1);',
        'vb6_RTB_Find((void*)vb6_hwnd_rt4, vb6_BSTR_FromStr(L"alph"), 0, (-1), 1)',
        'vb6_RTB_Find((void*)vb6_hwnd_rt4, vb6_BSTR_FromStr(L"nope-not-here"), -1, -1, 0)',
        'vb6_RTB_GetHScrollRange(vb6_hwnd_rt4',
        # RT-b：四条效果走 CHARFORMAT2W 的同一族 setter（布尔按 VB6 的 -1/0 发），
        # 颜色/字体名/字号/对齐/三缩进各一条 —— 全部钉"裸调用 + 裸数值"，不许出现装箱。
        'vb6_RTB_SetSelBold(vb6_hwnd_rt2, (-1));',
        'vb6_RTB_SetSelUnderline(vb6_hwnd_rt2, (-1));',
        'vb6_RTB_SetSelStrikethru(vb6_hwnd_rt2, (-1));',
        'vb6_RTB_GetSelItalic(vb6_hwnd_rt2',
        'vb6_RTB_SetSelColor(vb6_hwnd_rt2, col);',
        'vb6_RTB_SetSelFontName(vb6_hwnd_rt2, vb6_BSTR_FromStr(L"Courier New"));',
        'vb6_RTB_SetSelFontSize(vb6_hwnd_rt2, 14);',
        'vb6_RTB_GetSelFontSize(vb6_hwnd_rt2',
        'vb6_RTB_SetSelAlignment(vb6_hwnd_rt2, 2);',
        'vb6_RTB_SetSelIndent(vb6_hwnd_rt2, 720);',
        'vb6_RTB_SetSelRightIndent(vb6_hwnd_rt2, 1440);',
        'vb6_RTB_SetSelHangingIndent(vb6_hwnd_rt2, 360);',
        'vb6_RTB_GetSelHangingIndent(vb6_hwnd_rt2',
        # C29-RT-d: 两条事件的派发形状。Change 走 WM_COMMAND/1024(EN_UPDATE，**不是** EDIT 那
        # 条 768)；SelChange 两条通道各一条 arm（WM_COMMAND/1815 与 WM_NOTIFY/1794），
        # 判据侧 SimNotify 的发码形状也钉死 —— 标记没被语句路消费掉的症状就是运行期一声不响。
        'if (id == 100 && code == 1024) {',
        'if (id == 102 && code == 1024) {',
        'if (id == 100 && code == 1815) {',
        'if (pNM42->code == 1794 && (void*)pNM42->hwndFrom == vb6_hwnd_rt1) {',
        'extern void vb6_rt1_Change(); vb6_rt1_Change();',
        'extern void vb6_rt3_SelChange(); vb6_rt3_SelChange();',
        '{ vb6_RTB_SimNotify((void*)vb6_hwnd_rt1, (int32_t)1794); }',
        'vb6_CStrBool(vb6_RTB_GetReadOnly('
    )
    # 反面：这枚控件不许再走 COM 后期绑定；而 ScrollBars 那四位**不许有写口** ——
    # 事后写只有外观、没有量程，发一条"写得动但什么都不改"的 setter 比不发更难查。
    Test-EmitcAbsent "rt_emitc_no_com_fallback" @("$Tests\ctrlrichtextbox\RtfApp.vbp") @(
        'vb6_ComGetObjectProp(vb6_hwnd_rt1',
        'vb6_ComSetObjectProp(vb6_hwnd_rt2',
        'vb6_ComGetObjectProp(vb6_hwnd_rt3, L"MaxLength")',

        # C29-RT-c 的反面：三条方法与 TextRTF 都不许再落回拿 HWND 当 IDispatch 那条假路
        # （打了标记却没在语句路消费掉的症状就是编得过、运行期一声不响 —— 本线踩过三次）。
        'vb6_ComCall(vb6_hwnd_rt4, L"Find"',
        'vb6_ComGetObjectProp(vb6_hwnd_rt4, L"TextRTF")',
        'vb6_ComSetObjectProp(vb6_hwnd_rt3, L"TextRTF"',
        'vb6_ComCall(vb6_hwnd_rt3, L"LoadFile"',
        # RT-d：SimNotify 也不许落回"把 HWND 当 IDispatch"那条假路
        'vb6_ComCall(vb6_hwnd_rt1, L"SimNotify"',
        'vb6_RTB_SetScrollBars',
        # RT-b：格式面也不许退回 COM 兜底（一条都不许）
        'vb6_ComGetObjectProp(vb6_hwnd_rt2, L"SelBold")',
        'vb6_ComSetObjectProp(vb6_hwnd_rt2, L"SelColor"',
        'vb6_ComSetObjectProp(vb6_hwnd_rt2, L"SelAlignment"',
        'CoCreateInstance',
        'vb6_CStrLong(vb6_RTB_GetReadOnly('
    )
    # ai/029 C29-5a: Toolbar 换成原生 ToolbarWindow32（D6：不碰 MSCOMCTL.OCX）。
    # 改之前这枚控件**连窗口都没有**：controlTypeToWin32Class 缺格，而且被"ImageList || Toolbar
    # 走 CoCreateInstance"那一组扣住 (直接 continue) => vb6_hwnd_tb1 压根不声明 —— 实测读一个
    # tb1.Visible 就是 `C2065: vb6_hwnd_tb1 未声明的标识符`，整件工程编不过。12 条读数：
    # 设计期三条按钮进了控件 (TB1，问的是原生 TB_BUTTONCOUNT 不是我那张表)、没写的不被继承 (TB2)、
    # 矩形按 .frm (TB3-TB4，证 CCS_NORESIZE|CCS_NOPARENTALIGN 那两位)、标量属性设计期与默认
    # (TB5-TB7)、运行期可逆赋值 (TB8-TB9)、两枚不串 (TB10)、通用属性面 (TB11-TB12)。
    # Visible 刻意不问: 无头跑里父窗从未 ShowWindow，任何子窗口的 Visible 读数都是假 (TreeView 那
    # 条 TV1 同因)，换成与父窗无关的 Enabled 才问得出东西。
    # 路上量到两条 v6 主题的坑，都写进了 RTL 注释: TB_RESET 之后 TB_ADDBUTTONSW 会返回 TRUE
    # 却一个按钮都不加 (所以只 append/insert)；C3 的产物嵌了 Common-Controls 6.0 的 manifest，
    # v6 工具栏**没被告知结构体尺寸就静默吞按钮** (不嵌 manifest 的独立 C 探针在 v5 下是好的)
    # => 发按钮前先 TB_BUTTONSTRUCTSIZE。
    # ai/029 C29-5b: 同一个工程再加 15 条 Buttons/Button 读数 (TB13-TB27)。集合是**真 IDispatch**
    # (vb6forms_memberobj.c 的 BUTTONS 族，与 8b 的 Nodes 同一条 cheapest route)。分界: Caption /
    # Image / Enabled / Visible / Value 现问控件 (TB_GET/SETBUTTONINFOW)，Key / Tag / ToolTipText /
    # Style / Width 住 5a 那张表 (原生 fsStyle 分不出「占位符」那一档，ToolTipText 的原生面要
    # TTN_GETDISPINFO)。TB15 那条尤其值钱: 它证的是**设计期 caption 真进了控件的字符串表**
    # (iString 往返)，5a 只数过按钮个数、没验过文字。
    # 路上量到一条 v6 主题坑: TB_ADDBUTTONSW **不吃调用方给的 fsState** (实测建完读回 0，
    # 连 TBSTATE_ENABLED 都没有) ⇒ Button.Enabled 的默认读数会是 False，与 VB6 相反；
    # 建完补一条 TB_SETBUTTONINFOW 把启用位打上去 (TB19 就是这条的读数)。
    # 负控两条 (红在哪几条是**量出来的**，不是推的): ① `tb1.Buttons.Remove "open"` 换成
    #   一个不存在的 Key => **只红 TB26** (TB27 常绿是对的: 后面 Clear 照样把两边清空)。
    #   ② .frm 里把 tb1 的 `TextStyle` 从 1 改成 0 => 红 **TB5、TB10、TB27** —— 前两条是
    #   5a 的设计期/默认对照，第三条正是"集合那条路没把标量属性面抢走"的读数。
    # C29-5c 加 TB28-TB34 (两条按钮事件)。**两条不在同一条通道上**: ButtonClick 走
    #   WM_COMMAND(id=控件的 idCommand, code=0, lParam=工具栏)，ButtonMenuClick 走
    #   WM_NOTIFY(TBN_DROPDOWN=-710, hdr.idFrom=同一个 id)，且只有 Style 5 那颗发得出 (TB33)。
    $tbNeedles = @("CTRLTOOLBAR-DONE") + (1..34 | ForEach-Object { "TB$_=Y" })
    Test-Vbp "ctrltoolbar" "$Tests\ctrltoolbar\TbApp.vbp" $tbNeedles
    Test-Vbp "ctrltoolbar_x86" "$Tests\ctrltoolbar\TbApp.vbp" $tbNeedles -Arch "x86"
    # ai/029 C29-M: 工程自带一份**不含清单**的 .res（ResFile32="no_manifest.res"，里面只有一条
    # 对话框模板）时，内置那份 comctl v6 清单必须照样进产物。旧判据只看"给没给 ResFile"，
    # 于是这种 VB6 里很常见的工程连内置的一起让掉 ⇒ 产物静默退回 v5.82（实测：BASE 编译器编
    # 同一件夹具，产物 0 份清单；改后 1 份且是内置那份）。清单数=1 同时挡住"两份 #1 打架"。
    $mfNeedles = @("CTRLMANIFEST-DONE", "CM1=Y", "CM2=Y", "CM3=Y")
    Test-Vbp "ctrlmanifest" "$Tests\ctrlmanifest\MfApp.vbp" $mfNeedles -ShardGroup "mfapp"
    # 主判据：这份工程的 .res 里没有清单 ⇒ 产物必须仍然带**内置那一份**（改前 BASE 编出来是 0 份）。
    # "恰好 1 份"同时挡住最坏的那种错：两份 #1 会让加载器直接报错。
    Test-ProductManifest "ctrlmanifest_builtin" "$OutDir\MfApp.exe" 1 "Microsoft.Windows.Common-Controls" "dpiAware" -ShardGroup "mfapp"
    Test-Vbp "ctrlmanifest_x86" "$Tests\ctrlmanifest\MfApp.vbp" $mfNeedles -Arch "x86" -ShardGroup "mfapp"
    Test-ProductManifest "ctrlmanifest_builtin_x86" "$OutDir\MfApp.exe" 1 "Microsoft.Windows.Common-Controls" "dpiAware" -ShardGroup "mfapp"
    # 发码面: 设计期四条逐参数钉 (含 -999 哨兵那条没写过的控件)、创建样式那个常量、
    # 反面断这枚控件不再走 vb6_com_ 槽 / CoCreateInstance / Buttons 的 COM 兜底。
    Test-EmitcShape "tb_emitc_shape" @("$Tests\ctrltoolbar\TbApp.vbp") @(
        'vb6_Toolbar_Init((void*)vb6_hwnd_tb1, -999, 1, -999, 2);',
        'vb6_Toolbar_Init((void*)vb6_hwnd_tb2, -999, -999, -999, -999);',
        'vb6_Toolbar_AddButton((void*)vb6_hwnd_tb1, 2, NULL, L"", 3, -1, NULL, 8);',
        # C29-5b: 三条发码形状针 —— 集合对象本体 (真 IDispatch 的入口，宿主槽必须是
        # vb6_hwnd_ 而不是 vb6_com_)、按 Key 取下标、Button 属性写落到 COM 派发上。
        # 第二条还钉住「省略的实参要发成 Missing 而不是 0」—— 0 会被当成插到第 1 格前面。
        'vb6_ComCallObject(vb6_Toolbar_Buttons((void*)vb6_hwnd_tb1), L"Item", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"save"))}, 1)',
        'vb6_ComCallObject(vb6_Toolbar_Buttons((void*)vb6_hwnd_tb1), L"Add", (void*[]){vb6_ComPackMissing(), vb6_ComPackBSTR(vb6_BSTR_FromStr(L"cut"))',
        'vb6_ComSetProp(b1, L"Enabled", vb6_ComPackBool(0))',
        # C29-5c: 两条按钮事件各钉一条发码形状 —— 第一条是 WM_COMMAND 那一路按 lParam 认
        # 来源、按 id 取按钮；第二条是 WM_NOTIFY 那一路的 TBN_DROPDOWN 分支；第三条钉 Sim
        # 走的是 RTL 直调 (不是"取属性 + Item"那条被吞成静默空转的路，见 8c 的教训)。
        'void* vb6_tbBtn5c = vb6_Toolbar_ButtonAt((void*)vb6_tbSrc5c, id);',
        'if (pNM42->code == -710 && (void*)pNM42->hwndFrom == vb6_hwnd_tb1) {',
        'vb6_Toolbar_SimButtonClick((void*)vb6_hwnd_tb1, 1);',
        '1409353996L, 0L,'
    )
    Test-EmitcAbsent "tb_emitc_no_ocx" @("$Tests\ctrltoolbar\TbApp.vbp") @(
        'vb6_com_tb1',
        'CoCreateInstance',
        'vb6_ComGetObjectProp(vb6_hwnd_tb1, L"Buttons")',
        'vb6_ComGetObjectProp(vb6_hwnd_tb1, L"SimButtonClick")'
    )
    # ai/028 V1 的另两个 R4 落点: 模块头 Attribute 的值与 CreateObject 的工程内 ProgID
    # 都写成反引号串 —— 前者折错则模块名对不上 .vbp, 后者折错则没有改写、运行期变查注册表。
    $rsProjNeedles = @("RP1=OK", "RP2=OK", "RP3=OK", "RP4=OK", "RP5=OK", "RP-DONE")
    Test-Vbp "rawstr_proj" "$Tests\rawstr_proj\RsApp.vbp" $rsProjNeedles
    Test-Vbp "rawstr_proj_x86" "$Tests\rawstr_proj\RsApp.vbp" $rsProjNeedles -Arch "x86"


    # P20-38: ProgressBar 复刻 (msctls_progress32, 不加载 mscomctl.ocx)。
    # PB11 盯 SetPropW 存 0 被当成"未设置"回落默认值的坑。
    # P20-43 修正: 期望串必须与夹具 Debug.Print 的**完整标签**逐字一致
    # (此前登记成缩写 "PB1=100", 夹具打的是 "PB1-MAX=100" -> GA 报 output mismatch,
    #  内容其实全对 —— 纯粹是注册表与夹具漂移)。
    Test-Vbp "ctrlprogress" "$Tests\ctrlprogress\CtrlProgress.vbp" @(
        "PB1-MAX=100", "PB2-MIN=0", "PB3-VALUE=0", "PB4-SCROLLSTD=1",
        "PB5-ORIENTH=0", "PB6-SET40=40", "PB7-MAX200=200", "PB8-D2MAX=10",
        "PB9-D2MIN=-10", "PB10-D2ORI=1", "PB11-D2SCR=0", "CTRLPROGRESS-DONE")

    # P20-39: ImageList 复刻 (comctl32 ImageList_* API, 不加载 mscomctl.ocx)。
    # 图片三路来源: ①设计期 .frx 裸 DIB ②运行期 LoadPicture (VB6 StdPicture = 活着的
    # IPicture) ③Remove/Clear 对混插集合的 key 表搬动。`ListImages("Key")` 按 Key 取项
    # 也在这里 (Item 实参是宽字符串不是下标)。
    # IL1~IL3 盯 .frx 记录布局: 16B GUID + magic + imgSize 必须让 readPicture 读到 808,
    # GUID 少写一个字节就会整条记录后移、静默丢掉两张图 (不报任何错)。
    # 三张 .bmp 是**运行期**由 LoadPicture 从 App.Path 读的, 必须拷进 $OutDir。
    Copy-Item "$Tests\ctrlimagelist\*.bmp" $OutDir -Force
    Test-Vbp "ctrlimagelist" "$Tests\ctrlimagelist\CtrlImageList.vbp" @(
        "IL1-DTCOUNT=2", "IL2-DTKEY1=dt1", "IL3-DTKEY2=dt2", "IL4-ADDRT=3",
        "IL5-COUNT=3", "IL6-AFTERRM=2", "IL7-KEY1=dt2", "IL8-AFTERRM2=1",
        "IL9-KEY1=rt", "IL10-COUNT=2", "IL11-KEY1=first", "IL12-BYKEY=first",
        "IL13-BYKEYIDX=1", "IL14-W=16", "IL15-SETW=32", "IL16-H=16",
        "IL17-AFTERCLR=0", "CTRLIMAGELIST-DONE")
    # C29-3 顺手补的覆盖: 这条以前**从来没有 x86 版本**。而 C29-3 撞出来的那个越界写
    # 恰恰只在 x86 暴露 (sizeof(vb6_VARIANT)=24 vs Windows VARIANT=16 → 写坏堆),
    # x64 因为两个尺寸恰好相等而"绿得可疑"。控件类的判据必须双架构。
    Test-Vbp "ctrlimagelist_x86" "$Tests\ctrlimagelist\CtrlImageList.vbp" @(
        "IL1-DTCOUNT=2", "IL2-DTKEY1=dt1", "IL3-DTKEY2=dt2", "IL4-ADDRT=3",
        "IL5-COUNT=3", "IL6-AFTERRM=2", "IL7-KEY1=dt2", "IL8-AFTERRM2=1",
        "IL9-KEY1=rt", "IL10-COUNT=2", "IL11-KEY1=first", "IL12-BYKEY=first",
        "IL13-BYKEYIDX=1", "IL14-W=16", "IL15-SETW=32", "IL16-H=16",
        "IL17-AFTERCLR=0", "CTRLIMAGELIST-DONE") -Arch "x86"

    # --- ai/029 C29-3: 控件"成员对象"机制立样 (ImageList 的 ListImages / ListImage) ---
    # 四条验收 (计划书原文): ① Set img = ListImages.Add(, "Open", LoadPicture(..))
    # ② img.Key ③ ListImages.Count ④ For Each。
    # 口径 = 计划书 D1: 集合与成员对象都是**真 IDispatch** (vb6forms_memberobj.c),
    # 所以 `As Object` 的晚绑定吃的是同一个对象 (MO4 专测这条), `For Each` 由
    # _NewEnum 走标准 IEnumVARIANT。老写法 `n = .Add(..)` 仍按 VB6 取默认属性 Index
    # (Let 侧 memObjLetScalar_ 转换) —— 旧夹具 ctrlimagelist 的 IL4/IL10 盯这条。
    # 三张 bmp 复用 ctrlimagelist 那批 (上面已 Copy-Item 进 $OutDir)。
    $c29imgExpected = @(
        "MO1-ADD-KEY=Open", "MO2-ADD-IDX=1", "MO3-COUNT=1",
        "MO4-KEY2=Close", "MO5-COUNT=2", "MO6-ITEM1-KEY=Open",
        "MO7-ITEMKEY-IDX=2", "MO8-FOREACH=Open,Close,",
        "MO9-AFTERRM=1", "MO10-FOREACH2=Close,", "MO11-AFTERCLEAR=0")
    Test-Vbp "c29imgobj" "$Tests\c29imagelistobj\C29ImgObj.vbp" $c29imgExpected
    Test-Vbp "c29imgobj_x86" "$Tests\c29imagelistobj\C29ImgObj.vbp" $c29imgExpected -Arch "x86"

    # --- ai/029 C29-4: StatusBar 事件面 (PanelClick/PanelDblClick) ---
    # 数据面 P20-40 已有 ctrlstatusbar 42 条; 这里盯事件: SimClick 是判据专用方法
    # (RTL 程序化发真 WM_NOTIFY, 走完整派发链), handler 内真读/真写 Panel 对象成员。
    $c29sbevtExpected = @(
        "SB1-COUNT=3",
        "EVT1-CLICK-INDEX=1", "EVT2-CLICK-TEXT=one", "EVT3-CLICK-KEY=p1", "EVT4-CLICK-AFTER=one!",
        "EVT1-CLICK-INDEX=3", "EVT2-CLICK-TEXT=three", "EVT3-CLICK-KEY=p3", "EVT4-CLICK-AFTER=three!",
        "EVT5-DBL-INDEX=2")
    Test-Vbp "c29sbevt" "$Tests\c29statusbarevt\SbEvent.vbp" $c29sbevtExpected
    Test-Vbp "c29sbevt_x86" "$Tests\c29statusbarevt\SbEvent.vbp" $c29sbevtExpected -Arch "x86"


    # --- ai/029 C29-7: ListView (数据面 + 事件面) ---
    # 数据面: ColumnHeaders.Add (标题) / ListItems.Add (数据) / SubItems(i) **1 基, 1 就是
    # 第 2 列** / 两个集合的 Count 与 For Each / 按 Key 与按下标取项 / 成员属性读写 /
    # ListView 自身的 View(3=报表) 与 GridLines。
    # 口径: 集合与成员对象都走 C29-3 立起来的**真 IDispatch** (vb6forms_memberobj.c),
    # 所以 `Set itm = .ListItems.Add(..)` 之后 itm.Text / itm.SubItems(1) / itm.Selected
    # 全走晚绑定; ListView 是**真窗口**, owner 是 vb6_hwnd_X (ImageList 那族是 vb6_com_X)。
    $c29lvExpected = @(
        "LV1-COL-KEY=c1", "LV2-COL-TEXT=姓名", "LV3-COL-IDX=1", "LV4-COLWIDTH=1200",
        "LV5-COLCOUNT=2", "LV6-ITEM-KEY=r1", "LV7-ITEM-TEXT=张三", "LV8-ITEM-IDX=1",
        "LV9-SUB1=销售部", "LV10-ITEMCOUNT=2", "LV11-FOREACH=张三/销售部,李四/技术部,",
        "LV12-COLS=姓名,部门,", "LV13-VIEW=3", "LV14-GRID=True", "LV15-BYKEY=李四",
        "LV16-ITEM1=张三", "LV17-SEL=-1", "LV18-COLW=900", "LV19-AFTERRM=1",
        "LV20-AFTERCLEAR=0", "LV23=True/Boolean/True", "LV24=EQ", "LV25=False/False")
    Test-Vbp "c29listview" "$Tests\c29listview\C29ListView.vbp" $c29lvExpected
    Test-Vbp "c29listview_x86" "$Tests\c29listview\C29ListView.vbp" $c29lvExpected -Arch "x86"
    # 事件接线: 无头环境点不了鼠标 (生成代码里 LV21/LV22 只有真点击才会打),
    # 但"WM_NOTIFY 分支 → OnNotify 换算 → 取成员对象 → 回调"这条链必须在**生成代码里
    # 看得见** —— 少了任何一环都是"接线了却没生效", 而运行期完全静默。
    Test-EmitcShape "lv_emitc_events" @("$Tests\c29listview\C29ListView.vbp") @(
        "pNM42->code == -114",
        "vb6_ListView_OnNotify((void*)vb6_hwnd_ListView1, -114",
        "vb6_ListView_ListItemAt((void*)vb6_hwnd_ListView1",
        "pNM42->code == -108",
        "vb6_ListView_OnNotify((void*)vb6_hwnd_ListView1, -108",
        "vb6_ListView_ColumnHeaderAt((void*)vb6_hwnd_ListView1",
        "_ItemClick(vb6_lvItem7)", "_ColumnClick(vb6_lvHdr7)",
        'vb6_CStrBool(vb6_ListView_GetGridLines(',
        'vb6_CStrBool(vb6_ListView_GetMultiSelect(')
        # C29-4: 事件回调改**传值** (ByVal 对象语义)。旧形状传 &obj 是 void**, 与
        # handler 形参 void* 不符 —— 成员读拿"指针的地址"当 IDispatch, 必然 not found。
        # StatusBar 的 WM_NOTIFY 派发形状由 c29sbevt (SbEvent.vbp, 真有 StatusBar) 覆盖 ——
        # 本 ListView 夹具没有 StatusBar, 在此断言恒缺 (曾误挂于此致 GA vbp 红)。

    # Fix 195: .frx 三种 blob 的真实布局 —— 字符串 (Text) / 字符串表 (List) /
    # 整数表 (ItemData)。旧 readIntList 按"每项 2B 整数"读 ItemData, 读到的是
    # 结构的字节本身, 任何工程都解出 1/304/12288 这串恒定假值 → 设计期 ItemData
    # 编进 exe 一直是垃圾。本用例的 ItemData 取 5/300/-7, 旧实现必错。
    # 账 #207: 同一份 blob 接第二类控件。设计期 List/ItemData 的 .frx 引用以前只认
    # ListBox 一档，ComboBox 那 17 处（Charts 2020 四个 demo 工程的 "Number of Series"）
    # 全落空 ⇒ 下拉框是空的，而 ucTreeMaps 的 demo 正是用 Combo1.ListIndex 决定画不画。
    # FD8 是真判据（三项 List + 两项 ItemData 各自对上），FD9 留原始读数，
    # FD10 只钉前缀（留原始读数，不钉值）：`Combo1.ListIndex = 2` 之后 clicks=0。
    # 这一形对不对**本机量不了**（没有 VB6）。唯一能引的旁证是自家 ctrlfiles 的 CF14/CF15：
    # 那两条是**手工调 fileList_Click 来模拟一次点击**的，也就是说这套夹具一直按
    # "程序改 ListIndex 不发 Click" 写 —— 所以这里不把任何一种口径钉成断言（台账 §B43 / 账 #208）。
    Test-Vbp "frxdata" "$Tests\frxdata\FrxData.vbp" @(
        "FD1=alpha|beta", "FD2=3", "FD3=1234", "FD4=5", "FD5=300", "FD6=-7",
        "FD7=OK", "FD8-COMBO=True", "FD9-COMBO-RAW count=3 item0=1234 id0=5 id2=-7",
        "FD10-COMBO-LI-RAW", "FRXDATA-DONE")

    # P20-40: StatusBar 复刻 (msctls_status32, 不加载 mscomctl.ocx)。
    # comctl32 v5.82 / v6 都不注册 msctls_status32, 连 dwICC=0xFFFFFFFF 全开也补不上,
    # 所以 RTL 自己注册一个同名真窗口类 (见 vb6_StatusBar_RegisterClass)。
    # SB8/SB15 盯 sbrNum 面板的设计期 Text 不能被"系统自动显示"覆盖 (text / shown 两个字段);
    # SB29/SB31 盯 Panels.Add 插到中间时 memmove 留下的悬垂副本 (双重释放 → ClearPanels 崩)。
    # P20-43 修正: 同 ctrlprogress —— 期望串与夹具完整标签逐字一致。
    # SB0 原来钉的是「Me.hwnd 在 Debug.Print 里是空串」那格已知局限 —— 账 #230 第二十八刀
    # (§B136) 把句柄登记成指针数值档之后，那一路交回数字，所以这一格改成问「打出东西了没有」。
    # 值本身是窗口句柄，天生会抖，因此针面只吃 SBTF 那个布尔，不吃 RAW。
    # SB34-LASTKEY= 为空是对的 (第 3 格是没给 Key 的时间面板)。
    # SB36 是两半：第二十二刀把"写什么读什么"那条针换成「往弹簧档写宽不许改变它报出来的数」
    # (增量不变, 按 #157 就地取基线), 第二十三刀（账 #303）补上另一半 —— 三格必须铺满控件宽。
    # 内容档那格的实测宽以前没从 fixedTotal 里扣, 弹簧把它吃两次（BASE 读数 sum=6630 而 bar=6000,
    # 差的 630 缇 = 42 像素 = 那枚时钟文本宽）。RAW 那行把两个数一起打出来, 容差 3 像素。
    Test-Vbp "ctrlstatusbar" "$Tests\ctrlstatusbar\CtrlStatusBar.vbp" @(
        "SB0-HWND-NUM=True CAP=CtrlStatusBar CL=", "SB1-COUNT=3", "SB2-KEY1=pr",
        "SB3-TEXT1=Ready", "SB4-STYLE1=0", "SB5-AUTOSZ1=1", "SB6-MINW1=22",
        "SB7-KEY2=tp", "SB8-TEXT2=Tip", "SB9-STYLE2=2", "SB10-W2=120",
        "SB11-AUTOSZ2=0", "SB12-TIP2=NumLock state", "SB13-STYLE3=5",
        "SB14-IDXBYKEY=2", "SB15-TEXTBYKEY=Tip", "SB16-ALIGN=2", "SB17-STYLE=0",
        "SB18-SIMPLE2=Simple text here", "SB19-SIMPLE2B=Changed", "SB20-STYLE2B=0",
        "SB21-SETTEXT=Busy", "SB22-ADDIDX=4", "SB23-COUNT2=4", "SB24-NEWKEY=extra",
        "SB25-NEWTEXT=Extra", "SB26-INSERT=2", "SB27-COUNT3=5", "SB28-IDXP2=ins",
        "SB29-IDXP3=tp", "SB30-AFTERRM=4", "SB31-P2KEY=tp", "SB32-COUNT4=4",
        "SB33-AFTERRM2=3", "SB34-LASTKEY=", "SB35-SETMINW=77",
        "SB36-RAW before=", "SB36-SPRING-FOLLOWS-WINDOW=True", "SB36-TILES-BAR=True",
        "SB37-SETAUTOSZ=0", "SB38-SETTIP=hello", "SB39-SETSTYLE=6",
        "SB40-AFTERCLR=0", "CTRLSTATUSBAR-DONE")

    # 账 #205: 状态条那两处问字体（sbrContents 的排版宽 + 画文字）以前都裸问窗口，而状态条是
    # RTL 自注册的窗口类 ⇒ 恒回 NULL，实测同一串文字在 8pt 与 20pt 两枚上量出同一个宽(140)。
    # 排版结果从 VB 没有现成的门（Panels(i).Width 读的是**请求值**，不是排版后的宽），
    # 所以判据问窗口本人：SB_GETPARTS(WM_USER+6) 交回各格右边界。
    # SF02/SF04 两头钉"字体参与排版"（改前都 False），SF05 钉"显式给过 Width 的那格不许挪"。
    # RAW 三行只钉前缀 —— 110/260 是 DPI 的函数，不钉绝对数（#147 那条口径）。
    $sbFontExpected = @(
        "SF00-RAW pf8=", "SF01-RAW fix=", "SF02-CONTENTS-TRACKS-FONT=True",
        "SF03-RAW after=", "SF04-RUNTIME-FONT=True",
        "SF05-FIXED-EDGE-UNCHANGED=True", "SBFONT-DONE")
    Test-Vbp "sbfont" "$Tests\sbfont\SbFont.vbp" $sbFontExpected
    Test-Vbp "sbfont_x86" "$Tests\sbfont\SbFont.vbp" $sbFontExpected -Arch "x86"
    # <vbeclipse> 账 #206（§B41 的第一格）：**真 VB6 设计器**把状态条面板宽持久化成
    # `Object.Width`（himetric，0.01mm）。语料 5623 份 .frm 里 356 份 / 1634 处这么写，
    # 而本仓的 ingest 只认无前缀的 `Width` ⇒ 别人工程的面板几何整格丢掉（fixed 档退化成文字宽）。
    # HM01 是唯一那枚改前会 False 的判据；HM02 钉"只有一处换算"（两枚数的比 == himetric 的比）；
    # HM03/HM04 是反面证人（两台都 True，只拦"顺手把所有面板都改成内容宽/把面板整批丢掉"那种坏修法）；
    # HM05 只钉前缀：Panels(i).Width 读回仍是请求值 —— §B41 剩下的那一格，本刀刻意没动。
    # 账 #299（§B130）夹具格：`Panels` 作为**真集合对象**。改前这档压根没立起来，
    # "把成员当对象用"的写法头一律发成 `vb6_ComGetObjectProp(HWND, L"Panels")`
    # （拿 HWND 当 IDispatch —— C29-8b 给 TreeView Nodes 写下的同一句症状），
    # `For Each` 连循环都没进（实测 0 次，负控 = 改前的编译器）。
    # HM08 钉三头：迭代 3 次 + 每格 Index 之和 6 + 每格 Text 长度之和 5（"A"+"BB"+"SP"）——
    # 只钉"进过循环"会放过"集合只出一格"或"下标全答同一个"。
    # 宽度那一路仍只打 RAW：`Panels(i).Width` 交回的仍是**请求值**（§B41 剩下那一格），
    # 钉死它会让这一族的两格缠在一起。
    # 第二十一刀（同一账）：那张"成员集合由谁造"的表以前在**三处**各抄一遍（值语境 / 对象语境 /
    # 默认成员下标那个 binder），三处都缺 StatusBar 这一行 ⇒ `Set` / 模块级 `As Object` / `With`
    # 三形一直读空/读 0。收成一处出口 memberCollectionObjectExpr 之后，HM09..HM11 从"只打读数"
    # 升成判据，证人全部**不经过 RTL**（w1/w2 来自 SB_GETPARTS，键/下标/文本来自设计块）。
    # HM12 钉的正是本账开局那张脸：成员读法坐在**实参**位上（CStr(...) / CLng(...)）—— 实测从
    # 空串/0 变成 57/100 ⇒ 台账里"实参那一步重解接收者"那半不是第二个缺陷，就是同一处缺行。
    # 第二十二刀（账 #206 §B41 第二格）：面板几何改交**排版后的缇** ⇒ HM09..HM12 的证人从像素
    # 换成 `像素 * Screen.TwipsPerPixelX`（Screen 那一条独立路，不是本仓那对权威，否则就自己
    # 证自己）。HM13 是这一格的存在性证人（弹簧档从前请求宽恒 0 ⇒ 读回 0）；HM14 钉新补的
    # Panel.Left 那一面（改前全仓 0 个出口）；HM15 钉设计块 MinWidth 的 himetric 档
    # （语料 457 枚里 398 枚 MinWidth 与 Object.Width 逐字相同），回来的数不再是 .frm 里那 26。
    # 第二十五刀（同一账，剩下的那一格 (b)）：`With <集合本体>` 这第四条发射路以前**从不消费**
    # 那枚 COM 标记 ⇒ 两件事同时坏：接收者退成控件 HWND（.Count 读 0），而漏下的标记被体内
    # **第一条语句**当成自己的写目标 —— 实测 `withN = .Count` 发成
    # `vb6_ComSetProp(<hwnd>, L"Panels", …)`，一次读变成往控件属性写（不响、不崩）。
    # HM16 钉两头：块内 `.Count` == 3 且 `.Item(2).Text` 的长度 == 设计块里那个 "BB"；
    # HM16-BAR-INTACT 是"体内那一写没把状态条写坏"的证人（改前那一形真在写它）。
    # 语料里 `With x.Panels` 这一形 0 处 ⇒ 判据只能自己造，别指望门会红。
    $sbHmExpected = @("HM00-RAW w1=", "HM01-HM-DESIGN-WIDTH=True", "HM02-SINGLE-CONVERSION=True",
        "HM03-SPRING-TILES=True", "HM04-PANELS-ARRIVED=True", "HM05-RAW cs=",
        "HM06-INDEX-BOTH-FORMS=True", "HM07-RAW idx9=", "HM08-FOREACH-COLLECTION=True",
        "HM08-RAW fe=", "HM09-OBJVAR-ROADS=True", "HM10-MODVAR-ROADS=True",
        "HM11-WITH-AND-KEYSUB=True", "HM12-ARG-ROADS=True",
        "HM13-SPRING-WIDTH-FOLLOWS-WINDOW=True", "HM14-PANEL-LEFT=True",
        "HM15-RAW minw=", "HM15-DESIGN-MINWIDTH-NOT-RAW=True",
        "HM16-WITH-COLLECTION=True", "HM16-RAW with=", "HM16-BAR-INTACT=True",
        "HM-DONE")
    Test-Vbp "sbhm" "$Tests\sbhm\SbHm.vbp" $sbHmExpected
    Test-Vbp "sbhm_x86" "$Tests\sbhm\SbHm.vbp" $sbHmExpected -Arch "x86"
    # <vbeclipse> 账 #221 = C29-PL-a: Picture.Line 落原生 GDI。这条判据只能**画完再问像素** ——
    # 改前 8 处 Line 全发成 ComGetObjectProp(hwnd,"Line") 再取 Item, 两跳在 RTL 都登记成
    # "认识但什么都不做" ⇒ 编得过、跑得起、一笔不画、一条诊断也不打 (CLINE 那族静默空转的第三例)。
    # 四形各钉两头: 画过的那枚像素 == 交进去的颜色, 没画过的那枚 != 它 —— 只钉前者会放过
    # "整片刷成红", 只钉后者会放过"根本没落笔"。PL03 同时证明 BF(=1|4) 与 B(=1) 不是同一个数。
    # 画与问都放在 Timer 第一拍 (dcsurf 那条口径: 窗口问题在窗口活着的时候问);
    # 先试 Form_Load 时 GetPixel 一律 -1 (CLR_INVALID), 那不是本刀的靶子, 记在夹具注释里。
    # 账 #239: 控件那户 Print 的笔位。改前 picP.Print 用本族自存的像素光标 (VB6_PrintX/Y)，
    # 既不读 picP.CurrentX/CurrentY 也不推进它们 —— 同一份判据在改前的编译器上实测
    # 推进 = 0 (而同一枚控件答 TextHeight = 13)、笔位放到 60 而墨落在第 2 行、Cls 之后
    # CurrentY 仍是 400。PL08 钉"增量 == 自己量的 TextHeight"、PL09 钉 Cls 复位笔位、
    # PL10 钉缇档同一问 (一份存储不许两种单位)、PL11 钉 Cls 用的是带 Fix 187 哨兵那份背景色、
    # PL12 钉两行叠两行高。PL13/PL14 只钉前缀 (13/195/26 都是 DPI 的函数，不钉绝对数)。
    $pcDrawExpected = @("PL01-LINE=True", "PL02-BOX=True", "PL03-FILL=True", "PL04-CIRCLE=True",
        "PL08-PEN=True", "PL09-CLSPEN=True", "PL10-TWIPADV=True",
        "PL11-BLACKCLS=True", "PL12-STACK=True",
        "PL13-RAW dp=", "PL14-RAW twip=", "PL-DONE")
    Test-Vbp "pclinedraw" "$Tests\pcline\PcDraw.vbp" $pcDrawExpected
    Test-Vbp "pclinedraw_x86" "$Tests\pcline\PcDraw.vbp" $pcDrawExpected -Arch "x86"

    # 账 #233 = Form 的绘图状态属性。这一组改前**压根编不出来**：`Me.DrawWidth = 3` 发成
    # `vb6_Form_DrawGetWidth(vb6_hwnd_X) = 3;` (C2106) —— 写侧从没登记进 cgen 的写表，而
    # 那四条读侧硬编码住在 cgen_expr_member_form_builtin.inc 的一份侧表里（注释还写着"写侧
    # 不需要"）。两头各钉：FD01/02/03 = 写进去的数读回来一样（钉 +1 编码与写侧接线）；
    # FD07/08 = 一枚像素证人（画到的那一点问得到、旁边那一点不是那个颜色）；
    # FD10 = 两份编码合一的证人 —— `Print` 推进笔位之后，绘图那一路读得到同一个数
    # （改前那里读回的是 float 位图案当整数的天文数，或 0）。
    # FD04/05/06 钉的是自己算出来的定值，可以直接当判据；FD09 那行 **AFTERPRINT 的 y 与字号/DPI 有关**
    # ⇒ 只打印不当判据（本线口径：读数留档，判据换成"落在 30..3000 之间"那一枚布尔）。
    $fdrawExpected = @("FD01-drawwidth=True", "FD02-curxy=True", "FD03-pset2=True",
        "FD04-RAW xy=300,130 dw=3", "FD05-sm0=1", "FD06-sm1=3",
        "FD07-PIXEL=True", "FD08-neg=True",
        "FD11-forecolor=True", "FD12-RAW pen=16711680 blue=16711680 first=255",
        "FD10-printstore=True",
        # 237: the pen advance and the paint position must use this window's own unit.
        # The RAW lines carry DPI-dependent numbers, so only their prefixes and the
        # two scale-mode readings are pinned; the True/False judges are ratios.
        "FD13-printadvance-twips=True", "FD14-printadvance-points=True",
        "FD15-RAW", "sm0=1 sm1=2",
        "FD16-paint-units=True", "FD17-RAW",
        # 232-2: the same two canvas entries with an explicit receiver (Me.Cls / Me.Print).
        # Before they compiled to a COM no-op on the form HWND, so the ink survived a Cls
        # and the pen never moved. Each judge is ink + pen, so a fake "did something"
        # cannot win it.
        "FD18-mecls=True", "FD19-mepaint=True", "FD20-mepen=True",
        # 232-1: the same two canvas verbs written BARE (Cls / PSet (x, y)), no receiver.
        # These two judges cannot be won by a fake: before the fold the bare call reached
        # no RTL exit at all, so the whole project died at LNK2019 (unresolved Cls / PSet)
        # and there was no exe to run. FD21 = ink really disappears; FD22 = the pen colour
        # actually landed on the form, in this window's own unit.
        "FD21-barecls=True", "FD22-barepset=True",
        # 232-1 boundary: a user-written Sub named like a canvas verb must WIN -- the
        # fold only takes names that resolve to nothing here. Reading = how many times
        # the module's own Sub Point ran, so a silent fold onto the form canvas shows
        # up as 0 (and the emitted C would call vb6_Form_Point instead).
        "FD23-userpoint=1",
        # 232-3: the bare verb WITH a tail. Before this cut the parser dropped
        # everything after the coordinate pair for the BARE spelling (only `Me.Circle`
        # / `Pic.Line` reached the absorption), so `Circle (240, 90), 30` lost its
        # radius and a bare `Line (300, 40)-(300, 120)` did not parse at all (three
        # VB2001/VB2003/VB2002 off one line -- the pre-cut compiler exits 1 on this
        # very fixture). Two-sided on a colour nothing else here uses: scan empty,
        # draw, scan again and find the rows.
        "FD24-barecircle=True", "FD25-bareline=True",
# 232-4: `Line -(x, y)` -- the START is omitted (VB6: from CurrentX/CurrentY).
        # Before the cut the parser rejected the form outright (VB2001 "expected 'Input'
        # after 'Line'" plus the `-(460` read as an infix minus), so the pre-cut compiler
        # produced NO build and NO reading for these two at all -- there is nothing to
        # regress from, which is why the compile-side is pinned separately below.
        # Each judge is ink + pen. The ink window starts at the pen position, so a shape
        # that drew the two given coordinates as the START would leave it empty; the pen
        # must end on the endpoint the source named (the old codegen shape ended it on
        # (0,0) -- measured `pen=0,0` against `pen=120,100` / `pen=120,190` here).
        # The coordinates sit in the LEFT band on purpose: this form is 6400x3200 twips =
        # **426x213 px at 96 dpi** (1440 twips = 1 inch). Gate run 39209565086 read
        # `raw=-1,-1 pen=560,140` on FD27 with the first version's x up to 560: the pen
        # moved (the call is right) but the whole segment sat past the right edge of the
        # client area, so nothing was painted -- a pixel window that is off the window
        # produces a False that reads exactly like a broken codegen.
        "FD26-barelinestart=True", "FD27-melinestart=True",
# 232-5: PictureBox.Line -(x,y) —— 同 FD26/FD27 的起点省略形, 承载面从 Form 换到 PictureBox。
# 改前 vb6_ControlLine 是旧族里唯一没随账 #239 转发的那枚 (7 参无 has 位), Line - 画成
# (x,y)→(0,0) 且不挪笔; 改后转发 vb6_Form_Line, has1=0 ⇒ 从 picP.CurrentX/Y 起笔, 笔位落终点。
# 两側色扫 + pen 落终点同 FD26/FD27; 段压在 picP 自己的客户区内 (3000×3000 缇 ≈ 200×200px, 见
# draw-fixture-client-area-pixels)。pen 半钉的正是「把给的坐标当起点」那形 —— 那形 pen 不动 (40≠120)。
        "FD28-piclinestart=True", "FD29-piclinestart2=True",
        # 232-6: `Step` 前缀 (坐标相对 CurrentX/CurrentY). 改前这一族在 parser 就被拒:
        # `Line Step ...` 报 expected 'Input' after 'Line', `Circle Step (x,y), r` 报
        # expected ')' (got ,) —— 两个动词各自的错法. FD31 用**两个** Step 前缀 (VB6 语法里
        # `Line [Step] (x1,y1) [Step] -(x2,y2)` 两个都可选), FD32 走 PictureBox 那一支码头,
        # 三枚的 pen 半钉的都是「相对坐标被当绝对坐标」那一形.
        "FD30-psetstep=True", "FD31-linestep=True", "FD32-piclinestep=True",
        # 305 B227: 画布动词不写括号那一形 (Me.Scale / 裸 Scale = 复位坐标系)。改前这两形
        # 落到 vb6_ComCall(hwnd, L"Scale", NULL, 0) = 假 IDispatch 上的 no-op, 复位不生效,
        # 于是 after= 那一半读回的仍是设进去的数 (10,20 / 30,40) 而不是 0。两枚各钉两头:
        # raw= 证明带坐标那一形没坏, after= 证明不写括号那一形真到了 RTL 出口。
        "FD33-mescalereset=True", "FD34-barescalereset=True",
        "FD-DONE")
    Test-Vbp "fdrawstate" "$Tests\fdraw\FDemo.vbp" $fdrawExpected
    Test-Vbp "fdrawstate_x86" "$Tests\fdraw\FDemo.vbp" $fdrawExpected -Arch "x86"

    # --- 账 #230: 控件几何的 VB 侧读数 (Left/Top/Width/Height 写什么读什么) ---
    # 改前那一台跑**同一份夹具**：GC01..GC05 全 False (1007 读回 1005、5000 读回 4995)，
    # 因为读的是窗口位置的投影 —— 编译链接一路不响，语料里也没有一条针量过它 (238 处设计值
    # 不是 15 的倍数，没有一处读数被钉过)。GC03/GC04/GC05 各带一枚像素证人 (user32 rect +
    # kernel32 MulDiv)，钉住"存下那个数"没有把窗口挪走；GC06 是像素档容器的边界 (改前后同数，
    # 不当罪证)；GC07 切档回投影、切回还是那一个数；GC08 ComboBox 被 RTL 自己加高 ⇒ 缓存作废、
    # 跟着窗口答 —— 那一格是"别人挪过窗口"这一问的唯一防线。
    # raw 里那几个数是 DPI 相关的，只钉 =True 的判据，不钉绝对数 (本线口径)。
    # 账 #247 补 GC09..GC12：晚绑定那一路 (IDispatch → RTL 宿主模型) 以前自带第二份几何实现
    # —— 读侧自己 GetWindowRect + 写死缇，写侧四档一起 MoveWindow 且不存 VB 侧读数，于是同一句
    # `对象.Width = 7222` 两条路给两个数 (实测发码那路读 7222、宿主那路读 7215)。四条钉的是
    # 「两条路同数 + 写什么读什么 + 窗口真在那个像素上」。
    # 账 #250 补 GC13..GC14：宿主模型的 `Controls` 那一档以前问的是「刻意只交 Empty」那枚出口
    # (rev14 给 Item/Add 换了真交对象的出口，这一档漏了) ⇒ 上层拿到 NULL，Count / Item / For Each
    # 三条下游全哑 (窗体上实测 Count=0、For Each 零条)，Charts 的 ClsResizer 因此静默不做。
    # 两条钉的是「集合交得出对象 + 枚举真走得完」；成员名那一半另立账 #252 (实测 iters=5 而 Name 空)。
    # 账 #254 补第三条：`Form.Count` 与 `Controls.Count` 是同一件事。宿主模型那一档以前硬填 0，
    # 而 Charts 的 ClsResizer 用 `ReDim Rects(oForm.Count - 1)` 给 `For Each Controls` 铺格子
    # ⇒ 格子是空的，第一格写 Rects(0) 就是错误 9，启动期整进程退出（CI 报成「窗口 5s 没出现」）。
    $geomExpected = @("GC01-design=True", "GC02-child=True", "GC03-place=True",
        "GC04-write=True", "GC05-move=True", "GC06-pixbox=True",
        "GC07-modesw=True", "GC08-stale=True",
        "GC09-late-write=True", "GC10-late-height=True", "GC11-late-place=True",
        "GC12-direct-write=True",
        "GC13-coll-count=True", "GC14-foreach-iters=True",
        "GC15-form-count=True",
        # 账 #249：`& Me.Left` 把裸 int 交给 vb6_BSTR_Concat —— 对象位那一问不认 MeExpr，
        # 成员名就掉去按裸名查模块符号，撞上返回 String 的内置函数 `Left` ⇒ 类型答 String
        # ⇒ 拼接面不套数值转换。崩点就是 GC16 那一行（BASE 上整行不出现，GC-DONE 也跟着没）。
        "GC16-me-left-concat=True",
        # 账 #255：Charts 的排版器走的两步 —— `For Each oCtrl In oForm.Controls` 存进集合，
        # 再 `With 集合(i)` 写回去。两步各有一刀：
        #   GC17 钉「成员彼此不是同一枚」：包装器 (wrap->target) 表只追加不撤销，而 free 掉的
        #        块地址会被下一枚包装器复用，从第 0 格扫表永远先撞上那条旧登记 ⇒ 五枚成员一律
        #        解回第一枚（BASE 读数 4006/7918）。
        #   GC18/GC19 钉「With 的接收者是集合成员本身」：以前交的是那次默认 Item 调用返回的
        #        calloc VARIANT 的**地址**，宿主模型按身份认接收者，认不出的整座 With 块都掉进
        #        「property not found」（Charts 实测 168 条，一格都没落）。两头都钉：控件自报
        #        的数 + 窗口自己的像素。
        "GC17-item-identity=True", "GC18-with-item-write=True", "GC19-with-item-place=True",
        # 账 #252：控件的 VB 身份以前只有**窗体**登记过（vb6rtl_system.c 那一处），标准控件从没进
        # 那张表 —— 而四条读法（晚绑定 .Name / .Index / TypeName(对象) / Controls("名字")）本来就
        # 只问这张表，于是名字一律空串、类型一律 Control、按名查找一律 NULL。Charts 的 ClsResizer
        # 拿 `TypeName(CtrlNames(i)) = FBuf(j).CtrlTypeName` 挑字体档 ⇒ 恒不等，一条也不落地。
        # GC20 两头钉（成员自报的名字必须指向发码那条路自己那枚窗口），GC22 钉住「非数组答 -1」
        # —— 这条是防以后有人填表时顺手传 0。成员那条读 .Tag 仍空（晚绑定字符串读法，另一问，未钉）。
        "GC20-member-name=True", "GC21-member-typename=True",
        "GC22-member-index=True", "GC23-bynamed-lookup=True",
        # 账 #257：宿主模型里 `Container`/`Parent` 一档**压根没有**，而窗体自己的 `.Name` 从没登记
        # （vb6_Forms_Register 恒传 NULL）⇒ Charts 排版器那句 `If oCtrl.Container.Name = oForm.Name`
        # 是「空 = 空」的真空通过。这一批两半一起补，顺序不能反（先补名字会让那句翻 False、整条
        # 保存循环停摆）。口径不是新决定：容器成员资格在 uc_controls.c 里本来就是 GetParent(控件)==容器。
        # GC24 钉「没有第三种答案」+ 范围（#254 那条教训：光恒等式会放过「两边都坏」那一族）；
        # GC25 钉「相等是有内容的相等」（两边非空、且就是模块名）；
        # GC26 钉证人只能来自窗口本身（Caption 与 Me.hwnd，纯拼字符串的修法过不了这一格）；
        # GC27 钉**反面**：picP 自己的成员属于 picP，同一句判据必须答 False —— 否则「全都相等」
        # 与「空 = 空」在这一格里长得一模一样。
        "GC24-container-set=True", "GC25-container-name=True",
        "GC26-container-window=True", "GC27-nested-container=True",
        # GC28 钉的是「窗体自己没有容器」那一路（顶层窗口无父 ⇒ 交回空值）：反面证人是
        # 「这一档不是把接收者原样退回来」—— 若真退自己，GC25 那句相等照样成立。
        "GC28-form-has-no-container=True",
        # 账 #256：裸控件名出现在**晚绑定调用的实参位**时，发码会把默认属性折成一个值（BSTR / int），
        # 而装箱档以前只听类型 oracle —— 它对任何控件名都答 Object ⇒ vb6_ComPackObject(BSTR) 存进
        # VT_DISPATCH，语句收尾的 VariantClear 无条件 Release ⇒ 按那枚串的头几字节解 vtable，
        # 崩点就在那条 Add 上（BASE 编译这台夹具：GC01..GC28 全 True，GC29 那一行不出现，
        # EXIT=0xC0000005，GC-DONE 也没有 —— 两架构同形）。轴的订正见 §B85：不是「对象位 vs 值位」
        # （VB6 对 Variant 形参取默认属性恰恰是对的），而是「装箱档跟不跟上一步真正交出的值」。
        # 三格钉的是新那张表的**两行**都真的驱动打包：String 那行给 Text 与 Caption（两枚不同控件、
        # 两个不同属性名，读数各自回来），Integer 那行给 CheckBox.Value。每格都回读集合里那一枚，
        # 所以「活下来了」不是判据 —— 值必须是控件自己嘴里那句串。
        "GC29-pack-text=True", "GC30-pack-caption=True", "GC31-pack-checkvalue=True",
        "GC-DONE")
    Test-Vbp "geomcache" "$Tests\geomcache\GCCache.vbp" $geomExpected
    Test-Vbp "geomcache_x86" "$Tests\geomcache\GCCache.vbp" $geomExpected -Arch "x86"
    # 第二十七刀 = 账 #230（VB 侧几何缓存）里唯一没被问过的一条来路：**数组元素**。
    # 缓存按 (窗口, 属性名) 存，元素那条交的是 `vb6_CtrlArr_GetAt(&vb6_arr_<名>, i)` 这枚窗口 ⇒
    # "同一处权威"在原理上成立；但原理上不是判据：这台夹具之前，全门禁没有一条针向数组元素要过
    # 几何（#193 那枚 `U-ARREXT` 读的是自己写进去的 15 的倍数，量化差天生看不见）。
    # 为什么单独一枚夹具而不是往 geomcache 加控件：那 31 条里有五条是"把所有成员一起读/一起写"的
    # 形状（GC17 把每一枚的宽求和、GC18 用 With 给每一枚写 1234、GC20..GC23 按成员问身份），
    # 多两枚元素会把那五条一起改动 —— 那是重述别人的判据，不是本刀要办的事。
    # GA05b 单独打"两枚元素是两枚窗口"，不并进 GA05 那条 And 链：并进去那一版整条读 False、
    # 单独读 True（LongPtr 与 <> 混在 And 链里，§B238 那一族的另一张脸）—— 混在一格里只会让红找不到人。
    $gaExpected = @("GA-DONE", "GA01-e0-design=True", "GA02-e1-design=True", "GA03-e1-write=True", "GA04-e1-move=True", "GA05-e0-untouched=True", "GA05b-two-windows=True", "GA05c-inline=True chain=True eqself=True", "GA05d-digits=True hdcstr=True", "GA05e-notobj=True str=True num=True eq=True ne-other=True", "GA05e-vp-nz=True obj=True", "GA06-solo-write=True")
    Test-Vbp "geomarr" "$Tests\geomarr\GeomArr.vbp" $gaExpected
    Test-Vbp "geomarr_x86" "$Tests\geomarr\GeomArr.vbp" $gaExpected -Arch "x86"
    # 形状两头：元素的四档读写必须走那四个具名出口（单枚那条同表同一路，一起钉住不被带跑）；
    # 元素属性落回 COM 属性访问那一形必须**不在** —— 那是 §B75 那一族"同一个属性两个答案"的形状。
    # 元素的 `.Move` 今天走的是泛派发 vb6_ComCall(那一枚, L"Move", …) —— 属"带实参方法"那一族，
    # 行为面由 GA04 钉（四档读回 + 三枚像素证人），这里刻意不把它的形状当罪证。
    Test-EmitcShape "ga_emitc_arr_geometry_authority" @("$Tests\geomarr\GeomArr.vbp") @(
        "vb6_GetControlLeft(vb6_CtrlArr_GetAt(&vb6_arr_arrA, 0))",
        "vb6_GetControlWidth(vb6_CtrlArr_GetAt(&vb6_arr_arrA, 0))",
        "vb6_SetControlLeft(vb6_CtrlArr_GetAt(&vb6_arr_arrA, 1), 5000)",
        "vb6_SetControlWidth(vb6_CtrlArr_GetAt(&vb6_arr_arrA, 1), 7777)",
        "vb6_SetControlLeft(vb6_hwnd_soloT, 2227)")
    Test-EmitcAbsent "ga_emitc_arr_geometry_com_prop" @("$Tests\geomarr\GeomArr.vbp") @(
        'vb6_ComGetProp(vb6_CtrlArr_GetAt(&vb6_arr_arrA, 0), L"Left")',
        'vb6_ComGetProp(vb6_CtrlArr_GetAt(&vb6_arr_arrA, 1), L"Width")')
    # 句柄那一档的形状两头（账 #230 第二十八刀，§B136）：两枚窗口的句柄直接比必须发成**原生
    # !=** —— BASE 那台在同一份夹具上发的是七处对象装箱走 vb6_VarCmp*，而取数值那一头对
    # 对象档一律答 0.0，于是「两枚不同窗口」恒答相等，编得过、链得过、门不红。
    # 第二根针钉的是 CStr 那一路**保持**在 Variant 档上：属性读没登记具名出口时落 COM 兜底、
    # 交出的是 vb6_VARIANT，把它裸转成数值产物是 C2440 ⇒ 这一枚夹具压根编不过，
    # 所以它自己就是那道闸的编译级反面证人（实测：闸摘掉 ⇒ NEW-BUILD-RC=1）。
    Test-EmitcShape "ga_emitc_handle_value_compare" @("$Tests\geomarr\GeomArr.vbp") @(
        '-(vb6_GetControlHwnd(vb6_CtrlArr_GetAt(&vb6_arr_arrA, 0)) != vb6_GetControlHwnd(vb6_CtrlArr_GetAt(&vb6_arr_arrA, 1)))',
        'vb6_CStrStrict(vb6_VariantFromComResult(vb6_ComGetProp(vb6_hwnd_soloT, L"hDC")))')
    Test-EmitcAbsent "ga_emitc_handle_not_object_box" @("$Tests\geomarr\GeomArr.vbp") @(
        'vb6_VariantFromValue(vb6_GetControlHwnd(vb6_CtrlArr_GetAt(&vb6_arr_arrA, 0)))',
        'vb6_VariantFromValue(vb6_GetControlHwnd(vb6_CtrlArr_GetAt(&vb6_arr_arrA, 1)))')
    # 装箱那一路的形状两头（账 #230 第二十九刀，§B137）：句柄读进 Variant 槽必须发成
    # vb6_VariantFromValue((intptr_t)(…)) —— 宽度跟着架构走 ⇒ x86 落 VT_I4（VB6 对 hWnd 的答案就是
    # VarType 3），x64 落 VT_I8（不截断，与 Fix 082 那条 VarPtr 装箱同档）。实测出现次数 NEW 2 / BASE 0，
    # 而 BASE 那台在同一份夹具上发的是 10 处「指针值进对象档」（其中 8 处就是句柄读）——
    # 反面证人就是上面那枚 ga_emitc_handle_not_object_box，它现在同时管两条路：比较面（第二十八刀）
    # 与装箱面（这一刀）。pv12 那一枚钉的是「声明过的 LongPtr 变量」进槽那一路，与属性读那一路同档
    # 但发码点不同，所以两头各钉一针。
    Test-EmitcShape "ga_emitc_handle_variant_box" @("$Tests\geomarr\GeomArr.vbp") @(
        'vb6_VariantFromValue((intptr_t)(vb6_GetControlHwnd(vb6_CtrlArr_GetAt(&vb6_arr_arrA, 0))));',
        'vb6_VariantFromValue((intptr_t)(pv12));')
    # 发码两头：套了数值转换的形必须在，裸传 vb6_GetControlLeft 进 Concat 的形必须不在。
    # 只钉读数会放过"两边都不套"那一族；这一格是发码面的形状，直接钉形状。
    # (整条语句作针：PSParser 在 `@(` 续行里按**字面**数括号，单引号串里不配平的括号会让
    #  后面的 `)` 变成野 token —— 整份 run_tests.ps1 ParserError，而退出码照旧 0。)
    # 账 #468 §B164: 拼接站**自己**放掉左操作数（那一枚左操作数是「整枚就是一个 owned BSTR 档的 mint」
    #   ⇒ 那一站的发法从 Concat 变成 ConcatFree：值一个字没变，只是那一枚终于有人放了）⇒ 这几针随刀改钉。
    Test-EmitcShape "gc_emitc_meleft_wrap" @("$Tests\geomcache\GCCache.vbp") @(
        'vb6_BSTR_AssignMove(&s16, vb6_BSTR_ConcatFree(vb6_BSTR_FromStr(L"L"), vb6_CStrLong(vb6_GetControlLeft(vb6_hwnd_GCForm)  /* Form.Left via Me */)));'
    )
    Test-EmitcAbsent "gc_emitc_meleft_raw" @("$Tests\geomcache\GCCache.vbp") @(
        'vb6_BSTR_AssignMove(&s16, vb6_BSTR_Concat(vb6_BSTR_FromStr(L"L"), vb6_GetControlLeft(vb6_hwnd_GCForm)  /* Form.Left via Me */));'
    )
    # 账 #255 的发码那一半：With 的接收者必须先把那次调用返回的 VARIANT 解成里面的 dispatch。
    Test-EmitcShape "gc_emitc_with_member_unpack" @("$Tests\geomcache\GCCache.vbp") @(
        'vb6_ComUnpackObject(vb6_ComCallByDispid(collC, 0, (void*[]){vb6_ComPackInt(iC)}, 1))  /* With object ref */;'
    )
    Test-EmitcAbsent "gc_emitc_with_member_raw" @("$Tests\geomcache\GCCache.vbp") @(
        'void* _vb6_with_2 = (void*)vb6_ComCallByDispid(collC, 0, (void*[]){vb6_ComPackInt(iC)}, 1)  /* With object ref */;'
    )
    # 账 #257 的发码那一半：窗体登记必须把 VB 模块名带进去（读侧只问登记表，名字没处来
    # 就等于 `.Name` 恒空、排版器那句 gate 永远靠「空 = 空」）。两头都钉：带名的形在，
    # 旧的那条无名形不在 —— 少了反面这一格，「名字传了但传的是空串」也能蒙过去。
    Test-EmitcShape "gc_emitc_form_name_registered" @("$Tests\geomcache\GCCache.vbp") @(
        'vb6_Forms_Register((void*)hwnd, "GCForm");'
    )
    Test-EmitcAbsent "gc_emitc_form_name_missing" @("$Tests\geomcache\GCCache.vbp") @(
        'vb6_Forms_Register((void*)hwnd);'
    )
    # 账 #252：两条创建路各登记一次 VB 身份。lblP 是容器子控件（第二条创建路），txtA 是顶层 ——
    # 两条路必须都发，少一条就是「容器里的控件答不出名字」那种半通状态。
    Test-EmitcShape "gc_emitc_identity_both_create_routes" @("$Tests\geomcache\GCCache.vbp") @(
        'vb6_HostObj_Register((void*)vb6_hwnd_txtA, "txtA", "VB.TextBox", 0, -1);  /* VB identity */',
        'vb6_HostObj_Register((void*)vb6_hwnd_lblP, "lblP", "VB.Label", 0, -1);  /* VB identity */'
    )

    # 账 #256 的发码那一半：晚绑定实参的**装箱档必须跟着折出来的值**。两头都钉，三格一行一条 ——
    # 只钉 GC 读数会放过「打包改了但发码那条折法又跟着改错」，只钉一头会放过「旧形还在某一份里」。
    # 反面那三条正是 BASE 上原地崩掉的那三句（见 .build/gc256_base*/run_stdout.txt：GC29 那行不出现）。
    # 第四格是**证人**：`collC.Add oC`（oC 是 For Each 出来的 Object 变量，不是控件名）必须**照旧**
    # 按对象打包 —— 少了这一格，「把所有实参都改成标量档」那种修法也能过前三条。
    Test-EmitcShape "gc_emitc_pack_follows_default_prop" @("$Tests\geomcache\GCCache.vbp") @(
        'vb6_ComVarFree((void*)vb6_ComCall(collC, L"Add", (void*[]){vb6_ComPackBSTR(vb6_GetControlText(vb6_hwnd_txtA)  /* default prop: .Text */), vb6_ComPackBSTR(vb6_BSTR_FromStr(L"k29"))}, 2));  /* COM call, discard result */',
        'vb6_ComVarFree((void*)vb6_ComCall(collC, L"Add", (void*[]){vb6_ComPackBSTR(vb6_GetControlText(vb6_hwnd_lblP)  /* default prop: .Caption */), vb6_ComPackBSTR(vb6_BSTR_FromStr(L"k30"))}, 2));  /* COM call, discard result */',
        'vb6_ComVarFree((void*)vb6_ComCall(collC, L"Add", (void*[]){vb6_ComPackInt(vb6_GetCheckValue(vb6_hwnd_chkA)  /* default prop: .Value */), vb6_ComPackBSTR(vb6_BSTR_FromStr(L"k31"))}, 2));  /* COM call, discard result */',
        'vb6_ComVarFree((void*)vb6_ComCall(collC, L"Add", (void*[]){vb6_ComPackObject(oC)}, 1));  /* COM call, discard result */'
    )
    Test-EmitcAbsent "gc_emitc_pack_object_over_value" @("$Tests\geomcache\GCCache.vbp") @(
        'vb6_ComPackObject(vb6_GetControlText(vb6_hwnd_txtA)  /* default prop: .Text */)',
        'vb6_ComPackObject(vb6_GetControlText(vb6_hwnd_lblP)  /* default prop: .Caption */)',
        'vb6_ComPackObject(vb6_GetCheckValue(vb6_hwnd_chkA)  /* default prop: .Value */)'
    )

    # --- P20-42: SSTab (SysTabControl32 复刻) ---
    # M2 起 ctrlsstab 已并入 GUI 数据表 ($script:GuiCases 的 "ctrlsstab" 条目):
    # 用 Mode=self 等它 Timer 自关, 同一串 TS1..TS36 检查点全部来自 stdout, 另外还断言
    # "窗口真的出现过" + "退出码 0" —— 比原来只做 stdout 针多两条。
    # TS25..TS28 是切页显隐: vb6_GetControlVisible 走 IsWindowVisible 沿父链传播, 所以断言
    # 放在 Timer 里 (窗体已显示之后)。TS30 是 Click(PreviousTab), 由 RTL 在程序化改 Tab 时
    # 补发的 TCN_SELCHANGE 触发。TS35/TS36 是账 #167 容器 arm 的两个反向证人。

    # --- P20-43/44: 窗体事件面 + OLE 拖放 (目标侧 Drop + 源侧 OLEDrag) ---
    # **要 -Env**: OLE 的那几条断言靠 C3_OLEDDB_TEST=1 驱动 —— 无头环境没法真拖
    # (DoDragDrop 要真实鼠标键状态), RTL 在该变量下改走"直接 fire IDropTarget 方法 /
    # 只跑源事件链"的联测路径。EV24 的 X 坐标随屏幕布局变, 所以只断言到 EFF=1。
    Test-Vbp "frmevents" "$Tests\frmevents\FrmEvents.vbp" @(
        "EV01-INIT", "EV02-LOAD", "EV03-RESIZE", "EV04-ACTIVATE", "EV05-PAINT",
        "EV06-GOTFOCUS", "EV19-TIMER-FIRED", "EV20-LOOPDONE", "EV21-QUERYUNLOAD",
        "EV22-UNLOAD", "EV23-TERMINATE",
        "EV24-OLE-DROP=OLE-TEST-DROP EFF=1", "EV25-OLE-OVER",
        "EV26-DRAG-DONE", "EV27-STARTDRAG", "EV29-COMPLETE=3") -Env "C3_OLEDDB_TEST=1"

    # --- 账 #185: PictureBox/Image 的事件面 vs RTL 自绘子类的同名槽位碰撞 ---
    # 两层子类以前把原始窗口过程存在同一个窗口属性名 (VB6_OrigProc) 上, 又都写「属性已存在就不装」
    # ⇒ 后装的那层被静默丢掉: Paint / MouseDown / MouseUp / Click 一次也不响。
    # 判据两头 (缺一头就是假绿):
    #   ① 事件臂要响 —— PB02..PB05 只有事件层真装上才有; PB06 是 Label 的证人 (同为 STATIC,
    #      但不含 SS_BITMAP ⇒ 没人跟它抢), 修复前后都该有 —— 它排除「夹具自己没驱动起来」这种红。
    #   ② 表面不能丢 —— PB01 里那颗像素必须是设计期 BackColor 的红 (255)。画序定成「最外层
    #      BeginPaint/EndPaint 一次, DC 经 VB6_PaintDC 交下去让自绘层画表面, 再抬用户的 _Paint」。
    # 负控 = 修复前的编译器编同一份夹具: x64 与 x86 都只剩 PB00/PB06 两条,
    #   汇总行读 mdown=0 mup=0 click=0 img=0 lb=1 paint_ok=0。
    Test-Vbp "pbsub" "$Tests\pbsub\PbSub.vbp" @(
        "PB01-PAINT px=255", "PB02-PIC-MDOWN x=20", "PB03-PIC-MUP", "PB04-PIC-CLICK",
        "PB05-IMG-CLICK", "PB06-LB-MDOWN",
        "PB-CNT mdown=1 mup=1 click=1 img=1 lb=1 paint_ok=1", "PB-WAIT done=True")
    Test-Vbp "pbsub_x86" "$Tests\pbsub\PbSub.vbp" @(
        "PB01-PAINT px=255", "PB02-PIC-MDOWN x=20", "PB03-PIC-MUP", "PB04-PIC-CLICK",
        "PB05-IMG-CLICK", "PB06-LB-MDOWN",
        "PB-CNT mdown=1 mup=1 click=1 img=1 lb=1 paint_ok=1", "PB-WAIT done=True") -Arch "x86"
    # 账 <VB 系统色>: 31 枚系统色 (0..30) × 顶层控件 / 容器子控件 两条创建路 + 非系统色反例。
    # 旧产物 (裸 (COLORREF) 造刷) 必红; 白/黑/负非系统色那三条证明不是"凡负值都当系统色"。
    Test-Vbp "syscolor" "$Tests\syscolor\SysColor.vbp" @(
        "SC-TOP ok=31/31", "SC-CHILD ok=31/31", "SC-NONSYS ok=3/3", "SC-DONE")
    Test-Vbp "syscolor_x86" "$Tests\syscolor\SysColor.vbp" @(
        "SC-TOP ok=31/31", "SC-CHILD ok=31/31", "SC-NONSYS ok=3/3", "SC-DONE") -Arch "x86"

    # --- P20-46: 控件字符串全程 W / 支持多国语言（用户要求）的源码面反例断言 ---
    # 判据两条:
    #   ① RTL 源码里不得**直接调 A 版 Win32 API** —— 编译已带 /DUNICODE /D_UNICODE /utf-8
    #      (msvc_driver.cpp:172), 但不带后缀的宏与 A 版调用仍可能混进来。
    #      `src/rtl/core/di/` 下的 **DI 桩除外**: 那是用户 `Declare ... Alias "xxxA"` 时
    #      C3 提供的转发桩, 本来就该给 A 版。
    #   ② 字体 charset 必须是 DEFAULT_CHARSET —— 写死 GB2312_CHARSET 之类会让系统在字体里
    #      找不到韩文/俄文字形, 显示成方框 (Fix 190 的教训)。
    if (Enter-VbpShard) {
        $script:total++
        Write-Host -NoNewline "  [SRC] widechar_only ... "
        $rtlRoot = Join-Path (Split-Path $PSScriptRoot -Parent) "src\rtl\core"
        $ansiBad = @()
        if (Test-Path $rtlRoot) {
            # 递归取文件再 Select-String —— `-Path '...\*\*.c'` 这种通配是匹配不到文件的,
            # 那会让断言永远 PASS (假绿)。这里两向都验过: 不过滤 di/ 时必须命中。
            $rtlFiles = Get-ChildItem -Path $rtlRoot -Recurse -File -Include *.c, *.cpp -ErrorAction SilentlyContinue |
                        Where-Object { $_.FullName -notmatch '\\di\\' }
            if ($rtlFiles) {
                # 用 @() 强制数组: Select-String 只命中 1 条时返回标量, 直接 `$x += ...` 会
                # "MatchInfo 没有 op_Addition" 而抛异常 (断言崩掉而不是判红) —— 两向验证抓到过。
                $ansiBad = @(Select-String -Path $rtlFiles.FullName -ErrorAction SilentlyContinue `
                    -Pattern '\b(SendMessageA|PostMessageA|CreateWindowExA|RegisterClassA|DefWindowProcA|CallWindowProcA|GetWindowTextA|SetWindowTextA|GetClassNameA|DrawTextA|CreateFontA|LoadCursorA|LoadIconA)\s*\(' |
                    Where-Object { $_.Line -notmatch '^\s*(//|\*)' })
                $ansiBad += @(Select-String -Path $rtlFiles.FullName -ErrorAction SilentlyContinue `
                    -Pattern '(GB2312_CHARSET|SHIFTJIS_CHARSET|HANGEUL_CHARSET|CHINESEBIG5_CHARSET)' |
                    Where-Object { $_.Line -notmatch '^\s*(//|\*)' })
            }
        }
    }
    if ($ansiBad.Count -eq 0) {
        $script:pass++
        Write-Host "PASS" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL (ANSI/非默认 charset 残留)" -ForegroundColor Red
        $ansiBad | Select-Object -First 5 | ForEach-Object {
            Write-Host ("    " + $_.Filename + ":" + $_.LineNumber + "  " + $_.Line.Trim()) -ForegroundColor Red
        }
    }

    # --- 账 #167: 「谁是容器」只许有一处权威（结构性哨兵，钉的是**不许再抄**）---
    # 这一族的病根不是某一格写错，是同一张清单在好几处各抄一遍、每处抄的还不齐：
    # 创建那两路认 SSTab，事件派发那两路只认 Frame/PictureBox，拆子类那一路连 PictureBox 都漏。
    # 抄漏的后果不是崩，是**容器里的孩子收不到自己的事件**（子控件在两侧数到不同的 id）。
    # 判据：源码里任何一条布尔表达式中同时出现 {Frame, PictureBox, SSTab} 里的两型以上
    # = 有人又把容器清单手写了一遍。唯一权威 `controlIsContainerType` 自己是 switch-case 写的，
    # 这个形状扫不到它 ⇒ 不误伤。
    # 两向验过：收口前（HEAD）这份扫出 **10 处**，收口后 **0 处**。
    # ⚠ 它管不到「只写了一型」的那种漏（dispatch 里 `!= FrmControlType::Frame` 就是这一形）——
    #   那一格由上面的运行期证人 TS35/TS36 兜：容器少认一类，容器里的孩子就没有 _GotFocus。
    if (Enter-VbpShard) {
        $script:total++
        Write-Host -NoNewline "  [SRC] container_list_single_authority ... "
        $beRoot = Join-Path (Split-Path $PSScriptRoot -Parent) "src\backend"
        $copyBad = @()
        if (Test-Path $beRoot) {
            # 先把 `child.controlType` 这种「对象.成员」折成一个记号 CTL，这样两条比较之间
            # 只剩空白 / || / && / 括号 / ! 就说明它们同属一条布尔表达式（跨行续行也算）。
            $objRe = [regex] '\b[A-Za-z_][A-Za-z0-9_]*(?:\.[A-Za-z_][A-Za-z0-9_]*)*\.controlType\b'
            $cmpRe = [regex] '\bCTL\b\s*(?:==|!=)\s*FrmControlType::(Frame|PictureBox|SSTab)\b'
            $glueRe = [regex] '^[\s()!&|]*$'
            foreach ($f in @(Get-ChildItem -Path $beRoot -Recurse -File -Include *.c, *.cpp, *.h, *.inc)) {
                $txt = $objRe.Replace([IO.File]::ReadAllText($f.FullName), 'CTL')
                $ms = @($cmpRe.Matches($txt))
                $i = 0
                while ($i -lt $ms.Count) {
                    $j = $i + 1
                    $kinds = New-Object System.Collections.Generic.HashSet[string]
                    [void]$kinds.Add($ms[$i].Groups[1].Value)
                    while ($j -lt $ms.Count) {
                        # ⚠ `$ms[$k].End` 在 PS 5.1 里取回来是**空**（Match.End 没被绑定上），
                        #   Substring 就以 0 起、gap 变成整个文件 ⇒ 永远不判红。改成 Index+Length。
                        $prevEnd = $ms[$j - 1].Index + $ms[$j - 1].Length
                        $gap = $txt.Substring($prevEnd, $ms[$j].Index - $prevEnd)
                        if (-not $glueRe.IsMatch($gap)) { break }
                        [void]$kinds.Add($ms[$j].Groups[1].Value)
                        $j++
                    }
                    if ($kinds.Count -ge 2) {
                        $ln = ($txt.Substring(0, $ms[$i].Index) -split "`n").Count
                        $copyBad += ($f.Name + ":" + $ln + " [" + (($kinds | Sort-Object) -join ",") + "]")
                    }
                    $i = $j
                }
            }
        }
        if ($copyBad.Count -eq 0) {
            $script:pass++
            Write-Host "PASS" -ForegroundColor Green
        } else {
            $script:fail++
            Write-Host "FAIL (容器清单被手抄了 $($copyBad.Count) 处)" -ForegroundColor Red
            $copyBad | Select-Object -First 8 | ForEach-Object { Write-Host ("    " + $_) -ForegroundColor Red }
        }
    }

    # --- Fix 195: 资源引用缺失不得静默, 且 --extract-frx 能把 .frx 取值导成 VB 代码 ---
    # 背景: VB6 把多行文本/图片甩进同名 .frx, .frm 里只留 `属性 = "X.frx":含偏移`。
    # .frx 缺失时属性设计期取值被静默丢弃, 编出的 exe 与 VB6 不一致却没提示
    # (VB6 IDE 自己会写 <窗体>.log 报"文件引用无效")。
    $frxNoFile = Join-Path $OutDir "frx_nofile"
    if (Test-Path $frxNoFile) { Remove-Item $frxNoFile -Recurse -Force }
    New-Item -ItemType Directory -Path $frxNoFile | Out-Null
    Copy-Item "$Tests\frxdata\FrxData.frm" $frxNoFile
    Test-CliOk "frx_missing_warn" @(
        "`"$frxNoFile\FrxData.frm`"", "--output-dir", "`"$frxNoFile`"") "VB4004"

    $frxExDir = Join-Path $OutDir "frx_extract"
    if (Test-Path $frxExDir) { Remove-Item $frxExDir -Recurse -Force }
    New-Item -ItemType Directory -Path $frxExDir | Out-Null
    Copy-Item "$Tests\frxdata\FrxData.frm" $frxExDir
    Copy-Item "$Tests\frxdata\FrxData.frx" $frxExDir
    Test-CliOk "frx_extract" @("`"$frxExDir\FrxData.frm`"", "--extract-frx") ".frx.bas" -ShardGroup "frx"

    # 导出内容: 文本(多行拼接) / 列表项 / 列表项数据 三类都要落到普通 VB 语句上
    $frxExOut = Join-Path $frxExDir "FrxData.frx.bas"
    if (Enter-VbpShard -Group "frx") {
        $script:total++
        Write-Host -NoNewline "  [CLI] frx_extract_content ... "
        if ((Test-Path $frxExOut) -and
            (Select-String -Path $frxExOut -Pattern 'Text1\.Text = "alpha" & vbCrLf & "beta"' -Quiet) -and
            (Select-String -Path $frxExOut -Pattern 'List1\.AddItem "1234"' -Quiet) -and
            (Select-String -Path $frxExOut -Pattern 'List1\.ItemData\(1\) = 300' -Quiet)) {
            $script:pass++
            Write-Host "PASS" -ForegroundColor Green
        } else {
            $script:fail++
            Write-Host "FAIL" -ForegroundColor Red
            if ($Verbose) { Get-Content $frxExOut -ErrorAction SilentlyContinue }
        }
    }

    # --- Fix 196: 非 ASCII (中文) 路径下的完整编译 + 运行 ---
    # 真因: cl.exe / link.exe 读 @rsp 响应文件时按**系统 ANSI 代码页**解释字节, 而
    # 命令行本身就是 UTF-8。于是 /Fe"…\新建文件夹\out\x.exe" 被解成 GBK 乱码
    # (且 GBK 双字节会吃掉后面的 '\'), 链接期 LNK1104「无法打开文件」/ LNK1117。
    # 修法 = 响应文件写 UTF-16LE+BOM (见 msvc_driver.hpp 的实测矩阵)。
    #
    # 目录名用 [char] 拼出来, 让本脚本保持**纯 ASCII**: Windows PowerShell 5.1 读
    # 无 BOM 的 UTF-8 .ps1 会按 ANSI 解码, 直接写字面量会让路径本身先烂掉。
    $cnName = [string]::Join('', [char]0x4E2D, [char]0x6587, [char]0x8DEF, [char]0x5F84,
                                  [char]0x6D4B, [char]0x8BD5)   # 中文路径测试
    $cnDir = Join-Path $OutDir $cnName
    if (Test-Path $cnDir) { Remove-Item $cnDir -Recurse -Force }
    New-Item -ItemType Directory -Path $cnDir | Out-Null
    Copy-Item "$Tests\frxdata\*" $cnDir
    if (Enter-VbpShard) {
        $script:total++
        Write-Host -NoNewline "  [VBP] nonascii_path ... "
        $cnOut = Join-Path $cnDir "out"
        $cnCompile = & $C3 (Join-Path $cnDir "FrxData.vbp") --output-dir $cnOut @IncArg 2>&1
        $cnExe = Join-Path $cnOut "FrxData.exe"
        if ($LASTEXITCODE -ne 0 -or -not (Test-Path $cnExe)) {
            $script:fail++
            Write-Host "FAIL (compile in non-ASCII path)" -ForegroundColor Red
            if ($Verbose) { Write-Host ($cnCompile | Out-String) }
        } else {
            # 光能链接还不够: 跑起来核对取值, 顺带证明同目录下的 .frx 也按宽路径读到了
            $cnRun = Invoke-TestExe -ExePath $cnExe -WorkDir $cnOut -Name "FrxDataCn"
            $cnOk = $cnRun.Ok
            foreach ($needle in @("FD1=alpha|beta", "FD4=5", "FD6=-7", "FRXDATA-DONE")) {
                if (-not (Test-NeedleHit -Lines $cnRun.Output -Needle $needle)) { $cnOk = $false }
            }
            if ($cnOk) {
                $script:pass++
                Write-Host "PASS" -ForegroundColor Green
            } else {
                $script:fail++
                Write-Host "FAIL (non-ASCII path run)" -ForegroundColor Red
                if ($Verbose) { Write-Host ("    " + $cnRun.Detail); Write-Host ($cnRun.Output -join "`n") }
            }
        }
    }

    # --- Fix 196b: 非 ASCII 路径 + **缺 .frx** 不得让编译器 abort() ---
    # 崩溃机理 (实测栈, driver_frontend.cpp 的 VB4004 告警分支):
    #   std::filesystem::path(utf8String) 的**窄串**重载按系统 ACP(中文机 936/GBK) 解释
    #   char*, 而该处拿到的是 UTF-8。路径字节凑不成合法 GBK 序列时
    #   _Convert_narrow_to_wide 抛 filesystem_error -> 无人接 -> std::terminate -> abort()
    #   => 退出码 3 + 模态「Debug Error / abort() has been called」对话框。
    #   "非 ASCII 字符数为奇数" 几乎必然落进这条 (首字符起按 2 字节分组会剩半个)。
    #   目录名取「中文叉」(3 字 = 9 字节, 奇) 精确命中; 「新建目录」(4 字 = 12 字节, 偶)
    #   反而侥幸不崩 —— 所以上一用例覆盖不到, 必须单列。
    # 仍用 [char] 拼名字保持本脚本纯 ASCII (见上一段注释)。
    $cnOddName = [string]::Join('', [char]0x4E2D, [char]0x6587, [char]0x53C9)   # 中文叉
    $cnOddDir = Join-Path $OutDir $cnOddName
    if (Test-Path $cnOddDir) { Remove-Item $cnOddDir -Recurse -Force }
    New-Item -ItemType Directory -Path $cnOddDir | Out-Null
    Copy-Item "$Tests\frxdata\FrxData.frm" $cnOddDir      # 故意**不**拷 .frx
    if (Enter-VbpShard) {
        $script:total++
        Write-Host -NoNewline "  [VBP] nonascii_missing_frx ... "
        $oddOut = Join-Path $cnOddDir "out"
        $oddLog = (& $C3 (Join-Path $cnOddDir "FrxData.frm") --emit-c --output-dir $oddOut 2>&1 | Out-String)
        $oddRc = $LASTEXITCODE
        if ($oddRc -eq 3) {
            $script:fail++
            Write-Host "FAIL (abort() 复现: exit=3)" -ForegroundColor Red
            if ($Verbose) { Write-Host $oddLog }
        } elseif ($oddRc -ne 0) {
            $script:fail++
            Write-Host "FAIL (exit=$oddRc)" -ForegroundColor Red
            if ($Verbose) { Write-Host $oddLog }
        } elseif ($oddLog -notlike "*VB4004*") {
            $script:fail++
            Write-Host "FAIL (缺 .frx 却未报 VB4004)" -ForegroundColor Red
            if ($Verbose) { Write-Host $oddLog }
        } else {
            $script:pass++
            Write-Host "PASS" -ForegroundColor Green
        }
    }

    Test-Vbp "M6Test" "$Tests\M6Test.vbp" @("M6A:OK", "M6B:OK", "M6C:OK", "M6D:OK", "M6 PASSED")
    Test-Vbp "modulemethod" "$Tests\test_modulemethod.vbp" @("30", "21")

    # --- M2: GUI 用例改为数据驱动表 (表在文件上方 $script:GuiCases) ---
    # 每条固定三条断言: 窗口确认起来过 (采样) / 检查点齐全 / 退出码 0。
    # 七个历史用例的参数原样搬进表: Charts2020 的绘制缓冲(>=40色)、czUI/FlexGrid/NewTab
    # 的 x86 位数、NewTab 的 NewTab01.ocx 依赖都在那条目里声明; 新增用例只加一行。
    # 账 #305 工具刀 (2026-11-25, 不占刀号): CI 的 vbp 分片带 -SkipGui —— 这一族改住
    # gui 那只（continue-on-error）不阻塞 job，本地不传开关时照旧全跑。
    if (-not $SkipGui) { Invoke-GuiVbpTable }
    # 第328刀: 窗体图标落在**产物的资源目录**里 —— 判据只能真链接之后读 .rsrc。
    Test-FormIconResources
    # 账 #305 工具刀 (2026-11-25): -SkipGui 时 GUI 表没跑，而下面这条资源判据要的
    # BalloonTooltips.exe 原本是那张表建出来的（同组 -ShardGroup "balloon" 就是为这个
    # 接续写的）。被修圆：自己建一份，**判据不打折** —— 这一条只读产物字节，不涉
    # 起窗/抓屏。CI 头一轮就是这么红的（run 45596651256 / Tests (vbp #3): no exe）。
    if ($SkipGui) {
        $btDir = Join-Path $OutDir "BalloonTooltips"
        New-Item -ItemType Directory -Force -Path $btDir | Out-Null
        $null = & cmd /c ('"' + $C3 + '" "' + $Tests + '\BalloonTooltips\prjBalloonTooltips.vbp" --output-dir "' + $btDir + '" 2>&1')
    }
    Test-ProductManifest "balloon_manifest_is_user_supplied" "$OutDir\BalloonTooltips\BalloonTooltips.exe" 1 "dpiAware" -ShardGroup "balloon"
    # axcontrolsadd: 运行期 Me.Controls.Add 免注册创建第三方 OCX 控件 (NewTabCtl.NewTab), 验证
    # Object= 免注册表在运行时路径被查询 (regfree hit); OCX 在工程目录, 由 harness 复制到 exe 旁,
    # 不依赖本机注册。断言 ADD=OK (实例化+激活不崩)。x86: NewTab01.ocx 是 32 位, 必须与 32 位 exe 同架构。
    Test-Vbp "axcontrolsadd" "$Tests\axcontrolsadd\AxAdd.vbp" @("ADD=OK") -Arch "x86"
    Write-Host ""

    Test-Vbp "test_implements" "$Tests\test_implements.vbp" @("IMPL1:OK", "IMPL2:OK", "Implements test PASSED")
    Test-Vbp "test_events" "$Tests\test_events\test_events.vbp" @("Events test PASSED", "EvtRef test PASSED", "EvtVar test PASSED")
    # 账 #305 第三百八刀: 同一格病灶在 x86 上是「把 20B 的槽写进 4B 的标量存储」—— 栈被写穿
    # 才打死客户端 (ComCtlsDemo VirtualControls Demo 实测 0xC000041D)，x64 那一趟只是写得宽一点。
    # 两架构都真跑一遍，判据串完全相同。
    Test-Vbp "test_events_x86" "$Tests\test_events\test_events.vbp" @("Events test PASSED", "EvtRef test PASSED", "EvtVar test PASSED") -Arch "x86"
    # 账 #305 第二百五十六刀: 事件声明里明写 ByRef 的那几位是出参 —— 六处发形参表的地方
    # (回调 typedef / 窗体 thunk / 处理器 / RaiseEvent 实参位 / 模块级包装的声明与实现) 必须
    # 同一个形状。正针钉指针形的三处实物, 反面针钉修复前那两行原样 (少一枚 = 没钉住同一发)。
    Test-EmitcShape "b256_evt_byref_shape" @("$Tests\test_events\Button.cls", "$Tests\test_events\test_events.bas") @(
        "typedef void (*vb6_evt_Button_GetEmptyMarkup_cb)(void* handler, BSTR* Text, int16_t* Center);",
        "void vb6_evt_wrap_test_events_btn_GetEmptyMarkup(void* handler, BSTR* Text, int16_t* Center) {",
        "vb6_test_events_btn_GetEmptyMarkup(Text, Center);")
    Test-EmitcAbsent "b256_evt_byref_lesion" @("$Tests\test_events\Button.cls", "$Tests\test_events\test_events.bas") @(
        "typedef void (*vb6_evt_Button_GetEmptyMarkup_cb)(void* handler, BSTR Text, int16_t Center);",
        "void vb6_evt_wrap_test_events_btn_GetEmptyMarkup(void* handler, BSTR Text, int16_t Center) {")
    # 账 #305 第三百八刀: 形参声明是槽 (As Variant) 而实参是一枚标量局部 —— 五针钉同一发:
    # 盒子的声明 / 装箱 / 递地址 / 按实参档回写 / 清槽。最后一针钉**反面证人** (V 本来就是槽,
    # 直递 &V, 不许多套一层盒) —— 少了它, 「一律装箱」那种修法在这一格是绿的。
    Test-EmitcShape "b308_evt_variant_box" @("$Tests\test_events\Button.cls", "$Tests\test_events\test_events.bas") @(
        "vb6_VARIANT _evt_box_0 = vb6_VariantEmpty();",
        "vb6_VariantAssign(&_evt_box_0, vb6_VariantFromValue(S));",
        "me->events->onFillText(me->events->handler, &_evt_box_0);",
        "vb6_BSTR_AssignMove(&(S), vb6_VariantToString(_evt_box_0));",
        "(L) = (int32_t)vb6_VariantToLong(_evt_box_0);",
        "me->events->onFillText(me->events->handler, &(V));")
    # 修复前那一形: 标量局部的地址直接交给 vb6_VARIANT* 形参 (处理器往 4/8 字节里写一整枚槽)。
    # 这两针在今天的产物里必须**不在场**；它们同形的 &V 那一发仍在场 (槽的那一路), 所以
    # 不是死针 —— 「盒子里的名字」出现即说明又退回裸地址。
    Test-EmitcAbsent "b308_evt_variant_lesion" @("$Tests\test_events\Button.cls", "$Tests\test_events\test_events.bas") @(
        "me->events->onFillText(me->events->handler, &(S));",
        "me->events->onFillNum(me->events->handler, &(L));")
    Test-Vbp "M7Test" "$Tests\m7_test\M7Test.vbp" @("4/4 PASSED")
    # ai/022 B03: cross-module new-style contract reached through an Interface head-line host
    Test-Vbp "itf_xmod_writer" "$Tests\itf_xmod\XWriter.vbp" @("XMOD1:OK", "XMOD2:OK", "IFV1:OK", "IFV2:OK", "IFV3:OK", "LIFE1:OK", "LIFE2:OK", "LIFE3:OK", "LIFE9:OK", "TERM last=bye", "TERM last=scoped", "QI1:OK", "QI2:OK", "QI3:OK", "QI4:OK", "TOF1:OK", "TOF2:OK", "TOF3:OK", "DN0:OK", "DN1:OK", "DN2:OK", "DN3:OK", "TOC1:OK", "TOC2:OK", "TOC3:OK")
    # ai/022 B10: `Implements IViaNamed Via m_h` -- six slots served by generated
    # adapters over the holder's own interface table (no forwarding member written).
    # Both architectures: the adapter dereferences a field whose type is another
    # class's struct, so a layout slip would only surface on x86 (022 D40 rule).
    $viaExpected = @("VIA1:OK", "VIA2:OK", "VIA3:OK", "VIA4:OK", "VIA5:OK",
        "VIA6:OK", "VIA7:OK", "VIA8:OK", "VIA9:OK", "VIA-DONE")
    Test-Vbp "itf_via_pair" "$Tests\itf_via\Via.vbp" $viaExpected
    Test-Vbp "itf_via_x86" "$Tests\itf_via\Via.vbp" $viaExpected -Arch "x86"
    # ai/022 B11/C05 (ai/026 section 5, items 3-5): a CoClass block name used AS A TYPE --
    # `As Circle` / `New Circle` / `CreateObject("ActApp.Circle")` all bind to the block's
    # [Implementation] class. CC2/CC3 walk the other type positions (module field, parameter,
    # return type); CC6 proves the group view keeps the virtual table (an overridden Area on an
    # Inherits chain must answer), CC4/CC5/CC7 the ProgID rewrite including case.
    # Both architectures: the rewritten variable's C type is a class struct pointer, so a layout
    # slip would show up on x86 only (022 D40 rule).
    $ccActExpected = @("CC1:OK", "CC2:OK", "CC3:OK", "CC4:OK", "CC5:OK", "CC6:OK", "CC7:OK",
        "CC8:OK", "CC9:OK", "CC10:OK", "CC-DONE")
    # Fix 192: 元素类型为项目类的数组 (arr(i).Method)。此前接收者推断不出类 →
    # `VB6_SA_AT(void*, arr, i).Move(...)` → MSVC C2224。AC1/AC2 是静态数组 ——
    # 缺口不是 ReDim 专属; AC3 是 ReDim As <类名>; AC5 是 ReDim Preserve。
    # 基线(改动前)实测 28 条 C2224, 修后 0。两个架构都跑: 元素槽是 void*,
    # 转成 vb6_cls_X* 的布局只在 x86 上才会暴露对齐问题。
    $arrClsExpected = @("AC1:OK", "AC2:OK", "AC3:OK", "AC4:OK", "AC5:OK",
        "AC6:OK", "ARRCLS-DONE")
    Test-Vbp "arr_cls_elem" "$Tests\arr_cls\ArrCls.vbp" $arrClsExpected
    Test-Vbp "arr_cls_elem_x86" "$Tests\arr_cls\ArrCls.vbp" $arrClsExpected -Arch "x86"

    # Fix 193: `TypeOf lhs Is <项目类>`。此前落进 vb6_TypeOf —— 那是 vb6rtl_conv.c 里
    # 一个恒返 0 的桩, 于是项目类这一位一律答"否" (连 `TypeOf raw Is ShapeAct`
    # 都是 False)。改按"声明类 + 祖先链"静态判定后: TOF1-TOF3 自身/祖先 True,
    # TOF4-TOF7 兄弟/子类 False, TOF8-TOF9 Nothing False, TOF10 无虚槽的普通类,
    # TOF11 类数组元素 (与 Fix 192 联动), TOF12 进 If 分支不是只在 Print 里对。
    # 基线(改动前)实测 8 FAIL / 4 OK —— 那 4 个 OK 只是"本该 False"被恒假蒙对。
    $tofExpected = @("TOF1:OK", "TOF2:OK", "TOF3:OK", "TOF4:OK", "TOF5:OK", "TOF6:OK",
        "TOF7:OK", "TOF8:OK", "TOF9:OK", "TOF10:OK", "TOF11:OK", "TOF12:OK", "TOF13:OK", "TOF14:OK", "TOF-DONE")
    Test-Vbp "typeof_class" "$Tests\typeof\Tof.vbp" $tofExpected
    Test-Vbp "typeof_class_x86" "$Tests\typeof\Tof.vbp" $tofExpected -Arch "x86"
    # <vbeclipse>: `Option Compare Text` 按模块生效 (修复前 module.options 从没进代码生成层,
    # 整模块仍按二进制比)。同工程里再放一个**没有** Option Compare 的 Binary 模块
    # (OCBINARY: 读数是 BINARY) —— 模式若靠进程唯一的全局切, 这条就会变 TEXT。
    if (Test-Path "$Tests\optcmp\oc_ok.vbp") {
        $optCmpExpected = @("OC-eq=True", "OC-lt=False", "OC-instr=1", "OC-instr-exp-b=0",
            "OC-instr3=1", "OC-sc=0", "OC-rep=[----]", "OC-split-ub=2", "OC-filter-ub=1",
            "OC-like=True", "OC-case=hit", "OC-binary-mod=BINARY", "OC-DONE")
        Test-Vbp "optcmp_text_module" "$Tests\optcmp\oc_ok.vbp" $optCmpExpected
    }

    # 账 §38: Variant 的 **String ↔ 数值** 混比 —— VB6 的次序是「数值侧恒小于字符串侧」,
    # 与字符串内容能否转数无关 (真 VB6 /make 实测: "0"=0 为 False, "0">0 为 True,
    # "1"<2 为 False, 0<"x" 为 True); Empty 随对方 (与数值比当 0, 与字符串比当 "")。
    # 旧实现按 wcstod 折数 ⇒ ucTreeViewPlus.ctl:1487 `If N.Image > 0` (Image 是
    # Variant 字符串键) 恒假 ⇒ Form3/Form5 行框丢掉图片宽度 ⇒ 员工姓名被截断。
    # 同时钉住**类型化 String** 不适用本条 (那条路 cgen 不进 VarCmp*)。
    if (Test-Path "$Tests\varcmp_strnum\vcs.vbp") {
        $varCmpExpected = @("VCS-sgt0=True", "VCS-slt0=False", "VCS-seq0=False",
            "VCS-sne0=True", "VCS-sge0=True", "VCS-sle0=False", "VCS-str1lt2=False",
            "VCS-str10gt9=True", "VCS-n0lts=True", "VCS-long-gt=True", "VCS-long-eq=False",
            "VCS-long-lt=True", "VCS-empty-eq0=True", "VCS-empty-eqs=False",
            "VCS-empty-lts=True", "VCS-DONE")
        Test-Vbp "varcmp_strnum" "$Tests\varcmp_strnum\vcs.vbp" $varCmpExpected
    }

    # 账 §39: 定长串内嵌 NUL 的取子串 (Left$/Mid$/Right$ 不许走 wcslen 截断) +
    # 0 参 Variant 函数返回数组的 `F(i)` 下标形态 (GetDrive(i) 真 VB6 /make 实测:
    # Count=1、GetDrive(0)="C:\"、GetDrive(1)="D:\"、VarType=8)。
    if (Test-Path "$Tests\strnul_drive\snd.vbp") {
        $strNulExpected = @("SND-nulcmp=True", "SND-leftlen=True", "SND-midlen=True",
            "SND-hasdrive=True", "SND-drive0=True", "SND-drivevar=True", "SND-DONE")
        Test-Vbp "strnul_drive" "$Tests\strnul_drive\snd.vbp" $strNulExpected
    }

    # <vbeclipse>: CC2 走 **ByRef 组名形参** (`Sub UseCircle(c As Circle)`), CC10 走
    # **真 ByRef Variant 形参** —— 同一个类实参、两种槽。这一对是"别过度修复"的夹子:
    # CC2 曾被装箱成 vb6_VARIANT* (与 `vb6_cls_ShapeAct**` 形参 ABI 不符 → 段错误),
    # 而把 CC10 也一起改直传则会把裸类指针交给按 vb6_VARIANT 解析的被调方。
    Test-Vbp "cc_act_pair" "$Tests\cc_act\Act.vbp" $ccActExpected
    Test-Vbp "cc_act_x86" "$Tests\cc_act\Act.vbp" $ccActExpected -Arch "x86"

    # <vbeclipse> 回归夹子 (ve_list): 真工程 VbEclipse 的 Classes/List.cls 全文 + 它的两类
    # "类名/变体槽"坑。每一条都对应一个已修的根因, 且都曾**编得过 (MSVC 只给警告/rc=0)
    # 而运行期错** —— 只靠生成码逐处对照才发现, 所以必须有运行期夹子盯着:
    #   · idx/lit/bykey = Alpha/Beta/Gamma  → rev16: 类成员 **Variant 数组元素**赋值曾是
    #     identity 浅拷贝, 槽与 ByRef 实参共用同一只 BSTR ⇒ 每槽读出"最后写入的值"
    #     (修前这里三条全是 Gamma)。
    #   · objidB/takeid                     → rev17b: `As <工程类>` 的 ByRef 实参曾**不装箱**,
    #     `vb6_cls_X**` 被当 `vb6_VARIANT*` 直接传 (C4133 警告而已) ⇒ 取回 NULL + av read 0x4。
    #   · selfnil=False / pophits=1         → rev17: 成员与**类同名**的类符号被语义层 erase 掉,
    #     进不了 coclass 表 ⇒ 装箱出 vt=9/pdisp=NULL 的空壳 Variant (修前 selfnil=True 后崩)。
    #   · fwdnil=False/fwdid                → rev17b 的取用侧 (`Set x = L.Item(...)` 再读属性)。
    # x86 + x64 双跑: 这一族问题在 x86 多数"侥幸能过" (指针同宽/隐式声明截断), x64 才露。
    $veListExpected = @(
        "LOCAL a0=[A] a1=[B]", "LOCAL k0=[K0] k1=[K1]",
        "count=2",
        "idx=0 len=5 s=[Alpha]", "idx=1 len=4 s=[Beta]", "idx=2 len=5 s=[Gamma]",
        "lit0=[Alpha] lit1=[Beta] lit2=[Gamma]",
        "bykeyAlpha=[Alpha]", "bykeyGamma=[Gamma]",
        "vt0=8 vt2=8",
        "indexOfGamma=2",
        "objnil=False", "objidB=[Props]", "takeid=[Props]",
        "selfnil=False", "selfid=[SelfId]", "popnil=False", "pophits=1",
        "selfid2=[SelfId] pophits2=1",
        "fwdvt=9", "fwdnil=False", "fwdid=[FwdId]")
    Test-Vbp "ve_list" "$Tests\ve_list\VeList.vbp" $veListExpected
    Test-Vbp "ve_list_x86" "$Tests\ve_list\VeList.vbp" $veListExpected -Arch "x86"

    # <vbeclipse> 回归夹子 (b168_cvf, 账 #305 §B168 第五十九刀): 一枚类自己的公共 **Variant 字段**
    # 被**别的模块**写。修前这一句从来没进过装箱站 —— `h.PV = 7` 发成 `h->PV = 7;`、
    # `h.PV = s` 发成 `h->PV = vb6_BSTR_FromStr(L"..");`, cl C2440 是硬错误 ⇒ 整棵工程编不过
    # (实测 BASE 两台各 7 枚 C2440、根本没有 exe; 语料暴露面 94 个写点 / 28 份文件)。
    # 每一行钉的一半:
    #   W1            标量进槽 (C2440 那一形本身)
    #   W2/W4/W5      源头在赋值之后被改掉 —— 槽必须自己持有 (W5 走的是 BASE **编得过**的那条
    #                  类内 `Me.PV = v` 浅存路, 见 .build/k59_wit1.txt: BASE 答 bbb, NEW 答 aaa)
    #   W3            连着写两次: 新值赢 + 旧值有人回收
    #   W6            类内字面量进槽
    #   W7            无 As 子句的隐式 Variant 字段 (Fix 089j 那一路的跨对象形)
    #   W8            负控: 同类的 String / Long 字段照旧裸存, 一张表只答 Variant 那一档
    #   W9            数字读回 (串值走的是另一条还没接线的读路, 台账 §B168c)
    # x86 + x64 双跑: 浅存那一半在 x86 上是"读成别人的值"而不是崩, 只有两台都钉才看得见。
    $b168Expected = @(
        "B168-W1=7",
        "B168-W2=sharedbuf|9", "B168-W3=second|6", "B168-W4=wide|4",
        "B168-W5=callerslot|10", "B168-W6=insideme|8", "B168-W7=noclause|8",
        "B168-W8=plainstring|11|42", "B168-W9=256|256", "B168-DONE")
    Test-Vbp "b168_class_var_field" "$Tests\b168_cvf\B168.vbp" $b168Expected
    Test-Vbp "b168_class_var_field_x86" "$Tests\b168_cvf\B168.vbp" $b168Expected -Arch "x86"

    # <vbeclipse> 回归夹子 (b169_cfw, 账 #305 §B169 第六十刀): 一枚类自己的公共字段被写, 三站同问一张表。
    # 修前两形各错各的 (BASE 两台实测读数都在案):
    #   形① With 块里 `.PS/.PL/.PV/.PK = ...` 发的是一句**凭空拼出来的**属性写调用
    #        vb6_B169Holder_prop_let_PS(...) —— 那函数任何地方都不存在 ⇒ 4 枚 LNK2019 + LNK1120,
    #        COMPILE-RC=1, **两台都没有 exe** (语料里同一形实测 DllPrint.vbp 发 281 句);
    #   形② 直接路 `h.PS = s` / 类内 `Me.PS = v` 发的是裸指针赋值 ⇒ 与源头共用一只 BSTR,
    #        旧值不回收, 而类析构 vb6_BSTR_Free(那枚字段) 会把借来的那只块 free 第二遍。
    # 每一行钉的一半:
    #   B169-1        跨对象写 String 字段 = 借来的源 → 必须自己那份 (改源头不许改字段)
    #   B169-2        连着写两次: 新值赢 + 旧值有人回收
    #   B169-3        类内 Me.<字段> = String 形参 (BASE 编得过的浅存别名那一形, 见 .build/k59_wit1.txt 同族)
    #   B169-4/5      With 块四档各一枚: String / Long / Variant(VarType=2 —— 字面量 5 是 Integer) / 枚举(按 Long 入表)
    # 夹子里刻意**没有**类内 `With Me` 写字段那形 —— 那一站现在解析成 COMObject, 发的是
    # vb6_ComSetProp(me, L"PS", ...) 而字段没有 dispid ⇒ 运行期一声 property not found 就丢了,
    # 那是另一格 (台账 §B169 形③), 不许把它的答案写进本夹子的期望里。
    $b169Expected = @(
        "B169-1=aaa|3",
        "B169-2=ddd|3",
        "B169-3=eee|0|0|0|fff",
        "B169-4=ggg|9|2|1",
        "B169-5=ggg|9|1",
        "B169-DONE")
    Test-Vbp "b169_class_field_store" "$Tests\b169_cfw\B169.vbp" $b169Expected
    Test-Vbp "b169_class_field_store_x86" "$Tests\b169_cfw\B169.vbp" $b169Expected -Arch "x86"

    # <vbeclipse> 回归夹子 (b170_mrt, 账 #305 §B170 第六十一刀): 类字段的**读**那一问改问宿主那张表。
    # 修前 BASE 两台实测读数 (都在案):
    #   B170-1  `Public PV As Variant` 读回 0|1 —— 成员名的兜底查表撞上内置函数 PV()
    #           (builtin_funcs.inc:317 答 Double) ⇒ 发 vb6_CStrDbl(那枚槽), RTL 的 _Generic 按数值
    #           解它 (VarR8), 串值就折成 0;
    #   B170-3  同一名在另一枚类里声明成 `As String` 也答 Double —— 声明档整个被吞掉;
    #   B170-4  `Public Command As Long` 撞上内置 Command (答 String) ⇒ 发**裸 BSTR 读**, 把 7
    #           当指针解 ⇒ 两台 RUN-RC=0xC0000005 (原生 AV, 只有真跑才看得见);
    #   B170-5  With 块里 `.PV` 是同一枚问题的第二个站。
    # 每一行钉的一半:
    #   B170-1/2   撞名的 Variant 字段 vs 不撞名的 Variant 字段 (后者是负控, 修前后都得对)
    #   B170-3/4   撞名的 String 字段 / 撞名的 Long 字段 (两台都真跑)
    #   B170-5     With 那一站 (与点号那一路两个站问同一枚表)
    #   B170-6     类内 Me.<字段> 与裸名 <字段> 两条本来就对的腿 (本刀不许改坏)
    #   B170-7/8   VarType/TypeName 那一档 + 槽里换成数字之后 CStr 照旧对
    $b170Expected = @(
        "B170-1=withform|8", "B170-2=withform|8", "B170-3=withform|8", "B170-4=7|1",
        "B170-5=withform|withform",
        "B170-6=withform|withform|withform|withform",
        "B170-7=8|String", "B170-8=123", "B170-DONE")
    Test-Vbp "b170_member_read_type" "$Tests\b170_mrt\B170.vbp" $b170Expected
    Test-Vbp "b170_member_read_type_x86" "$Tests\b170_mrt\B170.vbp" $b170Expected -Arch "x86"

    # <vbeclipse> 回归夹子 (b171_slotarg, 账 #305 §B171 第六十二刀): 整枚类 Variant 字段
    # 递进 ByRef Variant 形参。修前两台都编不过 (含 §B170 那台 6 枚 C2440、不含那台 4 枚):
    # 装箱站问「这是不是一枚槽」的那一位只认得函数前缀, 认不出带尾注的成员读, 于是兜底把
    # 整只槽塞进 .bstrVal。两台实测读数 (x64/x86 逐行相同):
    #   B171-1/2  不撞名的槽 (PZ) 与撞名的槽 (PV 撞内置 PV()) 必须同答 [8|withform];
    #   B171-3    一枚普通 Variant 变量作同一形参 —— 控制组, 一直是错的它是对的;
    #   B171-4    数值槽 [3|7] 与内层 vt=3: 交**地址**才保得住档位 (若改走
    #             .bstrVal=vb6_VariantToString 那一档, 这里会答 [8|7] —— 静默压成串);
    #   B171-5    同类的 String 字段走 BSTR 装箱那一档, 本刀一个字没动它;
    #   B171-12   ByRef 回写落地 [8|changed] —— 传地址的另一半理由。
    $b171Expected = @(
        "B171-1=[8|withform]",
        "B171-2=[8|withform]",
        "B171-3=[8|withform]",
        "B171-4=[3|7]",
        "B171-5=[8|strfield]",
        "  inner vt=3 s=[7]",
        "B171-6=8",
        "B171-7=with",
        "B171-8=True",
        "B171-9=[withform]",
        "B171-10=[3|7]",
        "B171-11=8",
        "B171-12=[8|changed]",
        "B171-DONE")
    Test-Vbp 'b171_class_slot_arg' "$Tests\b171_slotarg\B171.vbp" $b171Expected
    Test-Vbp 'b171_class_slot_arg_x86' "$Tests\b171_slotarg\B171.vbp" $b171Expected -Arch "x86"
    # <vbeclipse> 回归夹子 (b172_paramslot, 账 #305 §B172 第六十三刀): 类**形参**那一站的成员读
    # 以前不写尾注 ⇒ 「这是不是一枚槽」两半判据全答否 ⇒ InStr/Replace 把整只 vb6_VARIANT 递给
    # BSTR 形参 = C2440 (修前两台都编不过)。两台实测读数逐行相同:
    #   B172-1..2  撞名 (PV) 与不撞名 (PZ) 必须同答 3;  B172-3  Replace 同一格;
    #   B172-4     数值槽 (PN=7) 找 "7" 答 1 = 档位留着;
    #   B172-5     同类的 String 字段 (PS) 是另一档, 本刀一个字没动它;
    #   B172-6     找不着的针 ("z") 答 0 —— 不许「1=空对空」那种假绿;
    #   B172-7     Len=8;  B172-8 With 块套在形参上那一形;  B172-9/10 局部变量那一形作对照。
    $b172Expected = @(
        "B172-1=3",
        "B172-2=3",
        "B172-3=withf0rm",
        "B172-4=1",
        "B172-5=3",
        "B172-6=0",
        "B172-7=8",
        "B172-8=3",
        "B172-9=3",
        "B172-10=withf0rm",
        "B172-DONE")
    Test-Vbp 'b172_param_slot_read' "$Tests\b172_paramslot\B172.vbp" $b172Expected
    Test-Vbp 'b172_param_slot_read_x86' "$Tests\b172_paramslot\B172.vbp" $b172Expected -Arch "x86"
    # <vbeclipse> 回归夹子 (b173_udtarg, 账 #305 §B173 第六十四刀): 整枚槽作内在函数实参时,
    # 「这是不是槽」那一问在两条臂上口径不同 (一条问 AST ∪ 文本, 一条只问文本) => UDT 的
    # Variant 成员 u.UV 走 InStr 那一路被裸交给 BSTR 形参 = cl C2440, 修前两台**都没有 exe**。
    # 两台实测读数逐行相同 (.build/k64_fix/o64.txt 与 o32.txt):
    #   B73-1..3   局部 Variant / 模块级 Variant / **UDT Variant 成员** (本刀的靶形) 必须同答 3;
    #   B73-4..8   Len / Replace / CStr / Left / Val 五枚证人: 形参表已知那一臂一字未动;
    #   B73-9      槽里换成数值 (7) 找 "7" 答 1 = 解包没把档位压成串;  B73-10 找不着答 0 (不许假绿);
    #   B73-11..12 ByRef / ByVal Variant 形参两形;  B73-13 槽数组元素;
    #   B73-14..15 工程类字段 (六十二/六十三刀那两站) 与返回 Variant 的用户函数;
    #   B73-16     String 变量证人: 继续裸送, 不许二次包装;  B73-18..19 类形参 + New 局部对象。
    $b173Expected = @(
        "B73-1=3",
        "B73-2=3",
        "B73-3=3",
        "B73-4=8",
        "B73-5=withf0rm",
        "B73-6=withform",
        "B73-7=wi",
        "B73-8=0",
        "B73-9=1",
        "B73-10=0",
        "B73-13=3",
        "B73-14=3",
        "B73-15=3",
        "B73-16=3",
        "B73-11=3",
        "B73-12=3",
        "B73-18=3",
        "B73-19=3",
        "B73-DONE")
    Test-Vbp 'b173_udt_slot_arg' "$Tests\b173_udtarg\B173.vbp" $b173Expected
    Test-Vbp 'b173_udt_slot_arg_x86' "$Tests\b173_udtarg\B173.vbp" $b173Expected -Arch "x86"
    # <vbeclipse> 回归夹子 (k173_udtmem, 账 #305 第一百七十三刀 / 新账 #468): 跨模块声明的 Type,
    # 它的**成员表**在消费者模块里从来没送到 —— 那格答案住在 driver_crossmod.cpp 的代表表
    # (globalPublicSyms, 按 storageKey 先到先得) 里, 而消费者自己解析 `As <跨模块 Type>` 时先立的
    # 无成员占位符号也进 getPublicSymbols(), 模块遍历顺序又不固定 (§B97) ⇒ 占位版常当上代表,
    # Fix 047 那条回填闸门 (`localSym 空 && srcSym 非空 → 抄') 无物可抄, 每个消费者只抄到空表。
    # 于是成员数组的下标没人折算秩: 六种接收者形状 (类字段 / 局部 / 模块级 / ByRef 形参 /
    # 嵌套一层 / With 那一层) 全发成 Coord(1) —— BASE 那台编这份夹具 = 28 发 C2064 + 1 发 C2440、
    # **没有 exe** (.build/k2342_base_cause.txt)。修后两台都有 exe、九条读数一字相同
    # (.build/k2339_k173_run.txt):
    #   K173-field=6 / K173-gridsep=20/40  类字段那一层 (Ray.vbp 的实物形状) + 多维成员两格互不覆盖
    #                                       (那是账 #262 §B90 的秩, 跨模块时同样没人答);
    #   K173-local=11 / K173-localgrid=7    局部 Dim 与它的一次函数外调用 (整枚 UDT 作实参);
    #   K173-modlevel=7                     模块级 Private 那一形;
    #   K173-nested=9                       套一层的 o.Inner.Row(3) = 读回刚写的那一格;
    #   K173-with=10                        With 那一层 (_vb6_with_0->Coord[2]) 自增读回;
    #   K173-dyn=21                         成员**动态**数组 (VB6_SA_AT 那一族) 也一起通了 ——
    #                                       同一格空成员表本来也压着它。
    #   欠一句(本刀不动, 已回台账): 这一发 ReDim 的元素档答 vb6_sa_variant 而访问档答 int32_t,
    #   两档不合账 (= 账 #42 那一族在"成员数组"这一支的残留), 值今天能往返是因为写读同偏。
    $k173Expected = @(
        "K173-field=6",
        "K173-gridsep=20/40",
        "K173-local=11",
        "K173-localgrid=7",
        "K173-modlevel=7",
        "K173-nested=9",
        "K173-with=10",
        "K173-dyn=21",
        "K173-DONE=1")
    Test-Vbp 'k173_udt_member_subscript' "$Tests\k173_udtmem\K173.vbp" $k173Expected
    Test-Vbp 'k173_udt_member_subscript_x86' "$Tests\k173_udtmem\K173.vbp" $k173Expected -Arch "x86"
    # 发码两面: 正面钉六种接收者形状都折成方括号 (多维那发要两层括号), 反面钉"原样把括号发进 C"
    # 那一形不许在任何一站复活。
    Test-EmitcShape "k173_udt_member_index_shape" @("$Tests\k173_udtmem\K173.vbp") @(
        "me->Loc.Coord[1] = a;",
        # 账 #477: VB6 多维是列主序, 所以 `Grid(1 To 2, 1 To 3)` 声明成 `Grid[3][2]`,
        # `Grid(1, 2)` 发成 `[2][1]` (第一维最快变); 方形的 M 形状不变。
        "me->Loc.Grid[2][1] = (a * 10);",
        "o.Inner.Row[2] = 8;",
        "_vb6_with_0->Coord[2] = vb6_ChkLong((_vb6_with_0->Coord[2] + 1));",
        "VB6_SA_AT(int32_t, b.Items, 2) = 21;",
        "int32_t Coord[5];")
    Test-EmitcAbsent "k173_udt_member_index_parens_gone" @("$Tests\k173_udtmem\K173.vbp") @(
        "Loc.Coord(1)",
        "Loc.Grid(1, 2)",
        "Inner.Row(2)",
        "_vb6_with_0->Coord(2)",
        "b.Items(2)")
    # <vbeclipse> 回归夹子 (k172_viewarg, 账 #305 第一百七十二刀): 接口的**视图**站在
    # **被接收**那一头的三站, 三站各问一位在册主人, 没长第二种答案。
    # 形状在 R4 (fdbd29e5) 前后是**两种, 都是预期内的**:
    #   R4 前 IK172 被 A2 的 `VB_Creatable` 闸挡在接口表外 ⇒ legacy 视图 (值结构体
    #     vb6_iface_IK172 {vtbl;obj}): 站B 问 legacyIfaceWrapFn、站C 比 `.obj`、
    #     站E 问 legacyViewBoxExpr (`(void*)(v).obj`);
    #   R4 起 IK172 进 ivreg_ ⇒ 新式 tB 视图 (薄指针 vb6_ivref_IK172*): 站B 交
    #     `&me->__iv_IK172`、站C 直接比指针、站E 问 ivrefViewBoxExpr (`(void*)(v)`)。
    # R4 之后这一投影还补了一刀: 归一后的接口形参同时登 knownIvrefVars_ (站B 的目标调用
    # 才发 `->vt->`), 否则 cl C2039 (`target.vtbl` 不是薄指针的成员)。
    # BASE(= 第一百七十三刀收线那台) 编这份夹具 = 4 发 C2088 + 2 发 C2440、**没有 exe**
    # (.build/k2392_base_err.txt)；而站E 那一形在 BASE 上是**静默**的: 发的是
    # `vb6_mdlK172_BoxValue(&v)`, 把视图描述符当 vb6_VARIANT 读 (越界读),
    # C 侧只是不兼容指针警告 ⇒ 只有门上的针看得见。两台读数一字相同 (.build/k2390_k172_run.txt)。
    #   K172-pushA=101 / pushB=202   同一枚形参收两枚不同实现类的 Me ⇒ 各拿自己那份 vtbl;
    #   K172-view2view=101           视图→视图形参 = 视图值直传, 不许再包一层 wrap (反面证人);
    #   K172-is-diff=0 / is-same=1   同一性: 不同实例 False、同一实例 True (legacy 比 .obj, 新式比薄指针);
    #   K172-nothing=1 / after=0     Is Nothing 认未赋值那一格, 接管值后翻面;
    #   K172-boxtype=0               ⚠ 这一条是**已知欠项的读数**, 不是 VB6 那一面的正确答案:
    #                                Exe 工程里工程类登记表恒空 (登记腿被 isDll_ 夹着, 账 #407 的
    #                                欠项), 所以按指针查身份交回 VT_EMPTY。它钉的是"这一站走的是
    #                                那位主人", 真值那一腿欠 ActiveX 档的正面对手 (任务 #481/#484)。
    $k172Expected = @(
        "K172-pushA=101",
        "K172-pushB=202",
        "K172-view2view=101",
        "K172-is-diff=0",
        "K172-is-same=1",
        "K172-nothing=1",
        "K172-after=0",
        "K172-boxtype=0",
        "K172-DONE")
    Test-Vbp 'k172_view_arg_wrap' "$Tests\k172_viewarg\K172.vbp" $k172Expected
    Test-Vbp 'k172_view_arg_wrap_x86' "$Tests\k172_viewarg\K172.vbp" $k172Expected -Arch "x86"
    Test-EmitcShape "k172_view_arg_shape" @("$Tests\k172_viewarg\K172.vbp") @(
        "vb6_ret_PushInto = vb6_mdlK172_ViewValue((vb6_ivref_IK172*)&((me)->__iv_IK172));",
        "if ((-(v == w))) {",
        "if ((-(v == u))) {",
        "if ((-(nVar == NULL))) {",
        "vb6_VARIANT _vb6_vararg_0 = vb6_VariantFromProjectInstance((void*)(v));",
        "vb6_VariantClear(&_vb6_vararg_0);")
    Test-EmitcAbsent "k172_view_arg_bare_shapes_gone" @("$Tests\k172_viewarg\K172.vbp") @(
        "vb6_mdlK172_ViewValue(me);",
        "vb6_mdlK172_BoxValue(&v);",
        "(v).obj",
        "(w).obj",
        "(nVar).obj",
        "vb6_iface_IK172")
    # <vbeclipse> 回归夹子 (k174_vieweach, 账 #305 第一百七十四刀 = 新账 #471 站A): For Each 的循环变量是一枚
    # legacy 接口的**视图** (值结构体 vb6_iface_<I>) —— 上一刀之前这一站发的是 `o = vb6_VariantFromStackVARIANT(&_fe_var_N)`
    # (把元素按泛对象槽存) ⇒ cl C2440, 语料 Ray.vbp 里 14 站全撞这一发。修法不新立答案: 集合交回来的元素是本族
    # 包装器, 「它是哪一枚实现类」只有运行期知道 (wrap 那一对的 vtbl 是 static, 住在实现类那份 TU 里, 消费侧看不见),
    # 所以由**接口自己**铸一枚 view_from, 按运行期类名选中在册的那一对 wrap; 站点三行的次序也是判据的一节 ——
    # 先取类名 (它内里问的就是那位唯一权威 vb6_ComObject_IsBoxed), 名字非空才敢要实例, 因为 GetInstance 头一句
    # 就是 obj->vtable 的裸读 (vb6comserver_obj.c 那条 0x20404 崩记录的同族)。视图是**借来的值** ⇒ 不退旧, 与第一百七十二刀站B 一字口径。
    # BASE(= 第一百七十二刀收线那台)编这份夹具 = mdlK174.c(39) 一发 C2440「vb6_VARIANT → vb6_iface_IK174」且
    # **没有 exe** (.build/k2506_base_cl.txt)；两台读数一字相同 (.build/k2500_k174_run.txt):
    #   K174-sum=303     两枚实现类各认出自己那一枚 vtbl (101 + 202) —— 站点认错 wrap 就得 0 或当场崩;
    #   K174-skipped=2   反面证人两形: 一枚没 Implements 的同族工程类 (认得出名字但配不上任何一对 wrap) +
    #                    一枚压根不是对象的数值元素 (解包交回 NULL) —— 两形都落**空视图**, 由 Is Nothing
    #                    那一问认出来 (视图档就是 .obj == NULL), 循环走完不退;
    #   K174-DONE        VB6 在这两形报 13 类型不匹配, 这里交空视图静默 = 在册的欠项口径 (ai/033 §34 末条), 本刀不引错误腿。
    $k174Expected = @(
        "K174-sum=303",
        "K174-skipped=2",
        "K174-DONE")
    Test-Vbp 'k174_vieweach_station_a' "$Tests\k174_vieweach\K174.vbp" $k174Expected
    Test-Vbp 'k174_vieweach_station_a_x86' "$Tests\k174_vieweach\K174.vbp" $k174Expected -Arch "x86"
    Test-EmitcShape "k174_vieweach_shape" @("$Tests\k174_vieweach\K174.vbp") @(
        'vb6_ivref_IK174* vb6_ivref_IK174_from_class(void* instance, const char* className);',
        'if (_stricmp(className, "K174Alpha") == 0) return (vb6_ivref_IK174*)vb6_iv_thin_of_K174Alpha(instance);',
        'if (_stricmp(className, "K174Beta") == 0) return (vb6_ivref_IK174*)vb6_iv_thin_of_K174Beta(instance);',
        'void* _vb6_fe_box_3 = vb6_ComUnpackObject(&_fe_var_3);',
        'const char* _vb6_fe_name_3 = vb6_ComObject_ClassNameA(_vb6_fe_box_3);',
        'o = vb6_ivref_IK174_from_class(_vb6_fe_name_3 ? vb6_ComObject_GetInstance(_vb6_fe_box_3) : (void*)0, _vb6_fe_name_3);',
        'if (o) o->vt->AddRef(o);')
    Test-EmitcAbsent "k174_vieweach_variant_store_gone" @("$Tests\k174_vieweach\K174.vbp") @(
        'o = vb6_VariantFromStackVARIANT(&_fe_var_0);',
        'vb6_VariantClear(&o);')
    # <vbeclipse> 回归夹子 (k175_viewstmt, 账 #305 第一百七十五刀 = 新账 #471 站D): 视图接收者的**零实参 + 无括号**
    # 方法调用写在**语句位**。改前这一形直接落 COM 兜底 `vb6_ComCall(x, L"Ping", NULL, 0)` —— 第一枚槽是 void*,
    # 整枚值结构体 vb6_iface_<I> 递进去 = cl **C2172 实参不是指针 : 参数 1**（外部真语料 24 行 / 去重 8 份文件，
    # 门禁语料 0）。修法不新立答案: P6.4 那一臂（表达式路现场拼 `x.vtbl->M(x.obj, …)`）提成一位主人
    # legacyViewCallExpr，表达式路**换主人不换形状**（产物逐字节相同 = 清单零移动），语句路在兜底之前问第二次
    # （与账 #143/C29-SL-l 那条「语句路也要问一次」同规）。
    # 带实参那两形（`x.Twice 5` / `x.Twice(5)`）本来就走表达式路 —— 本夹子把它们与零实参那形放在同一份产物里,
    # 就是为了让「换主人不换形状」被同日钉住（下面那条 Twice 针）。
    # With 那一头（站D′）= 第一百七十七刀，见下面那份 k177_viewwith 夹具 —— 同一位主人、同一次查表，只是多一个登记进名册的名字。
    # 两台真编真跑读数一字相同 (.build/k2571_k175_run.txt): K175-alpha=2（两发 Ping 各落 Alpha 的 vtbl）、
    # K175-beta=10（换一枚实现类后同一句 Ping 落 Beta 的 vtbl，×10）—— 认错 wrap 就得 0 或当场崩；
    # K175-t=15 = Beta.Twice(5)=3*5，即表达式路那一站在同一枚视图上也没漂。
    # 第二百一十五刀把同一份产物再吃一档: 视图进**类字段槽** (`Private m_lv As IK175`) —— 改前三张脸
    # (工厂 `me->m_lv = NULL` C2440 / 装填裸拷贝实例指针 C2440 / 属性读整枚结构体进 helper 首槽 C2172)
    # 一台都编不过 ⇒ 这一档今天存量 0，但一有人写就报红。两台读数 K175-f=1100（自家实现类）与
    # K175-fb=1200（同一格字段换装另一枚实现类）成对: 选错 wrap 时两条必有一条不是它自己的数。
    # 第二百一十七刀再吃一档: 同一格字段的**置空** (`Set m_lv = Nothing`) —— 改前发
    # `vb6_ReleaseObject((void**)&me->m_lv)`，而置空之后立刻重绑再读 = K175-fc=1100（清完装得回去）。
    $k175Expected = @(
        "K175-alpha=2",
        "K175-beta=10",
        "K175-t=15",
        "K175-f=1100",
        "K175-fb=1200",
        "K175-fc=1100",
        "K175-DONE")
    Test-Vbp 'k175_viewstmt_station_d' "$Tests\k175_viewstmt\K175.vbp" $k175Expected
    Test-Vbp 'k175_viewstmt_station_d_x86' "$Tests\k175_viewstmt\K175.vbp" $k175Expected -Arch "x86"
    Test-EmitcShape "k175_viewstmt_shape" @("$Tests\k175_viewstmt\K175.vbp") @(
        'x->vt->ping(x);',
        't = x->vt->twice(x, 5);',
        'me->m_lv = &((vb6_cls_K175Alpha_New()))->__iv_IK175;',
        'vb6_ret_NumViaField = me->m_lv->vt->get_num(me->m_lv);',
        'me->m_lv = NULL;')
    Test-EmitcAbsent "k175_viewstmt_com_fallback_gone" @("$Tests\k175_viewstmt\K175.vbp") @(
        'vb6_ComCall(x, L"Ping", NULL, 0)',
        'vb6_ComVarFree((void*)vb6_ComCall(x',
        'me->m_lv = (vb6_cls_K175Alpha_New());  /* Set */',
        'vb6_ComGetIntProp(me->m_lv, L"Num")',
        'vb6_ReleaseObject((void**)&me->m_lv)')
    # <vbeclipse> 回归夹子 (k177_viewwith, 账 #305 第一百七十七刀 = 新账 #471 站D′): With 的**接收者**是一枚视图。
    # 改前那一格发 "void* _vb6_with_0 = (void*)x" —— 整枚值结构体 vb6_iface_<I> 进 void* 槽 = cl **C2440**，
    # 一发把整块 With 打死（于是体内每一档成员的那条红在错误清单里压根排不上号）。
    # 修法 = 临时量按**视图值**发（同型值拷贝: 不取址、不强转、不退旧 = 与第一百七十二刀站B 一字口径），
    # 再把临时量自己的名字登记进那张名册（出块撤销，与本文件 listViewSlotVars_ / knownUdtVars_ 那两档同款），
    # 体内成员从此交给**在册的那两位主人** —— With 这一路一枚形状都不自己拼，也不给 WithObjKind 添档
    # （那一族被 15 份文件读，添一档 = 整张判定表重排，收益是零）。
    # 两台真编真跑读数一字相同 (.build/k2634_k175_run.txt): K177-alpha=2（块内两发零实参裸形各落 Alpha 的 vtbl）、
    # K177-beta=10（第二枚块换了实现类，认的是自己那枚 vtbl；"_vb6_with_1" 那一问没被上一块的登记污染 = 撤销那一腿的证人）、
    # K177-t1=6（块内 "t1 = .Twice(3)" = 表达式路 P6.4 吃同一枚临时量）、K177-t2=15（块外那一形没漂）。
    # 还红的那一族 = 视图的**属性**读写（"x.Label" / "x.Label = ..."），With 内外同红 ⇒ 另开新账 #488 站F。
    $k177Expected = @(
        "K177-alpha=2",
        "K177-beta=10",
        "K177-t1=6",
        "K177-t2=15",
        "K177-DONE")
    Test-Vbp 'k177_viewwith_station_d_prime' "$Tests\k177_viewwith\K177.vbp" $k177Expected
    Test-Vbp 'k177_viewwith_station_d_prime_x86' "$Tests\k177_viewwith\K177.vbp" $k177Expected -Arch "x86"
    Test-EmitcShape "k177_viewwith_shape" @("$Tests\k177_viewwith\K177.vbp") @(
        'vb6_ivref_IK177* _vb6_with_0 = x',
        '_vb6_with_0->vt->ping(_vb6_with_0);',
        't1 = vb6_ChkLong(_vb6_with_0->vt->twice(_vb6_with_0, 3));',
        '_vb6_with_1->vt->ping(_vb6_with_1);')
    Test-EmitcAbsent "k177_viewwith_void_temp_gone" @("$Tests\k177_viewwith\K177.vbp") @(
        'void* _vb6_with_0 = (void*)x',
        'vb6_ComCall(_vb6_with_0, L"Ping", NULL, 0)')
    # 账 #305 第一百九十四刀: knownClassVars_ 跨过程不清空 —— 同名局部在前一过程是工程类、
    # 后一过程是 Variant 时, Set 会走「工程类槽」那条腿 (__clsold / AddRef) ⇒ cl C2440/C2172
    # (VbEclipse ucPerspective.Refresh 同形 10 站)。夹具只声明类局部、不 Set, 让腿② 的唯一
    # 来源就是后一过程那一格。
    $k3060Expected = @("K3060-vt=9", "K3060-ref=False", "K3060-b=65", "K3060-DONE")
    Test-Vbp 'k3060_set_variant_slot' "$Tests\k3060_setvariant\K3060.vbp" $k3060Expected
    Test-Vbp 'k3060_set_variant_slot_x86' "$Tests\k3060_setvariant\K3060.vbp" $k3060Expected -Arch "x86"
    Test-EmitcShape "k3060_set_variant_shape" @("$Tests\k3060_setvariant\K3060.vbp") @(
        'vb6_VARIANT leak = vb6_VariantEmpty();',
        'leak = vb6_VariantFromValue(vb6_',
        # 第八十六刀: `bt = CByte("&H" & Mid(...))` 的右值里有 Mid ⇒ 现在走整型临时量形，
        # 针拆两截：取值那一行原样在场 + 目标吃临时量。
        '? (vb6_CByte(vb6_NumVal(_own_',
        ') bt = _av'
    )
    Test-EmitcAbsent "k3060_set_variant_lesion" @("$Tests\k3060_setvariant\K3060.vbp") @(
        '= leak;',
        'vb6_cls_C3060_AddRef(leak)',
        'vb6_CByte(_own_'
    )
    # 账 #305 第一百九十六刀: ByRef ivref 形参的实参站 —— 腿⑤ 已按形参 C 型
    # (`vb6_ivref_I**`) 交出 `&vb6_argtmp_vb6_ivref_I_N`, Fix<vbeclipse> 那一段又按
    # 「类实例实参」剥一层 `->__iv_I` ⇒ C2039 + C2198。
    # 第二百零四刀补「视图写侧那一发形状收成一处出口」的第四发 `Take New H3100`:
    # 视图槽收**自己交出引用的那枚实例**必须铸视图 `&(<实例>)->__iv_<I>` —— 改前两架构实测 0xC0000005。
    # 第二百零五刀把剩下「借来」的两形补齐 —— 三条成因各一发，发码形状与计数口径一一钉死：
    #   移交 `Take MakeI()`   = 原样 + **只交回**（它自带对价，再付就净 +1）；
    #   借来的实例 `Take c` / `Take n` = 铸视图（NULL 守卫那一档，n 从没 Set 过）+ 先付 + 交回；
    #   借来的视图 `Take v`     = 原样 + 先付 + 交回（修前境归净 −1：当场不炸，到过程出口
    #                            拆 v/c 那一格时 0xC0000374 = 过退的双自由）；
    #   自己交出的 `New` = 铸视图 + **只交回**（移交那句问句翻正后才不会给自己再付一遍）。
    # 改前实测（BASE = `299ce1a9`，同一份新夹具）：x64 只打出 `K3100-v=1` 即 rc=139（就墙在 `Take c`）；
    # 发码面那两形是裸的 `= c;` / `= n;` 且全模块 0 条 copy-in。
    # 读数口径：t=2（MakeI 与 New 各交回一枚，一台不多不少）/ t2=3（c 到 `Set c = Nothing` 才死）
    # = 既不过退也不泄漏；`New` 那一形若把移交问句遗失（先付一枚不交回）则 t2 停在 2。
    $k3100Expected = @("K3100-v=1", "K3100-b=2", "K3100-w=3", "K3100-n=4", "K3100-h=7",
        "K3100-v2=5", "K3100-t=2", "K3100-t2=3", "K3100-DONE")
    Test-Vbp 'k3100_ivref_arg' "$Tests\k3100_ivref_arg\K3100.vbp" $k3100Expected
    Test-Vbp 'k3100_ivref_arg_x86' "$Tests\k3100_ivref_arg\K3100.vbp" $k3100Expected -Arch "x86"
    Test-EmitcShape "k3100_ivref_arg_shape" @("$Tests\k3100_ivref_arg\K3100.vbp") @(
        'vb6_mdl3100_Take(&vb6_argtmp_vb6_ivref_IK3100_',
        'vb6_mdl3100_TakeVal((vb6_ivref_IK3100*)&((c)->__iv_IK3100));',
        'vb6_argtmp_vb6_ivref_IK3100_2 = ((c) ? &(c)->__iv_IK3100 : NULL);',
        'vb6_argtmp_vb6_ivref_IK3100_4 = ((n) ? &(n)->__iv_IK3100 : NULL);',
        'if (vb6_argtmp_vb6_ivref_IK3100_2) vb6_argtmp_vb6_ivref_IK3100_2->vt->AddRef(vb6_argtmp_vb6_ivref_IK3100_2);',
        'vb6_argtmp_vb6_ivref_IK3100_6 = &((vb6_cls_H3100_New()))->__iv_IK3100;'
    )
    Test-EmitcAbsent "k3100_ivref_arg_lesion" @("$Tests\k3100_ivref_arg\K3100.vbp") @(
        '(vb6_ivref_IK3100*)&((&vb6_argtmp_',
        'vb6_ivref_IK3100* vb6_argtmp_vb6_ivref_IK3100_2 = c;',
        'vb6_ivref_IK3100* vb6_argtmp_vb6_ivref_IK3100_4 = n;',
        'vb6_ivref_IK3100* vb6_argtmp_vb6_ivref_IK3100_6 = (vb6_cls_H3100_New());',
        'if (vb6_argtmp_vb6_ivref_IK3100_6) vb6_argtmp_vb6_ivref_IK3100_6->vt->AddRef'
    )

    # 账 #305 第二百零三刀: 槽的**声明档**是新式接口视图 (vb6_ivref_<I>*) 时, Set 那两站
    # (覆写腿② / 置空腿③) 都改派给视图那两位主人 —— 工程类主人只会按声明名拼
    # vb6_cls_<接口名>_AddRef/_Release, 而接口档从不铸这一对 ⇒ VbEclipse 链接期最后两声
    # (实测 BASE 上这枚夹具两台都停在 LNK2019: vb6_cls_IK3138_Release)。
    $k3138Expected = @("K3138-1=1/0/110", "K3138-2=1/1/0/210", "K3138-3=1/1/2/110",
        "K3138-4=1/1/2/210", "K3138-7=1200/1200", "K3138-5=1", "K3138-6=2", "K3138-DONE")
    Test-Vbp 'k3138_iface_field' "$Tests\k3138_iface_field\K3138.vbp" $k3138Expected
    Test-Vbp 'k3138_iface_field_x86' "$Tests\k3138_iface_field\K3138.vbp" $k3138Expected -Arch "x86"
    Test-EmitcShape "k3138_iface_field_shape" @("$Tests\k3138_iface_field\K3138.vbp") @(
        'vb6_ivref_IK3138* __ivold0 = me->m_iv;',
        'me->m_iv = &((vb6_cls_H3138B_New()))->__iv_IK3138;',
        'me->m_iv = ((g_impl) ? &(g_impl)->__iv_IK3138 : NULL);',
        'if (g_iv) g_iv->vt->QueryInterface(g_iv, vb6_iv_iid_IK3138, &__ivgot3);',
        'if (__ivold4) __ivold4->vt->Release(__ivold4);',
        # 账 #305 第二百一十刀 (新式视图的属性读): 两档接收者各钉一发。A/B (撤掉字段那一档
        # 的 `me->` 剥离、其余原样重编一台) 实测: `me->m_iv->vt->get_kind(...)` 在 BASE 上 0 处、
        # 本刀后 1 处 —— 这一枚是**翻转针**。`k1 = g_iv->...` 两头都在 (站S1 早接管了裸名那一档),
        # 所以它是**证人**不是翻转针: 别把它当成本刀的成果。
        'vb6_ret_KindViaField = me->m_iv->vt->get_kind(me->m_iv);',
        'k1 = g_iv->vt->get_kind(g_iv);')
    Test-EmitcAbsent "k3138_iface_field_lesion" @("$Tests\k3138_iface_field\K3138.vbp") @(
        'vb6_cls_IK3138* __clsold',
        'vb6_cls_IK3138_Release(__clsold',
        'vb6_cls_IK3138_AddRef(me->m_iv)',
        # 第二百一十刀修前实测那一发 (BASE 上 1 处, 全串取自那份 BASE 发码): 视图是一枚薄指针,
        # 晚绑定 helper 按 IDispatch 问它 ⇒ 每问必失败 ⇒ **静默 0** (不崩、不报号, 运行期只留
        # 一声 vb6_ComGetProp: property "Kind" not found 且 K3138-7=1200/0)。
        'vb6_ComGetIntProp(me->m_iv, L"Kind")')
    # 账 #305 第一百九十七刀: Pattern C/D2 属性写的**值槽档位**收成一处主人
    # writeValArgForParamSlot。夹具打在泛对象槽 (C 侧 void*) 那一档的两个方向:
    #   · RHS 是整只 vb6_VARIANT (工程内 `Function GetV() As Variant`) ⇒ 必须解箱
    #     vb6_VariantToObjectVal —— 修前裸拼 = cl C2172「实参不是指针: 参数 2」(两台同红);
    #   · RHS 本来就是对象指针 (类实例局部) ⇒ 必须原样, 谁都不许再包一层。
    # 另一头 (VbEclipse ucButton `Set Picture = PropBag.ReadProperty(...)`) 是这一档的反方向:
    # 语义档被折成 Variant 而 C 槽是 void* 时**不许装箱** —— 那一发交 vb6_ComCallObject(...)
    # 原样就对一个 void*, 包成 vb6_VARIANT 才是同一声 C2172。
    $k3122Expected = @("K3122-p=False", "K3122-r=False", "K3122-DONE")
    Test-Vbp 'k3122_own_prop_set' "$Tests\k3122_own_prop_set\K3122.vbp" $k3122Expected
    Test-Vbp 'k3122_own_prop_set_x86' "$Tests\k3122_own_prop_set\K3122.vbp" $k3122Expected -Arch "x86"
    Test-EmitcShape "k3122_own_prop_set_shape" @("$Tests\k3122_own_prop_set\K3122.vbp") @(
        'vb6_P3122_prop_set_Pic((void*)me, vb6_VariantToObjectVal(vb6_P3122_GetV((void*)me)));',
        'vb6_P3122_prop_set_Pic((void*)me, o);'
    )
    Test-EmitcAbsent "k3122_own_prop_set_lesion" @("$Tests\k3122_own_prop_set\K3122.vbp") @(
        'vb6_P3122_prop_set_Pic((void*)me, vb6_P3122_GetV',
        'vb6_P3122_prop_set_Pic((void*)me, vb6_VariantFromValue'
    )
    # 账 #305 第294刀: 赋值目标是**成员** (`Obj.Prop`) 且 RHS 是集合/COM 读时, 解包档必须问
    # **写方向的声明类型** (Property Let 的值槽)。修前只认裸标识符 / UDT 字段, 成员目标一律退到
    # 默认 BSTR: `o.Index = c.Count` 发成 vb6_ComGetStringProp ⇒ Collection.Count 的 BSTR 指针
    # 被截成 int32 存进 PropIndex。实物 = ComCtlsDemo 每个列头的 Index 都是垃圾 ⇒
    # LVM_GET/SETCOLUMN 永远问错列 ⇒ 表头的 SortArrow(HDF_SORTDOWN) / CheckBox(HDF_CHECKBOX)
    # 一个都不落地 (两架构实测 header fmt 全是 0x4000)。
    $k294Expected = @("K294-idx=3", "K294-DONE")
    Test-Vbp 'k294_idx_from_count' "$Tests\k294_idx_from_count\K294.vbp" $k294Expected
    Test-Vbp 'k294_idx_from_count_x86' "$Tests\k294_idx_from_count\K294.vbp" $k294Expected -Arch "x86"
    Test-EmitcShape "k294_idx_from_count_shape" @("$Tests\k294_idx_from_count\K294.vbp") @(
        'vb6_P294_prop_let_Index(o, vb6_ComGetIntProp(c, L"Count"));'
    )
    Test-EmitcAbsent "k294_idx_from_count_lesion" @("$Tests\k294_idx_from_count\K294.vbp") @(
        'vb6_P294_prop_let_Index(o, vb6_ComGetStringProp('
    )
    # <vbeclipse> 回归夹子 (k3136_lwa_guard, 账 #305 第一百九十八刀 = 链接期族A): 同一个模块里
    # 两条 Declare 指向同一枚 DLL 导出 —— 非别名路 (`Declare Sub RtlMoveMemory`) 与别名路
    # (`Declare Sub CopyMemory ... Alias "RtlMoveMemory"`, VB6 的常见写法; 实物 = VbEclipse
    # MagneticWnd.cls:120/:182)。修前别名路那**整块**被先发那条占下的 diGuard (钥匙 = 导出名)
    # 吃掉, 于是全工程唯一一份 `static __inline vb6_lwa_RtlMoveMemory` 没了主人, 而调用点按别名
    # 直发这个名字 —— cl 只报 C4013 (隐式声明是**警告**、不进错误日志), 到链接期才露出 LNK2019。
    # 两台实测读数 (尺 `.local/k3136_verdict.txt`): AB-OFF = mdl3136.obj 各一声 LNK2019 +
    # LNK1120 (x86 那台是修饰名 `_vb6_lwa_RtlMoveMemory`), AB-ON = rc=0 且两架构输出 3 行逐字节
    # 相同 (131 = 65+66 走按名那条, 135 = 67+68 走别名那条 —— 两条路各自真的搬到了字节)。
    $k3136Expected = @("K3136-a=131", "K3136-b=135", "K3136-DONE")
    Test-Vbp 'k3136_lwa_guard' "$Tests\k3136_lwa_guard\K3136.vbp" $k3136Expected
    Test-Vbp 'k3136_lwa_guard_x86' "$Tests\k3136_lwa_guard\K3136.vbp" $k3136Expected -Arch "x86"
    Test-EmitcShape "k3136_lwa_guard_shape" @("$Tests\k3136_lwa_guard\K3136.vbp") @(
        '#ifndef VB6_LWA_RtlMoveMemory_DEFINED',
        '#define VB6_LWA_RtlMoveMemory_DEFINED',
        'static __inline void __stdcall vb6_lwa_RtlMoveMemory(void* pDest, void* pSrc, intptr_t ByteLen) {'
    )
    Test-EmitcAbsent "k3136_lwa_guard_lesion" @("$Tests\k3136_lwa_guard\K3136.vbp") @(
        '#define CopyMemory vb6_lw_RtlMoveMemory',
        '#define RtlMoveMemory vb6_lwa_RtlMoveMemory',
        'vb6_lwa_RtlMoveMemory(void* Destination'
    )
    # <vbeclipse> 回归夹子 (k178_viewprop, 账 #305 第一百七十八刀 = 新账 #474 站F 的**读侧**那一半):
    # 视图的属性读。修前 With 内外都落晚绑定 helper 的首枚 `void*` 槽 = cl C2172 (两台同红、没有 exe);
    # 修后同一位读者只把**访问路**换成 `.vtbl-><槽>(….obj)` —— 类型那一问不自答, 拿站点本来要发的那一发
    # 逐字节比对, 同型才换 (换算与所有权口径一字不动)。
    # 两台实测读数逐行相同 (.build/k2699_k178_run.txt): rc=4 / rn=2 = 每一发真跑到自己那枚 vtbl 的 getter,
    # beta=1 / betan=1 / s=B1 = 换实现类之后选中的是 beta 那一份表, w=8 = 同一条链上的**方法**路没漂,
    # let=0 = 读从没落进同名 Let 那一档 (新账 #489 那条「槽只认裸成员名」的证人)。
    $k178Expected = @(
        "K178-s=B1",
        "K178-n=501",
        "K178-rc=4",
        "K178-rn=2",
        "K178-beta=1",
        "K178-betan=1",
        "K178-w=8",
        "K178-let=0",
        "K178-DONE")
    Test-Vbp 'k178_viewprop_station_f_read' "$Tests\k178_viewprop\K178.vbp" $k178Expected
    Test-Vbp 'k178_viewprop_station_f_read_x86' "$Tests\k178_viewprop\K178.vbp" $k178Expected -Arch "x86"
    Test-EmitcShape "k178_viewprop_shape" @("$Tests\k178_viewprop\K178.vbp") @(
        'vb6_iimpl_K178Alpha_IK178_get_label,',
        'vb6_iimpl_K178Alpha_IK178_put_label,',
        'vb6_iimpl_K178Beta_IK178_get_label,',
        'vb6_iimpl_K178Beta_IK178_put_label,',
        'vb6_BSTR_Assign(&s, x->vt->get_label(x));',
        'n = x->vt->get_num(x);',
        'wchar_t* _dbg_com_bstr = x->vt->get_label(x);',
        'vb6_BSTR_Assign(&s, _vb6_with_0->vt->get_label(_vb6_with_0));',
        'n = _vb6_with_0->vt->get_num(_vb6_with_0);',
        'w = x->vt->twice(x, 4);')
    # 四条负针抄自**改前那台的真实产物** (同一批语句, 探针 `.local/k2690_sd3` = `.build/k2691_emit.txt` 与
    # Let-first 探针 `.build/k2739_emit2.txt`, 变量名与成员名与本夹具一字相同): 这一族从此不再走 helper,
    # 而 Get 的函数也从此不再被硬套进 setter 的形状那一格 (新账 #489 的那枚静默错绑)。
    Test-EmitcAbsent "k178_viewprop_helper_gone" @("$Tests\k178_viewprop\K178.vbp") @(
        'vb6_ComGetStringProp(x, L"Label")',
        'vb6_ComGetIntProp(x, L"Num")',
        '.Label = (void (*)(void*, BSTR v))vb6_K178Alpha_prop_get_IK178_Label,',
        '.Label = (void (*)(void*, BSTR v))vb6_K178Beta_prop_get_IK178_Label,')

    # <vbeclipse> 回归夹子 (k489_slot_dir, 账 #305 新账 #489 = legacy 那两趟的去重键改按档):
    # 同名属性的 Get 与 Let 从前共用**裸成员名**那一把键, 一席只留一档, 留哪一档由各自的声明序定:
    # 接口侧按 Let 的形状铸出 `void (*Label)(void* me, BSTR v)`, 实现侧把 **Get 的函数**填进同一格
    # (硬套 setter 的强转) = **静默调错函数、一条 cl 诊断都不出**; 而 Get 那一档的形状从此在表里消失
    # ⇒ 第一百七十八刀那位读者问不到 (retType=void 当场拒接), 属性读落回晚绑定 helper 的首枚 void* 槽
    # = cl C2172。修法 = 两趟的键都改问 D2 那张词汇表 (ifaceSlotKeyNamed, 与 tB 式接口同一位主人);
    # 字段名只给 Let/Set 加 `_put` / `_putref` (Get/Sub/Function 一字不改 ⇒ 全部存量产物零移动)。
    # 本夹子钉的是 **Let 先写**那一形, K178 是 Get 先写那一形的证人 —— 同一趟里两形都钉住。
    # 两台实测读数逐行相同: s=Hzzz/2 = 两发 `x.Label = ...` 真落进 Let 那一档 (写值与计数都在
    # 实现类里), 紧接着那一发读的是 **getter 自己的串** (不是把 setter 的形状套在 getter 上);
    # n=489 = 同表另一档 Num 没漂; DONE = 进程没崩。写侧改前那一发的病灶形状 = 改前那台真产物
    # `vb6_IK489_prop_let_Label(x, ...)` = 把整枚视图交给接口模块自己的 `vb6_cls_IK489*` 形参
    # = cl C2440、没有 exe (读数 .build/k2778_emit.txt:389 与 .build/k2780_clerr.txt);
    # 本刀换成 `x.vtbl->Label_put(x.obj, 值)` = 视图调用主人的第四位消费者。
    # 第一百八十一刀把同一位读者接到 **With 体内那一支** (新账 #474 写侧第二格): 病灶 = 那一档从不问名册,
    # 现场发 `vb6_ComSetProp(载体, L"名", 打包值)` 把整枚视图交给 `void*` 首形 = cl C2172 (改前真产物
    # .build/k2815_sdw.txt:389, 已钉成反面针); 改后 = .build/k2852_489.txt 的
    # `_vb6_with_0.vtbl->Label_put(_vb6_with_0.obj, ...)`, 同体那发读本来就走 `.vtbl->Label`。
    # 站点那一问的**目标档**由它已经算好的打包器名反推 (comVbTypeForPackFn, 与正向同一张 kComPackTiers)。
    $k489Expected = @(
        "K489-s=Hwww/3",
        "K489-n=489",
        "K489-DONE")
    Test-Vbp 'k489_slot_dir_let_first' "$Tests\k489_slot_dir\K489.vbp" $k489Expected
    Test-Vbp 'k489_slot_dir_let_first_x86' "$Tests\k489_slot_dir\K489.vbp" $k489Expected -Arch "x86"
    Test-EmitcShape "k489_slot_dir_shape" @("$Tests\k489_slot_dir\K489.vbp") @(
        'void (__stdcall *put_label)(vb6_ivref_IK489* self, BSTR v);',
        'BSTR (__stdcall *get_label)(vb6_ivref_IK489* self);',
        'vb6_iimpl_K489Holder_IK489_put_label,',
        'vb6_iimpl_K489Holder_IK489_get_label,',
        'vb6_BSTR_Assign(&s, x->vt->get_label(x));',
        'n = x->vt->get_num(x);',
        'x->vt->put_label(x, vb6_BSTR_FromStr(L"abc"));',
        'x->vt->put_label(x, vb6_BSTR_FromStr(L"zzz"));',
        '_vb6_with_0->vt->put_label(_vb6_with_0, vb6_BSTR_FromStr(L"www"));')
    # 三条负针逐字节抄自**改前那台的真实产物**: 前两条 = Let-first 探针 .build/k2739_emit2.txt
    # (表里那一席裸名 + 属性读落回 helper); 第三条 = 写侧改前那台的真产物 .build/k2778_emit.txt
    # (站点按「接收者的类名」现场拼出口, 把整枚视图交给接口模块自己的 `vb6_cls_IK489*` 形参)。
    # 第四条 = R4 让 IK489 走 canonical 之后、写侧还没接上那一刀的真产物 (mdlK489.c:21/22,
    # `x.Label = v` 落 Module.var 回退 ⇒ cl C2065)。legacy 的 `.vtbl` 形状也一并钉住: R4 之后
    # 同一枚接口变量是薄指针, 谁把 `.vtbl->Label_put(...obj...)` 写回来就是退了档。
    Test-EmitcAbsent "k489_slot_dir_bare_slot_gone" @("$Tests\k489_slot_dir\K489.vbp") @(
        'void (*Label)(void* me, BSTR v);',
        'vb6_BSTR_Assign(&s, vb6_ComGetStringProp(x, L"Label"));',
        'vb6_IK489_prop_let_Label(x, vb6_BSTR_FromStr(L"abc"));  /* Property Let */',
        'vb6_ComSetProp(_vb6_with_0, L"Label", vb6_ComPackBSTR(vb6_BSTR_FromStr(L"www")));  /* With COM SetProp */',
        'vb6_x_Label = vb6_BSTR_FromStr(L"abc");  /* Module.Label */',
        'x.vtbl->Label_put(x.obj, vb6_BSTR_FromStr(L"abc"));')
    # <vbeclipse> 回归夹子 (b174_numstrarg, 账 #305 §B174 第六十五刀): 数值实参交进内在函数的
    # BSTR 形参。修前 InStr 那一路把 int32_t / double / int16_t 裸交给 wchar_t* —— cl 只给 C4047
    # (在 -W3 之外) ⇒ **编得过**, 而 BASE 那一台在别处 (Mid$(1.1,...) 那类) 拿的是 C2440, 本机
    # 两台真跑: 用 BASE 编译器编这份夹具 = 一条 C2440 硬错误、没有 exe; 修后两台都有 exe。
    # 两台实测读数逐行相同 (.build/k65_fix3/x64 与 /x86):
    #   B74-1..4   数值/浮点/布尔三档进 InStr 的串位: 12 找 "1" 答 1、1.5 找 "5" 答 3、
    #              True 折成 "True" 找 "-1" 答 0 (口径 = VB6 的 CStr(Boolean) = "True",
    #              名单那套 "-1" 从此消失);
    #   B74-2/17/18 内存宽度那一族的三条证人: Len(12&)=4、LenB(12&)=4、LenB(UDT)>LenB(Long);
    #   B74-5..9   名单原本管着的五枚 (Left/Mid/Replace/StrComp/Trim) 换站之后一字未动;
    #   B74-10..12 串/Variant/UDT 槽三种实参: 不许二次包装;  B74-13/14 Len 的串形参两形;
    #   B74-15     ULong 4000000000 折出来仍是无符号十进制 (名单独有的那四档收进共享闸);
    #   B74-16     写了 start 的三实参形: 起点没被折成串 (草稿的第一版就错在这里);
    #   B74-SN     工程过程 ByVal String 形参 —— 那一站本来就是主人, 从此只剩一位。
    $b174Expected = @(
        "B74-1=1",
        "B74-2=4",
        "B74-3=3",
        "B74-4=0",
        "B74-5=1",
        "B74-6=2",
        "B74-7=92",
        "B74-8=0",
        "B74-9=12",
        "B74-10=3",
        "B74-11=3",
        "B74-12=3",
        "B74-13=8",
        "B74-14=8",
        "B74-15=4000000000",
        "B74-16=3",
        "B74-17=4",
        "B74-18=True",
        "B74-SN=12",
        "B74-DONE")
    Test-Vbp 'b174_num_str_arg' "$Tests\b174_numstrarg\B174.vbp" $b174Expected
    Test-Vbp 'b174_num_str_arg_x86' "$Tests\b174_numstrarg\B174.vbp" $b174Expected -Arch "x86"

    # <vbeclipse> 回归夹子 (iface_wrap): 接口宿主**类型映射**的最小夹子, GA run 36732948503
    # (BalloonTooltips 红) 的直接切片。IFoo 显式 `Attribute VB_Creatable = True` ⇒ 进不了
    # ivref 登记表 (Pass A2 判据), `Dim f As IFoo` 必须经 Class/isInterface 分支发
    # `vb6_iface_IFoo` 包装类型 (阶段 3.6 对 Implements 宿主逐模块打标)。rev7 首版把
    # projectClassNameOf 短路放在符号真值之前, 把这路劫成裸 `vb6_cls_IFoo*` ⇒ 与 Set 侧
    # `vb6_iface_IFoo_wrap(...)` 对不上 → C2440 整工程编译红。`Set f = v` (Variant 往返)
    # 是 BalloonTooltips mdlSubclass.SubclassWnd 的原形态, Bar() 走接口 vtable 钉住运行期。
    # 负控三针 (真 VB6 探针 .temp/vb6probe_neg): 未实现类 / 外部对象 = 运行期 13,
    # 且失败后接口变量保持原值 (`IFACE-NEG-KEEP=7` 是前面 Set f = v 装进去的那枚 Impl)。
    $ifaceWrapExpected = @("IFACE-CALL-OK", "IFACE-NEG-KIND=13", "IFACE-NEG-EXT=13",
                           "IFACE-NEG-KEEP=7", "IFACE-DONE")
    Test-Vbp "iface_wrap" "$Tests\iface_wrap\IfaceWrap.vbp" $ifaceWrapExpected
    Test-Vbp "iface_wrap_x86" "$Tests\iface_wrap\IfaceWrap.vbp" $ifaceWrapExpected -Arch "x86"
    # <vbeclipse> 回归夹子 (iface_multi) = 新账 #464 / 第一百六十六刀: 一枚 legacy 接口被**两枚**类
    # Implements。宿主 IMul 显式 `Attribute VB_Creatable = True` ⇒ 进不了 tB 登记表, 走 legacy 那条
    # 发码路。从前 `emitInterfaceVtable` 在**每枚实现类里**按「自家成员声明顺序 + 自家 `me` 类型」各发
    # 一份同名 `vb6_vtbl_IMul` / `vb6_iface_IMul` / `vb6_iface_IMul_wrap` —— 改前编译器 (C3_base_k137)
    # 跑这片实测 **8 发 cl C2011 + 3 发 C2039** ("Three" 不是那份表的成员: 谁先定义谁赢, 另一枚类的
    # 槽直接没了)。真语料同族是 `图像/光线跟踪/Ray.vbp`: 54 发 C2011、四份表里槽序两套。
    # 改后表由接口自己发一份 (`#ifndef VB6_IFACE_IMUL_TBL` + 槽的 `me` 一律 `void*`), 实现类只发
    # 自家实例与 `_wrap_<实现类名>`。Alpha 刻意把成员声明序倒过来 (钉「槽序归接口」), Beta 刻意少写
    # `Three` (那一席发 438 桩 —— 表是工程级一份, 槽必须在; 留空 = 一枚静默 NULL 槽, 一跑就是原生 AV)。
    # 第一百七十一刀加的两发 (A-TNAME / B-TNAME) = 视图值进装箱站的**运行期**读数。
    # 两台实测都答 Empty: Exe 工程连工程类登记都不发 (§B187 第二格那条按工程类型分档的口径),
    # 所以按指针问身份那一张表是空的 ⇒ 本刀只保证「发码编得过 + 不冒充对象」;
    # 行为面 (VB6 答实现类名) 欠的是一枚 per-interface 的静态身份 resolver, 已另记在册。
    # 真 VB6 对「只实现 2/3 成员」直接拒 (`类模块需要实现 'Three' 为接口 'IMul'`) —— 本夹具
    # 从前被当成**合法**跑: C3 也已按真值拒 (VB3012), 于是它一直是 4 个 vbp 分片里的红。
    # 现在把判据改对: tests\iface_multi = **负控** (必须 VB3012 + 无 exe);
    # tests\iface_multi_full = 完整 3/3 的**正向**夹具 (k166 的槽序/单表/wrap 读数都搬去那边)。
    Test-CompileFails "iface_multi_incomplete_negcontrol" "$Tests\iface_multi\IfaceMulti.vbp" "VB3012"
    $ifaceMultiExpected = @("A-ONE=11", "A-TWO=12", "A-THREE=13", "B-ONE=21", "B-TWO=22",
                            "B-THREE=23", "A-TNAME=Object", "B-TNAME=Object", "MULTI-DONE")
    Test-Vbp "iface_multi_full" "$Tests\iface_multi_full\IfaceMulti.vbp" $ifaceMultiExpected
    Test-Vbp "iface_multi_full_x86" "$Tests\iface_multi_full\IfaceMulti.vbp" $ifaceMultiExpected -Arch "x86"
    # k166 两条 oracle 已按当前发码面改写: IMul 现在走 **tB 薄视图** (vb6_ivtbl_IMul /
    # vb6_ivref_IMul / _from_class), 不再是 legacy `vb6_iface_IMul` 胖对。旧针保留的语义
    # 只剩「槽序归接口」(Alpha 倒序声明)、「每实现类一张表」、「工程级唯一 from_class」。
    Test-EmitcShape "k166_emitc_shape" @("$Tests\iface_multi_full\IfaceMulti.vbp") @(
        "#ifndef VB6_IVTBL_IMUL",
        "    int32_t (__stdcall *one)(vb6_ivref_IMul* self);",
        "    int32_t (__stdcall *three)(vb6_ivref_IMul* self);",
        "static const vb6_ivtbl_IMul vb6_ivtbl_IMul_for_Alpha = {",
        "static const vb6_ivtbl_IMul vb6_ivtbl_IMul_for_Beta = {",
        "vb6_ivref_IMul* vb6_ivref_IMul_from_class(void* instance, const char* className);",
        "if (_stricmp(className, `"Alpha`") == 0) return (vb6_ivref_IMul*)vb6_iv_thin_of_Alpha(instance);",
        "if (_stricmp(className, `"Beta`") == 0) return (vb6_ivref_IMul*)vb6_iv_thin_of_Beta(instance);")
    # 反面针: 旧形状三发都必须绝迹 —— 表类型不再由实现类发 (那句注释 / 带类名的 me 槽)、
    # legacy wrap 不再发无实现者后缀的那一份。
    Test-EmitcAbsent "k166_emitc_absent_old_shape" @("$Tests\iface_multi_full\IfaceMulti.vbp") @(
        "// Interface vtable: IMul",
        "(*Three)(vb6_cls_",
        "vb6_iface_IMul_wrap(")

    # <vbeclipse> 回归夹子 (k171) = 账 #407 / §B190 第一百七十一刀: 视图值进 Variant 装箱站。
    # 真编证人 = b189_gate (Type=DLL) —— 它是门禁 495 份登记输入里**唯一**真撞这一族的一份,
    # 而从前它只有 --emit-c 的针、从没真编 ⇒ cl C2172「实参不是指针」在门十二格全绿下面存在了两轮
    # (第一百六十六刀收线时才发现, 台账与 022 已就地订正)。Test-Compile = 真编 rc=0、不跑产物。
    Test-Compile "b189_gate_real_build" "$Tests\b189_gate\B189g.vbp"
    Test-EmitcShape "k171_view_box_shape" @("$Tests\b189_gate\B189g.vbp") @(
        "vb6_VariantFromProjectInstance((void*)(o).obj)",
        "vb6_TypeName(vb6_VariantFromProjectInstance")
    # 反面针: 旧的那一发是「整枚值结构体喂进 _Generic 的 default 档」⇒ 必须绝迹。
    Test-EmitcAbsent "k171_view_box_generic_default_gone" @("$Tests\b189_gate\B189g.vbp") @(
        "vb6_VariantFromValue(o)")

    # <vbeclipse> 回归夹子 (ve_units): 控件**自己的坐标系**读数。两枚 UC 同尺寸、同字体,
    # 只差 .ctl 声明的 ScaleMode (1=缇 / 3=像素)。判据写成「缇型 = 像素型 x TwipsPerPixelX」
    # ⇒ 与 DPI 无关, 换机器不会漂。钉的是账 #175 (ScaleWidth) 与账 #177 (TextWidth/TextHeight)
    # 同一族口径: 控件宿主交出去的每一个量纲都得跟着它声明的 ScaleMode 走。
    # 改前实测: U-SW=True 而 U-TW/U-TH=False (文字量纲交的是设备像素)。
    # 账 #189 加的两条针 (ve_units 里塞一枚 UC 控件数组 uArr(0..2)): 整体成员 Count/LBound/UBound
    # 必须走 vb6_arr_<名>。修前这夹具**编不过** —— Count 发成对句柄变量的 COM 属性读, 跨窗体时
    # 是 undeclared identifier (C2065), 同窗体时恒答 0。负控实测 (a4e3b574 的编译器 x86):
    #   frmUnits.c(214)/(220): error C2065 "vb6_hwnd_uArr": 未声明的标识符, BUILD rc=1。
    $veUnitsExpected = @("U-SW=True", "U-TW=True", "U-TH=True", "U-CTX=True", "U-HW=True", "U-CNT=True",
        "U-ARR-RAW count=3 lb=0 ub=2", "U-ARRM-methods=3", "U-ARR=True",
        "U-ARREVT-RAW i1=1 h1=1 i2=2 h2=2 ret=7", "U-ARREVT=True",
        "U-ARRCLICK-RAW hw=True idx=2 hits=1 ret=0", "U-ARRCLICK=True",
        "U-ARRDBL-RAW hw=True idx=2 dbl=1 hits=0 ret=0", "U-ARRDBL=True",
        "U-ARREXT-RAW l=3600 t=1320 w=1200 h=1140", "U-ARREXT=True",
        "U-PMOVE-RAW l=607 t=451 w=2407 h=1811 dx=0 dy=0 dw=0 dh=0", "U-PMOVE=True", "U-DONE")
    Test-Vbp "ve_units" "$Tests\ve_units\Units.vbp" $veUnitsExpected
    Test-Vbp "ve_units_x86" "$Tests\ve_units\Units.vbp" $veUnitsExpected -Arch "x86"

    # 账 #260 = C29-GE-i: With 块里的属性写，右值**整枚就是一枚 `对象.成员` 读取**时那一步被整段丢掉 ——
    # 发出来的是 `vb6_ComSetProp(w, L"CompareMode", vb6_ComPackValue(d1))`，即把另一枚对象塞进数值档，
    # 而 With 外同一句一直是对的 ⇒ 同一张「packer → 解封类型」的表抄了两遍、第三处出口没问它。
    # 夹具只用 Scripting.Dictionary（晚绑定、不碰类型库 ⇒ 与本机注册表和 Reference= 相对路径无关）。
    # 存在性 = CW-WITH / CW-LOCAL / CW-PARAM 三条（三种接收者各一枚；形参那一枚在 BASE 上直接 err=13）；
    # CW-DIRECT / CW-EXPR 在 BASE 上也是 False，但那是**同一个根的第二症状**：With 那一支把标记漏给下一条
    # 语句，于是 BASE 把 `e1 = Err.Number` 发成了「把 Err.Number 再写进上一条挂着的 d1.CompareMode」⇒
    # d1 变 13，后面两头自然跟着 13。只有 CW-LIT（With 内右值是字面量）两台都 True ⇒ 它是反面证人，
    # 拦「把值位一律改回字面量档」那种修法，不当存在性证据。
    $comWithExpected = @("CW-WITH-RAW err=0 cm=1", "CW-WITH=True",
        "CW-LOCAL-RAW err=0 cm=1", "CW-LOCAL=True",
        "CW-PARAM-RAW err=0 cm=1", "CW-PARAM=True",
        "CW-EXPR-RAW err=0 cm=1", "CW-EXPR=True",
        "CW-DIRECT-RAW err=0 cm=1", "CW-DIRECT=True",
        "CW-LIT-RAW err=0 cm=0", "CW-LIT=True", "CW-DONE")
    Test-Vbp "comwith" "$Tests\comwith\WithCopy.vbp" $comWithExpected
    Test-Vbp "comwith_x86" "$Tests\comwith\WithCopy.vbp" $comWithExpected -Arch "x86"
    # 发码那一半，两头都钉：正面三条（三种接收者各一条 + With 外那条证人形），
    # 反面三条正是 BASE 上原地发出去的那三句（BASE 的 emit 实测过：两条 ComPackValue(d1) + 一条 ComPackValue(source)）。
    Test-EmitcShape "cw_emitc_with_member_read_resolved" @("$Tests\comwith\WithCopy.vbp") @(
        'vb6_ComSetProp(_vb6_with_0, L"CompareMode", vb6_ComPackValue(vb6_VariantFromComResult(vb6_ComCall(d1, L"CompareMode", NULL, 0))));  /* With COM SetProp */',
        'vb6_ComSetProp(_vb6_with_4, L"CompareMode", vb6_ComPackValue(vb6_VariantFromComResult(vb6_ComCall(source, L"CompareMode", NULL, 0))));  /* With COM SetProp */',
        'vb6_ComSetProp(d4, L"CompareMode", vb6_ComPackValue(vb6_VariantFromComResult(vb6_ComCall(d1, L"CompareMode", NULL, 0))));  /* COM SetProp */')
    Test-EmitcAbsent "cw_emitc_with_object_over_value" @("$Tests\comwith\WithCopy.vbp") @(
        'vb6_ComSetProp(_vb6_with_0, L"CompareMode", vb6_ComPackValue(d1));  /* With COM SetProp */',
        'vb6_ComSetProp(_vb6_with_1, L"CompareMode", vb6_ComPackValue(d1));  /* With COM SetProp */',
        'vb6_ComSetProp(_vb6_with_4, L"CompareMode", vb6_ComPackValue(source));  /* With COM SetProp */')

    # 账 #258 = C29-GE-j: Set 的右值是**对象引用上下文** —— `Set o = <控件名>` 交出的是控件本身,
    # 默认属性只在**值上下文**里展开 (`s = Text1` 才是 .Text)。改前 With 那一支之外还有一处按值发:
    # 泛对象槽存进一枚 BSTR (`o = vb6_GetControlText(vb6_hwnd_Text1)  /* default prop: .Text */`)、
    # Variant 槽存进默认属性的数值档 (`vt=3`)，而这一问当时有**两份答案** —— 环境闸 suppressDefaultProp_
    # (With 块 / As Object 形参) 与 P16 事后在发好的文本里 find("vb6_hwnd_") 再截取 (只认 typed 控件变量目标)。
    # 收成一处: 五个 Set 右值发码点全转调 CCodeGen::emitSetObjectRhs，句柄拼法转调 ctrlObjectRefExpr，
    # P16 那截手术撤掉。闸只在右值**整枚是一枚标识符**时开 —— 子树 (`Set o = f(Text1)`) 照旧按值上下文。
    # SO4/SO5/SO6 是证人 (BASE 上也是 True): SO4 拦「一律不折」那种修法, SO5 钉 P16 撤掉后 typed 控件
    # 变量那一档逐字不变, SO6 钉「裸 HWND 当对象交出去」这个表示本来就被宿主模型认得 (晚绑定属性写落地)。
    $setObjExpected = @("SO1-RAW err=0 tn=TextBox own=beta read=beta", "SO1=True",
        "SO2-RAW got=gamma own=gamma", "SO2=True",
        "SO3-RAW err=0 vt=9 tn=CheckBox", "SO3=True",
        "SO4-RAW s=gamma", "SO4=True",
        "SO5-RAW err=0 cap=cmd", "SO5=True",
        "SO6-RAW err=0 got=delta own=delta", "SO6=True", "SO-DONE")
    Test-Vbp "setobj" "$Tests\setobj\SetObj.vbp" $setObjExpected
    Test-Vbp "setobj_x86" "$Tests\setobj\SetObj.vbp" $setObjExpected -Arch "x86"
    # 发码两头: 正面三条 (泛对象槽 / Variant 槽 / typed 控件变量那枚证人形 = P16 撤后的同一串),
    # 反面两条正是 BASE (`aeb883a9` 那台) 原地发出去的默认属性形。
    Test-EmitcShape "so_emitc_set_rhs_is_object" @("$Tests\setobj\SetObj.vbp") @(
        '(void*)(vb6_hwnd_Text1); vb6_ComAddRefDispatch(',
        'vb6_ReleaseObject((void**)&o); o = _vref',
        'v = vb6_VariantFromValue(vb6_hwnd_Check1);  /* Set */',
        '(void*)(vb6_hwnd_Command1); vb6_ComAddRefDispatch(',
        'vb6_ReleaseObject((void**)&cmdW); cmdW = _vref')
    Test-EmitcAbsent "so_emitc_default_prop_in_set" @("$Tests\setobj\SetObj.vbp") @(
        'o = vb6_GetControlText(vb6_hwnd_Text1)  /* default prop: .Text */;  /* Set */',
        'v = vb6_VariantFromValue(vb6_GetCheckValue(vb6_hwnd_Check1)  /* default prop: .Value */);  /* Set */')

    # PD-Parent 语义刀: `Parent` 的三层语义, 全部由真 VB6 6.00.9782 探针钉死
    # (oracle 工程 = .build/oracle/parent, 与 tests/pd_parentsem 同形):
    #   ① 普通控件/容器控件/UC Extender 的 Parent = **顶层窗体** —— 摆在 Frame/PictureBox
    #      里的控件也一样 (`Command1.Parent.Name` = "Form1"); "直接父容器"那一问叫 Container。
    #   ② UserControl 内部裸 `Parent` = 顶层窗体 (UC 摆在 Frame 里也是 Form, 不是 Frame)。
    #   ③ UC **内层控件**的 `Parent` = 该 UserControl 对象本身: `Is Me` = True,
    #      `.Name` = 设计器类名 ("UCProbe", 不是实例名 "ucP1")。
    # 修前: ③ 的那几个成员发成未声明符号 vb6_Parent_Name/Caption/BackColor (C2065 ×3);
    # 只修发码不修 RTL 时: ① 答 Frame1/Pic1、③ 答 Is Me=False / Name="" / TypeName=Object。
    $pdParentSemExpected = @(
        "PS-CMD2-PARENT-NAME=Form1", "PS-CMD2-PARENT-CAPTION=HostForm",
        "PS-CMD2-PARENT-TYPENAME=Form1", "PS-LABEL2-PARENT-NAME=Form1",
        "PS-CMD1-PARENT-NAME=Form1", "PS-CMD1-PARENT-TYPENAME=Form1",
        "PS-CMD1-CONTAINER-CAPTION=FrameOne", "PS-CMD3-PARENT-NAME=Form1",
        "PS-UCP1-PARENT-NAME=Form1", "PS-UCP1-NAME=ucP1",
        "PS-UCP2-PARENT-NAME=Form1", "PS-UCP2-CONTAINER-CAPTION=FrameTwo",
        "P1-PARENT-NAME=Form1", "P1-PARENT-CAPTION=HostForm", "P1-PARENT-TYPENAME=Form1",
        "P1-INNER-PARENT-IS-ME=True", "P1-INNER-PARENT-NAME=UCProbe",
        "P1-INNER-PARENT-TYPENAME=UCProbe", "P1-PARENT-BACKCOLOR-IS-INNER=True",
        "P2-PARENT-NAME=Form1", "P2-PARENT-CAPTION=HostForm", "P2-PARENT-TYPENAME=Form1",
        "P2-INNER-PARENT-IS-ME=True", "P2-INNER-PARENT-NAME=UCProbe",
        "P2-INNER-PARENT-TYPENAME=UCProbe", "P2-PARENT-BACKCOLOR-IS-INNER=True",
        "PS-DONE")
    Test-Vbp "pd_parentsem" "$Tests\pd_parentsem\PdParentSem.vbp" $pdParentSemExpected
    # 发码形状面: UC 内部各成员走宿主模型 (不再是模块限定符拼名), 内层控件 Parent 仍交对象。
    Test-EmitcShape "pd_parentsem_emitc" @("$Tests\pd_parentsem\PdParentSem.vbp") @(
        'vb6_ComGetStringProp((void*)vb6_UC_ParentObject(), L"Name")',
        'vb6_ComGetStringProp((void*)vb6_UC_ParentObject(), L"Caption")',
        'vb6_ComGetIntProp((void*)vb6_UC_ParentObject(), L"BackColor")',
        '= vb6_ComGetObjectProp(vb6_hwnd_Label1, L"Parent");',
        'vb6_ComGetStringProp(_rrv')
    Test-EmitcAbsent "pd_parentsem_emitc_absent" @("$Tests\pd_parentsem\PdParentSem.vbp") @(
        "vb6_Parent_Name", "vb6_Parent_Caption", "vb6_Parent_BackColor")

    # <vbeclipse> 回归夹子 (evtcase) 账 #190: 控件事件臂调用的函数名必须按 **Sub 自己的拼写** 发。
    # VB6 的标识符大小写不敏感、C 敏感: 以前臂里那个名字是拿控件的设计期拼写现拼的, 于是
    # "改了控件名没改过程名" (VB6 完全合法) 就变成引用一个没人定义的函数 —— 链接期 LNK2019。
    # 三枚控件: cmdRun/CmdRun_Click 与 chkOpt/ChkOpt_Click 只差大小写 (本账的两条臂),
    # cmdSame/cmdSame_Click 拼写一致 = **证人** (它排除"BM_CLICK 这条路自己没驱动起来"那种假红)。
    # 负控 = 修复前的编译器 (ea5155af) 真编译同一份夹具:
    #   CaseForm.obj : error LNK2019 无法解析的外部符号 _vb6_cmdRun_Click / _vb6_chkOpt_Click,
    #   fatal LNK1120: 2 个  —— 恰好两枚, 证人那枚没有第三条。
    $evtCaseExpected = @("EC01-RUN-CLICK", "EC02-CHK-CLICK chk=1", "EC03-SAME-CLICK",
        "EC-CNT run=1 chk=1 same=1", "EC-DONE")
    Test-Vbp "evtcase" "$Tests\evtcase\EvtCase.vbp" $evtCaseExpected
    Test-Vbp "evtcase_x86" "$Tests\evtcase\EvtCase.vbp" $evtCaseExpected -Arch "x86"

    # <vbeclipse> 回归夹子 (piccur) 账 #192: With 块里读写的那一枚必须是**它自己**的状态。
    # 真工程那一形 = Charts 2020/ucTreeMaps 的 PropPagFMR.pag:256-266（`With Picture1 : .CurrentX /
    # .CurrentY`）与 pag:618（`With lstFonts : Call .Clear`）—— 后端两张表从没登记过这三条，
    # 于是全部落到 cgen_expr_with.cpp 那条 "tempVar + "." + 成员名" 的兜底 = C2039。
    # 三头: PC01 写了读得回；PC02 **另一枚没被写坏**（RTL 按 HWND 存窗口属性，全局一份就露馅，
    # 同 #156 那条双向钉）；PC03 清空前那个数确实是 2（拦住"Clear 什么都不做、本来就 0"那种假绿）。
    # 负控 = 修复前那台编译器 (40bbef67) 真编同一份夹具：PicForm.c 150/151/160 三条
    #   error C2039 "CurrentX"/"CurrentY"/"Clear" 不是 "HWND__" 的成员，BUILD rc=1、一条读数都不出。
    $picCurExpected = @("PC01-CUR=True", "PC02-SEP=True aX=350 bX=0",
        "PC03-CLEAR=True before=2 after=0", "PC-DONE")
    Test-Vbp "piccur" "$Tests\piccur\PicCur.vbp" $picCurExpected
    Test-Vbp "piccur_x86" "$Tests\piccur\PicCur.vbp" $picCurExpected -Arch "x86"

    # 账 #197 (§B32): `VB6_ScaleMode` 这个窗口属性以前**读点齐全、写者为零** —— 缺省 1=缇，
    # 而 ScaleWidth / 控件几何 (#175 那一族换算) / 文字量纲 (#177) 全按这一档折算，
    # 所以它错起来不是"某一枚控件长歪"，是**量出来的数全是错的**。
    # 两头判据（同 #153/#154 那条口径：存请求值 + 一枚问窗口的证人）：
    #   SM01 设计期声明各自读回（修前三枚全答 1 = 缺省）；SM02/SM03 问窗口 —— 同尺寸的缇框
    #   量出来必须比像素框大一个单位比（比值只取 >3，不钉绝对数，DPI 变了也不假红）；
    #   SM04 运行期换档后两枚**逐数相等**（证明这数是活的，不是创建时烘死的）；
    #   SM05 另一枚没被写坏（RTL 按 HWND 存，全局一份就露馅，同 #192 双向钉）；
    #   SM06/SM07 Frame 里那枚 —— **第二条创建路**也发了这一句（账 #83/#151 那条"两条路都要打"）。
    # 负控 = 改前那台真编同一份夹具：SmForm.c 166/182 两条 error C2039 "ScaleMode" 不是 "HWND__"
    #   的成员 + C2198，rc=1、一条读数都不出（物证 .build/b197out/b64/c3-error.log）。
    $scaleModeExpected = @("SM01-MODE=3/3/1", "SM02-UNIT=True", "SM03-CHILD=True",
        "SM04-SWITCH=True", "SM05-OTHER=True", "SM06-NEST=True", "SM07-NESTCHILD=True",
        "SM-DONE")
    Test-Vbp "scalemode" "$Tests\scalemode\ScaleMode.vbp" $scaleModeExpected
    Test-Vbp "scalemode_x86" "$Tests\scalemode\ScaleMode.vbp" $scaleModeExpected -Arch "x86"

    # 账 #196 (绘图面那一半): RTL 早有一处「这枚控件的绘图 DC 从哪儿来」的口径 (Print/Cls 走它)，
    # 但**句柄交不回 VB 代码** —— `.hDC` 没出口，只能撞 cgen_expr_with.cpp 那条 "hwnd.成员" 兜底
    # = C2039（真工程物证 Charts 2020/ucTreeMaps 的 PropPagFMR.pag:258 `With Picture1 : TextOut .hDC`）。
    # 四头判据（缺一头就是假绿）：
    #   DS01 同一枚反复读 + With 那一形三个数彼此相等且非零（不缓存就每次换个句柄，没出口就全是 0）；
    #   DS02 两枚互不相等（出口写成全局一份当场红，同 #192/#156 那条双向钉）；
    #   DS03 GetDeviceCaps(hDC, LOGPIXELSX) > 0 —— 问的是 GDI，证明交回来是一张**活的 DC**，
    #        不是数字或野句柄（DS05 只钉前缀：dpi 是函数的数，不钉绝对值）；
    #   DS04 GetPixel 各自等于**自己那枚**的设计期底色（红/蓝）—— 这才证明这张 DC 指的是这一枚
    #        控件的表面，而不是屏幕或别人的窗口。底色取设计期值，不与"谁最后落色"抢次序。
    # 负控 = 改前那台真编同一份夹具: DcForm.c(167) error C2039 "hDC" 不是 "HWND__" 的成员，
    #   BUILD rc=1、一条读数都不出（物证 .build/b196neg/）。
    $dcSurfExpected = @("DS01-SAME=True", "DS02-SEP=True", "DS03-LIVE=True",
        "DS04-PIXEL=True", "DS05-RAW",
        "TH01-TWOFORMS=True", "TH02-UNITS=True", "TH03-FONT=True", "TH04-WIDTH=True",
        "TH05-RAW", "TH06-FONTRAW", "FR01-DEFAULT=True", "FR02-RAW",
        "SX10-FOURFORMS=True", "SX11-RAW", "DS-DONE")
    Test-Vbp "dcsurf" "$Tests\dcsurf\DcSurf.vbp" $dcSurfExpected
    Test-Vbp "dcsurf_x86" "$Tests\dcsurf\DcSurf.vbp" $dcSurfExpected -Arch "x86"

    # 账 #187: Charts 2020 的三枚 UC 子工程真编真链 (x64 + x86)，只要求"编得过、出得了 exe"，不跑。
    # 本轮实测字节数 (当前这台)：x64 696,320 / 576,000 / 576,000；x86 496,128 / 498,176，
    # ucChartBar x86 = .build/b191new/ucChartBar/Proyecto1.exe。
    # ucProgressCircular **刻意不列** —— 它今天还红着 (B29③④)，列进来就是把已知的红当门禁基线；
    # 等编过之后再加，那一加就是"这个工程从此不许退回编不过"。ucTreeMaps 原本也在这条黑名单里，
    # 账 #201 手写三枚 DI 桩之后它编得过、链得出 exe ⇒ 移到下面那组去了。
    # 取证夹具里能编过的那几枚 (口径: 能确定编得过就必须进 Test-VbpBuild)。
    # guisample 例外地要 Codejock 类型库才能编: 仓库里没有这批商用 OCX (tests/guisample/*.ocx 被
    # .gitignore 忽略), CI 上不存在 ⇒ 编不过不是代码的错。所以改成**条件化**: 资产可用就照常
    # 必须编 (失败即 FAIL), 缺失则 SKIP 并写明缺哪个 LibID/文件/期望版本 —— 既不当 PASS, 也不染红。
    # 紧随其后的 Assert-CodejockSkipInvariant 是反向守卫: 资产可用却 SKIP、或探测异常都判红。
    # 真跑 (编 + 起窗 + 窗口存活 + 检查点 + 退出码) 走本机验收入口 -Category guisample, 不入 CI 判据。
    Test-VbpBuild "guisample"          "$Tests\guisample\GUISample.vbp" -RequiresCodejock
    Assert-CodejockSkipInvariant
    Test-VbpBuild "guisample_err438"   "$Tests\guisample\err438\E438App.vbp"
    Test-VbpBuild "guisample_mdimax"   "$Tests\guisample\mdimax\MaxApp.vbp"
    Test-VbpBuild "ctlident_idapp"     "$Tests\ctlident\IdApp.vbp"
    # P2 夹具: 「Variant 类型但非整只槽」(Array/Split/Filter, VarType=8204) 那几格。
    # 只编不跑 —— 运行期会走到 VB6 的 Type Mismatch 分支, 那不是本夹具要钉的东西。
    Test-VbpBuild "p2_array_variant"   "$Tests\p2_array_variant\p2_array_variant.vbp"
    # P4 取证回归 (2026-11-04): Variant() 数组里装 C3 伪对象 (内建 Collection), 整只装进 Variant 再
    # For Each —— 改前循环尾清栈上 VARIANT 走 OLEAUT32 VariantClear, 把伪对象身份标记当 vtable
    # 解引用 ⇒ exit=0xC0000005; 改后 exit=0 且输出齐全。必须**真跑** (编译过不代表不崩)。
    Test-Vbp "p4_coll_array_foreach"   "$Tests\p4_coll_array_foreach\p4_coll_array_foreach.vbp" @("P4 count=2", "P4 types=Date;Collection;", "DONE") -ExpectExitCode 0

    Test-VbpBuild "charts_ucChartBar"  "$Tests\Charts 2020\ucChartBar\Proyecto1.vbp"
    Test-VbpBuild "charts_ucChartBar_x86" "$Tests\Charts 2020\ucChartBar\Proyecto1.vbp" -Arch "x86"
    Test-VbpBuild "charts_ucChartArea"  "$Tests\Charts 2020\ucChartArea\Proyecto1.vbp"
    Test-VbpBuild "charts_ucChartArea_x86" "$Tests\Charts 2020\ucChartArea\Proyecto1.vbp" -Arch "x86"
    Test-VbpBuild "charts_ucPieChart"  "$Tests\Charts 2020\ucPieChart\Proyecto1.vbp"
    Test-VbpBuild "charts_ucPieChart_x86" "$Tests\Charts 2020\ucPieChart\Proyecto1.vbp" -Arch "x86"
    # 账 #201: ucTreeMaps 是 #187 立这条门禁时**刻意不列**的那两枚之一（当时卡在 B29③④ 与
    # #192/#196 的编译错上）。现在两刀的编译面全清、只剩三枚 DI 桩没登记 ⇒ 手写单桩之后
    # 第一次真编真链出 exe（本轮实测 x64 659,968 / x86 562,688 字节，.build/b201out/）。
    # 这一加就是那句口径："这个工程从此不许退回编不过"。
    Test-VbpBuild "charts_ucTreeMaps"  "$Tests\Charts 2020\ucTreeMaps\Proyecto1.vbp"
    Test-VbpBuild "charts_ucTreeMaps_x86" "$Tests\Charts 2020\ucTreeMaps\Proyecto1.vbp" -Arch "x86"

    # ucTreeView 示例工程 (2026-11-06): 本任务的 1:1 还原对象，口径是 **x86 锚点**
    # (PE machine=0x014C)，故只登记 x86 一档。像素判据 = tests\guisample\uctreeview_px.ps1
    # (真桌面 CopyFromScreen; 树区白底占比/文本行/选中高亮/图标彩色像素)。旧行为(hdc=0)
    # 实测 white=0 bg240=100% darkRows=0 hl=0 vivid=0 ⇒ 必红; 现在 PASS。
    # ejemplo.xml: Command1_Click 用 App.Path & "\ejemplo.xml" 读它 (缺这个文件时
    # MSXML Load 返回 False, 按钮"点了没反应"是夹具缺资产); 必须跟着产物走。
    # ucTreeView (2026-11-06): 底部五按钮那一族同样按 App.Path 找 XML ——
    # Form3 读 JerarquiaEmpresa.xml、Form5 读 menu.xml；缺资产时 ctl 的 LoadFromXML
    # 会弹 "XML Load Error" (#32770) 并卡在 Form_Load（窗体停在隐藏态 ⇒ 看着像"没反应"）。
    # 账 #118 续 (2026-11-07): 设计面子控件的**设计期状态属性**必须落地。
    # 旧产物 (只发几何) 必红: ucTreeViewPlus.ctl 的 Text1 / ucScrollbar1 / ucScrollbar2
    # 三条都写着 `Visible = 0`，一条都不发 ⇒ `.ctl` 里 `If ucScrollbar1.Visible`
    # 初值变 True ⇒ m_ClientWidth 少减一条滚动条宽，树区宽度/换行/行数全偏。
    Test-EmitcShape "uctreeview_designkids_state" @("$Tests\ucTreeView\Proyecto1.vbp") @(
        'vb6_hwnd_ucScrollbar2 = vb6_UC_CreateDesignUserControl("Proyecto1.ucScrollbar", "ucScrollbar2", 240, 3360, 4095, 135);',
        'vb6_SetControlVisible((void*)vb6_hwnd_ucScrollbar2, 0);',
        'vb6_SetControlVisible((void*)vb6_hwnd_ucScrollbar1, 0);',
        'vb6_SetControlVisible((void*)vb6_hwnd_Text1, 0);',
        'vb6_SetControlText((void*)vb6_hwnd_Text1, vb6_BSTR_FromStr(L"Text1"));  /* design Text */',
        'vb6_ComSetProp(vb6_hwnd_ucScrollbar2, L"Orientation", vb6_ComPackInt(1));  /* design Orientation */'
    )

    # 账 #416 续 (2026-11-07): CBool(晚绑定属性读) 必须问布尔主人, 不许过数值桥。
    # 根因: CBool 的 C 形参是 double ⇒ Object.Prop 的 Variant 在实参适配站被包成
    # vb6_VariantToDouble(...) ⇒ "True" 经 vb6_Val 答 0 ⇒ CBool 恒 False。
    # 实物: ucTreeViewPlus.ctl 的 FontBold/Expanded/Checked/Disabled 等 10 处;
    # 旧产物 10 行全是 vb6_CBool(vb6_VariantToDouble(vb6_VariantFromComResult(...)))
    # ⇒ FontBold 恒 0 ⇒ Form3/Form5 字重 400 (真 VB6 700)。旧产物必红。
    Test-EmitcShape "cbool_latebound_variant" @("$Tests\ucTreeView\Proyecto1.vbp") @(
        'newNode->FontBold  /* class var .FontBold field */ = vb6_CBoolV('
    )
    Test-EmitcAbsent "cbool_latebound_variant_numeric_bridge" @("$Tests\ucTreeView\Proyecto1.vbp") @(
        'vb6_CBool(vb6_VariantToDouble(vb6_VariantFromComResult('
    )

    # 账 #417 (2026-11-07): `Byte() = obj.responseBody` 必须走整只 VARIANT 再解封。
    # 旧产物: 空 pack hint => vb6_ComGetStringProp(obj, L"responseBody") => 把
    # VT_ARRAY|VT_UI1 当 BSTR 解 (实测 UBound=6619168, 元素读全错) => 树图标全灭
    # ("THE IMAGE ... DON'T EXIST")。旧产物必红。
    Test-EmitcShape "uctreeview_urlpic_responsebody" @("$Tests\ucTreeView\Proyecto1.vbp") @(
        'DataArr = vb6_ArrayAssign1D(DataArr, vb6_VariantToByteArray(vb6_VariantFromComResult(vb6_ComCall(oXMLHTTP, L"responseBody", NULL, 0))));'
    )

    # 账 #418 (2026-11-07): Declare 的 ByVal String 实参必须编组成 ANSI (Variant 来源也算)。
    # 旧产物把 `PathIsURL(SrcImg)` 的 Variant 解包成 BSTR (`_own_N`) 直接递给 PathIsURLA
    # (LPCSTR) => 它看到 UTF-16 'h',0,'t',0… => 只认出首字符 => 恒 0 => URL 分支永不进
    # => 远程头像全丢 (实测 Form3 photo=0)。改后发 `_ansi_N`。旧产物两条都红。
    Test-EmitcShape "declare_ansi_variant_arg" @("$Tests\ucTreeView\Proyecto1.vbp") @(
        'vb6_lwa_PathIsURLA(_ansi_'
    )
    Test-EmitcAbsent "declare_ansi_variant_arg_bstr" @("$Tests\ucTreeView\Proyecto1.vbp") @(
        'vb6_lwa_PathIsURLA(_own_'
    )

    # 账 (2026-11-07, ucTreeView 重复点击刀): 「再次 Show 已销毁窗体」闭环的两条形状断言。
    # 实测 (px 夹具 + 自建探针, 同一进程连续点五按钮 3 轮): 修前第 2/3 轮 5 窗全 OPEN-FAIL,
    # 且被点窗体在两轮之间进程 0xC0000005 (Form5) / 0xC0000374 (Form2)。
    # ① WM_DESTROY 必须把默认实例三槽复位 (否则 load 见 hwnd 非空直接早退, Show 打在死句柄上);
    Test-EmitcShape "uctreeview_form_reload_reset" @("$Tests\ucTreeView\Proyecto1.vbp") @(
        'vb6_hwnd_Form5 = NULL;',
        'vb6_formLoaded_Form5 = 0;',
        'vb6_formLoading_Form5 = 0;'
    )
    # ② UC 宿主销毁只能交回**自己那一枚**引用 (实例是引用计数的; 直接 Destroy 会把还被
    #    ClsTreeExplorer.cTVP 握着的实例连内存一起放掉 ⇒ 下次 Form_Load 释放旧对象时 AV)。
    Test-EmitcShape "uctreeview_uc_host_terminate_release" @("$Tests\ucTreeView\Proyecto1.vbp") @(
        'vb6_cls_ucTreeViewPlus_Release(me);'
    )
    Test-EmitcAbsent "uctreeview_uc_host_terminate_no_force_destroy" @("$Tests\ucTreeView\Proyecto1.vbp") @(
        'vb6_cls_ucTreeViewPlus_Destroy((vb6_cls_ucTreeViewPlus*)me);'
    )

    # 账 §40 (2026-11-07): .ctl 里**裸写**的宿主伪对象方法 `Cls` 等价于 `UserControl.Cls`。
    # 旧语义层只放行 HPF_BARE ⇒ 这一行在 Option Explicit 下配 VB3001「未声明的标识符: 'Cls'」
    # (发码侧补括号那一支其实一直是对的, 只是被假诊断盖住)。
    Test-EmitcShape "uctreeview_usercontrol_cls_bare" @("$Tests\ucTreeView\Proyecto1.vbp") @(
        'vb6_UserControl_Cls();'
    )
    # 旧产物在这一条上必红: 语义层认不得裸 `Cls`, 每条都配「未声明的标识符: 'Cls'」。
    Test-EmitcAbsent "uctreeview_usercontrol_cls_no_vb3001" @("$Tests\ucTreeView\Proyecto1.vbp") @(
        "未声明的标识符: 'Cls'"
    )

    Test-VbpBuild "ucTreeView" "$Tests\ucTreeView\Proyecto1.vbp" -Arch "x86" `
        -AssetDir "img" -AssetFile @("ejemplo.xml","JerarquiaEmpresa.xml","menu.xml") `
        -PixelAssert @("guisample\uctreeview_px.ps1")

    # ucSlider_2022 (2026-11-08): C3 x86 首版已能启动；像素判据 = tests\guisample\ucslider_px.ps1
    # (只抓客户区 1020x539, 采集侧排除 y>=576 桌面壁纸)。三条读数双向验证:
    #   真 VB6 参考 exe:  A1.bg=0.881  A2.knobPngBlue=1135  B.slider4PureBlack=0   => PASS
    #   旧 C3 产物(HEAD): A1.bg=0.349  A2.knobPngBlue=0     B.slider4PureBlack=4641 => FAIL
    # 对应三处差异: Picture1 内 UC 背景被刷成窗体底色 / 旋钮没画 .frx PNG / ucSlider1(4) 多一条黑条。
    Test-VbpBuild "ucSlider_2022" "$Tests\ucSlider_2022\Proyecto1.vbp" -Arch "x86" `
        -PixelAssert @("guisample\ucslider_px.ps1")

    # GifcontrolSource (2026-11-15 入册): 老 GIF 用户控件示例（ucGIF.ctl 74KB + 7 张 gif + 属性页）。
    # 它是全树十几处 "账 (prjNewAniGif …)" 的**真实来源**：`With ucGIF1 : .Move` 的 UC 成员发码、
    # `ListIndex = 6` 赋值的 Click 语义、GetMapMode/SetMapMode 的 DI 桩、定长串 → BSTR 的换算、
    # `ucGIF1.gifMinFrameDelay = Val(...)` 的属性写，都是在这个工程上被真实踩出来的。
    # 以前它一直在 tests\ 里却**不在任何清单**里 ⇒ 编不编得过门禁不知道（与 dbgdlg 那条同源）。
    #
    # 外部 OCX 依赖交底（本轮实测，非推断）：.vbp 里两行引用 COMDLG32.OCX 与 DAO350.DLL，
    # 但**代码零引用**（全工程搜不到 CommonDialog / DAO / Recordset）；CommonDialog 有原生复刻，
    # DAO350 只是类型库路径缺失 → 只出 VB4001 警告、rc 照 0。emit-c 实测：
    #   vb6_OcxHost_Create = 0、CoCreateInstance = 0（只有一条 Fix 143d 的 vb6_OcxHost_PaintAll，
    #   那是每个窗体的通用重绘入口，不是 OCX 宿主）⇒ **不靠注册表、不靠 CoCreateInstance**。
    #
    # 只编不跑：GUI 工程、无 Timer、无自退出（Form_Load 只在缺 gif 时 Unload Me），
    # 拿它跑得靠人点；而它的像素面已被 ucSlider/ucTreeView 那几条覆盖。所以两档：
    #   ① 整工程 x64 + x86 编得过（不许退回编不过）；
    #   ② 形状钉子 —— UC 方法/属性表真来自 .ctl 编译，且**不许**冒出 OCX 宿主。
    Test-VbpBuild "gifcontrol"     "$Tests\GifcontrolSource\prjNewAniGif.vbp"
    Test-VbpBuild "gifcontrol_x86" "$Tests\GifcontrolSource\prjNewAniGif.vbp" -Arch "x86"
    Test-EmitcShape "gifcontrol_uc_native" @("$Tests\GifcontrolSource\prjNewAniGif.vbp") @(
        'void vb6_ucGIF_UnloadGIF(vb6_cls_ucGIF* me);',
        '{ L"gifMinFrameDelay", vb6_ucGIF_ucPropGet_gifMinFrameDelay, NULL, NULL },',
        'vb6_ucGIF_LoadGIF((void*)me, gifFileName);'
    )
    # 反证：这个工程里一行 OCX 宿主都不允许出现（出现了就说明某个控件掉了回落路）。
    Test-EmitcAbsent "gifcontrol_no_ocx_host" @("$Tests\GifcontrolSource\prjNewAniGif.vbp") @(
        'vb6_OcxHost_Create(',
        'CoCreateInstance('
    )

    # <vbeclipse> 回归夹子 (dbgdlg) 2026-10-06: 「Alias 名与 VB 名相同」这条路上**真调用**过
    # DI 包装的那一份夹具 —— 只要求"编得过、链得出 exe"，不跑 (它是 GUI 工程，跑起来要人点)。
    # 缺口是什么：cDlg.cls:196 `Declare Function PageSetupDlg Lib "COMDLG32" Alias "PageSetupDlgA"...`,
    #   VB 名 = Alias，于是生成侧根本不发 `#define`、也不进 declareAliasMap_，包装体名照旧
    #   `vb6_lw_PageSetupDlgA`，体内引用的却是 `vb6_di_PageSetupDlgA` —— 而桩表里没这枚 ⇒ LNK2019。
    # 为什么以前抓不住：**判据不是"声明"，是"调用"**。包装是 `static __inline`，未被引用时 MSVC
    #   根本不发符号，桩缺也不报；全树只有 cDlg.cls:2233 `mApiReturn = PageSetupDlg(iPsd)` 真调了它。
    #   而 dbgdlg 此前**不在门禁任何清单里** ⇒ 编不过的东西在门禁里连"红"都算不上 (与 #188 那句同源)。
    # 两头钉住：x64 与 x86 各一 (x86 的 WINAPI 折叠与 .lib 选择是另一条路，缺一边就是假绿)。
    Test-VbpBuild "dbgdlg"     "$Tests\dbgdlg\dbgdlg.vbp"
    Test-VbpBuild "dbgdlg_x86" "$Tests\dbgdlg\dbgdlg.vbp" -Arch "x86"

    # 2026-10-06 (同一笔: 由新的 [STATIC] vbp_fixture_census 逼出来的): 这四份夹具**早就存在、
    # 天天在树里**, 却一直不在任何清单里 —— 于是它们编不编得过, 门禁既不知道也不关心。
    # 处置口径: 四条都能**确定地编得过**(本轮逐一实测 x64+x86: rc=0 且出了 exe), 那就登记进来,
    # 从此"不许退回编不过"; 只看编译面, **不跑** (它们要跑得先在本机注册 COM/OLE 服务, 门禁
    # 环境不保证, 拿运行当基线就是把环境问题算成产品红)。
    #   · c29data          数据控件 (DataApp + data\)   · olecon          OLE 容器
    #   · test_validate    Validate 事件                · test_com_events_winhttp  COM 事件 (winhttp 类型库)
    # 未登记的其余 .vbp 不在这里, 而是挂账在 scripts/vbp_fixtures_unregistered.txt 并写明理由
    # (ucProgressCircular=刻意不列; vbman_host / vbp_project=别处已覆盖)。
    Test-VbpBuild "c29data"        "$Tests\c29data\DataApp.vbp"
    Test-VbpBuild "c29data_x86"    "$Tests\c29data\DataApp.vbp" -Arch "x86"
    Test-VbpBuild "olecon"         "$Tests\olecon\OleCon.vbp"
    Test-VbpBuild "olecon_x86"     "$Tests\olecon\OleCon.vbp" -Arch "x86"
    Test-VbpBuild "test_validate"  "$Tests\test_validate\ValidateTest.vbp"
    Test-VbpBuild "test_validate_x86" "$Tests\test_validate\ValidateTest.vbp" -Arch "x86"
    Test-VbpBuild "com_events_winhttp"     "$Tests\test_com_events_winhttp\test_com_events_winhttp.vbp"
    Test-VbpBuild "com_events_winhttp_x86" "$Tests\test_com_events_winhttp\test_com_events_winhttp.vbp" -Arch "x86"
    # diff_smoke: 差分对照首例 (docs/tests/plan.md P0)。它当年的验收是"VB6Mini /make 与 C3 --arch x86
    # 各出一份 result.txt 逐行一致", 那套差分 runner (P0 的 P2 后续) 还没落地; 但它本身编得过
    # (本轮实测 x64+x86 均 rc=0 且出 exe), 按同一口径登记为"编译面"用例, 保住"不许退回编不过"。
    Test-VbpBuild "diff_smoke"     "$Tests\diff_smoke.vbp"
    Test-VbpBuild "diff_smoke_x86" "$Tests\diff_smoke.vbp" -Arch "x86"

    # <vbeclipse> 回归夹子 (optdef) 账 #194: VB 的整数类型后缀是**词法**，不许抄进生成 C。
    # 语义层那份 Optional 默认值求值以前直接 return rawText，于是 `Optional ... As Long = 0&` 发成
    # `(*FontIndex) = 0&;` = C2059 (真工程证据: Charts 2020/ucTreeMaps 的 PropPagFMR.pag:740/886)。
    # 两头钉: OD-VAL 证明四个默认值各按声明落地 (十六进制那枚同时证明"按数值重打"没把值改错)，
    # OD-EXPL 证明显式实参照样赢 —— 只钉前头那条的话，"恒取默认值"也是绿的。
    # 负控 = 修复前的那台编译器 (ea3eeeec) 真编同一份夹具: OptForm.c 116/118/119 三条
    #   error C2059 语法错误 ";" + C2065 "H10"，BUILD rc=1、一条读数都不出。
    $optDefExpected = @("OD-RAW l=12 i=3 h=16 z=0", "OD-VAL=True",
        "OD-SET l=1 i=5 h=32 z=9", "OD-EXPL=True", "OD-DONE")
    Test-Vbp "optdef" "$Tests\optdef\OptDef.vbp" $optDefExpected
    Test-Vbp "optdef_x86" "$Tests\optdef\OptDef.vbp" $optDefExpected -Arch "x86"

    # <vbeclipse> 回归夹子 (erase_sub) 账 #186: `Erase m_items(1).bvData` —— 销毁 **UDT 数组那一格里**
    # 的动态数组。修前 parser 一律 VB2001 "Erase 不支持带下标的形式"，把真工程挡在最前面
    # (Charts 2020/ucTreeMaps 的 PropPagFMR.pag:720 `Erase m_tvFiles(lIndex).bvData` 就卡在这)。
    # 两头钉 (缺一头就是假绿):
    #   ①EA01-KEEP 别的格不受影响 (s0=30 / s2=50) —— 拦"静默退化成销毁整个数组";
    #   ②EA02-RECYCLE 那一格还能重新分配并用 (s1=20 len=1) —— 拦"没置 NULL"：ReDim 自己会先销毁旧数组,
    #     没置 NULL 就是双释放 (现场直接崩)；反过来"没真销毁"这里会读到残留的 40。
    # 负控 = 修复前的编译器 (a159b85d) 编同一份夹具: VB2001 + VB2003, BUILD rc=1, 一条读数都不出现。
    $eraseSubExpected = @("EA01-KEEP s0=30 s2=50", "EA02-RECYCLE s1=20 len=1",
        "EA-CNT keep_ok=True recycle_ok=True", "EA-DONE")
    Test-Vbp "erase_sub" "$Tests\erase_sub\EraseSub.vbp" $eraseSubExpected
    Test-Vbp "erase_sub_x86" "$Tests\erase_sub\EraseSub.vbp" $eraseSubExpected -Arch "x86"

    # <vbeclipse> 账 #212 的两面判据 (夹子 tests/pberr, 一枚 .cls + 一个 Sub Main): 运行时错误 9 从
    # **实例方法体内**抛出时 —— ① 方法自己写的 On Error GoTo 有没有接住它 (而不是越过它落到调用方,
    # 或干脆落不回); ② 抛过之后那枚对象的成员还读不读得出数 (跳走时实例栈必须已经解链, 否则现场就是
    # 「错误被吃掉了」那一族: 错误还在、对象已坏)。来源是 #209/#214: 越界元素访问改成抛 9 之后,
    # VbEclipse 那批调用点全在 UC 的实例方法里 (`With m_Serie(Index)` 取的就是 &(me->m_arr(k)) 当对象),
    # 而此前只量过「没处理器 ⇒ Unhandled error 9 + 进程按 9 退出」这一面。
    # PE-1d/PE-2d/PE-null = 处理器在同一枚方法里 (一维越界 / 二维越界 / 从没 ReDim 的成员动态数组);
    # PE-caller = 方法内**没有**处理器, 9 必须继续往上交回调用方的处理器; PE-state = 三次抛出之后
    # 那枚对象的成员照旧读得出 20-40。真 VB6 五个数全同 (9/9/9/9/20-40) —— 实测两台逐行相同,
    # 所以这一格没有产品改动, 是把「不回归」钉住的一枚夹子 (见 §B46 末段与 §B47)。
    $pbErrExpected = @("PE-1d=9", "PE-2d=9", "PE-null=9", "PE-caller=9", "PE-state=20-40", "PE-DONE")
    Test-Vbp "pberr" "$Tests\pberr\PbErr.vbp" $pbErrExpected
    Test-Vbp "pberr_x86" "$Tests\pberr\PbErr.vbp" $pbErrExpected -Arch "x86"

    # 账 #186 的**边界**负例: `Erase m_list(1)` 这形 VB6 只在元素是 Variant(装着数组) 时合法,
    # 本仓没那条通路 —— 静默降级成"销毁整个数组"会改变语义, 所以必须继续报诊断。
    # 针面取消息里的英文片段 (GBK 控制台下中文会被折行/转码, 与既有 Test-CompileFail 同一口径)。
    Test-CompileFail "erase_neg_indexed" @("$Tests\erase_neg\EraseNeg.bas") `
        "indexed Erase target not supported here"

    # 发码形状针 (账 #186): 元素成员数组的销毁必须走 VB6_SA_AT(...) 那一形, 不能退回整数组,
    # 也不能漏掉置 NULL 那半 (双释放探测器)。
    Test-CodegenNote "erase_member_shape" @("$Tests\erase_sub\EraseSub.vbp") @(
        "vb6_SafeArrayDestroy1D(VB6_SA_AT(vb6_type_TElem, m_items, 1).bvData); VB6_SA_AT(vb6_type_TElem, m_items, 1).bvData = NULL;") @(
        "vb6_SafeArrayDestroy1D(m_items);")

    # test_vbman 用于验证外部 COM 组件 VBMANLIB (x86 DLL, 供 32 位程序调用)
    # ai/022 B07b: INH2..INH11 cover the merged member face + prefix-copied fields +
    # forwarding stubs (private Long/UDT/BSTR fields, Optional params, Property Get/Let,
    # 3-level chain, child-wins shadowing, base/derived instance isolation).
    # ai/022 B09b: run the same project on BOTH architectures. An inherited field is embedded by
    # value, so the derived struct's prefix must be byte-exact against the base struct; a wrong
    # field type is invisible on x64 when sizeof(void*) happens to equal that type's size, and only
    # the x86 build/run catches it (022 D39: INH35/INH36/INH39 failed on x86 for exactly that).
    $inhExpected = @(
        "INH0:derived", "INH1:OK", "INH2:OK", "INH3:OK", "INH4:OK", "INH5:OK",
        "INH6:OK", "INH7:OK", "INH8:OK", "INH9:OK", "INH10:OK", "INH11:OK",
        "INH12:OK", "INH13:OK", "INH14:OK", "INH15:OK", "INH16:OK",
        "INH17:OK", "INH18:OK", "INH19:OK", "INH20:OK", "INH21:OK",
        "INH22:OK", "INH23:OK", "INH24:OK", "INH25:OK", "INH26:OK",
        # ai/022 B09: INH44/INH45 = MyBase de-virtualized (the same members answer "derived"
        # through Me./obj.), INH49/INH50 = construction chain root->leaf + MyBase.Class_Initialize,
        # INH51 = Overrides returning a project class (com_entry.c forward-decl ordering).
        "INH44:OK", "INH45:OK", "INH46:OK", "INH47:OK", "INH48:OK", "INH49:OK", "INH50:OK",
        "INH51:OK", "INH52:OK",
        # ai/022 B09c: INH53/INH54 = `Set MyBase.<Property Set>` target side, INH55 = property
        # write through a UDT object field, INH56/INH57 = immediate-base Class_Initialize,
        # INH58 = root's Private UDT field used two levels down (the x86 stride case).
        "INH53:OK", "INH54:OK", "INH55:OK", "INH56:OK", "INH57:OK", "INH58:OK", "INH59:OK")
    Test-Vbp "cls_inh_pair" "$Tests\cls_inh\Inh.vbp" $inhExpected
    Test-Vbp "cls_inh_x86" "$Tests\cls_inh\Inh.vbp" $inhExpected -Arch "x86"
    # --- ai/022 B13a: the ActiveX DLL pipeline enters the gate for the first time ---
    # Both projects under tests\test_activex_dll have existed since P6 but were never
    # registered, so nothing in the regression had ever LINKED a .dll -- every claim on
    # the COM server side was unmeasured. These three cases make that surface observable
    # (product + exports + the generated coclass table) without changing compiler code.
    # 账 #305 第330刀 (账 #605) 第三档的钉子: .vbp 无 Title= 且无 ExeName32 时, 播的是**可执行名**
    # (= 产物文件名 = .vbp 文件名 stem), 不是工程 Name="TestAXDLL"。取证四条:
    #   ① 本夹具 dll_entry.c 实测 `vb6_SetAppTitle(L"test_activex_dll");` (--keep-for-debug 指到的
    #      会话目录, 不是 --emit-c 的 stdout —— 那一份压根不含 dll_entry.c);
    #   ② GUISample (Name="Project1" / ExeName32="GUISample.exe" / 无 Title=) 的参考运行把
    #      App.Title 记成 "GUISample": 空白 Title 跟的是**可执行名**, 不是工程名 (第359刀的依据);
    #   ③ 真语料 画地图.vbp (Name="工程1" / 无 ExeName32 / 无 Title=) 的 VB6 产物叫 画地图.exe:
    #      没有 ExeName32 时, 可执行名的默认值就是 .vbp 文件名 ⇒ 第三档 = 文件 stem, 与产物同名。
    #   ④ **DLL 侧 VB6 实测** (2026-11-03, VB6Mini /make, 探针留在 .temp\vb6dllprobe 不入语料):
    #      Vb6Fallback.vbp (Name="Vb6FallbackName", 无 Title=, 无 ExeName32) /make 产出
    #      **Vb6Fallback.dll** (vbp 文件名 stem), 在 DLL 内读 App.Title = "Vb6Fallback"、
    #      App.EXEName = "Vb6Fallback" —— 不是工程名 Vb6FallbackName ⇒ DLL 不是特例,
    #      与第二档同口径。故「DLL 无 ExeName32 回退到工程 Name」被实测否掉。
    # 因此 appTitleSeed() 不改 (「回退到工程 Name」这一猜测被 ②③④ 否掉, 见 ai/probes/app_title_dll)。
    Test-VbpDll "ax_dll_calc" "$Tests\test_activex_dll\test_activex_dll.vbp" @(
        "const vb6_CoClassDesc g_vb6_coclasses[]",
        '"TestAXDLL.Calc"',
        '"{D84F362F-8EF1-D16D-8814-C16ADB700BAB}"',
        'L"SetValue", 1, 1',
        'vb6_SetAppTitle(L"test_activex_dll");',
        "DllGetClassObject", "DllRegisterServer")
    Test-VbpDll "ax_dll_event" "$Tests\test_activex_dll\test_event_dll.vbp" @(
        '"EventCalc"', '"{E1F2A3B4-C5D6-7890-ABCD-123456789ABC}"',
        "vb6_disp_EventCalc_Increment_invoke", "DllCanUnloadNow", "DllUnregisterServer")
    Test-VbpDll "ax_dll_calc_x86" "$Tests\test_activex_dll\test_activex_dll.vbp" @(
        "const vb6_CoClassDesc g_vb6_coclasses[]", '"TestAXDLL.Calc"',
        '"{D84F362F-8EF1-D16D-8814-C16ADB700BAB}"',
        "DllGetClassObject", "DllRegisterServer") -Arch "x86"
    # 账 #305 第330刀 (账 #605): 一枚自己会读 App.* 的 ActiveX DLL —— 形状 (dll_entry.c 里播种那
    # 一行) 与行为 (进程内一点拿到的答案) 在同一趟编译里各读一次。改前三条一起答**宿主**：
    #   BASE  READ_ANS=605-title=[disp_probe]     exe=[disp_probe]  tailOk=False
    #   本刀  READ_ANS=605-title=[B605 Dll Title] exe=[B605k]       tailOk=True
    # 后两条 absent 各挡一种退路：宿主的名字顶回来 = 又回到 GetModuleFileNameW(NULL)；
    # title=[B605k] = 播种没落但读取改了模块名 —— 两脸只修了一半也算不过。
    Test-DllAppSelf "b605_dll_app_self" "$Tests\b605_dllapp\B605k.vbp" "B605k" `
        "{11112222-3333-4444-5555-66667777B605}" "ReadApp" `
        'vb6_SetAppTitle(L"B605 Dll Title");' @(
        "READ_ANS=605-title=[B605 Dll Title]",
        "exe=[B605k]",
        "tailOk=True") @(
        "exe=[disp_probe",
        "title=[B605k]")
    # B13b: the two identity channels are merged for the DLL product. This case used to
    # PIN THE FORK (needle 0x0AD9CBC7 / absent CoDll.PG); flipping it is the batch's
    # acceptance evidence, so the needles are now exactly the other way round:
    #   - the group ProgID CoDll.PG is in the product (a second row, same CLSID) because the
    #     block writes [ComCreatable(True)] -- the first product-level consequence that bit has
    #   - IID_vb6iface_IProbe == the stage-2.7 value (0xF5CEF988), so the dllentry minter no
    #     longer answers for an interface the resolver already resolved
    #   - 0AD9CBC7 (what generateIid derived here before B13b) must be gone
    # The legacy <Proj>.<Class> row stays: existing DLL clients keep working.
    # B13e: IID_vb6def_CImpl is back to the *default dispinterface* GUID (0x7CA8CD81, written
    # back by the TypeLib builder) instead of the interface's own -- the server's member
    # surface (desc->methods) is that one, so table and typelib now advertise what they answer.
    Test-VbpDll "cc_dll_identity_single_source" "$Tests\cc_dll\CoDll.vbp" @(
        '"CoDll.CImpl"',
        '"CoDll.PG"',
        "const int g_vb6_coclassCount = 2;",
        "{11112222-3333-4444-5555-666677778888}",
        "0xF5CEF988",
        "0x7CA8CD81",
        # ai/022 B17: CImpl 多了个公有成员 Twice（外部晚绑定要有东西可点），methodCount 0→1。
        # 这条针同时钉住"表里的成员面与库里 `_CImpl` 那一档同源"（B13e 的广告==应答）。
        # 账 #305 §B144 (第三十八刀): 本格为了让 Decimal 跨过 COM 边界又加了三枚公有成员
        # （Amt / Quarter / EchoVal），表里的成员面随之 1→4 —— 动的是**这条针**，不是产物走样。
        "4, /* methodCount */") @(
        "0AD9CBC7") @(
        "CoClass 'PG' identity: CLSID={11112222-3333-4444-5555-666677778888} (vbp)",
        "IID={F5CEF988-3217-6173-94B7-BB99C4B8CB81} (minted)",
        "ProgID=CoDll.PG (minted)",
        "impl='CImpl' comCreatable=True")

    # ai/022 B13c/B13e: two invariants read out of the *products* (dll_entry.c / CImpl.h /
    # CoDll.tlb): (甲) one interface == one GUID across table / vtable QI / typelib (B13c);
    # (乙) the typelib's coclass DEFAULT ref == the IID the server actually answers with, i.e.
    # the class's own default dispinterface (B13e, after B13c's redirect was reverted).
    # B15: 甲's third channel now reads the interface's own row (TKIND_INTERFACE, named IProbe)
    # instead of the empty `_IProbe` dispinterface, and the helper also asserts the two rows this
    # batch deleted stay deleted -- so reverting the shape turns this same case red.
    Test-TlbIdentitySingleSource "cc_dll_tlb_matches_table" "$Tests\cc_dll\CoDll.vbp" "CoDll" "CImpl" "IProbe" "{11112222-3333-4444-5555-666677778888}"
    # ai/022 B16: 库里那一档真接口的**成员面**。B15 只摆正了形状与身份（cFuncs 仍是 0），
    # 本批起它要如实发契约，两条读数（x64 / x86）各钉自己的槽偏移 —— 同一个 vtable，
    # x86 客户端按 4 字节一步读到的槽 3/4 在 12/16，x64 客户端在 24/32；
    # 「建库 flag 与目标位数不配」或「发成员却不发偏移」都会让其中一条红。
    Test-TlbIfaceContract "cc_dll_tlb_contract_x64" "$Tests\cc_dll\CoDll.vbp" "CoDll" @(
        "TYPE 0 kind=interface name=IProbe guid={F5CEF988-3217-6173-94B7-BB99C4B8CB81} cFuncs=2 cVars=0 cImplTypes=0 cbSizeInstance=8",
        "FUNC 0 memid=1 name=Ping invkind=1 funckind=purevirtual callconv=stdcall oVft=24 cParams=1 ret=0x0018",
        "PARAM 0 flags=0x0001 vt=0x0003",
        "FUNC 1 memid=2 name=get_Got invkind=2 funckind=purevirtual callconv=stdcall oVft=32 cParams=0 ret=0x0003") @(
        "name=IProbe guid={F5CEF988-3217-6173-94B7-BB99C4B8CB81} cFuncs=0",
        "oVft=12",
        "oVft=16")
    Test-TlbIfaceContract "cc_dll_tlb_contract_x86" "$Tests\cc_dll\CoDll.vbp" "CoDll" @(
        "TYPE 0 kind=interface name=IProbe guid={F5CEF988-3217-6173-94B7-BB99C4B8CB81} cFuncs=2 cVars=0 cImplTypes=0 cbSizeInstance=4",
        "FUNC 0 memid=1 name=Ping invkind=1 funckind=purevirtual callconv=stdcall oVft=12 cParams=1 ret=0x0018",
        "FUNC 1 memid=2 name=get_Got invkind=2 funckind=purevirtual callconv=stdcall oVft=16 cParams=0 ret=0x0003") @(
        "oVft=24",
        "oVft=32") "x86"
    # ai/022 B14: the DLL product finally gets a real caller. TestAXDLL.Calc is the legacy
    # face (Public members exist, so IDispatch must answer); cc_dll's CImpl only satisfies a
    # modern interface, so its IDispatch member surface must be EMPTY (B13c ruling (b)).
    # B16 DID flip the second half of that pin on purpose: the interface IID now answers with
    # the THIN pointer (same=no -- it is no longer the IDispatch wrapper), and the new
    # CREATE_IFACE/VTBL_* readings call its contract slots by the library's shape. The slot
    # numbers [3]=Ping, [4]=Got are the library's oVft=24/32 read back by tests\tools -- if the
    # row's shape and the shipped vtable ever drift apart, VTBL_GET_AFTER stops being 42.
    Test-DispatchInvoke "ax_dll_dispatch_invoke" "$Tests\test_activex_dll\test_activex_dll.vbp" `
        "test_activex_dll" "{D84F362F-8EF1-D16D-8814-C16ADB700BAB}" @(
        "CREATE hr=0x00000000 ptr=OK",
        "QI_IUNKNOWN hr=0x00000000 same=yes",
        "TYPEINFOCOUNT=1 hr=0x00000000",
        "CALL=ADD hr=0x00000000 result=42",
        "CALL=GETVALUE hr=0x00000000 result=7",
        "NAMES=bogus hr=0x80020006 dispid=-1") @(
        # 账 #305 §B144: 探针现在也按名问 AMT/QUARTER/ECHO，而那三枚只属于 cc_dll ——
        # legacy 这张脸一个都不该答（答了就等于新增成员泄进了另一个工程）。
        "CALL=AMT")
    Test-DispatchInvoke "cc_dll_dispatch_iface_only" "$Tests\cc_dll\CoDll.vbp" `
        "CoDll" "{11112222-3333-4444-5555-666677778888}" @(
        "CREATE hr=0x00000000 ptr=OK",
        "QI_IUNKNOWN hr=0x00000000 same=yes",
        "EXTRA_IID={F5CEF988-3217-6173-94B7-BB99C4B8CB81}",
        "QI_EXTRA hr=0x00000000 same=no",
        "CREATE_IFACE hr=0x00000000 ptr=OK",
        "VTBL_GET_BEFORE=0",
        "VTBL_GET_AFTER=42",
        # 账 #305 §B144 (第三十八刀): 服务端交回一枚 Decimal 时，两处裸 memcpy 在两台上都静默
        # 答错数 —— BASE 的读数：AMT 交 0 (x64) / 19669320 (x86)、QUARTER 交 131086 / 19669584。
        # 探针现在把返回值交给 oleaut32 换算成 CY(×10000) 与 I8 两档，三行都钉住。
        # ⚠ ECHO 是入站那一半的**反面证人**：BASE 上它也答 5 —— 旧的两个方向恰好对称地把那 16
        # 字节搬了个来回，所以它钉的是"改成借用之后没把 Decimal 读丢"，能红的是前两条。
        "CALL=AMT hr=0x00000000 resultvt=14 dec_cy=12345670000 dec_i8=1234567",
        "CALL=QUARTER hr=0x00000000 resultvt=14 dec_cy=12500 dec_i8=1",
        "CALL=ECHO hr=0x00000000 resultvt=14 dec_cy=50000 dec_i8=5",
        # Acct #305 SB159/SB162 (knife 50): a real SAFEARRAY that comes IN to our own IDispatch
        # server must be readable and must come back OUT. EchoVal only hands its argument back,
        # so arrsum=60 can only come from the elements the inbound arm **copied** (10+20+30) and
        # lo/hi only from SafeArrayGetLBound/UBound on our own descriptor.
        # Negative controls, both run: drop the SB162 arm -> the probe dies inside that Invoke
        # (measured 0xC000041D, the CALL=ECHOARR line never prints); drop the Byte row of the
        # whitelist -> VB-b159-mb in test_com_latebound turns 0/Empty.
        "CALL=ECHOARR hr=0x00000000 resultvt=8195 arrvt=8195 dims=1 lo=0 hi=2 arrsum=60") @(
        "CALL=ADD") "{F5CEF988-3217-6173-94B7-BB99C4B8CB81}"
    # ai/022 B16: 同一批断言在 x86 上再真跑一遍 —— 这是布局改动（vtable 槽 + 库里的偏移 +
    # 调用约定）唯一的 x86 侧端到端读数：x86 探针按库里那形状直调槽 3/4，
    # 若槽位置/调用约定/返回值任何一处对不上，VTBL_GET_AFTER 就不是 42。
    Test-DispatchInvoke "cc_dll_dispatch_iface_only_x86" "$Tests\cc_dll\CoDll.vbp" `
        "CoDll" "{11112222-3333-4444-5555-666677778888}" @(
        "CREATE hr=0x00000000 ptr=OK",
        "QI_IUNKNOWN hr=0x00000000 same=yes",
        "QI_EXTRA hr=0x00000000 same=no",
        "CREATE_IFACE hr=0x00000000 ptr=OK",
        "VTBL_GET_BEFORE=0",
        "VTBL_GET_AFTER=42",
        # 账 #305 §B144 (第三十八刀): 服务端交回一枚 Decimal 时，两处裸 memcpy 在两台上都静默
        # 答错数 —— BASE 的读数：AMT 交 0 (x64) / 19669320 (x86)、QUARTER 交 131086 / 19669584。
        # 探针现在把返回值交给 oleaut32 换算成 CY(×10000) 与 I8 两档，三行都钉住。
        # ⚠ ECHO 是入站那一半的**反面证人**：BASE 上它也答 5 —— 旧的两个方向恰好对称地把那 16
        # 字节搬了个来回，所以它钉的是"改成借用之后没把 Decimal 读丢"，能红的是前两条。
        "CALL=AMT hr=0x00000000 resultvt=14 dec_cy=12345670000 dec_i8=1234567",
        "CALL=QUARTER hr=0x00000000 resultvt=14 dec_cy=12500 dec_i8=1",
        "CALL=ECHO hr=0x00000000 resultvt=14 dec_cy=50000 dec_i8=5",
        # Acct #305 SB159/SB162 (knife 50): a real SAFEARRAY that comes IN to our own IDispatch
        # server must be readable and must come back OUT. EchoVal only hands its argument back,
        # so arrsum=60 can only come from the elements the inbound arm **copied** (10+20+30) and
        # lo/hi only from SafeArrayGetLBound/UBound on our own descriptor.
        # Negative controls, both run: drop the SB162 arm -> the probe dies inside that Invoke
        # (measured 0xC000041D, the CALL=ECHOARR line never prints); drop the Byte row of the
        # whitelist -> VB-b159-mb in test_com_latebound turns 0/Empty.
        "CALL=ECHOARR hr=0x00000000 resultvt=8195 arrvt=8195 dims=1 lo=0 hi=2 arrsum=60",
        "DONE") @(
        "CALL=ADD") "{F5CEF988-3217-6173-94B7-BB99C4B8CB81}" "x86"

    # 账 #305 §B185 (第七十七刀): IDispatch 服务端进门那趟的错误边界。
    # 为什么这一格值得单独两条用例：改前 `ComObj_Invoke` 收下 pExcepInfo 却从不碰、invokeFunc 返回
    # void、末尾无条件 return S_OK ⇒ 服务端里**任何**没人接住的运行期错误一路走到 vb6_RaiseError,
    # 那里没帧 ⇒ 打一行 stderr 再 exit(错误号) —— **打死的是客户端进程**。两台实测(BASE):
    #   越界写 Public Integer 字段 ⇒ probe exit=6；体里一句 Err.Raise 5 ⇒ probe exit=5。
    # ⇒ 判据的形状是「一台进程活到底 + 十三行读数」：BASE 上第一臂 PUTRANGE 就把进程打死,
    #   后面每一行都不存在, 所以这些针在 BASE 上必红（不需要反着写期望）。
    # 针面：
    #   - 两头 = 合法值经客户真落位(GETLEGAL num=7) + 越界不许静默截断(GETRANGE 读回**上一个**
    #     合法值 7, 既不是 -25536 也不是 0)；GETSEED/GETSEEDLONG 先证种子真存进去过(防「空=空」蒙)。
    #   - scode 必须单独钉：DISP_E_EXCEPTION 只说「服务端抛了一条 VB 错误」, 错误号住在
    #     EXCEPINFO.scode —— 只比 hr 就等于把「hr 是 0x80020009」当结论(§B144 那条同形)。
    #   - 证人身 = 三次 Long 档写(40000/30000)照落, 且 PUTLONG2 证「不是只有第一次生效」；
    #     CALL=HANDLED hr=0 证新帧没抢走体里自己那枚 On Error(那一臂还会打 B185-handled-raised=5)。
    #   - desc 只在 ASCII 那一形钉(Overflow)；Err.Raise 那一臂的描述来自那张中文表, 针面不碰字节。
    # 针面两台各写一份(不提成变量): H5 那道哨兵按 AST 数「每条调用点自带的数组实参」,
    # 提给变量它就只看得见一份, 与这一族既有形状(各自一份)不同形。
    Test-DispatchInvoke "b185_server_error_frame" "$Tests\b185_srv\B185d.vbp" "B185d" `
        "{11112222-3333-4444-5555-6666777788A0}" @(
        "CALL=SEED hr=0x00000000",
        "CALL=GETSEED hr=0x00000000 resultvt=2 num=12345",
        "CALL=GETSEEDLONG hr=0x00000000 result=999",
        "CALL=PUTLEGAL hr=0x00000000",
        "CALL=GETLEGAL hr=0x00000000 resultvt=2 num=7",
        "CALL=PUTRANGE hr=0x80020009 scode=0x800A0006 desc=Overflow",
        "CALL=GETRANGE hr=0x00000000 resultvt=2 num=7",
        "CALL=GETLONG hr=0x00000000 result=40000",
        "CALL=GETLONG2 hr=0x00000000 result=30000",
        "CALL=BOOM hr=0x80020009 scode=0x800A0005",
        "CALL=HANDLED hr=0x00000000",
        "DONE") @(
        "CALL=PUTRANGE hr=0x00000000")
    Test-DispatchInvoke "b185_server_error_frame_x86" "$Tests\b185_srv\B185d.vbp" "B185d" `
        "{11112222-3333-4444-5555-6666777788A0}" @(
        "CALL=SEED hr=0x00000000",
        "CALL=GETSEED hr=0x00000000 resultvt=2 num=12345",
        "CALL=GETSEEDLONG hr=0x00000000 result=999",
        "CALL=PUTLEGAL hr=0x00000000",
        "CALL=GETLEGAL hr=0x00000000 resultvt=2 num=7",
        "CALL=PUTRANGE hr=0x80020009 scode=0x800A0006 desc=Overflow",
        "CALL=GETRANGE hr=0x00000000 resultvt=2 num=7",
        "CALL=GETLONG hr=0x00000000 result=40000",
        "CALL=GETLONG2 hr=0x00000000 result=30000",
        "CALL=BOOM hr=0x80020009 scode=0x800A0005",
        "CALL=HANDLED hr=0x00000000",
        "DONE") @(
        "CALL=PUTRANGE hr=0x00000000") -Arch "x86"

    # 账 #305 §B219 (第二百二十刀): 入站 IDispatch「VARIANT → 形参声明档」那一问的主人。
    # 改前两处各答一半 —— 服务端只折 I2/I1/UI1/UI2/BOOL/EMPTY→I4 与 R4→R8 那半张名单, 生成的读臂
    # 按声明档裸取联合体成员、从不看标签。合成夹具**改前**实测(两枚读数同一趟拿的, 绝对路径):
    #   EchoStr ← VT_I4 ⇒ 把标量当 BSTR 解, 原生 AV 打死客户端(RC=139, 它后面一条读数都打不出来);
    #   EchoLng ← BSTR("12") 与 BSTR("abc") ⇒ hr=0x00000000 + val=-975707208 (串指针低 32 位, 静默错);
    #   EchoLng ← VT_R8 12.75 ⇒ val=0。
    # 改后每一格先过唯一出口 vb6_ComArgNormalize: 同档不动(保持 §B144 的借用语义)、异档把换算产物
    # 落进服务端自己的 scratch 再借进槽、收尾那一臂回收, 换不动才交回 DISP_E_TYPEMISMATCH ——
    # 客户端 vb6_ComCheckError 已经把这码折成 VB 13(vb6com.c:256)。
    # 两条方向各钉一头: 「文本→数值档 = 12」与「数值→文本档 = <40>」钉换算成功, 「abc→Long」与
    # 「Null→Long」钉报错且客户端活到 DONE; Absent 那一枚钉的是改前的**静默错**(hr=0 交回垃圾) ——
    # 只比 hr 就等于把「换不动」漏成一格没人看。
    # EchoLng ← VT_BOOL / VT_EMPTY 那两发是改前**侥幸对**的档位, 原样钉住 = 这刀没把对的答案改坏;
    # 账 #305 §11.141 (第一百五十九刀): **EchoBool 那两发改口了** —— 改前 Boolean 形参的
    # 入站归一化借 VT_I4 就地透传，`EchoBool:i` 答 40 / `EchoBool:s` 答 12（把 CBool 那一步
    # 跳过了）；真 VB6 里「数值/字符串 → Boolean 形参」是一次 CBool 换算，所以两发都答 **-1**。
    # 现在 cDispatchArgVt 给 VT_BOOL，读臂读 boolVal 折成 -1/0（tests/b160_late_bool_arg）。
    # EchoVar 那两发钉 Variant 形参没被换算(VarType 照原标签答 3/8), 就是表里 VB6_ARGVT_SKIP 的证人。
    # 账 #305 §B224 (第二百三十八刀): EchoStr ← VT_BOOL 改前答 <-1> (Automation 的 VarBstrFromBool),
    # 而真 VB6 6.0 服务端实测答 [True]/[False] (ai/probes/bool_string A1/A2, 用户那台跑出来的) ——
    # 目的档 BSTR 的换算收成唯一出口 vb6_ComChangeType。这里两颗针: True 与 False 各一发,
    # Absent 里那枚 = 改前的 -1 拼法不许再出现。
    # 两台 27 发读数逐字节相同 ⇒ 针面两台各写一份(不提成变量: 这一族既有各格就是各自一份)。
    Test-DispatchInvoke "b220_inbound_argvt" "$Tests\b220_args\B220a.vbp" "B220a" `
        "{11112222-3333-4444-5555-6666777788B7}" @(
        "VTARG=EchoLng:i giving=VT_I4 hr=0x00000000 vt=3 val=40",
        "VTARG=EchoLng:s giving=BSTR(12) hr=0x00000000 vt=3 val=12",
        "VTARG=EchoLng:x giving=BSTR(abc) hr=0x80020005 vt=0 scode=0x00000000 argerr=0",
        "VTARG=EchoLng:r giving=VT_R8 hr=0x00000000 vt=3 val=13",
        "VTARG=EchoLng:f giving=VT_R4 hr=0x00000000 vt=3 val=13",
        "VTARG=EchoLng:b giving=VT_BOOL hr=0x00000000 vt=3 val=-1",
        "VTARG=EchoLng:e giving=VT_EMPTY hr=0x00000000 vt=3 val=0",
        "VTARG=EchoLng:n giving=VT_NULL hr=0x80020005 vt=0 scode=0x00000000 argerr=0",
        "VTARG=EchoLng:t giving=VT_I2 hr=0x00000000 vt=3 val=9",
        "VTARG=EchoLng:u giving=VT_UI1 hr=0x00000000 vt=3 val=7",
        "VTARG=EchoStr:i giving=VT_I4 hr=0x00000000 vt=8 val=<40> len=2",
        "VTARG=EchoStr:s giving=BSTR(12) hr=0x00000000 vt=8 val=<12> len=2",
        "VTARG=EchoStr:x giving=BSTR(abc) hr=0x00000000 vt=8 val=<abc> len=3",
        "VTARG=EchoStr:r giving=VT_R8 hr=0x00000000 vt=8 val=<12.75> len=5",
        "VTARG=EchoStr:b giving=VT_BOOL hr=0x00000000 vt=8 val=<True> len=4",
        "VTARG=EchoStr:B giving=VT_BOOL(False) hr=0x00000000 vt=8 val=<False> len=5",
        "VTARG=EchoStr:e giving=VT_EMPTY hr=0x00000000 vt=8 val=<> len=0",
        "VTARG=EchoDbl:i giving=VT_I4 hr=0x00000000 vt=5 val=40.0000",
        "VTARG=EchoDbl:s giving=BSTR(12) hr=0x00000000 vt=5 val=12.0000",
        "VTARG=EchoDbl:r giving=VT_R8 hr=0x00000000 vt=5 val=12.7500",
        "VTARG=EchoBool:b giving=VT_BOOL hr=0x00000000 vt=3 val=-1",
        "VTARG=EchoBool:i giving=VT_I4 hr=0x00000000 vt=3 val=-1",
        "VTARG=EchoBool:s giving=BSTR(12) hr=0x00000000 vt=3 val=-1",
        "VTARG=EchoVar:i giving=VT_I4 hr=0x00000000 vt=3 val=3",
        "VTARG=EchoVar:x giving=BSTR(abc) hr=0x00000000 vt=3 val=8",
        "VTARG=SumTwo:i,s giving=VT_I4+BSTR(12) hr=0x00000000 vt=8 val=<12:40> len=5",
        "VTARG=SumTwo:s,i giving=BSTR(12)+VT_I4 hr=0x00000000 vt=8 val=<40:12> len=5",
        "DONE") @(
        "VTARG=EchoLng:x giving=BSTR(abc) hr=0x00000000",
        "VTARG=EchoStr:b giving=VT_BOOL hr=0x00000000 vt=8 val=<-1>") `
        -Tail @(
            "VTARG=EchoLng:i", "VTARG=EchoLng:s", "VTARG=EchoLng:x", "VTARG=EchoLng:r",
            "VTARG=EchoLng:f", "VTARG=EchoLng:b", "VTARG=EchoLng:e", "VTARG=EchoLng:n",
            "VTARG=EchoLng:t", "VTARG=EchoLng:u", "VTARG=EchoStr:i", "VTARG=EchoStr:s",
            "VTARG=EchoStr:x", "VTARG=EchoStr:r", "VTARG=EchoStr:b", "VTARG=EchoStr:B", "VTARG=EchoStr:e",
            "VTARG=EchoDbl:i", "VTARG=EchoDbl:s", "VTARG=EchoDbl:r", "VTARG=EchoBool:b",
            "VTARG=EchoBool:i", "VTARG=EchoBool:s", "VTARG=EchoVar:i", "VTARG=EchoVar:x",
            "VTARG=SumTwo:i,s", "VTARG=SumTwo:s,i")
    Test-DispatchInvoke "b220_inbound_argvt_x86" "$Tests\b220_args\B220a.vbp" "B220a" `
        "{11112222-3333-4444-5555-6666777788B7}" @(
        "VTARG=EchoLng:i giving=VT_I4 hr=0x00000000 vt=3 val=40",
        "VTARG=EchoLng:s giving=BSTR(12) hr=0x00000000 vt=3 val=12",
        "VTARG=EchoLng:x giving=BSTR(abc) hr=0x80020005 vt=0 scode=0x00000000 argerr=0",
        "VTARG=EchoLng:r giving=VT_R8 hr=0x00000000 vt=3 val=13",
        "VTARG=EchoLng:f giving=VT_R4 hr=0x00000000 vt=3 val=13",
        "VTARG=EchoLng:b giving=VT_BOOL hr=0x00000000 vt=3 val=-1",
        "VTARG=EchoLng:e giving=VT_EMPTY hr=0x00000000 vt=3 val=0",
        "VTARG=EchoLng:n giving=VT_NULL hr=0x80020005 vt=0 scode=0x00000000 argerr=0",
        "VTARG=EchoLng:t giving=VT_I2 hr=0x00000000 vt=3 val=9",
        "VTARG=EchoLng:u giving=VT_UI1 hr=0x00000000 vt=3 val=7",
        "VTARG=EchoStr:i giving=VT_I4 hr=0x00000000 vt=8 val=<40> len=2",
        "VTARG=EchoStr:s giving=BSTR(12) hr=0x00000000 vt=8 val=<12> len=2",
        "VTARG=EchoStr:x giving=BSTR(abc) hr=0x00000000 vt=8 val=<abc> len=3",
        "VTARG=EchoStr:r giving=VT_R8 hr=0x00000000 vt=8 val=<12.75> len=5",
        "VTARG=EchoStr:b giving=VT_BOOL hr=0x00000000 vt=8 val=<True> len=4",
        "VTARG=EchoStr:B giving=VT_BOOL(False) hr=0x00000000 vt=8 val=<False> len=5",
        "VTARG=EchoStr:e giving=VT_EMPTY hr=0x00000000 vt=8 val=<> len=0",
        "VTARG=EchoDbl:i giving=VT_I4 hr=0x00000000 vt=5 val=40.0000",
        "VTARG=EchoDbl:s giving=BSTR(12) hr=0x00000000 vt=5 val=12.0000",
        "VTARG=EchoDbl:r giving=VT_R8 hr=0x00000000 vt=5 val=12.7500",
        "VTARG=EchoBool:b giving=VT_BOOL hr=0x00000000 vt=3 val=-1",
        "VTARG=EchoBool:i giving=VT_I4 hr=0x00000000 vt=3 val=-1",
        "VTARG=EchoBool:s giving=BSTR(12) hr=0x00000000 vt=3 val=-1",
        "VTARG=EchoVar:i giving=VT_I4 hr=0x00000000 vt=3 val=3",
        "VTARG=EchoVar:x giving=BSTR(abc) hr=0x00000000 vt=3 val=8",
        "VTARG=SumTwo:i,s giving=VT_I4+BSTR(12) hr=0x00000000 vt=8 val=<12:40> len=5",
        "VTARG=SumTwo:s,i giving=BSTR(12)+VT_I4 hr=0x00000000 vt=8 val=<40:12> len=5",
        "DONE") @(
        "VTARG=EchoLng:x giving=BSTR(abc) hr=0x00000000",
        "VTARG=EchoStr:b giving=VT_BOOL hr=0x00000000 vt=8 val=<-1>") `
        -Tail @(
            "VTARG=EchoLng:i", "VTARG=EchoLng:s", "VTARG=EchoLng:x", "VTARG=EchoLng:r",
            "VTARG=EchoLng:f", "VTARG=EchoLng:b", "VTARG=EchoLng:e", "VTARG=EchoLng:n",
            "VTARG=EchoLng:t", "VTARG=EchoLng:u", "VTARG=EchoStr:i", "VTARG=EchoStr:s",
            "VTARG=EchoStr:x", "VTARG=EchoStr:r", "VTARG=EchoStr:b", "VTARG=EchoStr:B", "VTARG=EchoStr:e",
            "VTARG=EchoDbl:i", "VTARG=EchoDbl:s", "VTARG=EchoDbl:r", "VTARG=EchoBool:b",
            "VTARG=EchoBool:i", "VTARG=EchoBool:s", "VTARG=EchoVar:i", "VTARG=EchoVar:x",
            "VTARG=SumTwo:i,s", "VTARG=SumTwo:s,i") -Arch "x86"
    # 账 #305 §B220 (第二百二十二刀): 类字段出厂那一圈的问序 —— resolveArrayElemType 把数组性剥掉,
    # 先问元素档的那一版里一枚 `Dim mK() As String` 答出 String, 走进标量那一支把 SafeArray 载体整枚
    # 交给 SysFreeString。改前实测 (同一枚夹具、同一根探针、两台): x64 与 x86 都死在探针自己那次
    # IDispatch_Release 里, RC=0xC0000374 (STATUS_HEAP_CORRUPTION), 六行 VTARG 读数全在管道里、就是没有
    # DONE —— 「读数对」与「出厂坏」这两件同时成立。夹具里三种形状都在: mK() 动态 (第一次 ReDim 才有
    # 载体)、mF(2) 定长 (载体跟着实例一起建, create+Release 就坏)、mS 标量 (必须继续走 BSTR_Free 那一支)。
    # 反面证人 = TagAt/EchoS 两行读数改前改后一字未动: 本刀只改出厂那一问, 没碰存与读。
    Test-DispatchInvoke "b221_strarr_field_release" "$Tests\b221_strarr\B221k.vbp" "B221k" `
        "{11112222-3333-4444-5555-66667777B221}" @(
        "VTARG=Count giving=- hr=0x00000000 vt=3 val=1",
        "VTARG=Add:s giving=BSTR(12) hr=0x00000000 vt=3 val=2",
        "VTARG=Add:i giving=VT_I4 hr=0x00000000 vt=3 val=3",
        "VTARG=KeyAt:i giving=VT_I4 hr=0x00000000 vt=8 val=<40> len=2",
        "VTARG=TagAt:i giving=VT_I4 hr=0x00000000 vt=8 val=<tag1> len=4",
        "VTARG=EchoS:x giving=BSTR(abc) hr=0x00000000 vt=8 val=<abc> len=3",
        "DONE") @() `
        -Tail @("VTARG=Count", "VTARG=Add:s", "VTARG=Add:i", "VTARG=KeyAt:i", "VTARG=TagAt:i", "VTARG=EchoS:x")
    Test-DispatchInvoke "b221_strarr_field_release_x86" "$Tests\b221_strarr\B221k.vbp" "B221k" `
        "{11112222-3333-4444-5555-66667777B221}" @(
        "VTARG=Count giving=- hr=0x00000000 vt=3 val=1",
        "VTARG=Add:s giving=BSTR(12) hr=0x00000000 vt=3 val=2",
        "VTARG=Add:i giving=VT_I4 hr=0x00000000 vt=3 val=3",
        "VTARG=KeyAt:i giving=VT_I4 hr=0x00000000 vt=8 val=<40> len=2",
        "VTARG=TagAt:i giving=VT_I4 hr=0x00000000 vt=8 val=<tag1> len=4",
        "VTARG=EchoS:x giving=BSTR(abc) hr=0x00000000 vt=8 val=<abc> len=3",
        "DONE") @() `
        -Tail @("VTARG=Count", "VTARG=Add:s", "VTARG=Add:i", "VTARG=KeyAt:i", "VTARG=TagAt:i", "VTARG=EchoS:x") -Arch "x86"

    # 账 #305 SB220 (第二百二十四刀): 通用销毁 vb6_SA_Destroy 之前只对 1D 成立 —— 多维定长字段的载体是
    # vb6_SafeArrayND*, 硬投成 vb6_SafeArray1D* 之后: x86 上 1D 的 data 槽读到的是 ND.totalElements
    # (free(0x8) = 0xC0000005), x64 上 data 偏移恰好相同所以"看着没事"(ND String 那一形静默漏元素 BSTR)。
    # 夹具 tests\b223_nddestroy 三枚类 = ND Long / ND String / 1D String(同 DLL 里的对照形),
    # 每枚走 create -> 一次 VTARG -> Release; 改前 x86 上两枚 ND 都死在 Release、改后两台六格全 DONE。
    Test-DispatchInvoke "b223_nddestroy_long" "$Tests\b223_nddestroy\B223k.vbp" "B223k" `
        "{22223333-4444-5555-6666-77778888B223}" @(
        "VTARG=Put:i giving=VT_I4 hr=0x00000000 vt=3 val=140",
        "DONE") @() `
        -Tail @("VTARG=Put:i")
    Test-DispatchInvoke "b223_nddestroy_long_x86" "$Tests\b223_nddestroy\B223k.vbp" "B223k" `
        "{22223333-4444-5555-6666-77778888B223}" @(
        "VTARG=Put:i giving=VT_I4 hr=0x00000000 vt=3 val=140",
        "DONE") @() `
        -Tail @("VTARG=Put:i") -Arch "x86"
    Test-DispatchInvoke "b223_nddestroy_str" "$Tests\b223_nddestroy\B223k.vbp" "B223k" `
        "{22223333-4444-5555-6666-77778888B224}" @(
        "VTARG=Put:x giving=BSTR(abc) hr=0x00000000 vt=8 val=<abc> len=3",
        "DONE") @() `
        -Tail @("VTARG=Put:x")
    Test-DispatchInvoke "b223_nddestroy_str_x86" "$Tests\b223_nddestroy\B223k.vbp" "B223k" `
        "{22223333-4444-5555-6666-77778888B224}" @(
        "VTARG=Put:x giving=BSTR(abc) hr=0x00000000 vt=8 val=<abc> len=3",
        "DONE") @() `
        -Tail @("VTARG=Put:x") -Arch "x86"

    # 账 #305 SB222 (第二百三十刀): 数组形参的**出站回写**。VB6 里数组只能按引用传, 真客户端递的是
    # VT_BYREF|VT_ARRAY|VT_I4; 被调方 ReDim 之后新载体只活在服务端这一趟的槽里, 不写回去客户端拿到的
    # 还是调用前那枚(改前实测: hr=0、返回 4、客户数组四个元素一字未动, 且 BYREF 形每发漏 85.8 B)。
    # 两条臂同在一趟里, 互为证人: ARRARG=(byref) 必须看到 7/14/21/28 且 same=0(描述符被换成新造的那枚),
    # ARRARGV=(plain VT_ARRAY) 必须原样 0x11111111…(按值那一形没有落点, 刻意不回写)。
    Test-DispatchInvoke "b230_arrout_writeback" "$Tests\b230_arrout\B230k.vbp" "B230k" `
        "{11112222-3333-4444-5555-66667777B230}" @(
        "ARRARG=Fill:4 mode=byref hr=0x00000000 ret=4 back n=4 v0=7 v1=14 v2=21 v3=28 same=0",
        "ARRARG=Fill:4 mode=plain hr=0x00000000 ret=4 back n=4 v0=286331153 v1=572662306 v2=858993459 v3=1145324612 same=1",
        "DONE") @() `
        -Tail @("ARRARG=Fill:4", "ARRARGV=Fill:4")
    Test-DispatchInvoke "b230_arrout_writeback_x86" "$Tests\b230_arrout\B230k.vbp" "B230k" `
        "{11112222-3333-4444-5555-66667777B230}" @(
        "ARRARG=Fill:4 mode=byref hr=0x00000000 ret=4 back n=4 v0=7 v1=14 v2=21 v3=28 same=0",
        "ARRARG=Fill:4 mode=plain hr=0x00000000 ret=4 back n=4 v0=286331153 v1=572662306 v2=858993459 v3=1145324612 same=1",
        "DONE") @() `
        -Tail @("ARRARG=Fill:4", "ARRARGV=Fill:4") -Arch "x86"

    # 账 #610 第344刀 (GetXData 的 VT_ARRAY|VT_VARIANT 元素档): 服务端**入站**那一格
    # (vb6_VariantBorrowIntoSlot -> vb6_VariantArrayIntoSlot) 以前把整枚数组丢成 Empty ——
    # VARIANT 元素不能整块 memcpy, 落在 blittable 白名单之外 (上游 FIX-011 §5 记着:
    # 「GetXData 的 XDataValue 元素档是 VT_VARIANT ... 仍会转成 Empty」)。
    # 修前实测 (本机): 服务端读 UBound(v) 直接抛异常 ⇒ hr=0x80020009 / ans=EMPTY。
    # 修后: 逐枚深拷贝进来 ⇒ 四枚元素 (BSTR/I4/R8/BOOL) 全部读得出真值。
    # 探针臂 ARRVAR= 递一个真 SAFEARRAY(VARIANT) (tests/tools/disp_probe.c 的 call_arrvar),
    # 服务端把读到的拼成串交回来 —— 那串就是证人。
    Test-DispatchInvoke "fgz_fix014_vararr_inbound" "$Tests\fgz_fix014\FgzFix014.vbp" "FgzFix014" `
        "{44445555-6666-7777-8888-9999AAAA0144}" @(
        "ARRVAR=TakeVarArr mode=plain hr=0x00000000 ans=n=4;t0=String;v0=FGZ-STR;t1=Long;v1=4242;t2=Double;v2=2.5;t3=Boolean;v3=True",
        "ARRVAR=TakeVarArr mode=byref hr=0x00000000 ans=n=4;t0=String;v0=FGZ-STR;t1=Long;v1=4242;t2=Double;v2=2.5;t3=Boolean;v3=True",
        "DONE") @() `
        -Tail @("ARRVAR=TakeVarArr", "ARRVAR=TakeVarArr:b")
    Test-DispatchInvoke "fgz_fix014_vararr_inbound_x86" "$Tests\fgz_fix014\FgzFix014.vbp" "FgzFix014" `
        "{44445555-6666-7777-8888-9999AAAA0144}" @(
        "ARRVAR=TakeVarArr mode=plain hr=0x00000000 ans=n=4;t0=String;v0=FGZ-STR;t1=Long;v1=4242;t2=Double;v2=2.5;t3=Boolean;v3=True",
        "ARRVAR=TakeVarArr mode=byref hr=0x00000000 ans=n=4;t0=String;v0=FGZ-STR;t1=Long;v1=4242;t2=Double;v2=2.5;t3=Boolean;v3=True",
        "DONE") @() `
        -Tail @("ARRVAR=TakeVarArr", "ARRVAR=TakeVarArr:b") -Arch "x86"
    # 账 #305 SB223 (第二百三十三刀): ByRef **标量**形参的两半 —— 入槽按 pointee 拷值(体里读对) + 调用后
    # 按 pointee 的类型写回(客户读对)。改前: 客户端递 VT_BYREF|VT_I4 时体里读到的**是指针**(实测 ret 是
    # 指针低 32 位 + 1), 且客户变量一字未动。两条臂同在一趟里互为证人: BYREFARG 要 11/11(读对+写回),
    # BYVALARG(自家客户端按值那一形) 要 11/10(读对、本来就没有写回落点)。
    Test-DispatchInvoke "b231_byref_scalar" "$Tests\b231_byrefparam\B231k.vbp" "B231k" `
        "{11112222-3333-4444-5555-66667777B231}" @(
        "BYREFARG=Bump hr=0x00000000 ret=11 retvt=3 client_after=11",
        "BYVALARG=Bump hr=0x00000000 ret=11 retvt=3 client_after=10",
        "DONE") @() `
        -Tail @("BYREFARG=Bump:10", "BYVALARG=Bump:10")
    Test-DispatchInvoke "b231_byref_scalar_x86" "$Tests\b231_byrefparam\B231k.vbp" "B231k" `
        "{11112222-3333-4444-5555-66667777B231}" @(
        "BYREFARG=Bump hr=0x00000000 ret=11 retvt=3 client_after=11",
        "BYVALARG=Bump hr=0x00000000 ret=11 retvt=3 client_after=10",
        "DONE") @() `
        -Tail @("BYREFARG=Bump:10", "BYVALARG=Bump:10") -Arch "x86"


    # 账 #305 SB186 (第七十八刀): 服务端进门的**第二站** —— IClassFactory::CreateInstance 走进
    # Class_Initialize 那一步。这条通道连 EXCEPINFO 都没有, 错误号只能编在交回的 HRESULT 里; 这一趟过去同样
    # 没有边界: 体里一条没人接住的 Err.Raise 123 会把客户端进程打死(两台实测 RC=123 + stderr
    # "Unhandled error 123", CREATE 那一行根本没打出来)。
    # 主 CLSID 故意用**干净的那一枚类**(B186Good): 它自己的 CREATE 那一行就是「不是所有构造都坏」的
    # 证人; 抛错的那枚(B1)与自带 On Error 的那枚(B3)走 -Tail 的 CREATE= 臂, 排在最后跑 —— 万一客户端
    # 被打死, 前面的读数已经落在管道里了。臂里成功的那枚还要点一次成员(CREATE2MEM=42), 否则「一律失败」也能蒙过。
    # 反面证人(「交回 NULL 不准再一律说成 E_OUTOFMEMORY」)就是 0x800A007B 这一枚数本身: 低 16 位 = 123,
    # 而旧行为交回的是 0x8007000E。这一条通道上没有 scode, 所以针面只钉 hr, 不钉描述。
    Test-DispatchInvoke "b186_factory_error_frame" "$Tests\b186_srv\B186d.vbp" "B186d" `
        "{11112222-3333-4444-5555-6666777788B2}" @(
        "CREATE hr=0x00000000 ptr=OK",
        "CREATE=1[{11112222-3333-4444-5555-6666777788B1}] hr=0x800A007B ptr=NULL",
        "CREATE=2[{11112222-3333-4444-5555-6666777788B3}] hr=0x00000000 ptr=OK",
        "CALL=CREATE2MEM hr=0x00000000 result=42",
        "DONE") @(
        "CREATE=1[{11112222-3333-4444-5555-6666777788B1}] hr=0x8007000E",
        "CREATE=1[{11112222-3333-4444-5555-6666777788B1}] hr=0x00000000") `
        -Tail @("CREATE={11112222-3333-4444-5555-6666777788B1},{11112222-3333-4444-5555-6666777788B3}")
    Test-DispatchInvoke "b186_factory_error_frame_x86" "$Tests\b186_srv\B186d.vbp" "B186d" `
        "{11112222-3333-4444-5555-6666777788B2}" @(
        "CREATE hr=0x00000000 ptr=OK",
        "CREATE=1[{11112222-3333-4444-5555-6666777788B1}] hr=0x800A007B ptr=NULL",
        "CREATE=2[{11112222-3333-4444-5555-6666777788B3}] hr=0x00000000 ptr=OK",
        "CALL=CREATE2MEM hr=0x00000000 result=42",
        "DONE") @(
        "CREATE=1[{11112222-3333-4444-5555-6666777788B1}] hr=0x8007000E",
        "CREATE=1[{11112222-3333-4444-5555-6666777788B1}] hr=0x00000000") `
        -Tail @("CREATE={11112222-3333-4444-5555-6666777788B1},{11112222-3333-4444-5555-6666777788B3}") -Arch "x86"

    # 账 #305 §B188 (第八十刀): 服务端进门**第三站** = 出厂那一趟。ComObj_Release 走到零 ⇒ destroyFunc ⇒
    # Class_Terminate, 以前是本文件三站里唯一没接边界的一站, 而它比前两站更狠: 这条通道**没有带号的载体**
    # (Release 交回 ULONG 引用计数, 也没有 EXCEPINFO), 所以改前是「体里一句没人接住的错 = 客户端的死法」:
    # 两台实测一枚 terminate 只写 Err.Raise 234 的类 ⇒ 探针 exit=234, 后面那枚干净对象的 CREATE=2 与 DONE
    # 全都没打出来。修完的口径 = 只保证客户端不死 + 一条带号诊断(见 stderr), 号交不回任何人。
    # 主 CLSID 用干净那枚(D2): 「不是所有出厂都坏」的证人; 抛错那枚(D1)走 -Tail 的 CREATE= 臂, 排在前面造、
    # 最后放 —— 两枚都造成功之后才轮到 Release, 所以 D1 的 Release 一旦打死进程, DONE 就出不来(= 本针会红)。
    # 臂里两枚都点一次成员(42): 否则「服务器压根没建成对象」也能蒙过前两条。
    Test-DispatchInvoke "b188_terminate_error_frame" "$Tests\b188_term\B188d.vbp" "B188d" `
        "{11112222-3333-4444-5555-6666777788D2}" @(
        "CREATE hr=0x00000000 ptr=OK",
        "CREATE=1[{11112222-3333-4444-5555-6666777788D1}] hr=0x00000000 ptr=OK",
        "CALL=CREATE1MEM hr=0x00000000 result=42",
        "CREATE=2[{11112222-3333-4444-5555-6666777788D2}] hr=0x00000000 ptr=OK",
        "CALL=CREATE2MEM hr=0x00000000 result=42",
        "DONE") @(
        "Unhandled error") `
        -Tail @("CREATE={11112222-3333-4444-5555-6666777788D1},{11112222-3333-4444-5555-6666777788D2}")
    Test-DispatchInvoke "b188_terminate_error_frame_x86" "$Tests\b188_term\B188d.vbp" "B188d" `
        "{11112222-3333-4444-5555-6666777788D2}" @(
        "CREATE hr=0x00000000 ptr=OK",
        "CREATE=1[{11112222-3333-4444-5555-6666777788D1}] hr=0x00000000 ptr=OK",
        "CALL=CREATE1MEM hr=0x00000000 result=42",
        "CREATE=2[{11112222-3333-4444-5555-6666777788D2}] hr=0x00000000 ptr=OK",
        "CALL=CREATE2MEM hr=0x00000000 result=42",
        "DONE") @(
        "Unhandled error") `
        -Tail @("CREATE={11112222-3333-4444-5555-6666777788D1},{11112222-3333-4444-5555-6666777788D2}") -Arch "x86"

    # 账 #305 §B187 第二腿 (第八十三刀): 装箱腿一处 —— `Set <泛对象槽> = <工程内实例>`。
    # 改前这一问的答案是"什么都不交": 槽里躺着一枚裸 `vb6_cls_X*`, 于是同一枚槽被两条读路各读各的 ——
    # vb6_ComCall 认不出它 (实测 `method "Twice" not found` 之后静默空答 42000), 而把它当 IDispatch*
    # 交给外部 COM 实参的那一路直接在 OLE 的 VariantClear 里 0xC0000005 (BASE 上探针 exit=-1073741819,
    # x64/x86 两架构皆然)。现在交的是**借用型**包装器 (ownsInstance=0, 不接管实例生命周期), 闸门只有一问:
    # 这枚类在运行期 coclass 表里占不占一行 (Symbol::isCoClassTableEntry, 与建表那侧同一条)。
    # 八条臂各交一个数, 编码见 tests\b187_box\*.cls:
    #   42042  = 早绑定 + 晚绑定两条腿都真 (42000 = 晚绑定那半又空了),
    #   999    = 只有把槽里那枚对象**交给外部 IDispatch 客户端当实参**才可能出的数 (BASE 在这里崩),
    #   101042 = 同一枚实例包装器进槽、解包回typed形参后仍是它自己 (Is 那一路的类型归一)。
    #   42042 (第四臂) = ByVal 泛对象形参收到工程内实例也点得动晚绑定 (第八十四刀),
    #   42014201 (第五臂) = ByRef 那一座桥的四形一数同台: 实形参位晚绑定 42 / 被调方 Set p = Nothing 落回调用方 /
    #              Set p = <实例> 之后早绑定 42 / Set p = CreateObject 那枚活对象没被判成 Nothing; BASE 那一台交 14201 (第一形 = 0)
    #   42081 (第六臂, §B189 第一档 / 第八十六刀) = TypeName 认出自家包装器是哪一枚工程类。编码 = 早绑定 42e3
    #              + 名字长度*10 + (名字等 B187Good 那一形); 长度那一项就是没有换成别的非空名字的证人,
    #              BASE 那一台交 42060 (长度 6 = Object)
    #   42717151 (第七臂, §B189 第二格 / 第八十七刀) = 一枚对象变量不指向任何对象时 TypeName 答
    #              Nothing 而不是 Object。一臂三形同台, 每形 = 名字长度*10 + (命中 VB6 那个答案):
    #              从没 Set 的泛对象槽 / Set 过又置回 Nothing 的 typed 实例 / 从没赋值的 Variant
    #              (最后一形是别把它顺手动了的证人, 两台都该是 Empty 长度 5 且命中) ⇒ BASE 42606051
    #   501717181 (第八臂, §B189 第二档 / 第八十八刀) = TypeName 吃一枚**声明成工程类**的变量时答**类名**
    #              而不是 Object —— 答案按声明档在编译期折出三元式。一臂四形同台, 每形 = 名字长度*10 + 命中:
    #              Set 过的 typed 实例 (BASE 60 "Object" / 本刀 81 "B187Good") / 置回 Nothing 的那一枚 (两台 71) /
    #              从没 Set 的 typed 实例 (两台 71, 走的就是折叠那支的 NULL 那一头) / **另一枚声明档**
    #              (tx As B187Name, Set 过: BASE 60 / 本刀 81) —— 最后这一形钉的是"折的是声明, 不是写死的一个名字"
    #              ⇒ BASE 480717160, 本刀 501717181 (四形里只有两形动, 另两形是本刀的证人)
    # 反面证人 = Absent 里那枚 42000: 装箱没落地它就回来了。
    Test-DispatchInvoke "b187_boxed_object_slot" "$Tests\b187_box\B187d.vbp" "B187d" `
        "{11112222-3333-4444-5555-6666777788E3}" @(
        "CREATE hr=0x00000000 ptr=OK",
        "CALL=CREATE1MEM hr=0x00000000 result=42042",
        "CALL=CREATE2MEM hr=0x00000000 result=999",
        "CALL=CREATE3MEM hr=0x00000000 result=101042",
        "CALL=CREATE4MEM hr=0x00000000 result=42042",
        "CALL=CREATE5MEM hr=0x00000000 result=42014201",
        "CALL=CREATE6MEM hr=0x00000000 result=42081",
        "CALL=CREATE7MEM hr=0x00000000 result=42717151",
        "CALL=CREATE8MEM hr=0x00000000 result=501717181",
        "DONE") @(
        "CALL=CREATE1MEM hr=0x00000000 result=42000",
        "CALL=CREATE4MEM hr=0x00000000 result=42000",
        "CALL=CREATE5MEM hr=0x00000000 result=14201",
        "CALL=CREATE6MEM hr=0x00000000 result=42060",
        "CALL=CREATE7MEM hr=0x00000000 result=42606051",
        "CALL=CREATE8MEM hr=0x00000000 result=480717160") `
        -Tail @("CREATE={11112222-3333-4444-5555-6666777788E3},{11112222-3333-4444-5555-6666777788E4},{11112222-3333-4444-5555-6666777788E5},{11112222-3333-4444-5555-6666777788E6},{11112222-3333-4444-5555-6666777788E7},{11112222-3333-4444-5555-6666777788E8},{11112222-3333-4444-5555-6666777788E9},{11112222-3333-4444-5555-6666777788EA}")
    Test-DispatchInvoke "b187_boxed_object_slot_x86" "$Tests\b187_box\B187d.vbp" "B187d" `
        "{11112222-3333-4444-5555-6666777788E3}" @(
        "CREATE hr=0x00000000 ptr=OK",
        "CALL=CREATE1MEM hr=0x00000000 result=42042",
        "CALL=CREATE2MEM hr=0x00000000 result=999",
        "CALL=CREATE3MEM hr=0x00000000 result=101042",
        "CALL=CREATE4MEM hr=0x00000000 result=42042",
        "CALL=CREATE5MEM hr=0x00000000 result=42014201",
        "CALL=CREATE6MEM hr=0x00000000 result=42081",
        "CALL=CREATE7MEM hr=0x00000000 result=42717151",
        "CALL=CREATE8MEM hr=0x00000000 result=501717181",
        "DONE") @(
        "CALL=CREATE1MEM hr=0x00000000 result=42000",
        "CALL=CREATE4MEM hr=0x00000000 result=42000",
        "CALL=CREATE5MEM hr=0x00000000 result=14201",
        "CALL=CREATE6MEM hr=0x00000000 result=42060",
        "CALL=CREATE7MEM hr=0x00000000 result=42606051",
        "CALL=CREATE8MEM hr=0x00000000 result=480717160") `
        -Tail @("CREATE={11112222-3333-4444-5555-6666777788E3},{11112222-3333-4444-5555-6666777788E4},{11112222-3333-4444-5555-6666777788E5},{11112222-3333-4444-5555-6666777788E6},{11112222-3333-4444-5555-6666777788E7},{11112222-3333-4444-5555-6666777788E8},{11112222-3333-4444-5555-6666777788E9},{11112222-3333-4444-5555-6666777788EA}") -Arch "x86"

    # 账 #481 (第一百八十二刀注销腿的运行时证人, 第一百八十三刀接上): 进程内客户端驱动一枚真 DLL ——
    # Churn(600) 在 DLL 里同时建 600 枚 SatImpl (并存 ⇒ 地址各不相同, 表真的往里长), 全部拆掉,
    # 再建一枚**另一个类** SatOther, 经视图装进 Variant 用 TypeName 问身份 ⇒ 必须答 "SatOther"。
    # 这一格补的是「表在多轮建/拆之后仍答得出身份」的正面运行期证人 (此前这张表只有形状与静态读数);
    # 它不是饱和那一半的判别针: 修前那台同样答 SatOther (陈旧记录在地址复用时被新的登记覆盖, 实测)。
    Test-DispatchInvoke "k481_projclass_identity_after_churn" "$Tests\k481_sat\K481Sat.vbp" "K481Sat" `
        "{A4810003-1111-2222-3333-444455556603}" @(
        "CREATE hr=0x00000000 ptr=OK",
        "CHURN_CALL hr=0x00000000 vt=8",
        "CHURN_TYPE=SatOther",
        "DONE") @() -Tail @("CHURN=600")
    Test-DispatchInvoke "k481_projclass_identity_after_churn_x86" "$Tests\k481_sat\K481Sat.vbp" "K481Sat" `
        "{A4810003-1111-2222-3333-444455556603}" @(
        "CREATE hr=0x00000000 ptr=OK",
        "CHURN_CALL hr=0x00000000 vt=8",
        "CHURN_TYPE=SatOther",
        "DONE") @() -Tail @("CHURN=600") -Arch "x86"

    # 账 #305 §B189 第二档 (第八十八刀): 折叠那一刀**是发码改动** ⇒ 形状要在产物上钉住。
    # 正针三枚 = 三枚 typed 工程类变量各自折成的三元式 (tg 那一枚出现两次: Set 过与置回 Nothing 之后,
    # 这里只钉一次; tn = 从没 Set, 走的就是折叠那支的 NULL 那一头; tx 折的是**另一枚类名** ⇒ 钉的是
    # "折的是声明档"而不是一个写死的名字)。
    Test-EmitcShape "b189_decl_fold_shape" @("$Tests\b187_box\B187d.vbp") @(
        '(((tg) != NULL) ? vb6_BSTR_FromStr(L"B187Good") : vb6_BSTR_FromStr(L"Nothing"))',
        '(((tn) != NULL) ? vb6_BSTR_FromStr(L"B187Good") : vb6_BSTR_FromStr(L"Nothing"))',
        '(((tx) != NULL) ? vb6_BSTR_FromStr(L"B187Name") : vb6_BSTR_FromStr(L"Nothing"))')
    # 闸门那一问的两侧同站同台 (tests\b189_gate, 两份声明只差"这个类有没有被谁 Implements"):
    # 没被 implements 的那一枚照折 (正针), 被 implements 的那一枚**一口都不许折** (反针) —— 视图那一头
    # VB6 答的是实体真身类名, 按声明折就是把接口名当成对象的名字。
    # ⚠ 这份夹具只发码、不进 cl: 接口档变量进 Variant 期望的那一站今天交的是**整枚视图结构体**
    #   (vb6_iface_X 是 {vtbl,obj} 的值类型, _Generic 落 default ⇒ vb6_VariantObject(结构体) = cl C2172),
    #   两台都一样 —— 那一格是独立的缺陷, 已另立任务 (#407), 本刀不并批。
    Test-EmitcShape "b189_gate_plain_class_folds" @("$Tests\b189_gate\B189g.vbp") @(
        '(((m) != NULL) ? vb6_BSTR_FromStr(L"B189Impl") : vb6_BSTR_FromStr(L"Nothing"))')
    Test-EmitcAbsent "b189_gate_interface_view_not_folded" @("$Tests\b189_gate\B189g.vbp") @(
        '(((o) != NULL) ? vb6_BSTR_FromStr(L"B189Iface")')
    # 第四道闸 = 实参是整枚槽 ⇒ 那是运行期的问句。F4 与 F3 **同名 (Value) 而声明档不同**:
    # 一枚 As 工程类 (要折)、一枚 As Variant (不许折)。这一双钉的就是"按名那张类表会跨过程漏"
    # —— 实物 = 本刀护栏那台 A/B 上唯一一处真语料移动 (VBFlexGrid.ctl 的 `ByVal Value As Variant`
    # 被另一过程同名的 `As IVBFlexDataSource` 折成了常量, `TypeName(Value) = "ImageList"` 变恒假)。
    # 第八十三刀: String 目标的守卫改成「先算进临时量 BSTR _avN、再按序号决定写不写」⇒ 右值那一行
    # 从 `AssignMove(&目标, <右值>)` 变成 `BSTR _avN = (<守卫>) ? (<右值>) : NULL;`。针拆两截钉同一件事:
    # ① 右值原样在场 (不许折成常量 —— 这就是本条用例的靶子); ② 目标吃的是那枚临时量。
    # 第一百二十四刀 (§11.106): 只读谓词的实参已改按**借用档**装箱 (不必要的 AddRef 漏引用),
    # 形状从 `vb6_VariantFromValue(Value)` 变成 `vb6_VariantBorrowFromValue(Value)`。本条用例
    # 钉的是「不许折成常量」那一面 (不是装箱函数名), 故按实测换名 —— 证据: `.temp/k124/ab`
    # 四份夹具把借用档改回原名后与基线产物逐字节相同。
    Test-EmitcShape "b189_gate_same_name_slot_pair" @("$Tests\b189_gate\B189g.vbp") @(
        '? ((((Value) != NULL) ? vb6_BSTR_FromStr(L"B189Impl") : vb6_BSTR_FromStr(L"Nothing"))) : NULL;',
        'vb6_BSTR_AssignMove(&vb6_ret_F4, _av',
        '? (vb6_TypeName(vb6_VariantBorrowFromValue(Value))) : NULL;',
        'vb6_BSTR_AssignMove(&vb6_ret_F3, _av')

    # 账 #305 #408 (第八十九刀第五试): 按名那张类表 (knownClassVars_) 全程不清空, 于是**上一过程**
    # 里 `ByVal Item As <工程类>` 登记的 "item" 会替**本过程**那枚 `ByVal Item As Object` 答题。两形病灶
    # (夹具 tests\b190_scope, 两台实测): ① 成员读发成 `Item->Alpha` 而这枚形参的 C 类型是 void* =
    #   cl C2223, 整棵工程压根编不出 exe (改前两台都 rc=1 且无产物); ② 第八十八刀把 TypeName(Thing)
    #   折成了上一过程的类名常量。
    # 修法两半同批: 读侧否决 (procObjectFormals_ 那一问排在按名的表与符号表退路**之前**, 治折叠那一形)
    # 再 + 形参遮蔽那一站把表里那条撤掉 (治成员读那一形, 形状照仓里现成的 UDT 形参那一格); 撤表要有底 =
    # moduleClassVars_ 那份**模块级**快照每张过程入口恢复一次, 否则后面过程里同名模块级类变量的原生
    # 字段读会跟着掉 (P5 与上面那枚 Thing->Alpha 针钉的就是这一条)。
    Test-EmitcShape "b190_object_formal_goes_late" @("$Tests\b190_scope\B190.vbp") @(
        'vb6_BSTR_AssignMoveIfOk(&vb6_ret_ShadowParam, vb6_ComGetStringProp(Item, L"Alpha"), _e',
        'vb6_BSTR_AssignMoveIfOk(&vb6_ret_UsesObj, vb6_ComGetStringProp(Thing, L"Alpha"), _e',
        'vb6_BSTR_Assign(&vb6_ret_UsesModuleVar, Thing->Alpha  /* class var .Alpha field */);')
    Test-EmitcAbsent "b190_object_formal_keeps_no_stale_class_answer" @("$Tests\b190_scope\B190.vbp") @(
        'vb6_ret_ShadowParam, Item->Alpha',
        'vb6_ret_UsesObj, Thing->Alpha',
        '(((Thing) != NULL) ? vb6_BSTR_FromStr(L"B190A")')
    # 第八十三刀: 同上 —— 右值挪进临时量行, 针改成「这枚形参的 TypeName 仍在运行期算」+「目标吃临时量」。
    # 第一百二十四刀 (§11.106): 同上, 装箱函数名按实测换成借用档 (物体档那一枚 AddRef
    # 原先无主 —— TypeName 那条链的 D2 term=0 就出在这里)。
    Test-EmitcShape "b190_typename_of_object_formal_stays_runtime" @("$Tests\b190_scope\B190.vbp") @(
        '? (vb6_TypeName(vb6_VariantBorrowFromValue(vb6_VariantBorrowFromValue(Thing)))) : NULL;',
        'vb6_BSTR_AssignMove(&vb6_ret_TnShadow, _av')
    # 两台真跑只钉 VB6 也答得出的那五条: P1/P2 = 类形参照旧早绑定 (负条件, 否决不许过界),
    # P5 = 模块级同名变量没被撤走, P6 = 折叠那一支的 NULL 头, DONE = 进程活着。
    # P3/P4/P7-P12 今天交空串与 "Object" —— 那不是本刀的靶子, 是 #412 (Type=Exe 工程里 Set 工程实例
    # 进 Object 槽从不发包器 ⇒ Object 那一路晚绑定全落空) 的读数, 故意不钉成针。
    $b190Needles = @("C3ProbeB190-P1-classparam=A1", "C3ProbeB190-P2-classparamB=B2",
                     "C3ProbeB190-P5-modulevar=A1", "C3ProbeB190-P6-typename-nothing=Nothing",
                     "C3ProbeB190-DONE")
    Test-Vbp 'b190_object_formal_scope' "$Tests\b190_scope\B190.vbp" $b190Needles
    Test-Vbp 'b190_object_formal_scope_x86' "$Tests\b190_scope\B190.vbp" $b190Needles -Arch "x86"

    # 账 #305 #412 (第一百二十五刀): `Type=Exe` 工程里 `Set <工程类实例>` 进 **Object 槽**
    # 这一条以前在册为缺口 (「从不发包器 ⇒ Object 那一路的晚绑定调用全落空」)。
    # 第一百二十二〜一百二十四刀把装箱站/包装器归属/谓词实参收拾完之后, 它已经不是缺口了:
    # 本夹具在两条架构上都读到 P1/P3=类名 (包器身上问了类名), P2=22 / P4=23 (晚绑定 Set+Get
    # 真进了实例), P5/P6 证明拆掉 Object 槽那一枚不影响 typed 变量那一枚 (借用型包装器),
    # TERM=23 只在最后一枚 `Set a = Nothing` 之后打一次。
    # 探针来历: `.temp/k125` (VJ x86 / B412 x86+x64 六臂读数逐字相同)。
    $b412Needles = @("C3ProbeB412-P1=B412Item", "C3ProbeB412-P2=22",
                     "C3ProbeB412-P3=B412Item", "C3ProbeB412-P4=23",
                     "C3ProbeB412-P5=23", "C3ProbeB412-P6=23",
                     "C3ProbeB412-TERM=23", "C3ProbeB412-DONE")
    Test-Vbp 'b412_objslot_latebind' "$Tests\b412_objslot\B412ObjSlot.vbp" $b412Needles
    Test-Vbp 'b412_objslot_latebind_x86' "$Tests\b412_objslot\B412ObjSlot.vbp" $b412Needles -Arch "x86"

    # 账 #305 §11.108 (第一百二十六刀): 标准模块的 `Public gObj As Object` 跨模块那一臂。
    # 本刀在跨模块登记站加了一条闸 (类模块的 Public 字段不进 knownObjectVars_),
    # 这夹具钉的是闸的**上限**: 标准模块的 Object 全局仍然要进晚绑定集合, 消费模块里
    # `gObj.Seed = 8` 发 vb6_ComSetProp / 读回 8, 不许因为是闸就一并放过。
    $b126Needles = @("C3ProbeB126-A1=B126Item", "C3ProbeB126-A2=8", "C3ProbeB126-DONE")
    Test-Vbp 'b126_crossmod_objglobal' "$Tests\b126_crossmod_objglobal\B126ObjGlobal.vbp" $b126Needles
    Test-Vbp 'b126_crossmod_objglobal_x86' "$Tests\b126_crossmod_objglobal\B126ObjGlobal.vbp" $b126Needles -Arch "x86"

    # 账 #305 §11.109 (第一百二十七刀): 腿④ 的第四档 —— 局部泛对象槽 (`Dim o As Object`)。
    # 修前这一格压根不在 slotsToRelease_ 里: 过程里现造现丢, 包装器与它握着的那一枚类引用一起漏,
    # 循环三次一枚 Terminate 不打。修后甲=3 / 丙再 +1 = 4; 乙是反面证人 (For Each 循环变量
    # 每一轮由循环自己写, 出口不许退) ⇒ 容器里那一枚还活着。
    $b127Needles = @("C3ProbeB127-A1-terms=3", "C3ProbeB127-A2-live=B127Item",
                     "C3ProbeB127-A3-terms=4", "C3ProbeB127-DONE")
    Test-Vbp 'b127_objlocal_scope_exit' "$Tests\b127_objlocal_scope\B127ObjLocal.vbp" $b127Needles
    Test-Vbp 'b127_objlocal_scope_exit_x86' "$Tests\b127_objlocal_scope\B127ObjLocal.vbp" $b127Needles -Arch "x86"
    # 发码两面: 正 = 出口那一发真在 (泛对象档专属注释); 反面 = `oEach` 那一格不许有。
    Test-EmitcShape 'b127_objlocal_exit_release_shape' @(
        "$Tests\b127_objlocal_scope\B127ObjLocal.vbp") @(
        'vb6_ReleaseObject((void**)&o);  /* 账 #305 (甲) 腿④ 泛对象档: scope-exit release')
    Test-EmitcAbsent 'b127_each_loop_var_never_gets_exit_release' @(
        "$Tests\b127_objlocal_scope\B127ObjLocal.vbp") @(
        'vb6_ReleaseObject((void**)&oEach)')

    # 账 #305 §11.110 (第一百二十八刀): 晚绑定实参打包后的「内容」放手。
    # 打包函交出的是堆上自造的 VARIANT: 结构体 free 之前内容得问 VariantClear。
    # 修前宿主对象那一岔 (内建 Collection 走 vb6_Host_Call) 与 vb6_ComSetPropArg 两处
    # 只 free 结构体 ⇒ 每发实参漏一枚引用, 元素到 Remove 也退不到 0。
    # 甲 = 宿主那岔 (Collection.Add + Remove), 乙 = 真 IDispatch 那岔 (d("k") = o + Remove)。
    $b128Needles = @("C3ProbeB128-A1-terms=1", "C3ProbeB128-A2-terms=2", "C3ProbeB128-DONE")
    Test-Vbp 'b128_argpack_release' "$Tests\b128_argpack_release\B128ArgPack.vbp" $b128Needles
    Test-Vbp 'b128_argpack_release_x86' "$Tests\b128_argpack_release\B128ArgPack.vbp" $b128Needles -Arch "x86"
    # 账 #305 §11.111 (第一百二十九刀): 内建 Collection 的**载体寿命**。
    # 载体是 calloc 的一枚指针, 而 Set 那对出口 (vb6_ComAddRefDispatch / vb6_ReleaseObject)
    # 都先问 vb6_ComIsDispatchable —— 宿主对象一律不可分派 ⇒ 两个出口双双空跑。
    # 修前三条岔的 terms 全 0 (载体既不拆、元素也不出厂)。
    #   A1 = Set Nothing 两枚元素一起出厂; A2 = 重新赋值丢掉旧载体 (1) + 末了 Nothing (1);
    #   B  = 两枚槽指同一枚载体 —— 反面证人: 退掉一枚槽不许拆, 最后一枚槽才拆。
    #   C  = 集合套集合: 包进包装器的那一份引用护着载体, inner 置 Nothing 后仍可用。
    $b129Needles = @(
        "B129-A-count=2", "B129-A1-terms=2", "B129-A2-terms=4",
        "B129-B-alive=1", "B129-B-terms=5",
        "B129-C-inner=1", "B129-DONE")
    Test-Vbp 'b129_coll_carrier_lifetime' "$Tests\b129_coll_lifetime\B129Coll.vbp" $b129Needles
    Test-Vbp 'b129_coll_carrier_lifetime_x86' "$Tests\b129_coll_lifetime\B129Coll.vbp" $b129Needles -Arch "x86"

# 账 #305 §11.112（第一百三十刀）：腿④ 宿主类局部档 —— `Dim c As New Collection` 出作用域那一句。
# 反面证人两条：从字段借来的局部（出口只退自己那一份）、Static 槽（跨调用活着，不许放手）。
$b130Needles = @(
"B130-E1-count=1", "B130-E2-terms=1",
"B130-A1-count=1", "B130-A2-field=1",
"B130-S1-count=1", "B130-S2-terms=1",
"B130-DONE")
Test-Vbp 'b130_hostlocal_scope' "$Tests\b130_hostlocal_scope\B130Scope.vbp" $b130Needles
Test-Vbp 'b130_hostlocal_scope_x86' "$Tests\b130_hostlocal_scope\B130Scope.vbp" $b130Needles -Arch "x86"

# 账 #305 §11.113（第一百三十一刀）：腿④ 宿主类局部档第二格 —— `Dim dc As Dictionary` 出作用域那一句。
# 三条反面证人：从字段借的局部、Static 槽、局部交给字段之后不许把字段手里的东西带走。
$b131Needles = @(
"B131-E1-count=1", "B131-E2-terms=1",
"B131-A1-count=1", "B131-A2-field=1",
"B131-S1-count=1", "B131-O1-alive=1", "B131-Z-terms=3",
"B131-DONE")
Test-Vbp 'b131_dict_local_scope' "$Tests\b131_dict_local_scope\B131Dict.vbp" $b131Needles
Test-Vbp 'b131_dict_local_scope_x86' "$Tests\b131_dict_local_scope\B131Dict.vbp" $b131Needles -Arch "x86"

# 账 #305 §11.114（第一百三十二刀）：腿④ 第三档 —— 类型化 COM 接口局部（`vb6_ComIface_I<X>*`）
# 出作用域那一句。三条反面证人：从字段借、Static 槽、局部交给字段；另加一枚真外部服务器 (scrrun)。
$b132Needles = @(
"B132-A1-count=1", "B132-A2-terms=1",
"B132-C1-count=1", "B132-C2-terms=2",
"B132-F1-count=1", "B132-F2-field=1",
"B132-S1-count=1", "B132-S2-terms=2",
"B132-K1-alive=1", "B132-Z-terms=4",
"B132-X1-name=win.ini", "B132-DONE")
Test-Vbp 'b132_typedcom_local_scope' "$Tests\b132_typedcom_local_scope\B132Typed.vbp" $b132Needles
Test-Vbp 'b132_typedcom_local_scope_x86' "$Tests\b132_typedcom_local_scope\B132Typed.vbp" $b132Needles -Arch "x86"

# 账 #305 §11.115（第一百三十三刀）：`With` 自己造的那一枚载体（`With New Collection` /
# `With CreateObject(...)`）在 `End With` 放手。三条反面证人：字段借的、局部借的、工程类 `New`（在册）。
$b133Needles = @(
"B133-A1-count=1", "B133-A2-terms=1",
"B133-B1-count=1", "B133-B2-terms=2",
"B133-C1-count=1", "B133-C2-terms=2",
"B133-D1-count=2", "B133-D2-terms=2",
"B133-E1-tag=11", "B133-E2-terms=3",
"B133-Z-terms=3", "B133-DONE")
Test-Vbp 'b133_with_carrier_scope' "$Tests\b133_with_carrier_scope\B133Carr.vbp" $b133Needles
Test-Vbp 'b133_with_carrier_scope_x86' "$Tests\b133_with_carrier_scope\B133Carr.vbp" $b133Needles -Arch "x86"

# 账 #305 §11.116（第一百三十四刀）：`With New …` 体内 `Exit Sub/Function` 那几条 goto 口
# 先把本块自己造的那一枚放手。反面证人：With <字段> 里 Exit（借用型，不许退）+ 嵌套两层。
$b134Needles = @(
"B134-A1-count=1", "B134-A2-terms=1",
"B134-F1-count=1", "B134-F2-terms=2",
"B134-G1-count=1", "B134-G2-terms=2",
"B134-H1=7", "B134-H2-terms=3",
"B134-I2-terms=5", "B134-Z-terms=5", "B134-DONE")
Test-Vbp 'b134_with_exit_scope' "$Tests\b134_with_exit_scope\B134Carr.vbp" $b134Needles
Test-Vbp 'b134_with_exit_scope_x86' "$Tests\b134_with_exit_scope\B134Carr.vbp" $b134Needles -Arch "x86"

# 账 #305 §11.117（第一百三十五刀）：`With New <工程类>` 的载体在块尾 / Exit 出块时放手
# （类自己的 vb6_cls_X_Release 那一档）。反面证人：字段借来的实例、局部借来的实例 + Exit。
$b135Needles = @(
"B135-A1-tag=11", "B135-A2-terms=1",
"B135-B1-tag=22", "B135-B2-terms=2",
"B135-C1-tag=33", "B135-C2-terms=2",
"B135-E1-tag=44", "B135-E2-terms=2",
"B135-Z-terms=2", "B135-D1-field=44", "B135-DONE")
Test-Vbp 'b135_with_class_carrier' "$Tests\b135_with_class_carrier\B135Carr.vbp" $b135Needles
Test-Vbp 'b135_with_class_carrier_x86' "$Tests\b135_with_class_carrier\B135Carr.vbp" $b135Needles -Arch "x86"

# 账 #305 §11.118（第一百三十六刀）：`With <工程函数>()` 的载体在块尾 / Exit 出块时放手。
# 被调方的返回槽被腿④ 排除在出口放手之外 ⇒ 那一枚引用是交回给调用方的，With 临时量是它的主人。
# 反面证人：字段借来的集合、局部借来的集合（借来的一枚一枚都不能退）。
$b136Needles = @(
"B136-A1-count=1", "B136-A2-terms=1",
"B136-B1-count=1", "B136-B2-terms=2",
"B136-C1-count=2", "B136-C2-terms=2",
"B136-D1-count=3", "B136-D2-terms=2",
"B136-Z-terms=2", "B136-DONE")
Test-Vbp 'b136_fnret_carrier' "$Tests\b136_fnret_carrier\B136Fn.vbp" $b136Needles
Test-Vbp 'b136_fnret_carrier_x86' "$Tests\b136_fnret_carrier\B136Fn.vbp" $b136Needles -Arch "x86"

# 账 #305 §11.120（第一百三十八刀）：`Resume Next` 在块内的落点位置——回到出错语句的下一条，
# 与嵌套深浅无关（以前只有过程顶层发 resume 点，块内 `Resume Next` 落到块尾之后，
# 块内剩下的语句与块尾那句放手一并被跳过）。
# A 路原先是 §11.119 的在册边界（handler 里一句 Resume 都没有）；§11.119 落码后由落点名册
# 关掉（A2 0 -> 1），B/C 两路的累计数随之上移。
$b137Needles = @(
"B137-A1-count=1", "B137-A2-terms=1",
"B137-B1-count=1", "B137-B1b-after-error", "B137-B2-terms=2",
"B137-C1-count=1", "B137-C1c-after-error", "B137-C2-terms=3",
"B137-Z-terms=3", "B137-DONE")
Test-Vbp 'b137_resume_in_block' "$Tests\b137_resume_in_block\B137Res.vbp" $b137Needles
Test-Vbp 'b137_resume_in_block_x86' "$Tests\b137_resume_in_block\B137Res.vbp" $b137Needles -Arch "x86"

# 账 #305 §11.119（第一百三十九刀）：错误落点的活载体名册 —— 只在"本过程一句 Resume 都没有"时
# 启用（那种 handler 回不到块内，落点可以逐枚放掉）。
# C 路是反面证人：借来的（模块字段）那一枚落点一枚都不许动，handler 里仍能读 gColl.Count。
$b138Needles = @(
"B138-A1-count=1", "B138-A2-terms=1",
"B138-B1-count=1", "B138-B2-terms=2",
"B138-C1-count=2", "B138-C2-count=2", "B138-C3-terms=2",
"B138-D2-terms=4",
"B138-E1-count=1", "B138-E2-terms=5",
"B138-Z-terms=5", "B138-Z-count=2", "B138-DONE")
Test-Vbp 'b138_handler_landing' "$Tests\b138_handler_landing\B138Res.vbp" $b138Needles
Test-Vbp 'b138_handler_landing_x86' "$Tests\b138_handler_landing\B138Res.vbp" $b138Needles -Arch "x86"

# 账 #305 §11.119 八.3（第一百四十刀）：出错语句是块内**最后一条** + handler Resume Next。
# 修前落点落到块外，块尾那句放手被跨过（A2/B2 = 0）；补点必须落在放手**之前**，
# 否则 Resume Next 跳过去时把清理一起跳过。C 路对照（末句之后还有一句）不动；
# D 路反面证人：借来的那一枚块尾没有清理可跳，handler 里仍能读 gColl.Count。
$b139Needles = @(
"B139-A2-terms=1", "B139-B2-terms=2",
"B139-C1-after-error", "B139-C2-terms=3",
"B139-D2-count=2",
"B139-Z-terms=3", "B139-Z-count=2", "B139-DONE")
Test-Vbp 'b139_blocktail_resume' "$Tests\b139_blocktail_resume\B139Res.vbp" $b139Needles
Test-Vbp 'b139_blocktail_resume_x86' "$Tests\b139_blocktail_resume\B139Res.vbp" $b139Needles -Arch "x86"

# 账 #305 §11.116 五（第一百四十一刀）：`GoTo` 跳出 With 块时，本块自己造的载体要先退。
# 跳出去之后块尾那句放手永远跑不到。C 路对照（标签就在本块体内）一枚都不退；
# E 路反面证人：借来的那一枚不许动。
$b140Needles = @(
"B140-A2-terms=1", "B140-B2-terms=3",
"B140-C1-terms=3", "B140-C2-terms=4",
"B140-D2-terms=5", "B140-E2-count=2",
"B140-Z-terms=5", "B140-Z-count=2", "B140-DONE")
Test-Vbp 'b140_goto_out_with' "$Tests\b140_goto_out_with\B140Res.vbp" $b140Needles
Test-Vbp 'b140_goto_out_with_x86' "$Tests\b140_goto_out_with\B140Res.vbp" $b140Needles -Arch "x86"

# 账 #305 §11.119 四.4（第一百四十二刀）：工程类载体进错误落点名册 ——
# 名册槽里只有 `void**`，落点分不出类名，所以登记时把类自己的 `vb6_cls_X_Release`
# 地址一并存进 `_vb6_ownRel[k]`。C 路反面证人：借来的那一帧不进名册。
$b141Needles = @(
"B141-A1-terms=1", "B141-B1-terms=3",
"B141-C1-count=2", "B141-D1-terms=5",
"B141-Z-terms=5", "B141-Z-count=2", "B141-DONE")
Test-Vbp 'b141_roster_class' "$Tests\b141_roster_class\B141Res.vbp" $b141Needles
Test-Vbp 'b141_roster_class_x86' "$Tests\b141_roster_class\B141Res.vbp" $b141Needles -Arch "x86"

# 账 #305 §11.124（第一百四十三刀）：`With <对象>.<Property Get>` 交回的那一枚也归 With。
# B 路反面证人：对象**字段**（`With gBox.Bare`）只是借，块尾一枚不许退，之后还要读得出来。
$b142Needles = @(
"B142-A2-terms=1", "B142-B2-tag=2",
"B142-C1-terms=2", "B142-D1-terms=3",
"B142-Z-terms=3", "B142-DONE")
Test-Vbp 'b142_propget_with' "$Tests\b142_propget_with\B142Res.vbp" $b142Needles
Test-Vbp 'b142_propget_with_x86' "$Tests\b142_propget_with\B142Res.vbp" $b142Needles -Arch "x86"

# 账 #305 §11.126（第一百四十五刀）：`With <晚绑定对象>.<属性>` 交回的引用归 With。
# 前置：第一百四十四刀先把桥的账量清楚（一次读数多交两枚），本刀把桥对平（适配器转移 +
# 服务端清 tmpRet），一次读数恰好交出 1 枚 —— 四口这才有可判红的读数。
# B 路反面证人：交回的是模块级共用实例，退自己那一枚之后它必须还活着（B2-terms 不前移）。
$b144Needles = @(
"B144-A2-terms=1", "B144-B2-tag=8", "B144-B2-terms=1",
"B144-C1-terms=2", "B144-D1-terms=3", "B144-E1-terms=4",
"B144-Z-terms=4", "B144-Z-tag=8", "B144-DONE")
Test-Vbp 'b144_late_with_prop' "$Tests\b144_late_with_prop\B144Res.vbp" $b144Needles
Test-Vbp 'b144_late_with_prop_x86' "$Tests\b144_late_with_prop\B144Res.vbp" $b144Needles -Arch "x86"

# 账 #305 §11.127（第一百四十六刀）：`Set x = <晚绑定对象>.<属性>` 交回的引用归槽。
# 桥在 §11.126 已对平 ⇒ 一次读数恰好交出 1 枚；setlet 站那一步多余的 claim 撤掉之后:
#   A 新造实例: Set Nothing 后恰好 Terminate 一次
#   B 反面证人: 交回模块级共用实例, 退读数那一枚之后它仍活 (tag=7, terms 不增)
#   C 反方向的证人: `Set d = c` 是裸槽拷贝 (那一枚 claim 必须留着) ⇒ Set c = Nothing 之后
#     实例仍活 (C1-alive=0), 直到 Set d = Nothing 才 Terminate (C2-terms=1)
$b146Needles = @(
"B146-A1-terms=1", "B146-B1-tag=7", "B146-B2-terms=0",
"B146-C1-alive=0", "B146-C2-terms=1",
"B146-Z-terms=2", "B146-Z-made=3", "B146-DONE")
Test-Vbp 'b146_set_late_prop' "$Tests\b146_set_late_prop\B146Res.vbp" $b146Needles
Test-Vbp 'b146_set_late_prop_x86' "$Tests\b146_set_late_prop\B146Res.vbp" $b146Needles -Arch "x86"

# 账 #305 §11.128（第一百四十七刀）：`Set <晚绑定对象>.<属性> = <对象>` 的写口。
# 改前 Get/Set 各拿一枚 dispid + 服务端 PUTREF 撞不上 `wFlags & PUT` ⇒ 写静默无效。
#   W1/W2: 写进去之后 gHold 持有, 清 gHold 才 Terminate
#   W3: 同一槽覆写两次, 清空之后恰好 2
#   W4: 写 Nothing 不取引用
#   R1..R3: 同名 Let/Get、普通 Sub、带参 Function 三条反而证人
#   R4/R5: 写进去的再用 Get 读回 (那一枚归调用方, 见 §11.127)
$b147Needles = @(
"B147-W0-made=1", "B147-W1-terms=0", "B147-W2-terms=1",
"B147-W3-terms=2", "B147-W4-terms=2",
"B147-R1-num=41", "B147-R2-num=42", "B147-R3-tag=0",
"B147-R4-terms=2", "B147-R5-terms=2",
"B147-Z-made=3", "B147-DONE")
Test-Vbp 'b147_setref_putref' "$Tests\b147_setref_putref\B147Res.vbp" $b147Needles
Test-Vbp 'b147_setref_putref_x86' "$Tests\b147_setref_putref\B147Res.vbp" $b147Needles -Arch "x86"

# 账 #305 §11.129（第一百四十八刀）：服务端 getter 适配器的**本类返回**那一档。
# 改前 `Property Get Self As B148Box`（返回类型 = 所在类自己）被当整数交出去（VT_I4, 指针截断）。
#   A2: 本类返回交回的就是那枚对象（改前 = Nothing）
#   A3: 清 s 之后 o 仍可用（交回的那一枚归调用方, 见 §11.126）
#   B2/B3: 异类返回是对照组, 收放照样对得上
#   C2/C3: As Object 返回同样坏（改前也是 VT_I4）, 且交回的确实是写进去那一枚
#   Z:  box 那一格停在 0 = 在册的那一枚残留（`Set Self = Me` 在返回槽上 claim 的, 另一把尺）
$b148Needles = @(
"B148-A2-self-tag=5", "B148-A3-tag=6",
"B148-B2-fresh-tag=11", "B148-B3-item-terms=1",
"B148-C2-held-tag=77", "B148-C3-item-terms=2",
"B148-Z-box-terms=0", "B148-Z-item-made=2", "B148-Z-item-terms=2", "B148-DONE")
Test-Vbp 'b148_selfcls_return' "$Tests\b148_selfcls_return\B148Res.vbp" $b148Needles
Test-Vbp 'b148_selfcls_return_x86' "$Tests\b148_selfcls_return\B148Res.vbp" $b148Needles -Arch "x86"

# 账 #305 §11.130（第一百四十九刀）：`Set <晚绑定 o>.<Child>.<Prop> = <对象>` 的两槽串位。
# 改前发码 `prop_set_<P>(o, vb6_ComGetObjectProp(o, L"Child"))` —— 接收者写成裸 o、值写成 o.Child；
# 首读就 438（量具实测）。改后 `vb6_ComSetRef(vb6_ComGetObjectProp(o, L"Child"), L"Held", it)`。
#   A1: 根对象自己的 Held 仍是空（没写到根上）
#   A2/A3: 子对象上写的确实是 it 那一枚（改 h.Tag 后 it.Tag 跟着变）
#   Z:  box = 2（根 + 子都 Terminate）。本夹具里的嵌套读链 `Set h1 = o.Child.Held` 由 §11.132
#       对平，所以这一行从 1 变 2；item 那枚由 §11.133 对平（0→1）
$b149Needles = @(
"B149-A1-root-held=empty", "B149-A2-child-held=B149Item", "B149-A3-tag=9",
"B149-C1-item-terms=0", "B149-Z-box-terms=2", "B149-Z-item-made=1",
"B149-Z-item-terms=1", "B149-DONE")
Test-Vbp 'b149_chain_write' "$Tests\b149_chain_write\B149Res.vbp" $b149Needles
Test-Vbp 'b149_chain_write_x86' "$Tests\b149_chain_write\B149Res.vbp" $b149Needles -Arch "x86"

# 账 #305 §11.131（第一百五十刀）：链写**接收者**那一枚临时引用。
# 改前 `vb6_ComSetRef(vb6_ComGetObjectProp(p, L"Child"), …)` —— 取回来的那一枚没人放，
# 中间那枚对象永不 Terminate（box-terms 1）；改后落 _rcvN、派发完即放（box-terms 2）。
#   A2: 写进去的确实是 it 那一枚
#   Z : 根 + 子都 Terminate = 2；Z-item 也 Terminate（§11.133: As Object 字段出厂放手）
$b150Needles = @(
"B150-A2-held-tag=9", "B150-C1-item-terms=0", "B150-Z-box-terms=2",
"B150-Z-item-made=1", "B150-Z-item-terms=1", "B150-DONE")
Test-Vbp 'b150_chain_recv_ref' "$Tests\b150_chain_recv_ref\B150Res.vbp" $b150Needles
Test-Vbp 'b150_chain_recv_ref_x86' "$Tests\b150_chain_recv_ref\B150Res.vbp" $b150Needles -Arch "x86"

# 账 #305 §11.132（第一百五十一刀）：链读**接收者**那一枚临时引用。
# 改前 `vb6_ComGetIntProp(vb6_ComGetObjectProp(p, L"Child"), L"Tag")` —— 接收者那枚没人放，
# 每多一层链漏一枚（box-terms 1）；改后接收者落 _rrvN、语句末放（box-terms 3）。
#   A2/B1: 嵌套对象读 / 嵌套标量读的值都对
#   C1: 两层链 `p.Child.Child.Tag` 的值
#   Z : 根 + 两级子对象都 Terminate = 3（改前 1）；Z-item 也 Terminate（§11.133）
$b151Needles = @(
"B151-A2-held-tag=7", "B151-B1-child-tag=99", "B151-C1-two-level-tag=99",
"B151-Y-box-made=3", "B151-Z-box-terms=3", "B151-Z-item-made=1",
"B151-Z-item-terms=1", "B151-DONE")
Test-Vbp 'b151_chain_read_ref' "$Tests\b151_chain_read_ref\B151Res.vbp" $b151Needles
Test-Vbp 'b151_chain_read_ref_x86' "$Tests\b151_chain_read_ref\B151Res.vbp" $b151Needles -Arch "x86"

# 账 #305 §11.133（第一百五十二刀）：`As Object` 字段出厂那一枚引用。
# 改前 `_Destroy` 只放类类型字段（`if (me->mChild) vb6_cls_X_Release(...)`），`As Object`
# 那一格整支不出现 ⇒ 字段里握着的实例永不走 Class_Terminate（改前 Z-items=0）。
#   A1: 写进字段、放掉局部变量之后仍被字段握着 = 0
#   Z : 放掉持有者之后 item Terminate = 1（改前 0）—— 本刀的判据
#   B1/B2: 裸实例 (Me) 进字段后出厂放手只清指针（Fix 191 判据），不崩
$b152Needles = @(
"B152-A1-items=0", "B152-A2-held-tag=7", "B152-Z-items=1",
"B152-B1-self-nothing=False", "B152-B2-ok", "B152-DONE")
Test-Vbp 'b152_object_field_teardown' "$Tests\b152_object_field_teardown\B152Res.vbp" $b152Needles
Test-Vbp 'b152_object_field_teardown_x86' "$Tests\b152_object_field_teardown\B152Res.vbp" $b152Needles -Arch "x86"

# 账 #305 §11.134（第一百五十三刀）：`As Variant` 字段的两站 —— 读出去那一枚要取引用,
# 出厂那一站要清槽。
# 改前: `V = mV` 发 `Clear + vb6_VariantFromValue(me->mV)`，而 `vb6_VariantFromValue` 对
# vb6_VARIANT 是 identity **浅拷贝** ⇒ 返回槽与字段**共用**同一个对象，
# `Set got = h.V` 之后 `Set got = Nothing` 就把字段还握着的那枚实例拆了（悬垂）。
#   A1: 写进槽、放掉局部变量后 item 仍被槽握着 = 0
#   A2: 槽里读得回
#   A3: 读回并放掉那一枚之后 item **仍然活著** = 0（改前 1 ← 本刀的判据之一）
#   Z : 放掉持有者 ⇒ 出厂清槽 ⇒ item Terminate = 1（改前就是 0 枚，因为早已被拆）
#   B : 槽里放标量/串，出厂清槽不许把它们弄坏（1 / 4）
#   C1: 两枚持有者各握一枚 ⇒ A(1) + C(1) = 2（改前 1：C 那一枚漏）
$b153Needles = @(
"B153-A1-terms=0", "B153-A2-held-tag=5", "B153-A3-terms=0", "B153-Z-terms=1",
"B153-B1-len=1", "B153-B2-len=4", "B153-C1-terms=2", "B153-DONE")
Test-Vbp 'b153_variant_field_teardown' "$Tests\b153_variant_field_teardown\B153Res.vbp" $b153Needles
Test-Vbp 'b153_variant_field_teardown_x86' "$Tests\b153_variant_field_teardown\B153Res.vbp" $b153Needles -Arch "x86"
# 账 #305 §11.135 (第一百五十四刀): 晚绑定属性写口的工程类实参。
# 调用点递的是**裸实例** (`vb6_ComSetRef(o, L"Item", it)`), 而 COM 适配器剥壳问的是
# `vb6_ComObject_GetInstance`（只认包装器, 其余答 NULL）⇒ 服务端形参收到 Nothing,
# 属性写静默丢掉整枚对象。改后问 `vb6_ComObject_UnboxVb6Instance`（非包装器原样交回）。
#   A: 早绑定写口对照（两条路径都必须存住）
#   B1/B2: 晚绑定 `Set o.Item = it` 之后 `ItemIsNothing=False` 且读回 11（改前 True / -1）
#   C1/C2: 放掉调用方那一枚后盒子还握着（False / 11）
#   Z: 盒子放手 ⇒ 字段出厂放手 ⇒ item Terminate = 1（改前也 1: 那一枚从没进过盒子）
$b154Needles = @(
"B154-A1-nothing=False", "B154-A2-held=11", "B154-B1-nothing=False", "B154-B2-held=11",
"B154-C1-nothing=False", "B154-C2-held=11", "B154-Z-terms=1", "B154-Z-made=1", "B154-DONE")
Test-Vbp 'b154_late_prop_set' "$Tests\b154_late_prop_set\B154Res.vbp" $b154Needles
Test-Vbp 'b154_late_prop_set_x86' "$Tests\b154_late_prop_set\B154Res.vbp" $b154Needles -Arch "x86"
# 账 #305 §11.136 (第一百五十五刀): `Set <工程类>.Prop = Nothing` 必须调 setter 传 NULL。
# 改前发成 `vb6_ReleaseObject((void**)(&(void*){vb6_B155Box_prop_get_Item(box)}))` ——
# 拿 getter 的返回值 (借来的槽指针, 没 AddRef) 去 Release: 属性没清空 + 多算一次引用。
#   P1: 置空后 ItemIsNothing=True (改前 False) ← 判据
#   P2: 晚绑定置空经 COM 派发 (对照, 两档都 True)
#   P3: 置空后再写还能存住 11
#   P4: 放掉调用方那一枚后盒子还握着 (False)
#   Z: 盒子放手 ⇒ item Terminate=1 (改前 0: 置空那一站把引用算坏了)
$b155Needles = @(
"B155-P1-held=11", "B155-P1-cleared=True", "B155-P2-cleared=True", "B155-P3-held=11",
"B155-P4-nothing=False", "B155-Z-terms=1", "B155-Z-made=1", "B155-DONE")
Test-Vbp 'b155_prop_set_nothing' "$Tests\b155_prop_set_nothing\B155Res.vbp" $b155Needles
Test-Vbp 'b155_prop_set_nothing_x86' "$Tests\b155_prop_set_nothing\B155Res.vbp" $b155Needles -Arch "x86"
# 账 #305 §11.137 (第一百五十六刀): 晚绑定读带类型的属性，已验证过的 BSTR 出口不许再套 CStr。
# `o.Held`（Property Get Held() As Long，o 是 Object）在**拼串/裸值**那一格发成
#   vb6_CStrLong(vb6_ComGetStringProp(o, L"Held"))
# —— 把 BSTR 指针当 int32_t（改前 x64 打 128849432、x86 打 14248540）。
#   Q1: 赋给 Long → ComGetIntProp（本来就对）
#   Q2: 参与算术 → ComGetIntProp
#   Q3: 与字面量比 → 对
#   Q4: 赋给 String 的 String 属性 → ComGetStringProp 直通
#   Q5: 拼串里的裸值 → 改前垃圾指针、改后 11 ← 判据
$b156Needles = @(
"B156-Q1=11", "B156-Q2=12", "B156-Q3=eq", "B156-Q4=hi", "B156-Q5=11", "B156-DONE")
Test-Vbp 'b156_late_typed_prop_read' "$Tests\b156_late_typed_prop_read\B156Res.vbp" $b156Needles
Test-Vbp 'b156_late_typed_prop_read_x86' "$Tests\b156_late_typed_prop_read\B156Res.vbp" $b156Needles -Arch "x86"
# 账 #305 §11.139 (第一百五十七刀): 声明为 Variant 的成员晚绑定读，按 VARIANT 读（保留真实 VT）。
# 改前 `n = o.V`（V 是 Property Get V() As Variant）发成
#   vb6_ChkLong(vb6_VariantToLong(vb6_ComGetIntProp(o, L"V")))
# —— 目标侧按 Variant 套 VariantToLong，读口却按目标档发 int ⇒ **C2440 编不过**。
#   L1/L2/L3: 读进 Long / 参与算术 / CStr —— 改前整份工程编不过
#   L4: 属性里揣着串时按 VB6 隐式转换取数 (42)
#   L5: 读进 Variant 的型别必须是服务端那一档 (8 = VT_BSTR) 且值对
$b158Needles = @(
"B158-L1=11", "B158-L2=12", "B158-L3=11", "B158-L4=42", "B158-L5=8/42", "B158-DONE")
Test-Vbp 'b158_late_variant_prop_read' "$Tests\b158_late_variant_prop_read\B158Res.vbp" $b158Needles
Test-Vbp 'b158_late_variant_prop_read_x86' "$Tests\b158_late_variant_prop_read\B158Res.vbp" $b158Needles -Arch "x86"
# 账 #305 §11.140 (第一百五十八刀): 成员声明为浮点/串档时，读口不与 consumer 各说一套。
# 改前三笔真账（B159Box: S As String = "101" / D As Double = 1.5）：
#   `d = o.S`  → `vb6_Dbl_AssignFromBSTR(&d, vb6_ComGetDoubleProp(...))` = **C2440**
#   `n = o.S + 1` → `vb6_CStrDbl(vb6_Val(vb6_ComGetIntProp(...)) + 1)` = **运行期 AV**
#   `n = o.D`  → `FltToLng(ComGetIntProp(...))` 先被 ChangeType 截断 = 1（VB6 要 2）
$b159Needles = @(
"B159-S1=101", "B159-S2=102", "B159-S3=101", "B159-S4=1.5", "B159-S5=2",
"B159-S6=8/101", "B159-S7=77", "B159-Z-terms=1", "B159-DONE")
Test-Vbp 'b159_late_decl_typed_read' "$Tests\b159_late_decl_typed_read\B159Res.vbp" $b159Needles
Test-Vbp 'b159_late_decl_typed_read_x86' "$Tests\b159_late_decl_typed_read\B159Res.vbp" $b159Needles -Arch "x86"
# 账 #305 §11.141 (第一百五十九刀): 晚绑定写进 Boolean 形参要有 CBool 那一步换算。
# 改前 `o.B = 7` 借 VT_I4 就地透传 ⇒ m_B 真的存 7，`n = box.B` 答 7（真 VB6 是 -1）。
#   W1~W4/W7/W8: 数值→Double、数值→String、串→Double、Double→Integer (2.5→2)、
#                串→Integer、Variant→Integer (9.75→10)
#   W5/W6: 数值→Boolean 存成 True、读回 Boolean 转 Long = -1
$b160Needles = @(
"B160-W1=2", "B160-W2=2", "B160-W3=3.5", "B160-W4=2", "B160-W5=True",
"B160-W6=-1", "B160-W7=42", "B160-W8=10", "B160-Z=2/3.5", "B160-DONE")
Test-Vbp 'b160_late_bool_arg' "$Tests\b160_late_bool_arg\B160Res.vbp" $b160Needles
Test-Vbp 'b160_late_bool_arg_x86' "$Tests\b160_late_bool_arg\B160Res.vbp" $b160Needles -Arch "x86"
# 账 #305 §11.142 (第一百六十刀): 窄整型形参的入站收窄要有溢出语义。
# 改前 Integer/Byte 借 VT_I4 就地透传 ⇒ `o.I = 40000` 静默存成 -25536（真 VB6 报错误 6且目标不变）。
$b161Needles = @(
"B161-I1=ok 4000", "B161-I2=err6 val=4000", "B161-I3=err6 val=4000",
"B161-Y1=ok 200", "B161-Y2=err6 val=200", "B161-L1=ok 2000000000", "B161-DONE")
Test-Vbp 'b161_narrow_arg_overflow' "$Tests\b161_narrow_arg_overflow\B161Res.vbp" $b161Needles
Test-Vbp 'b161_narrow_arg_overflow_x86' "$Tests\b161_narrow_arg_overflow\B161Res.vbp" $b161Needles -Arch "x86"
# 账 #305 §11.143 (第一百六十一刀): ByRef String 形参的出站回写 —— 改前按值打包，体里的赋值
# 落在我们的副本上，调用方变量原样不动（"hi" 而不是 "hi-ok"）。S4 是 ByVal 对照（不许回写），
# S5 是体里不改（串必须完好），S6 是空串进，S7 是同一夹具里数值那六档的对照。
$b162Needles = @(
"B162-S1=5/hi-ok", "B162-S2=3/new", "B162-S3=0/[]", "B162-S4=4/keep",
"B162-S5=4/loop", "B162-S6=3/-ok", "B162-S7=42", "B162-DONE")
Test-Vbp 'b162_byref_string_arg' "$Tests\b162_byref_string_arg\B162Res.vbp" $b162Needles
Test-Vbp 'b162_byref_string_arg_x86' "$Tests\b162_byref_string_arg\B162Res.vbp" $b162Needles -Arch "x86"
# 账 #305 §11.144 (第一百六十二刀): 引用形不只裸标识符 —— 数组元素 / 类字段 / With 成员。
# A6 是属性读（不可取址，仍按值 —— 在册），A8 是同一个元素连发两次（回写后槽仍是能用的串）。
$b163Needles = @(
"B163-A1=la-ok", "B163-A2=ma-ok", "B163-A3=new", "B163-A4=fs-ok",
"B163-A5=ws-ok", "B163-A6=pt", "B163-A7=mg-ok", "B163-A8=tw-ok-ok", "B163-DONE")
Test-Vbp 'b163_byref_addr' "$Tests\b163_byref_addr\B163Res.vbp" $b163Needles
Test-Vbp 'b163_byref_addr_x86' "$Tests\b163_byref_addr\B163Res.vbp" $b163Needles -Arch "x86"
# 账 #305 §11.145 (第一百六十三刀): 数值五档 / Boolean 的引用形也认数组元素与类字段。
# N12 是 Byte（无 UI1 那一档，仍按值）、N13 是属性读（不可取址，仍按值），两条都是在册的负对照；
# N10/N11 是要分清 `int16_t` 既是 Integer 也是 Boolean 的那两格（档靠声明表）。
$b164Needles = @(
"B164-N1=11", "B164-N2=21", "B164-N3=31", "B164-N4=41", "B164-N5=51",
"B164-N6=61", "B164-N7=71.5", "B164-N8=81.5", "B164-N9=90.5",
"B164-N10=True", "B164-N11=True", "B164-N12=7", "B164-N13=6", "B164-N14=2", "B164-DONE")
Test-Vbp 'b164_byref_numeric_addr' "$Tests\b164_byref_numeric_addr\B164Res.vbp" $b164Needles
Test-Vbp 'b164_byref_numeric_addr_x86' "$Tests\b164_byref_numeric_addr\B164Res.vbp" $b164Needles -Arch "x86"

# 账 #305 §11.146 (第一百六十四刀): Byte / Currency / Date 三档的引用形。
# C1 是货币**数组元素** —— 在册欠项 (标量 double 值语义 vs 元素 int64 存法)，仍按值。
# 账 #305 §11.153 (第一百七十一刀): C2/C3 现在打出真值 (21.25/31.25) —— 改前 Currency 的
# 类字段/模块级变量在拼串里走 vb6_CStrLong 被截成 21/31。C1 (数组元素) 仍截 —— 表示不一致
# 那一格在册。
$b165Needles = @(
"B165-Y1=7", "B165-Y2=7", "B165-Y3=7",
"B165-C1=10", "B165-C2=21.25", "B165-C3=31.25",
"B165-T1=ok", "B165-T2=ok", "B165-T3=ok",
"B165-Y4=7", "B165-DONE")
Test-Vbp 'b165_byref_byte_cur_date' "$Tests\b165_byref_byte_cur_date\B165Res.vbp" $b165Needles
Test-Vbp 'b165_byref_byte_cur_date_x86' "$Tests\b165_byref_byte_cur_date\B165Res.vbp" $b165Needles -Arch "x86"

# 账 #305 §11.147 (第一百六十五刀): 属性读当 ByRef 实参的读-改-写。
# 真 VB6 不递属性本身 (没地址)，而是「拷临时量 → 递地址 → 回来经 Let 写回」。
# P1/P2 = 同一格连发两次 (每次都该在**已经写回**的值上再走一步)；
# P8 / Q3 从第一百六十七刀 (§11.149) 起是正例了: String 属性也走读-改-写。
$b166Needles = @(
"B166-P1=41", "B166-P2=42", "B166-P3=21", "B166-P4=31.5",
"B166-P5=7", "B166-P6=True", "B166-P7=2020,1,3",
"B166-P8=abcd", "B166-P9=xyz",
"B166-Q1=41", "B166-Q2=31.5", "B166-Q3=abcd", "B166-DONE")
Test-Vbp 'b166_prop_byref' "$Tests\b166_prop_byref\B166Res.vbp" $b166Needles
Test-Vbp 'b166_prop_byref_x86' "$Tests\b166_prop_byref\B166Res.vbp" $b166Needles -Arch "x86"

# 账 #305 §11.150 (第一百六十八刀): 带索引的属性读当 ByRef 实参 —— 读-改-写。
# S1/S2 单索引 (早绑定 / 晚绑定接收者)、S3 两个索引实参、S4 String 档带索引、
# S5 索引本身是表达式。
$b168Needles = @(
"B168-S1=11", "B168-S2=12", "B168-S3=1002",
"B168-S4=ab!", "B168-S5=31", "B168-DONE")
Test-Vbp 'b168_indexed_prop_byref' "$Tests\b168_indexed_prop_byref\B168Res.vbp" $b168Needles
Test-Vbp 'b168_indexed_prop_byref_x86' "$Tests\b168_indexed_prop_byref\B168Res.vbp" $b168Needles -Arch "x86"

# 账 #305 §11.151 (第一百六十九刀): With 块里的属性读 (改前一个都不成立)。
# W2 = 型不一致那一格，§11.152 (第一百七十刀) 之后也换算写回了 ⇒ 41（本刀之前是 40）。
$b169Needles = @(
"B169-W1=41", "B169-W2=41", "B169-W3=41",
"B169-W4=ab!", "B169-W5=11", "B169-DONE")
Test-Vbp 'b169_with_prop_byref' "$Tests\b169_with_prop_byref\B169Res.vbp" $b169Needles
Test-Vbp 'b169_with_prop_byref_x86' "$Tests\b169_with_prop_byref\B169Res.vbp" $b169Needles -Arch "x86"

# 账 #305 §11.152 (第一百七十刀): 型不一致那一格的换算 (临时量按形参 C 型造 + 两向换算)。
# T6 用 3.7 而不是 3.2: 把「取整」与「截断」分开 (vb6_FltToLng 折 4 ⇒ 5; 截断会得 4)。
# T7 是 Currency 证人 (本刀仍按值); 用比较串而不拼值 —— Currency 属性的拼串格式化
# 另有一个旧病 (按 Long 发, 丢小数), 在册。
$b170Needles = @(
"B170-T1=41", "B170-T2=8", "B170-T3=21", "B170-T4=21",
"B170-T5=2.5", "B170-T6=5", "B170-T7=unchanged", "B170-DONE")
Test-Vbp 'b170_prop_byref_narrow' "$Tests\b170_prop_byref_narrow\B170Res.vbp" $b170Needles
Test-Vbp 'b170_prop_byref_narrow_x86' "$Tests\b170_prop_byref_narrow\B170Res.vbp" $b170Needles -Arch "x86"

# 账 #305 §11.153 (第一百七十一刀): Currency 属性在拼串里的格式化。改前只 Q3/Q6 (双精度/局部变量)
# 是对的, Q1/Q2/Q4/Q5/Q7 全把小数截掉 (CStrLong)。
$b171Needles = @(
"B171-Q1=10.5", "B171-Q2=11.5", "B171-Q3=10.5", "B171-Q4=20.25",
"B171-Q5=11.5", "B171-Q6=7.25", "B171-Q7=11.5", "B171-DONE")
Test-Vbp 'b171_currency_prop_str' "$Tests\b171_currency_prop_str\B171Res.vbp" $b171Needles
Test-Vbp 'b171_currency_prop_str_x86' "$Tests\b171_currency_prop_str\B171Res.vbp" $b171Needles -Arch "x86"

# 账 #305 §11.155 (第一百七十二刀): String 与数值之间的隐式换算。
# 1-4 是赋值站 (以前发 `vb6_ChkLong(<BSTR>)`, 实测 Error 6); 5-6 是属性读交 String 形参
# (以前发 `BSTR _pb = ((BSTR)(get_N(b)))`, 体里一拼串就 0xC0000005); 7-8 是同档对照。
$b175Needles = @(
"B175-1=12", "B175-2=34", "B175-3=200", "B175-4=1.5",
"B175-5=70", "B175-6=1.55", "B175-7=15", "B175-8=4", "B175-DONE")
Test-Vbp 'b175_str_num_conv' "$Tests\b175_str_num_conv\B175Res.vbp" $b175Needles
Test-Vbp 'b175_str_num_conv_x86' "$Tests\b175_str_num_conv\B175Res.vbp" $b175Needles -Arch "x86"

# 账 #305 §11.156 (第一百七十三刀): String 属性读当**数值** ByRef 实参。
# 改前这一格落到兜底复合字面量 (`(&(int32_t){prop_get_S1(b)})`), 写回全丢;
# 改后两枚临时量 + 写回现造 BSTR。T1/T2/T3/T4 = Long/Integer/Double/Byte 形参,
# T5 是同档对照。
$b176Needles = @(
"B176-1=13", "B176-2=41", "B176-3=3", "B176-4=11", "B176-5=12", "B176-DONE")
Test-Vbp 'b176_str_prop_num_arg' "$Tests\b176_str_prop_num_arg\B176Res.vbp" $b176Needles
Test-Vbp 'b176_str_prop_num_arg_x86' "$Tests\b176_str_prop_num_arg\B176Res.vbp" $b176Needles -Arch "x86"

# 账 #305 §11.157 (第一百七十四刀): Boolean 数组元素在拼串里的档位。
# 改前元素读答 Variant ⇒ 装箱成 int16 ⇒ 打 "-1"; VB6 打 "True"/"False"。
# B177-2 是同一件事的另一形 (元素 And True); B177-4 是反向证人 (数值上下文仍是 -1)。
$b177Needles = @(
"B177-1=True", "B177-2=True", "B177-3=False", "B177-4=-1",
"B177-5=True", "B177-6=False", "B177-DONE")
Test-Vbp 'b177_bool_arr_str' "$Tests\b177_bool_arr_str\B177Res.vbp" $b177Needles
Test-Vbp 'b177_bool_arr_str_x86' "$Tests\b177_bool_arr_str\B177Res.vbp" $b177Needles -Arch "x86"

# 账 #305 §11.158 (第一百七十五刀): Currency 是定点 4 位 —— 赋值站圈掉第 5 位起。
# 改前直接存原值 `c = 10.123456` 打 10.123456, VB6 存 10.1235。
# 覆盖五处声明站 (局部/模块级/形参/UDT 字段/类属性) + Function 返回 + 显式 Let;
# B178-11 是反向证人 (Double 目标不圈)。
$b178Needles = @(
"B178-1=10.1235", "B178-2=-1.2346", "B178-3=2.5", "B178-4=0",
"B178-5=10.1235", "B178-6=10.1235", "B178-7=10.1235", "B178-8=10.1235",
"B178-9=10.1235", "B178-10=10.1235", "B178-11=10.123456", "B178-DONE")
Test-Vbp 'b178_currency_round' "$Tests\b178_currency_round\B178Res.vbp" $b178Needles
Test-Vbp 'b178_currency_round_x86' "$Tests\b178_currency_round\B178Res.vbp" $b178Needles -Arch "x86"

# 账 #305 §11.159 (第一百七十六刀): Currency 折数不许**两次舍入**。
# 改前 vb6_CCur 是 round(v*10000.0)/10000.0 —— 乘积先被舍进 double，探针
# .temp/k176/p1 量到六格恰好落在「乘积= .5」上，于是各偏一个单位；A7 那格真值
# 本来就在半分之上，两边相同。读数取真 VB6 的立即窗口，用 CStr(CLng(c*10000))
# 钉成整数（不经过区域设置的小数点）。
$b179Needles = @(
"B179-1=101235", "B179-2=-12346", "B179-3=25000", "B179-4=0",
"B179-5=30000", "B179-6=10001", "B179-7=1", "B179-8=20000",
"B179-9=10002", "B179-10=-30000", "B179-11=12346", "B179-12=20002",
"B179-13=40000", "B179-DONE")
Test-Vbp 'b179_currency_tie' "$Tests\b179_currency_tie\B179Res.vbp" $b179Needles
Test-Vbp 'b179_currency_tie_x86' "$Tests\b179_currency_tie\B179Res.vbp" $b179Needles -Arch "x86"

# 账 #305 §11.160 (第一百七十七刀): ByVal Currency 形参在**调用点**就折 4 位。
# 探针 .temp/k177p 是真 VB6 编成 exe 后写出的 19 行读数; 两列都要钉 ——
# 第一列 CStr(CLng(x*10000)) 会被 CLng 的四舍五入遮住 (A1 改前也是 12346),
# 第二列 CStr(x) 才露尾巴 (改前 A1 打 1.234567, B2 打 10.123456)。
$b180Needles = @(
"A1=12346 | 1.2346", "A2=12345 | 1.2345", "A3=12346 | 1.2346", "A4=1 | 0.0001",
"A5=30000 | 3", "A6=-12346 | -1.2346", "B1=12346 | 1.2346", "B2=101235 | 10.1235",
"C1=12345 | 1.2345", "C2=12346 | 1.2346", "D1=12346 | 1.2346", "D2=12346 | 1.2346",
"E1=12346 | 1.2346", "E2=12345 | 1.2345", "F1=12346 | 1.2346", "F2=30000 | 3",
"G1=420000 | 42", "G2=70000 | 7", "H1=12346 | 1.2346", "PROBE-DONE")
Test-Vbp 'b180_currency_byval' "$Tests\b180_currency_byval\B180Res.vbp" $b180Needles
Test-Vbp 'b180_currency_byval_x86' "$Tests\b180_currency_byval\B180Res.vbp" $b180Needles -Arch "x86"

# 账 #305 §11.161 (第一百七十八刀): Currency 变量的身份是 VT_CY(6)。
# 探针 .temp/k178p 是真 VB6 编成 exe 后写出的读数; 四列 = VarType|TypeName|CStr|n。
# P6/P7/P8 是反向证人 (Double 必须仍 VT_R8), P9 钉 Integer 字面量, P11 钉
# TypeName(c)/VarType(c) 直问也要答 Currency。
$b181Needles = @(
"P1=6|Currency|10.1235|101235", "P2=6|Currency|10.1235|101235",
"P3=6|Currency|10.1235|101235", "P6=5|Double|10.1235|101235",
"P7=5|Double|10.1235|101235", "P8=5|Double|1.5|15000",
"P9=2|Integer|1|10000", "P11=Currency|6",
"P12=6|Currency|10.1235|101235", "P13=6|Currency|5.4321|54321",
"P14=6|Currency|5.4321|54321", "B181-DONE")
Test-Vbp 'b181_currency_variant' "$Tests\b181_currency_variant\B181Res.vbp" $b181Needles
Test-Vbp 'b181_currency_variant_x86' "$Tests\b181_currency_variant\B181Res.vbp" $b181Needles -Arch "x86"

# 账 #305 §11.162 (第一百七十九刀): Currency 参与算术后的身份。
# 真机 .temp/k179p 的读数是不对称的: + - 吸收一切数值 (Currency 6);
# * 遇 Single/Double 就在浮点里算 (Double 5, 且不圈); / 恒 Double。
# A8/B2/E2/E3 是浮点侧的值证人 (不许被顺手圈成 4 位)。
$b182Needles = @(
"A1=6|Currency|10.1235|101235", "A2=6|Currency|10.1235|101235",
"A3=6|Currency|10.1235|101235", "A4=5|Double|10.1235|101235",
"A5=6|Currency|-10.1235|-101235", "A6=6|Currency|20.247|202470",
"A7=6|Currency|10.1235|101235", "A8=5|Double|15.18525|151852",
"A9=5|Double|15.18525|151852", "A10=6|Currency|10.6235|106235",
"B1=6|Currency|20.247|202470", "B2=5|Double|102.48525225|1024853",
"B3=6|Currency|20.247|202470", "C1=6|Currency|101235|1012350000",
"D1=6|Currency|10.1235|101235", "E1=5|Double|3.3745|33745",
"E2=5|Double|10.12451235|101245", "E3=5|Double|20.2490247|202490",
"V1=6|Currency", "V2=6|Currency", "B182-DONE")
Test-Vbp 'b182_currency_arith' "$Tests\b182_currency_arith\B182Res.vbp" $b182Needles
Test-Vbp 'b182_currency_arith_x86' "$Tests\b182_currency_arith\B182Res.vbp" $b182Needles -Arch "x86"

# 账 #305 §11.163 (第一百八十刀): Currency 中间量每一步都圈。
# T4/T8 是判据格 (改前 20.2471 / 10.1236); T1/T3/T5/T6 是 Double 段的反向证人。
$b183Needles = @(
"T1=5|Double|20.2490247|202490", "T2=6|Currency|10.1235|101235",
"T3=5|Double|10.124006175|101240", "T4=6|Currency|20.247|202470",
"T5=5|Double|10.12451235|101245", "T6=5|Double|10.1235|101235",
"T7=6|Currency|20.249|202490", "T8=6|Currency|10.1235|101235",
"B183-DONE")
Test-Vbp 'b183_currency_step' "$Tests\b183_currency_step\B183Res.vbp" $b183Needles
Test-Vbp 'b183_currency_step_x86' "$Tests\b183_currency_step\B183Res.vbp" $b183Needles -Arch "x86"

# 账 #305 §11.164 (第一百八十一刀): Currency 数组元素存 double（与标量同口径）。
# 真机 .temp/k181p 读数: 元素读/写都是 6 Currency 且写入即圈; ByRef 传元素能真接上。
# A5 钉未赋值元素=0 Currency; A7 钉 ReDim 动态数组。
$b184Needles = @(
"A1=6|Currency|10.1235|101235", "A2=6|Currency",
"A3=6|Currency|10.1235|101235", "A4=6|Currency|11.1235|111235",
"A5=6|Currency|0|0", "D1=11.1235",
"A6=6|Currency|11.1235|111235", "A7=6|Currency|10.1235|101235",
"B184-DONE")
Test-Vbp 'b184_currency_array' "$Tests\b184_currency_array\B184Res.vbp" $b184Needles
Test-Vbp 'b184_currency_array_x86' "$Tests\b184_currency_array\B184Res.vbp" $b184Needles -Arch "x86"

# 账 #305 §11.165 (第一百八十二刀): Currency 的值域闸门与溢出 Err 6。
# 真机 .temp/k182p (P190.bas): E1/E2 报 6，E3 清后为 0；N1/N2/N3/N5/N6 值域内逐字相同。
$b185Needles = @(
"N1=0|1234567.8912", "N2=0|-1234567.8912",
"N3=0|1000000000000", "N5=0|123456789.1234",
"N6=0|10.1235",
"E1=6", "E2=6", "E3=0",
"B185-DONE")
Test-Vbp 'b185_currency_overflow' "$Tests\b185_currency_overflow\B185Res.vbp" $b185Needles
Test-Vbp 'b185_currency_overflow_x86' "$Tests\b185_currency_overflow\B185Res.vbp" $b185Needles -Arch "x86"

# 账 #305 §11.166 (第一百八十三刀): Currency 经 Abs/Int/Fix/Round 保持 Currency。
# 真机 .temp/k183p (P192.bas) 逐格; M5/M13/M14 是 Sgn/整除/Mod 的反向证人 (Integer/Long),
# M15 (^) 仍 Double —— 三枚钉住「不把*所有*数值结果都当 Currency」。
$b191Needles = @(
"M1=6|Currency|10.1235|101235", "M2=6|Currency|10|100000",
"M3=6|Currency|10|100000", "M4=6|Currency|10.12|101200",
"M5=2|Integer|1|10000", "M8=6|Currency|-10.1235|-101235",
"M6=6|Currency|10.1235|101235", "M7=6|Currency|-11|-110000",
"M9=6|Currency|-10|-100000", "M10=6|Currency|-10.12|-101200",
"M11=6|Currency|10|100000", "M12=6|Currency|10.1235|101235",
"M13=3|Long|5|50000", "M14=3|Long|1|10000",
"M15=5|Double|102.48525225|1024853",
"B191-DONE")
Test-Vbp 'b191_currency_math' "$Tests\b191_currency_math\B191Res.vbp" $b191Needles
Test-Vbp 'b191_currency_math_x86' "$Tests\b191_currency_math\B191Res.vbp" $b191Needles -Arch "x86"

# 账 #305 §11.167 (第一百八十四刀): Format 数值段里的字面量 / 负号段 / 零段 / Percent 分组。
# 真机 .temp/k184p (P197.bas) 逐格。H9 (零段) 与 H15 (#.##) 是本刀两枚边角证人。
$b192Needles = @(
"H1=[(1234.57)]", "H2=[-1234.57]", "H3=[(1234.57)]",
"H4=[1234.57x]", "H5=[1234.57-]", "H6=[-1234.57-]",
"H7=[#1234.57]", "H8=[1234.57]", "H9=[zero]",
"H10=[123456.78%]", "H11=[-123456.78%]", "H12=[12.50%]",
"H13=[1234.57]", "H14=[1.50]", "H15=[.5]", "H16=[1.0]",
"B192-DONE")
Test-Vbp 'b192_format_literal' "$Tests\b192_format_literal\B192Res.vbp" $b192Needles
Test-Vbp 'b192_format_literal_x86' "$Tests\b192_format_literal\B192Res.vbp" $b192Needles -Arch "x86"

    # 账 #305 §11.168 (第一百八十五刀): 「数值 + 单位文本」——谁先进格式串, 谁赢。
    # 真机 .temp/k184p (P200/P201/P202/P203.bas) 逐格。语料那族裸写单位 (#,##0 Twip /
    # Settings / T0 / #### Byte / #,# bytes / 0 KB) 改前全被日期臂拿去交乱码。
    # U16..U20 是反向证人: 字母先出现、或串里有冒号时, 日期档的既有读法不许动。
    $b193Needles = @(
    "U1=[1234 Byt]", "U2=[1,234 bytes]", "U3=[1,234 Twip]",
    "U4=[1024 KB]", "U5=[1,234 Settings]", "U6=[1234 AM]",
    "U7=[1234 A/P]", "U8=[1234.00 d]", "U9=[1234 mm]",
    "U10=[1234 Bytes]", "U11=[1234 ]", "U12=[1234 e]",
    "U13=[1234e]", "U14=[1234 ttttt]", "U15=[1234 ww]",
    "U16=[18 0]", "U17=[180]", "U18=[1903 0]",
    "U19=[00:00]", "U20=[05]",
    "B193-DONE")
    Test-Vbp 'b193_numeric_unit_text' "$Tests\b193_numeric_unit_text\B193Res.vbp" $b193Needles
    Test-Vbp 'b193_numeric_unit_text_x86' "$Tests\b193_numeric_unit_text\B193Res.vbp" $b193Needles -Arch "x86"

    # 账 #305 §11.169 (第一百八十六刀): 整数区多组占位符 —— 数字按组分配。
    # 真机 .temp/k186p (P204.bas + P199 L16 + P203 R10 + P200 N14) 逐格。
    # 口径 = 整串先插千分位 + 右往左按容量切组 + 最左组吸收余数 + 空组按 0/# 补位。
    # G18 (分段不是分组) 与 G20 (0 之后的 A/P 只是字面量) 是反向证人。
    $b194Needles = @(
    "G1=[123 4]", "G2=[12 34]", "G3=[123 4]", "G4=[1 234]",
    "G5=[123 4]", "G6=[12 34]", "G7=[1,23 4]", "G8=[0 1,234]",
    "G9=[123 4]", "G10=[12 34]", "G15=[00 12]", "G16=[1 2]",
    "G17=[0 0]", "G18=[1234]", "G19=[123 / 4]", "G20=[123 A/P 4]",
    "G21=[1,23 h 4 m]",
    "B194-DONE")
    Test-Vbp 'b194_multi_int_group' "$Tests\b194_multi_int_group\B194Res.vbp" $b194Needles
    Test-Vbp 'b194_multi_int_group_x86' "$Tests\b194_multi_int_group\B194Res.vbp" $b194Needles -Arch "x86"

    # 账 #305 §11.170 (第一百八十七刀): 三家的十进制半值进位 (远离零)。
    # 真机 .temp/k187p (P205~P208) 逐格。R1/R2/R3/R11 是「十进制文本」那四枚 (%.*f 交不出来),
    # R4/R10 是反向证人 (1.0049999 不得减成 1.01、0.4999999999999999 必须进成 1),
    # B 那一族钉大数/小数不转科学记数, C1 只钉货币那一档的形状 (符号随区域设置)。
    $b195Needles = @(
    "D1=[1]", "D2=[2]", "D3=[3]", "D4=[4]", "D5=[-1]", "D6=[-2]",
    "D7=[0.1]", "D8=[0.2]", "D9=[0.3]", "D10=[0.13]", "D11=[50%]", "D13=[1,235]",
    "R1=[1.01]", "R2=[2.68]", "R3=[0.15]", "R4=[1.00]", "R5=[3]", "R6=[1,234.57]",
    "R7=[0.5%]", "R8=[1.5%]", "R9=[-0.1]", "R10=[1]", "R11=[1.001]", "R12=[1]",
    "R13=[2]",
    "B1=[1,000,000,000,000,000.00]", "B2=[100,000,000,000,000,000,000.00]",
    "B3=[123,456,789,012,346]", "B4=[0]", "B5=[0.00]", "B6=[0.00]",
    "B7=[1,234,567,891]", "B8=[1]", "B9=[10.00]", "B10=[-10.00]",
    "B11=[0.00]", "B12=[123]",
    "F1=[1,234.57]", "F2=[1,234.6]", "F3=[1,234.567]", "F4=[1,234.57]",
    "F5=[1234.57]", "F6=[1]", "F7=[-1,234.57]", "C1=[1]",
    "B195-DONE")
    Test-Vbp 'b195_format_round_decimal' "$Tests\b195_format_round_decimal\B195Res.vbp" $b195Needles
    Test-Vbp 'b195_format_round_decimal_x86' "$Tests\b195_format_round_decimal\B195Res.vbp" $b195Needles -Arch "x86"

    # 账 #305 §11.171 (第一百八十八刀): `Format` 数值格式串的定点进位 —— 与三家 FormatNumber 同一条十进制口径。
    # 改前 4 格错：F1/F2/F6 是二进制进位在下半值一侧，F9 是「15 位十进制先归再判半」；
    # F8/F10 是反向证人（不得被十进制进位误伤），F11 是「改前撞对」的那一格，
    # F14/F18 钉 `#` 占位符与百分比区不能因换成型链而变形。
    $b196Needles = @(
    "F1=[1.01]", "F2=[10.00]", "F3=[1]", "F4=[3]", "F5=[2]", "F6=[-1.01]", "F7=[-1]",
    "F8=[1.00]", "F9=[1]", "F10=[0.1]", "F11=[2.68]", "F12=[1234.57]", "F13=[1.001]",
    "F14=[.5]", "F15=[2.5]", "F16=[0.001]", "F17=[1000.00]", "F18=[50%]",
    "B196-DONE")
    Test-Vbp 'b196_format_string_round' "$Tests\b196_format_string_round\B196Res.vbp" $b196Needles
    Test-Vbp 'b196_format_string_round_x86' "$Tests\b196_format_string_round\B196Res.vbp" $b196Needles -Arch "x86"
    # 账 #305 §11.172 (第一百八十九刀): IsNumeric / IsDate 的文本判定 + 整只变体槽各档。
    # 改前只有 E1/V1 两格错（IsNumeric(Empty) 落 default 答 False，真机 True）；
    # 其余 63 格是「已经对了」的证人 —— 本刀改的是 switch 里那一档，不是重写判定面，
    # 所以这 63 格的逐字相同就是「没有误伤」的证据。
    # ⚠ 第二版撤掉 N14 IsNumeric("$1")：货币符号跟机器 locale 走（本机 zh-CN ¥ 答 False，
    #   CI en-US $ 答 True），真值不唯一，不能进跨机夹具（§11.172 在册第二条）。
    $b197Needles = @(
    "N1=[True]",
    "N2=[True]",
    "N3=[True]",
    "N4=[True]",
    "N5=[True]",
    "N6=[True]",
    "N7=[True]",
    "N8=[True]",
    "N9=[True]",
    "N10=[True]",
    "N11=[True]",
    "N12=[True]",
    "N13=[True]",
    "N15=[False]",
    "N16=[False]",
    "N17=[False]",
    "N18=[False]",
    "N19=[False]",
    "N20=[True]",
    "N21=[True]",
    "N22=[False]",
    "N23=[True]",
    "N24=[True]",
    "N25=[True]",
    "N26=[True]",
    "N27=[True]",
    "N28=[False]",
    "N29=[False]",
    "N30=[False]",
    "D1=[True]",
    "D2=[True]",
    "D3=[True]",
    "D4=[False]",
    "D5=[False]",
    "D6=[False]",
    "D7=[True]",
    "D8=[True]",
    "D9=[False]",
    "D10=[False]",
    "D11=[False]",
    "D12=[True]",
    "E1=[True]",
    "E2=[False]",
    "E3=[False]",
    "E4=[False]",
    "E5=[True]",
    "E6=[True]",
    "E7=[True]",
    "E8=[False]",
    "E9=[True]",
    "E10=[True]",
    "E11=[True]",
    "E12=[True]",
    "E13=[True]",
    "E14=[False]",
    "E15=[True]",
    "E16=[False]",
    "V1=[True]",
    "V2=[False]",
    "V3=[False]",
    "V4=[False]",
    "V5=[True]",
    "V6=[False]",
    "V7=[True]",
    "V8=[False]",
    "B197-DONE")
    Test-Vbp 'b197_ispred_variant' "$Tests\b197_ispred_variant\B197Res.vbp" $b197Needles
    Test-Vbp 'b197_ispred_variant_x86' "$Tests\b197_ispred_variant\B197Res.vbp" $b197Needles -Arch "x86"
    # 账 #305 §11.173 (第一百九十刀): StrConv 的档位语义。判据以 TwinBASIC 为准
    # (.temp/k189p/TB_StrConv.bas; C3 的 String 是 Unicode, 字节重解释那两档跟 VB 的
    # ANSI 语义有真实差异; VB6Mini 在这两档上自相矛盾)。改前三档全错:
    #   vbUnicode / vbFromUnicode 是 no-op; 999 被 and 0x3C 拆成 vbWide+vbHiragana
    #   交出全角串; vbUnicode + vbUpperCase 既不报错也不折大小写。
    # 钉 18 格 + DONE。S6 (TB 字节串的隐式奇数字节)、S7 的逐字符码点 (跟代码页走)、
    # X1/X3/X4 的值那半边 (要等语句中止闸) 不钉, 理由都写在 §11.173 在册。
    $b198Needles = @(
    "S1=[len 6 :65,0,66,0,67,0,]",
    "S2=[len 1 :16961,]",
    "S3=[6]",
    "S4=[0]",
    "S5=[0]",
    "S7L=[2]",
    "S8=[len 0 :]",
    "S9=[2]",
    "S10=[0]",
    "C1=[len 3 :65,66,67,]",
    "C2=[len 3 :97,98,99,]",
    "C3=[len 11 :72,101,108,108,111,32,87,111,114,108,100,]",
    "C4=[len 3 :97,98,99,]",
    "C5=[len 7 :65,98,99,32,68,101,102,]",
    "X1E=[5]",
    "X2=[0]",
    "X3E=[5]",
    "X5=[len 0 :]",
    "L1=[len 3 :65,66,67,]",
    "B198-DONE")
    Test-Vbp 'b198_strconv_bytes' "$Tests\b198_strconv_bytes\B198Res.vbp" $b198Needles
    Test-Vbp 'b198_strconv_bytes_x86' "$Tests\b198_strconv_bytes\B198Res.vbp" $b198Needles -Arch "x86"
    # 账 #305 §11.174 (第一百九十一刀): 语句位置调用的实参中止面。判据是真机
    # (.temp/k191p/P217.bas 的 A7/A8 两格, 读数 p217.txt; 本夹具的四格另有自己的
    # 真机读数 b199.txt, VB6Mini 与 C3 x64/x86 逐格一致)。
    # 改前: 实参守卫只在「实参含晚绑定 COM 读」时开闸 —— `Take2 FEscape(), LogTag(2)`
    # 两个实参都求值且被调方进去了 (B1 改前 1002, 真机 0)。
    # B3 是 ByRef 不提升那条纪律的哨兵: 提升临时量会把写回丢到 _agN 上。
    $b199Needles = @(
    "B1=[0,11]",
    "B2=[1,11]",
    "B3=[8,3,0]",
    "B4=[5,0,11]",
    "B199-DONE")
    Test-Vbp 'b199_stmt_arg_abort' "$Tests\b199_stmt_arg_abort\B199Res.vbp" $b199Needles
    Test-Vbp 'b199_stmt_arg_abort_x86' "$Tests\b199_stmt_arg_abort\B199Res.vbp" $b199Needles -Arch "x86"
    # §11.175 第一百九十二刀: 赋值站的语句级中止。右值里直接调用了**自身没有 On Error** 的
    # 工程过程时 raise 必然爬出被调方 ⇒ 目标那一步不写 (真机 .temp/k192p/P219.bas, 读数 p219.txt)。
    # F2/F7 是反例哨兵: 被调方自带 Resume Next / GoTo 处理器时序号同样会变, 但语句照常完成、
    # 目标该写 —— 只靠「序号变了就中止」会把这两格写错, 所以判据落在「被调方有没有处理器」上。
    $b200Needles = @(
    "F1 n=-1 err=11",
    "F2 n=5 err=11",
    "F3 n=-1 err=11",
    "F4 mPub=-1 err=11",
    "F6 n=-1 err=11",
    "F7 n=3 err=0",
    "F8 n=-1 err=11",
    "F9 d=-1 err=11",
    "F10 n=0 err=11")
    Test-Vbp 'b200_assign_abort' "$Tests\b200_assign_abort\B200Res.vbp" $b200Needles
    Test-Vbp 'b200_assign_abort_x86' "$Tests\b200_assign_abort\B200Res.vbp" $b200Needles -Arch "x86"
    # §11.176 第一百九十三刀: Resume Next 的作用面收回到**过程级**。
    # raise 一发生，被调方的剩余语句与调用方这条语句都不再执行，控制流落到最近的
    # Resume Next 帧、从「出错语句的下一条」继续；隐式 resume **不清 Err**（G1 err=11）。
    # G2 是反例哨兵: 被调方自带 Resume Next 时它自己那条语句中止、后面的 hits+1 照跑。
    $b201Needles = @(
    "G1 call_escape: hits=0 err=11",
    "G2 call_swallow: hits=1 err=0",
    "G3 assign_escape: n=0 hits=0 err=11",
    "G4 two_hop: n=0 hits=10 err=11",
    "G5 next_stmt: n=0 hits=1 err=11",
    "G6 last_stmt: hits=1 err=11")
    Test-Vbp 'b201_resume_scope' "$Tests\b201_resume_scope\B201Res.vbp" $b201Needles
    Test-Vbp 'b201_resume_scope_x86' "$Tests\b201_resume_scope\B201Res.vbp" $b201Needles -Arch "x86"
    # §11.177 第一百九十四刀: 一维 Variant 下标的错误档。
    # 槽不是数组（Empty / Long / Null / String / Boolean）→ 13；数组没分配 / 越界（上下同）→ 9；
    # 界内照常取值；读侧 vb6_VariantArrayGet 与写侧 vb6_VariantArraySet 同一口径，
    # 二维 vb6_VariantArrayGetND 也是 13 / 9。真机: .temp/k194p/p223.txt / p224.txt / p225.txt。
    # 不钉 raise 之后目标槽的内含 —— 真机保持原值、本仓仍写 Empty（192 刀的 Variant 目标缺口）。
    $b202Needles = @(
    "V1 empty-err=13",
    "V2 long-err=13",
    "V3 null-err=13",
    "V4 string-err=13",
    "V5 bool-err=13",
    "V6 inrange=7",
    "V6 inrange-err=0",
    "V7 oob_hi-err=9",
    "V8 oob_lo-err=9",
    "V9 longarr=11",
    "V10 unalloc-err=9",
    "V11 arrayfn=22",
    "V12 set_empty-err=13",
    "V13 set_oob-err=9",
    "V14 ubound_empty=0-err=13",
    "V15 lbound_empty=0-err=13",
    "V16 empty2d-err=13",
    "V17 inrange2d=31",
    "V18 oob2d-err=9",
    "V19 hits=1-err=13")
    Test-Vbp 'b202_variant_subscript' "$Tests\b202_variant_subscript\B202Res.vbp" $b202Needles
    Test-Vbp 'b202_variant_subscript_x86' "$Tests\b202_variant_subscript\B202Res.vbp" $b202Needles -Arch "x86"
    # §11.178 第一百九十五刀: Variant 里**有类型**数组元素的写侧（改前整段静默丢弃）。
    # 按元素档转换: Long←99 / "42" / 1.9→2；String←77→"77" / "new"；Boolean←2→True；
    # Double←3；Currency←1.23456→1.2346；Byte←300 ⇒ 6 且元素不动；Integer←40000 ⇒ 6；
    # Long←Null ⇒ 94；String←Null ⇒ 94；Long←"abc" ⇒ 13；越界仍 9。
    # 真机: .temp/k195p/p226.txt / p227.txt。不钉「源数组变不变」（本仓这条装箱仍共用）。
    $b203Needles = @(
    "T1 long_set99-err=0",
    "T1 long_after=99-err=0",
    "T2 variant_set99-err=0",
    "T2 variant_after=99-err=0",
    "T3 str_set77-err=0",
    "T3 str_after=77-err=0",
    "T4 str_setnew-err=0",
    "T4 str_after=new-err=0",
    "T5 bool_set2-err=0",
    "T5 bool_after=True-err=0",
    "T6 dbl_set3-err=0",
    "T6 dbl_after=3-err=0",
    "T7 long_setnumstr-err=0",
    "T7 long_after=42-err=0",
    "T8 long_round-err=0",
    "T8 long_after=2-err=0",
    "T9 oob-err=9",
    "T10 byte300-err=6",
    "T10 byte_after=1-err=0",
    "T11 byte200-err=0",
    "T11 byte_after=200-err=0",
    "T12 int40000-err=6",
    "T12 int_after=1-err=0",
    "T13 cy-err=0",
    "T13 cy_after=1.2346-err=0",
    "T14 long_null-err=94",
    "T14 long_after=5-err=0",
    "T15 long_empty-err=0",
    "T15 long_after=0-err=0",
    "T16 str_null-err=94",
    "T16 str_after=z-err=0",
    "T17 long_abc-err=13",
    "T17 long_after=12-err=0")
    Test-Vbp 'b203_typed_elem_write' "$Tests\b203_typed_elem_write\B203Res.vbp" $b203Needles
    Test-Vbp 'b203_typed_elem_write_x86' "$Tests\b203_typed_elem_write\B203Res.vbp" $b203Needles -Arch "x86"
    # §11.179 第一百九十六刀: 数组装进 Variant 是**副本**（改前共用一枚描述符）。
    # 真机读数: .temp/k196p/p230.txt。T1 写槽源不动 / T2 写源槽不动 / T3 Variant→Variant 各持一份 /
    # T4 Variant() 数组逐元素另拷 / T5 String() 数组 BSTR 另分配 / T6 源被 ReDim 后槽留旧界旧值 /
    # T7 槽换档后标签跟着换 / T8 界与身份照旧。背账: 未分配数组装箱的 VarType（真机 8195，本仓 8204）。
    $b204Needles = @(
    "T1 slot=99 src=11",
    "T2 src=55 slot=11",
    "T3 r1=11 r2=77",
    "T4 slot=88 src=7",
    "T5 slot=bb src=aa",
    "T6 src_ub=9 slot_ub=2 slot0=11",
    "T7 vt=8200 tn=String()",
    "T8 isarr=True vt=8195 lb=0 ub=2")
    Test-Vbp 'b204_variant_array_copy' "$Tests\b204_variant_array_copy\B204Res.vbp" $b204Needles
    Test-Vbp 'b204_variant_array_copy_x86' "$Tests\b204_variant_array_copy\B204Res.vbp" $b204Needles -Arch "x86"
    # §11.180 第一百九十七刀: **未分配**数组（`Dim x()` 未 ReDim / Erase 之后）装进 Variant。
    # 真机 .temp/k197p/p233.txt: 标签按**声明**那一档（Long 8195 / String 8200 / Double 8197 /
    # Currency 8198 / Boolean 8203 / Byte 8209 / Variant 8204 / Object 8201），UBound/LBound 抛 9；
    # Erase 之后同形；装箱后 ReDim 源，槽的标签与界不变。
    # 刻意不钉: Date()（真机 8199/"Date()"，本仓 8197/"Double()"，§B159）与 Object() 的 UBound
    # （真机 -1 且不报错，本仓 9）。
    $b205Needles = @(
    "T1 long vt=8195 isarr=True tn=Long() ub=9 lb=9",
    "T2 str vt=8200 tn=String() ub=9",
    "T3 dbl vt=8197 tn=Double() ub=9",
    "T4 cur vt=8198 tn=Currency() ub=9",
    "T5 bool vt=8203 tn=Boolean() ub=9",
    "T6 byte vt=8209 tn=Byte() ub=9",
    "T7 variant vt=8204 tn=Variant() ub=9",
    "T8 object vt=8201 tn=Object()",
    "T9 erased vt=8195 tn=Long() ub=9",
    "T10 srcredim vt=8195 isarr=True ub=9",
    "T11 overwrite vt=2 val=5")
    Test-Vbp 'b205_unalloc_array_box' "$Tests\b205_unalloc_array_box\B205Res.vbp" $b205Needles
    Test-Vbp 'b205_unalloc_array_box_x86' "$Tests\b205_unalloc_array_box\B205Res.vbp" $b205Needles -Arch "x86"
    # §11.181 第一百九十八刀: **Date 元素档**。元素枚举里补 vb6_sa_date（与 vb6_sa_double
    # 同宽同布局，只差标签），于是 VarType 8199 / TypeName "Date()" / 元素 7 / "Date" 全对上。
    # 真机 .temp/k198p/p234.txt 与夹具同一批读数（D1..D13 逐行相同）。
    # 刻意不钉两格（见 §11.181 第五节）: Erase 之后 VarType/TypeName 走「谓词实参」那一站，
    # 仍答 8204/"Variant()"（.temp/k198p/p236.txt）；String→Date 隐式转换（.temp/k198p/p235.txt）。
    $b206Needles = @(
    "D1 unalloc vt=8199 isarr=True tn=Date()",
    "D2 alloc vt=8199 tn=Date() lb=0 ub=2",
    "D3 elem vt=7 tn=Date dbl=43832.6278356481",
    "D4 num vt=7 tn=Date dbl=45000.5",
    "D5 box vt=7 tn=Date dbl=45000.5",
    "D6 arr vt=8199 tn=Date() isarr=True lb=0 ub=2",
    "D7 aftererase vt=8199 tn=Date() ub=2",
    "D8 literal vt=7 tn=Date dbl=44259",
    "D9 each vt=7 tn=Date",
    "D10 scalar vt=7 tn=Date dbl=36525.9999884259",
    "D11 back vt=7 tn=Date dbl=38020.2125810185",
    "D12 pres vt=8199 tn=Date() ub=3 dbl=39606",
    "D13 tovar dbl=39606")
    Test-Vbp 'b206_date_elem_array' "$Tests\b206_date_elem_array\B206Res.vbp" $b206Needles
    Test-Vbp 'b206_date_elem_array_x86' "$Tests\b206_date_elem_array\B206Res.vbp" $b206Needles -Arch "x86"
    # §11.182 第一百九十九刀: **谓词实参站**的数组标签。
    # 九枚只读谓词 (VarType/TypeName/IsArray/…) 的实参站以前对裸数组名落 _Generic 的 C 指针
    # 一档, 未分配/Erase 之后一律答 8204/"Variant()"; 模块级 Date 数组更糟 —— 发
    # vb6_VariantDate(md) (C2440, 编不过)。改法是装箱站接一枚「带档但不深拷」的借用口。
    # 真机 .temp/k199p/p238.txt (局部/模块级 × Long/Date/String/Byte/Variant, 一维)
    # 与 p238b.txt (多维) 同批读数, 逐行相同。
    # 刻意不钉: Erase 之后**多维**的 UBound/LBound (C3 答 0/err=0, 真机抛 9 —— 不经装箱站)。
    $b207Needles = @(
    "L1 vt=8195 tn=Long() isa=True err=0",
    "L2 vt=8199 tn=Date() isa=True err=0",
    "L3 vt=8200 tn=String() isa=True err=0",
    "L4 vt=8209 tn=Byte() isa=True err=0",
    "L5 vt=8204 tn=Variant() isa=True err=0",
    "M1 vt=8195 tn=Long() isa=True err=0",
    "M2 vt=8199 tn=Date() isa=True err=0",
    "M3 vt=8200 tn=String() isa=True err=0",
    "M4 vt=8195 tn=Long() isa=True err=0",
    "M5 vt=8204 tn=Variant() isa=True err=0",
    "E1 vt=8195 tn=Long() isa=True err=0",
    "E1 ub err=9",
    "E2 vt=8195 tn=Long() isa=True err=0",
    "A1 vt=8195 tn=Long() isa=True err=0",
    "A1 ub=1 err=0",
    "N1 vt=8195 tn=Long() isa=True err=0",
    "N2 vt=8199 tn=Date() isa=True err=0",
    "N3 vt=8200 tn=String() isa=True err=0",
    "N4 vt=8195 tn=Long() isa=True err=0",
    "N5 vt=8195 tn=Long() isa=True err=0")
    Test-Vbp 'b207_pred_array_tag' "$Tests\b207_pred_array_tag\B207Res.vbp" $b207Needles
    Test-Vbp 'b207_pred_array_tag_x86' "$Tests\b207_pred_array_tag\B207Res.vbp" $b207Needles -Arch "x86"
    # §11.183 第二百刀: **多维数组的 UBound/LBound** —— 载体与维号同一套错误口径。
    # 真机 .temp/k200p/p239.txt（VB6Mini /make）：未分配 / Erase 之后的多维数组、维号越界
    # （3 / 0 / -1）、以及 1D 上的 dim≠1 一律抛 9。改前 C3 这 19 行全部 err=0。
    # 顺带修掉一处发码错配：同一过程里出现过 UBound(b,2) 时，scanNDArraysInExpr 按名字
    # 把同名的 1D 数组也发成 ND 版；改后 ND 入口先认 1D 描述符（按自己的秩答）。
    $b208Needles = @(
    "N1 ub err=9",
    "N1 lb err=9",
    "N1 ub2 err=9",
    "N2 ub1=2 err=0",
    "N2 lb1=1 err=0",
    "N2 ub2=3 err=0",
    "N2 lb2=1 err=0",
    "N2 ub0d=2 err=0",
    "N3 ub3 err=9",
    "N3 lb3 err=9",
    "N3 ub0 err=9",
    "N3 ubm1 err=9",
    "N4 ub err=9",
    "N4 lb err=9",
    "N4 ub2 err=9",
    "N5 ub=4 err=0",
    "N5 ub2 err=9",
    "N5 lb2 err=9",
    "N5 ub0 err=9")
    Test-Vbp 'b208_nd_bounds' "$Tests\b208_nd_bounds\B208Res.vbp" $b208Needles
    Test-Vbp 'b208_nd_bounds_x86' "$Tests\b208_nd_bounds\B208Res.vbp" $b208Needles -Arch "x86"
    # §11.186 第二百零三刀: **纯时间形日期字面量** `#h:mm:ss AM/PM#`。
    # 真机 .temp/k202p/p247.txt（11 行）。改前 C3 在**词法**就把 `#12:00:00 PM#`
    # 当成文件号 `#12` 切下去（判据只认 `/` 与 `-`），后头那串成为垃圾 token。
    # 解析侧 foldDateLiteralToOADate 本就支持纯时间形，缺的只是词法那一格。
    $b210Needles = @(
    "T1 isdate=True err=0",
    "T2 fmt=12:00:00 err=0",
    "T3 cdbl=0.5 err=0",
    "T4 fmt=13:05:00 err=0",
    "T5 fmt=00:30:00 err=0",
    "T6 fmt=23:59:59 err=0",
    "T7 datepart=1899-12-30 err=0",
    "T8 cmp=True err=0",
    "T9 cdate=12:00:00 err=0",
    "T10 cdbl=0 err=0",
    "T11 fmt=13:02:03 err=0")
    Test-Vbp 'b210_time_literal' "$Tests\b210_time_literal\B210Res.vbp" $b210Needles
    Test-Vbp 'b210_time_literal_x86' "$Tests\b210_time_literal\B210Res.vbp" $b210Needles -Arch "x86"
    # §11.183 第二百刀: String→Date 的隐式转换 (赋值站)。
    # 真机 `.temp/k200p/p241.txt` (VB6Mini /make) 八行逐字：字面量 / 数组元素 / String 变量 /
    # 元素取变量 / CDate 五条都答 44259 err=0；非法文本两条保住旧值 45000 并抛 13。
    # 修前数组元素那一形发裸 BSTR 进 double 槽 (cl C2440, 无 exe)，三种形态还各报一条假 VB3003。
    $b208Needles = @(
    "S1 d=44259 err=0",
    "S2 d=44259 err=0",
    "S3 d=44259 err=0",
    "S4 d=44259 err=0",
    "S5 d=44259 err=0",
    "S6 d=45000 err=13",
    "S7 d=45000 err=13",
    "S8 vt=7 tn=Date")
    Test-Vbp 'b208_string_to_date' "$Tests\b208_string_to_date\B208Res.vbp" $b208Needles
    Test-Vbp 'b208_string_to_date_x86' "$Tests\b208_string_to_date\B208Res.vbp" $b208Needles -Arch "x86"
    # §11.184 第二百零一刀: Date 元素的身份与**秩**无关 (多维那一形)。
    # 真机 .temp/k201p/p242.txt + p243.txt (VB6Mini /make): 2D/3D 静态元素与 ReDim 出来的
    # 2D 元素都按日期折算 (44259/44687/45115 err=0)，非法文本抛 13 保住旧值 (45000 / 0)；
    # VarType 四档 (标量/1D动态/1D静态/2D静态) 全答 7/Date。
    # 修前多维那一形发裸 BSTR 进 double 槽 (cl C2440, 无 exe)，装箱那站答 5/Double。
    $b209Needles = @(
    "S1 d=44259 err=0",
    "S2 d=44259 err=0",
    "S3 d=44687 err=0",
    "S4 d=45115 err=0",
    "S5 d=45000 err=13",
    "S6 d=0 err=13",
    "T1 scalar vt=7 tn=Date",
    "T2 1d-dyn vt=7 tn=Date",
    "T3 1d-sta vt=7 tn=Date",
    "T4 2d-sta vt=7 tn=Date")
    Test-Vbp 'b209_nd_date_elem' "$Tests\b209_nd_date_elem\B209Res.vbp" $b209Needles
    Test-Vbp 'b209_nd_date_elem_x86' "$Tests\b209_nd_date_elem\B209Res.vbp" $b209Needles -Arch "x86"
    # §11.187 第二百零四刀: Date 数组住在 UDT 里那一形 (`u.dt(0) = "2021-03-04"`)。
    # 真机 .temp/k204p/p244.txt (VB6Mini /make) 八行: 1D/2D 成员元素都按日期折算
    # (44259/44259/44687/44259 err=0)、非法文本抛 13 保住旧值 (45000 / 0)、
    # VarType 两档全答 7/Date。修前六个赋值点全是裸 BSTR 进 double 槽 (cl C2440, 无 exe)。
    $b211Needles = @(
    "U1 d=44259 err=0",
    "U2 d=44259 err=0",
    "U3 d=44687 err=0",
    "U4 d=44259 err=0",
    "U5 d=45000 err=13",
    "U6 d=0 err=13",
    "U7 vt=7 tn=Date",
    "U8 vt=7 tn=Date")
    Test-Vbp 'b211_udt_date_elem' "$Tests\b211_udt_date_elem\B211Res.vbp" $b211Needles
    Test-Vbp 'b211_udt_date_elem_x86' "$Tests\b211_udt_date_elem\B211Res.vbp" $b211Needles -Arch "x86"
    # §11.188 第二百零五刀: 右值是 **Variant** 的 Date 赋值站。
    # 真机 .temp/k205p/p245.txt (VB6Mini /make) 九行: 装文本日期答 44259、装数字答 45000、
    # 装 "abc" 抛 13 保住旧值 (45000)、装 Date 答 44259 且 vt=7、装 Empty 答 0、
    # 装 Null 抛 94 保住旧值。改前一律 vb6_VariantToDouble: 文本被当数字答 2021，
    # "abc" 与 Null 静默答 0 且 Err=0 —— 错读数而不报错。
    $b212Needles = @(
    "V1 d=44259 err=0",
    "V2 d=44259 err=0",
    "V3 d=45000 err=0",
    "V4 d=45000 err=0",
    "V5 d=45000 err=13",
    "V6 d=45000 err=13",
    "V7 d=44259 err=0 vt=7",
    "V8 d=0 err=0",
    "V9 d=45000 err=94")
    Test-Vbp 'b212_variant_to_date' "$Tests\b212_variant_to_date\B212Res.vbp" $b212Needles
    Test-Vbp 'b212_variant_to_date_x86' "$Tests\b212_variant_to_date\B212Res.vbp" $b212Needles -Arch "x86"
    # §11.189 第二百零六刀: Variant 右值还有第二个载体形 —— 调用的返回值。
    # 真机 .temp/k206p/p246.txt 九行与局部变量那一组逐档相同; 改前一律 vb6_VariantToDouble(调用):
    # 文本日期答 2021、"abc" 与 Null 静默答 0 且 Err=0。
    $b213Needles = @(
    "W1 d=44259 err=0",
    "W2 d=44259 err=0",
    "W3 d=45000 err=0",
    "W4 d=45000 err=13",
    "W5 d=45000 err=13",
    "W6 d=44259 err=0",
    "W7 d=0 err=0",
    "W8 d=45000 err=94",
    "W9 vt=8 tn=String")
    Test-Vbp 'b213_variant_call_to_date' "$Tests\b213_variant_call_to_date\B213Res.vbp" $b213Needles
    Test-Vbp 'b213_variant_call_to_date_x86' "$Tests\b213_variant_call_to_date\B213Res.vbp" $b213Needles -Arch "x86"
    # §11.190 第二百零七刀: Date 与 String 相比 —— 折成日期序列比数值, 不比格式化文本。
    # 真机 .temp/k207p/p248.txt 七行; 改前 Y2/Y3 答 0、Y7 答 1、Y5 不报错、Y6 主语被截成 int32_t。
    $b214Needles = @(
    "Y1 gt=1 err=0",
    "Y2 eq=1 err=0",
    "Y3 lt=1 err=0",
    "Y4 rev=1 err=0",
    "Y5 bad=1 err=13",
    "Y6 sel=1 err=0",
    "Y7 time=0 err=0")
    Test-Vbp 'b214_date_string_compare' "$Tests\b214_date_string_compare\B214Res.vbp" $b214Needles
    Test-Vbp 'b214_date_string_compare_x86' "$Tests\b214_date_string_compare\B214Res.vbp" $b214Needles -Arch "x86"
    # §11.191 第二百零八刀: Date 与 Variant 相比 —— 文本按日期解、Null 参与则全假。
    # 真机 .temp/k208p/p249.txt 八行; 改前 Date 被装成 VT_R8 ⇒ Z1/Z2/Z8 答 0, Null 按 0 解包 ⇒ Z5 答 1。
    $b215Needles = @(
    "Z1 gt=1 err=0",
    "Z2 eq=1 err=0",
    "Z3 num=0 err=0",
    "Z4 bad=0 err=0",
    "Z5 null=0 err=0",
    "Z6 empty=1 err=0",
    "Z7 elem=1 err=0",
    "Z8 rev=1 err=0")
    Test-Vbp 'b215_date_variant_compare' "$Tests\b215_date_variant_compare\B215Res.vbp" $b215Needles
    Test-Vbp 'b215_date_variant_compare_x86' "$Tests\b215_date_variant_compare\B215Res.vbp" $b215Needles -Arch "x86"
    # §11.192 第二百零九刀: Select Case 的标签是 Variant 槽（主语 Date）/ 主语是 Variant 槽（标签日期字面量）。
    # 真机 .temp/k209p/p250.txt + p251.txt 十三行; 改前主语被截成 int32_t / Variant 主语走 ToLong。
    $b216Needles = @(
    "A1 hit err=0",
    "A2 else err=0",
    "A3 hit err=13",
    "A4 hit err=94",
    "A5 hit err=0",
    "A6 hit err=0",
    "A7 hit err=0",
    "A8 else err=0",
    "B1 hit err=0",
    "B2 else err=0",
    "B3 hit err=0",
    "B4 else err=0",
    "B5 hit err=0")
    Test-Vbp 'b216_select_variant_label_date' "$Tests\b216_select_variant_label_date\B216Res.vbp" $b216Needles
    Test-Vbp 'b216_select_variant_label_date_x86' "$Tests\b216_select_variant_label_date\B216Res.vbp" $b216Needles -Arch "x86"
    # §11.193 第二百一十刀: Select Case 的串主语 × Date 标签 —— 标签先折成 VB6 短日期文本再按串比。
    # 真机 .temp/k210p/p252.txt + p253.txt 十一行; 改前根本编不过 (vb6_StrCmp(BSTR, 44259.0))。
    $b217Needles = @(
    "S1 else err=0",
    "S4 else err=0",
    "S6 else err=0",
    "T1 hit err=0",
    "T2 else err=0",
    "T3 hit err=0",
    "T4 hit err=0",
    "T5 else err=0",
    "U1 hit err=0",
    "U2 else err=0",
    "U3 else err=0",
    "U4 else err=0")
    Test-Vbp 'b217_string_select_date_label' "$Tests\b217_string_select_date_label\B217Res.vbp" $b217Needles
    Test-Vbp 'b217_string_select_date_label_x86' "$Tests\b217_string_select_date_label\B217Res.vbp" $b217Needles -Arch "x86"
    # §11.194 第二百一十一刀: Option Compare Text 与 Date 标签共存 —— C3 本来就对, 入账守形。
    # 真机 .temp/k211p/p256.txt 五行。
    $b218Needles = @(
    "V1 hit err=0",
    "V2 else err=0",
    "V3 hit err=0",
    "V4 hit err=0",
    "V5 else err=0")
    Test-Vbp 'b218_octext_date_label' "$Tests\b218_octext_date_label\B218Res.vbp" $b218Needles
    Test-Vbp 'b218_octext_date_label_x86' "$Tests\b218_octext_date_label\B218Res.vbp" $b218Needles -Arch "x86"
    # §11.195 第二百一十二刀: Select Case 的**主语**是 Date 数组元素 / UDT 成员。
    # 真机 .temp/k212p/p259.txt 五行; 改前 inferExprType 答 Variant ⇒ 走串承载 ⇒ C2440。
    $b219Needles = @(
    "E1 hit err=0",
    "E2 hit err=0",
    "E3 hit err=0",
    "E4 hit err=0",
    "E5 hit err=0")
    Test-Vbp 'b219_date_subject_elem' "$Tests\b219_date_subject_elem\B219Res.vbp" $b219Needles
    Test-Vbp 'b219_date_subject_elem_x86' "$Tests\b219_date_subject_elem\B219Res.vbp" $b219Needles -Arch "x86"
    # §11.196 第二百一十三刀: Select Case 的主语是日期内建 (Now/Date/DateSerial/DateValue/...)。
    # 真机 .temp/k213p/p260.txt + p261.txt + p262.txt 十四行 (H4 因 CStr(Now) 另欠，不钉)。
    $b220Needles = @(
    "F1 hit err=0",
    "F2 hit err=0",
    "F3 hit err=0",
    "F4 hit err=0",
    "G1 hit err=0",
    "G2 hit err=0",
    "G3 hit err=0",
    "G4 else err=0",
    "G5 hit err=0",
    "H1 else err=0",
    "H2 hit err=0",
    "H3 hit err=0",
    "H5 hit err=0",
    "H6 hit err=0")
    Test-Vbp 'b220_date_builtin_subject' "$Tests\b220_date_builtin_subject\B220Res.vbp" $b220Needles
    Test-Vbp 'b220_date_builtin_subject_x86' "$Tests\b220_date_builtin_subject\B220Res.vbp" $b220Needles -Arch "x86"
    # §11.197 第二百一十四刀: CStr(零参日期内建) 交短日期/时间**文本**而不是裸序列号。
    # 真机 .temp/k214p/P267.bas -> p267.txt 十二格全 True; 改前 CStr(Now) 发成
    # vb6_CStr(vb6_VariantFromValue(vb6_Now())) (VT_R8) ⇒ 打出 "46353.4325925926"。
    # 只钉区域无关格 (含 "/" 与 ":" / CDate 可解析 / 往返同一瞬时 / 长度), 不钉文本。
    $b221Needles = @(
    "W1 len=True",
    "W2 slash=True",
    "W3 colon=True",
    "W4 isdate=True",
    "W5 str=True",
    "W6 round=True",
    "X1 isdate=True",
    "X2 len=True",
    "X3 nocolon=True",
    "Y1 colon=True",
    "Y2 len=True",
    "Y3 diff=True")
    Test-Vbp 'b221_cstr_now_date' "$Tests\b221_cstr_now_date\B221Res.vbp" $b221Needles
    Test-Vbp 'b221_cstr_now_date_x86' "$Tests\b221_cstr_now_date\B221Res.vbp" $b221Needles -Arch "x86"
    # §11.198 第二百一十五刀: general date 的文本形状 —— 日期部分为零 (序列 0..1) 只给时间,
    # 时间部分为零只给日期。真机 .temp/k215p/P270.bas -> p270.txt 二十一格全 True;
    # 改前 CStr(TimeSerial(12,30,0)) 打 "1899/12/30 12:30:00" (P268 的 D3/D5)。
    # 同样只钉区域无关格 (含 "/" / 含 ":" / IsDate / VarType / 长度)。
    $b222Needles = @(
    "A1 colon=True",
    "A2 noslash=True",
    "A3 isdate=True",
    "A4 len=True",
    "B1 slash=True",
    "B2 nocolon=True",
    "C1 noslash=True",
    "C2 colon=True",
    "C3 len=True",
    "D1 slash=True",
    "D2 nocolon=True",
    "E1 noslash=True",
    "E2 colon=True",
    "G1 slash=True",
    "G2 nocolon=True",
    "H1 noslash=True",
    "H2 colon=True",
    "K1 slash=True",
    "K2 nocolon=True",
    "V1 vt=True",
    "V2 vt=True")
    Test-Vbp 'b222_time_general_date' "$Tests\b222_time_general_date\B222Res.vbp" $b222Needles
    Test-Vbp 'b222_time_general_date_x86' "$Tests\b222_time_general_date\B222Res.vbp" $b222Needles -Arch "x86"
    # §11.199 第二百一十六刀: 「日期部分为零」的窗口是 (−1,1)（向零截断为 0），不是 [0,1)；
    # Print # 那一站 (vb6_FileDateText) 有自己的一份同规则窗口。真机 .temp/k216p/P272.bas ->
    # p272.txt 十七格全 True; 改前 CStr(CDate(-0.5)) 打 "1899/12/30 12:00:00" (P271 的 N1/N3/N8)。
    $b223Needles = @(
    "A1 noslash=True",
    "A2 colon=True",
    "A3 noslash=True",
    "A4 colon=True",
    "A5 noslash=True",
    "B1 slash=True",
    "B2 colon=True",
    "C1 slash=True",
    "C2 colon=True",
    "C3 noslash=True",
    "D1 slash=True",
    "D2 nocolon=True",
    "E1 slash=True",
    "F1 colon=True",
    "G1 noslash=True",
    "G2 slash=True",
    "G3 colon=True")
    Test-Vbp 'b223_negative_serial_text' "$Tests\b223_negative_serial_text\B223Res.vbp" $b223Needles
    Test-Vbp 'b223_negative_serial_text_x86' "$Tests\b223_negative_serial_text\B223Res.vbp" $b223Needles -Arch "x86"
    # §11.200 第二百一十七刀: Write # 的 #...# 文本 —— 时间部分为零就整段不写。
    # 真机 .temp/k217p/P273.bas -> p273w.txt / P274.bas -> p274.txt 十四格全 True;
    # 改前 CDate(0) 写成 "#1899-12-30 00:00:00#" (无谓的 " 00:00:00")。
    # Write # 是 ISO 形状, 格本身与区域无关 (只钉含 ":" / 长度 / 两端 #)。
    $b224Needles = @(
    "A1 nocolon=True",
    "A2 len=True",
    "A3 hash=True",
    "B1 colon=True",
    "B2 len=True",
    "B3 hash=True",
    "C1 nocolon=True",
    "C2 len=True",
    "D1 colon=True",
    "D2 hash=True",
    "E1 nocolon=True",
    "E2 len=True",
    "F1 noslash=True",
    "F2 colon=True")
    Test-Vbp 'b224_write_date_time_zero' "$Tests\b224_write_date_time_zero\B224Res.vbp" $b224Needles
    Test-Vbp 'b224_write_date_time_zero_x86' "$Tests\b224_write_date_time_zero\B224Res.vbp" $b224Needles -Arch "x86"
    # §11.201 第二百一十八刀: 零日判据跟着四入走 —— 时间四入到 24:00 就进位一天。
    # 真机 .temp/k218p/P275.bas -> p275{p,w,c}.txt / P276.bas -> p276.txt 二十格全 True;
    # 改前 CStr(CDate(±0.9999999)) 给 "0:00:00"、Print # 给 "23:59:59 "。
    $b225Needles = @(
    "C1 slash=True",
    "C2 nocolon=True",
    "C3 slash=True",
    "C4 noslash=True",
    "C5 colon=True",
    "C6 noslash=True",
    "G1 slash=True",
    "G2 nocolon=True",
    "G3 slash=True",
    "G4 nocolon=True",
    "P1 noslash=True",
    "P2 colon=True",
    "P3 slash=True",
    "P4 nocolon=True",
    "P5 slash=True",
    "W1 nocolon=True",
    "W2 len=True",
    "W3 nocolon=True",
    "W4 colon=True",
    "W5 len=True")
    Test-Vbp 'b225_boundary_carry' "$Tests\b225_boundary_carry\B225Res.vbp" $b225Needles
    Test-Vbp 'b225_boundary_carry_x86' "$Tests\b225_boundary_carry\B225Res.vbp" $b225Needles -Arch "x86"
    # §11.202 第二百一十九刀: DateAdd 的日期半与时间半必须问同一句 splitter。
    # 真机 .temp/k219p/P277.bas / P278.bas / P279.bas 全格一致; 改前
    # DateAdd("s",1,CDate(44259.9999999)) 给 2021/3/4 0:00:01 (少一整天)。
    # 格都是整数读数 + 含 "/" / 含 ":", 与区域无关。
    $b226Needles = @(
    "D1 day=5",
    "D2 hour=0",
    "A1 day=5",
    "A2 hour=0",
    "A3 sec=1",
    "A4 day=31",
    "A5 sec=1",
    "A6 sec=59",
    "A7 day=4",
    "A8 sec=0",
    "A9 min=1",
    "B1 day=5",
    "B2 sec=1",
    "B3 year=1899",
    "B4 day=30",
    "B5 sec=1",
    "C1 slash=True",
    "C2 colon=True",
    "C3 slash=True")
    Test-Vbp 'b226_dateadd_carry' "$Tests\b226_dateadd_carry\B226Res.vbp" $b226Needles
    Test-Vbp 'b226_dateadd_carry_x86' "$Tests\b226_dateadd_carry\B226Res.vbp" $b226Needles -Arch "x86"
    # §11.203 第二百二十刀: DateDiff / DatePart 的「哪一天」走同一句 splitter。
    # 真机 .temp/k220p/P280.bas -> p280.txt / P281.bas -> p281.txt 二十格全同;
    # 改前 DateDiff("d",…)=1、DatePart("d",…)=4（裸截断落在前一天）。
    $b227Needles = @(
    "A1 day=6",
    "A2 month=4",
    "A3 day=5",
    "A4 year=2022",
    "A5 hour=23",
    "A6 min=59",
    "B1 diff=0",
    "B2 diff=0",
    "B3 diff=0",
    "B4 diff=0",
    "B5 diff=0",
    "C1 d=5",
    "C2 h=0",
    "C3 n=0",
    "C4 s=0",
    "C5 m=3",
    "C6 y=2021",
    "D1 slash=True",
    "D2 nocolon=True",
    "E1 wd=6",
    "E2 wd=5",
    "E3 wd=1",
    "E4 wd=6")
    Test-Vbp 'b227_part_diff_carry' "$Tests\b227_part_diff_carry\B227Res.vbp" $b227Needles
    Test-Vbp 'b227_part_diff_carry_x86' "$Tests\b227_part_diff_carry\B227Res.vbp" $b227Needles -Arch "x86"
    # §11.204 第二百二十一刀: Int/Fix 在 Date 实参上保持 Date 身份。
    # 真机 .temp/k221p/P283/P284/P285/P286 全格一致; 改前 VarType(Int(t))=5、
    # CStr(Int(t))="44259"、IsDate(Int(t))=False。
    $b228Needles = @(
    "F1=7",
    "F2=7",
    "F3=5",
    "F4=7",
    "G1 slash=True",
    "G2 nocolon=True",
    "G3 day=29",
    "G4 day=29",
    "G5 day=28",
    "H1=[2]",
    "H2=[-3]",
    "H3=[-2]",
    "H4=[44259]",
    "H5 slash=True",
    "I1=True",
    "I2=False",
    "J1=4",
    "J2=0",
    "K1 slash=True",
    "K2 nocolon=True",
    "K3=[88518]",
    "K4 colon=True")
    Test-Vbp 'b228_int_fix_date' "$Tests\b228_int_fix_date\B228Res.vbp" $b228Needles
    Test-Vbp 'b228_int_fix_date_x86' "$Tests\b228_int_fix_date\B228Res.vbp" $b228Needles -Arch "x86"
    # §11.205 第二百二十二刀: Abs / Round 也保持 Date 身份。
    # 真机 .temp/k222p/P288 / P289 全格一致; 改前 VarType(Abs(t))=5、CStr(Round(t,0))="44260"。
    $b229Needles = @(
    "E1=7",
    "E2=7",
    "E3=7",
    "E4=7",
    "E5=5",
    "E6=5",
    "F1 slash=True",
    "F2 colon=True",
    "F3 slash=True",
    "F4 nocolon=True",
    "F5=5",
    "F6=12",
    "F7=[2.5]",
    "G1=3",
    "G2=[44260]",
    "G3=6",
    "G4 err=6")
    Test-Vbp 'b229_abs_round_date' "$Tests\b229_abs_round_date\B229Res.vbp" $b229Needles
    Test-Vbp 'b229_abs_round_date_x86' "$Tests\b229_abs_round_date\B229Res.vbp" $b229Needles -Arch "x86"
    # §11.206 第二百二十三刀: Round 半到偶（银行家四入）+ numdecimalplaces 0..22。
    # 真机 .temp/k223p/P296 全格一致; 改前是 C 的 round()（半值向外）+ 无位域门。
    $b230Needles = @(
    "R1=[0]",
    "R2=[2]",
    "R3=[4]",
    "R4=[0] len=1",
    "R5=[-2]",
    "R6=[0.12]",
    "R7=[0.38]",
    "R8=[2.68]",
    "R9=[1]",
    "RA=[1.234]",
    "RB=[0]",
    "RC=[0.2]",
    "RD=[1236]",
    "RE=[3]",
    "RF=[2]",
    "RG=[2]",
    "S1 err=5",
    "S2 err=5",
    "S3 err=0 v=[1.5]")
    Test-Vbp 'b230_round_banker' "$Tests\b230_round_banker\B230Res.vbp" $b230Needles
    Test-Vbp 'b230_round_banker_x86' "$Tests\b230_round_banker\B230Res.vbp" $b230Needles -Arch "x86"
    # §11.207 第二百二十四刀: Abs/Int/Fix/Round 的返回子类型 = 实参子类型。
    # 真机 .temp/k224p/P298/P300/P302 全格一致。变体载体那一列只钉 Int/Fix
    # （Round 的载体出口是下一刀的账，本轮不钉）。
    $b231Needles = @(
    "S1=2346175",
    "S2=2346175",
    "S3=2346175",
    "S4=2346175",
    "T1=222",
    "T2=[-1]",
    "U1=77",
    "V1=33",
    "V2=1717",
    "V3=22",
    "V4=11",
    "V5=44",
    "W1=[-5][-5]",
    "W2=[70000][2]")
    Test-Vbp 'b231_num_kind' "$Tests\b231_num_kind\B231Res.vbp" $b231Needles
    Test-Vbp 'b231_num_kind_x86' "$Tests\b231_num_kind\B231Res.vbp" $b231Needles -Arch "x86"
    # §11.208 第二百二十五刀: Round 的**变体载体**出口（Round(v) 保载体子类型）。
    # 真机 .temp/k224p/P298(vI..vN) / P300(V1..V7 第三列) / P304 全格一致。
    $b232Needles = @(
    "N1=2/3",
    "N2=3/70000",
    "N3=4/2",
    "N4=6/2",
    "N5=17/7",
    "N6=7/5",
    "N7=2/-1",
    "N8=2/0",
    "N9=True/1",
    "M1=2/2/2.5",
    "M2=0",
    "M3=2.68",
    "M4=5/3",
    "M5=-5/-5",
    "K1=236")
    Test-Vbp 'b232_round_carrier' "$Tests\b232_round_carrier\B232Res.vbp" $b232Needles
    Test-Vbp 'b232_round_carrier_x86' "$Tests\b232_round_carrier\B232Res.vbp" $b232Needles -Arch "x86"
    # §11.209 第二百二十六刀: Hex/Oct 的实参收窄 = CLng 那一档（先四入后进制 + 越界报 6）。
    # 真机 .temp/k225p/P305/P306/P307 全格一致。
    $b233Needles = @(
    "H1=ACE4",
    "H3=ACE4",
    "H5=ACE0",
    "H7=2",
    "H8=2",
    "H10=4",
    "H11=FFFFFFFE",
    "H12=2",
    "H13=2",
    "H15=ACE4",
    "H16=2",
    "H17=2",
    "H18=10",
    "H19=0",
    "H20=True",
    "H21=FFFFFFFE",
    "H22=FFFFFFFF",
    "H23=7FFFFFFF",
    "O1=126344",
    "O2=126343",
    "O6=37777777776",
    "O9=126340",
    "Y1=6/x",
    "Y2=6/x",
    "Y3=6/x",
    "Y4=0/80000000")
    Test-Vbp 'b233_hex_oct_narrow' "$Tests\b233_hex_oct_narrow\B233Res.vbp" $b233Needles
    Test-Vbp 'b233_hex_oct_narrow_x86' "$Tests\b233_hex_oct_narrow\B233Res.vbp" $b233Needles -Arch "x86"
    # §11.210 第二百二十七刀: Hex/Oct 的**答案宽度**跟载体档走（Byte 2 位 / Integer 4 位 / 其余 8 位）。
    # 真机 .temp/k225p/P308/P309/P310 全格一致。
    $b234Needles = @(
    "W1=FF FFFF FFFFFFFF FFFF",
    "W2=377 177777 37777777777 177777",
    "W3=10 10 10",
    "W4=0 0 0",
    "W5=80 8000 80000000",
    "W6=200 100000 20000000000",
    "W7=FFFE FF FFFFFFFE",
    "V1=2/FFFF",
    "V2=17/FF",
    "V3=3/FFFFFFFF",
    "V4=11/FFFF",
    "V5=177777",
    "V6=377",
    "V7=37777777777",
    "V8=2 5",
    "V9=FFFFFFFF 7",
    "V10=FFFFFFFF 4",
    "L1=1 9C40",
    "L2=1 116100")
    Test-Vbp 'b234_hex_oct_width' "$Tests\b234_hex_oct_width\B234Res.vbp" $b234Needles
    Test-Vbp 'b234_hex_oct_width_x86' "$Tests\b234_hex_oct_width\B234Res.vbp" $b234Needles -Arch "x86"
    # §11.211 第二百二十八刀: Sgn 没有变体位 —— Null ⇒ 94、文本非数值 ⇒ 13。
    # 真机 .temp/k225p/P313/P314/P315 全格一致。
    $b235Needles = @(
    "G1=-99/94",
    "G2=-99/94",
    "G3=-99/94",
    "G4=-99/94",
    "G5=-99/13",
    "G6=-99/13",
    "G7=1/0",
    "G8=-99/13",
    "G9=-99/94",
    "G10=1/0",
    "G11=-1/0",
    "N1=TrueTrueTrue",
    "N2=0000",
    "N3=-101/0")
    Test-Vbp 'b235_sgn_null_gate' "$Tests\b235_sgn_null_gate\B235Res.vbp" $b235Needles
    Test-Vbp 'b235_sgn_null_gate_x86' "$Tests\b235_sgn_null_gate\B235Res.vbp" $b235Needles -Arch "x86"
    # §11.212 第二百二十九刀: 整枚数组进 Hex/Oct 的实参位 ⇒ 13，目标一字不动。
    # 真机 .temp/k225p/P322 十二格逐行相同（x64 / x86）。
    $b236Needles = @(
    "H1=[keep]/13",
    "H2=[keep]/13",
    "H3=[keep]/13",
    "H4=[keep]/13",
    "H5=[keep]/13",
    "H6=[FFFFFFFB]/0",
    "H7=[FF]/0",
    "H8=[keep]/13",
    "H9=[keep]/13",
    "H10=[177773]/0",
    "H11=[FF]/0",
    "H12=[FFFFFFFB]/0")
    Test-Vbp 'b236_hex_oct_array_arg' "$Tests\b236_hex_oct_array_arg\B236Res.vbp" $b236Needles
    Test-Vbp 'b236_hex_oct_array_arg_x86' "$Tests\b236_hex_oct_array_arg\B236Res.vbp" $b236Needles -Arch "x86"
    # §11.213 第二百三十刀: Abs/Int/Fix 的整只槽实参在非变体面上一律严格
    # （Null ⇒ 94、文本非数值 ⇒ 13），变体面仍保 Null。真机 .temp/k225p/P324 十八格。
    $b237Needles = @(
    "S1=[keep]/13",
    "S2=[keep]/13",
    "S3=[2.5]/0",
    "S4=[keep]/94",
    "S5=[0]/0",
    "T1=[keep]/13",
    "T2=[keep]/13",
    "T3=[keep]/94",
    "T4=[-2]/0",
    "U1=[keep]/13",
    "U2=[keep]/13",
    "U3=[2.5]/0",
    "U4=[keep]/94",
    "V1=[keep]/13",
    "V2=[keep]/13",
    "V3=[n=2.5]/0",
    "W1=[]/0/True",
    "X1=[keep]/13")
    Test-Vbp 'b237_abs_string_face' "$Tests\b237_abs_string_face\B237Res.vbp" $b237Needles
    Test-Vbp 'b237_abs_string_face_x86' "$Tests\b237_abs_string_face\B237Res.vbp" $b237Needles -Arch "x86"
    # §11.214 第二百三十一刀: 右值里一次 raise ⇒ 语句整条中止，Variant 目标一个字不写。
    # 真机 .temp/k225p/P326 十四格逐行相同（x64 / x86）。
    $b238Needles = @(
    "Q1=[keep]/94/False",
    "Q2=[keep]/13/False",
    "Q3=[keep]/13/False",
    "Q4=[keep]/13/False",
    "Q5=[keep]/11/False",
    "Q6=[keep]/13/False",
    "Q7=[]/0/True",
    "Q8=[keep]/13/False",
    "Q9=[]/0/True",
    "Q10=[2.5]/0/False",
    "Q11=[keep]/94",
    "Q12=[keep]/13",
    "Q13=[keep]/11",
    "Q14=[-99]/13")
    Test-Vbp 'b238_variant_store_abort' "$Tests\b238_variant_store_abort\B238Res.vbp" $b238Needles
    Test-Vbp 'b238_variant_store_abort_x86' "$Tests\b238_variant_store_abort\B238Res.vbp" $b238Needles -Arch "x86"
    # §11.215 第二百三十二刀: CStr(<整只 Variant 槽>) 的 Null 面 —— 不论消费者是谁都是 94。
    # 真机 .temp/k225p/P327（十七格）：V1/V5 变体目标 keep/94、D1/D4 Double 目标 -99/94、
    # N1 Long 目标 -99/94、C1 拼接进 String keep/94、C2 Len 实参 keep/94、C3 拼接进变体
    # keep/94；Empty/文本/数值那一批照旧（V2/V3/V4/D2/D3/N2/N3/S2）。
    $b239Needles = @(
    "V1=[keep]/94/False",
    "V2=[]/0/False",
    "V3=[x]/0",
    "V4=[1.5]/0",
    "V5=[keep]/94",
    "D1=[-99]/94",
    "D2=[-99]/13",
    "D3=[2.5]/0",
    "D4=[-99]/94",
    "S1=[keep]/94",
    "S2=[]/0",
    "N1=[-99]/94",
    "N2=[-99]/13",
    "N3=[7]/0",
    "C1=[keep]/94",
    "C2=[keep]/94",
    "C3=[keep]/94")
    Test-Vbp 'b239_cstr_null_face' "$Tests\b239_cstr_null_face\B239Res.vbp" $b239Needles
    Test-Vbp 'b239_cstr_null_face_x86' "$Tests\b239_cstr_null_face\B239Res.vbp" $b239Needles -Arch "x86"
    # §11.216 第二百三十三刀: Hex/Oct 收到「文字档」的整只 Variant 槽。
    # 真机 .temp/k225p/P328（十四格）：H1 "x" ⇒ keep/13、H3 "" ⇒ keep/13、H2 "12" ⇒ C、
    # O2 "9" ⇒ 11、H4/L2 Null ⇒ Null（不报错）；S1/N1/C1 三个消费者也跟着 13。
    $b240Needles = @(
    "H1=[keep]/13/False",
    "H2=[C]/0",
    "H3=[keep]/13",
    "H4=[]/0/True",
    "H5=[D]/0",
    "H6=[FFFF]/0",
    "O1=[keep]/13",
    "O2=[11]/0",
    "S1=[keep]/13",
    "N1=[-99]/13",
    "N2=[-99]/13",
    "C1=[keep]/13",
    "L1=[keep]/13",
    "L2=[]/0/True")
    Test-Vbp 'b240_hex_oct_text' "$Tests\b240_hex_oct_text\B240Res.vbp" $b240Needles
    Test-Vbp 'b240_hex_oct_text_x86' "$Tests\b240_hex_oct_text\B240Res.vbp" $b240Needles -Arch "x86"
    # §11.217 第二百三十四刀: Err.Source / Err.Description 的「空串面」与「运行期 raise 面」。
    # 真机 .temp/k225p/p329.txt（十格）：无错误时两者皆空；用户 Err.Raise 的源与描述原样保留；
    # 运行期 13/11 的 Source 是**工程名**（真机 "P329"，本夹具 "B241Res"）、
    # Description 是 "Type mismatch"/"Division by zero"。改前 C3 两格都是空串（raise 站点没源）。
    $b241Needles = @(
    "E1=[]/0",
    "E2=[]/0",
    "E3=[mySrc]/[myDesc]/5",
    "E4=[]/[]/0",
    "E7=13/[B241Res]/[Type mismatch]",
    "E8=[]/[]/0",
    "E9=11/[B241Res]/[Division by zero]",
    "E10=0/0/0")
    Test-Vbp 'b241_err_source_desc' "$Tests\b241_err_source_desc\B241Res.vbp" $b241Needles
    Test-Vbp 'b241_err_source_desc_x86' "$Tests\b241_err_source_desc\B241Res.vbp" $b241Needles -Arch "x86"
    # §11.218 第二百三十五刀: `Err.Source = v` / `Err.Description = v` 的写面。
    # 真机 .temp/k226p/p330.txt（十格）：赋值只动那一格文本、Number 不动；
    # `Err.Raise 5`（省掉源与描述）**不清格**（A2/A9），只有 `Err.Clear` 才清。
    # 改前这两句整份工程编不过（error C2106: '=' 左操作数必须为左值）。
    $b242Needles = @(
    "A1=[s1]/[d1]/0",
    "A2=[s1]/[d1]/5",
    "A3=[]/[]/0",
    "A4=[]/[only desc]/0",
    "A5=[only src]/[]/0",
    "A6=[over]/[rd]/5",
    "A7=[]/[]/0",
    "A8=13/[B242Res]/[after13]",
    "A9=[B242Res]/[x]/5",
    "A10=[ss]/[dd]/0")
    Test-Vbp 'b242_err_assign' "$Tests\b242_err_assign\B242Res.vbp" $b242Needles
    Test-Vbp 'b242_err_assign_x86' "$Tests\b242_err_assign\B242Res.vbp" $b242Needles -Arch "x86"
    # §11.219 第二百三十六刀: `Err.HelpFile` / `Err.HelpContext` 读写两面 + 五参 `Err.Raise`。
    # 真机 .temp/k227p/p331.txt（九格）：赋值能存能读、Number 不动；`Err.Raise` 缺参保留两格；
    # `Err.Raise 5,"s1","d1","hf",7` 的两格照设（改前被截成三参 ⇒ 空串/0）。
    $b243Needles = @(
    "B1=[h1]/42/0",
    "B2=[h1]/42/5",
    "B3=[]/0/0",
    "B4=[hf]/7/5/[s1]/[d1]",
    "B5=[]/0/0",
    "B6=[]/9/0",
    "B7=[]/0/0",
    "B8=13/[]/3",
    "B9=[]/0/0")
    Test-Vbp 'b243_err_help' "$Tests\b243_err_help\B243Res.vbp" $b243Needles
    Test-Vbp 'b243_err_help_x86' "$Tests\b243_err_help\B243Res.vbp" $b243Needles -Arch "x86"
    # §11.220 第二百三十七刀: Hex/Oct 的第四阶 —— 64 位载体 (LongLong / ULongLong)。
    # VB6 没有 LongLong，读数由 twinBASIC 台出 (.temp/k228p/tbhex, 0.15.1047):
    # Hex(CLngLng(-1)) = 16 位 / Oct 22 位；正值不补零；负值掩到 64 位；变体槽装 I8 时同值。
    $b244Needles = @(
    "L1=FFFFFFFFFFFFFFFF/1777777777777777777777/len=16",
    "L2=0/0/len=1",
    "L3=10/20/len=2",
    "L4=80000000/20000000000/len=8",
    "L5=100000000/40000000000/len=9",
    "L6=FFFFFFFF00000000/1777777777740000000000/len=16",
    "L9=FFFFFFFF/37777777777",
    "L10=FFFF/177777",
    "L11=FFFFFFFFFFFFFFFF/1777777777777777777777",
    "L12=100000000/40000000000",
    "L13=FFFFFFFFFFFFFFFF/1777777777777777777777",
    "L14=12345678/2215053170",
    "L15=100000000/40000000000",
    "L16=FFFFFFFFFFFFFFFF/1777777777777777777777")
    Test-Vbp 'b244_hex_oct_longlong' "$Tests\b244_hex_oct_longlong\B244Res.vbp" $b244Needles
    Test-Vbp 'b244_hex_oct_longlong_x86' "$Tests\b244_hex_oct_longlong\B244Res.vbp" $b244Needles -Arch "x86"
    # §11.221 第二百三十八刀: Hex/Oct 的第五阶 —— 指针宽载体 (LongPtr)。
    # 判据 twinBASIC 两边各量一遍 (.temp/k229p/tbptr, 0.15.1047):
    #   win64 (LenB=8): 16 位 / Oct 22 位; win32 (LenB=4): 8 位 / Oct 11 位。
    # 位数 = 载体宽度 ⇒ 这两套针按架构分开；P2/P3/P5/P6/P8/P9 两架构同值。
    $b245x64 = @(
    "P1=FFFFFFFFFFFFFFFF/1777777777777777777777/lenb=8",
    "P2=10/20",
    "P3=12345678/2215053170",
    "P4=FFFFFFFFFFFFFFFF/1777777777777777777777",
    "P5=FFFFFFFFFFFFFFFF/len=16",
    "P6=12345678/2215053170",
    "P7=FFFFFFFFFFFFFFFF/1777777777777777777777",
    "P8=FFFFFFFF/37777777777",
    "P9=FFFF/177777")
    $b245x86 = @(
    "P1=FFFFFFFF/37777777777/lenb=4",
    "P2=10/20",
    "P3=12345678/2215053170",
    "P4=FFFFFFFF/37777777777",
    "P5=FFFFFFFFFFFFFFFF/len=16",
    "P6=12345678/2215053170",
    "P7=FFFFFFFF/37777777777",
    "P8=FFFFFFFF/37777777777",
    "P9=FFFF/177777")
    Test-Vbp 'b245_hex_oct_longptr' "$Tests\b245_hex_oct_longptr\B245Res.vbp" $b245x64
    Test-Vbp 'b245_hex_oct_longptr_x86' "$Tests\b245_hex_oct_longptr\B245Res.vbp" $b245x86 -Arch "x86"
    # §11.222 第二百四十刀: Err.Description 的默认表（11 枚 → 87 枚 + 三条边缘）。
    # 真机一键扫 .temp/k230p/P335: 1..4000 里只有 87 个号不是兑底句；
    # P336/P337: 9999 兑底、-1 Automation error、0 与 65536 改报 5；P338: 非法号不动 help 两格。
    $b246Needles = @(
    "D1=3/Return without GoSub",
    "D2=28/Out of stack space",
    "D3=53/File not found",
    "D4=91/Object variable or With block variable not set",
    "D5=424/Object required",
    "D6=481/Invalid picture",
    "D7=746/Replacements too long",
    "D8=9999/Application-defined or object-defined error",
    "D9=-1/Automation error",
    "D10=-1/d3/s3",
    "D11=9999/[]",
    "D12=5/Invalid procedure call or argument/hf=hf0/hc=77/src=B246Res",
    "D13=5/Invalid procedure call or argument/hf=hf1/hc=88/src=B246Res")
    Test-Vbp 'b246_err_default_desc' "$Tests\b246_err_default_desc\B246Res.vbp" $b246Needles
    Test-Vbp 'b246_err_default_desc_x86' "$Tests\b246_err_default_desc\B246Res.vbp" $b246Needles -Arch "x86"
    # §11.223 第二百四十一刀: `Error(n)` 函数面（与 Err.Raise 的默认描述同表，但号门/负号不同）。
    # 真机 twin .temp/k231p/P347（同一份夹具源码改 Print #f）逐格对照；两架构同值。
    $b247Needles = @(
    "E1=[Division by zero]",
    "E2=[Application-defined or object-defined error]",
    "E3=[]/len=0",
    "E4=[Application-defined or object-defined error]",
    "E5=[Type mismatch]",
    "E6=num=6/[Overflow]/s=[]",
    "E7=[Application-defined or object-defined error]/num=0",
    "E8=num=13/[Type mismatch]",
    "E9=num=94/[Invalid use of Null]",
    "E10=[Application-defined or object-defined error]/[Division by zero]/num=0",
    "E11=[Invalid procedure call or argument]/[Invalid procedure call or argument]",
    "E12=[]/num=0/[Type mismatch]")
    Test-Vbp 'b247_err_function' "$Tests\b247_err_function\B247Res.vbp" $b247Needles
    Test-Vbp 'b247_err_function_x86' "$Tests\b247_err_function\B247Res.vbp" $b247Needles -Arch "x86"
    # §11.224 第二百四十二刀: vbNullString 的空指针语义沿赋值/返回/形参/变体槽保真。
    # 针脚取自同一份源码的 VB6 孪生 .temp/k232p/P349（只把 Debug.Print 换成 Print #f）。
    $b248Needles = @(
    "N1=True/0/0",
    "N2=False",
    "N3=True/0",
    "N4=[x]/False",
    "N5=True/1",
    "N6=True/False",
    "N7=True/False",
    "N8=True",
    "N9=8/True",
    "N10=8/False",
    "N11=True",
    "N12=False/0",
    "N13=False",
    "N14=False",
    "N15=False")
    Test-Vbp 'b248_null_bstr_face' "$Tests\b248_null_bstr_face\B248Res.vbp" $b248Needles
    Test-Vbp 'b248_null_bstr_face_x86' "$Tests\b248_null_bstr_face\B248Res.vbp" $b248Needles -Arch "x86"
    # §11.225 第二百四十三刀: `&` 与 Null/Empty 的口径（一侧 Null 当空串、Empty 当空串、
    # 两侧都 Null ⇒ Null）。针脚取自同一份源码的 VB6 孪生 .temp/k233p/P354。
    $b249Needles = @(
    "D1=0/[x]",
    "D2=0/[xy]",
    "D3=0/[x]",
    "D4=0/[]",
    "D5=0/True",
    "D6=0/False/8/[x]",
    "D7=0/False",
    "D8=94/[Invalid use of Null]",
    "D9=94/[Invalid use of Null]",
    "D10=0/[1]",
    "D11=0/[x1.5]",
    "D12=0/[xTrue]",
    "D13=0/False/[3.5]",
    "D14=0/False/[True]",
    "D15=0/[x]",
    "D16=0/[x]",
    "D17=0/0",
    "D18=0/[x]",
    "D19=0/[ab]",
    "D20=0/True",
    "D21=0/False/[x]")
    Test-Vbp 'b249_amp_null_face' "$Tests\b249_amp_null_face\B249Res.vbp" $b249Needles
    Test-Vbp 'b249_amp_null_face_x86' "$Tests\b249_amp_null_face\B249Res.vbp" $b249Needles -Arch "x86"
    # §11.226 第二百四十四刀: `+` 与 Null/Empty 的口径（与 `&` 相反，`+` 是 Null 传播：
    # 任一侧 Null ⇒ 结果 Null；String/Long 目标 94 且目标不变、Variant 目标 IsNull=True）。
    # 针脚取自同一份源码的 VB6 孪生 .temp/k233p/P355（夹具工程 B250Res）。
    $b250Needles = @(
    "E1|num=94|[Invalid use of Null]|s=[]",
    "E2|num=94|s=[]",
    "E3|num=0|isnull=True",
    "E4|num=0|isnull=True",
    "E5|num=0|isnull=True",
    "E6|num=0|isnull=True",
    "E7|num=0|isnull=True",
    "E8|num=0|isnull=False|[x]",
    "E9|num=0|[1]",
    "E10|num=0|[0]",
    "E11|num=0|n=1",
    "E12|num=0|s=[x]",
    "E13|num=0|[12]",
    "E14|num=0|[3]",
    "E15|num=0|n=3",
    "E16|num=0|s=[3]",
    "E17|num=13|[Type mismatch]",
    "E18|num=94|n=3",
    "E19|num=94|[Invalid use of Null]",
    "E20|num=0|n=2")
    Test-Vbp 'b250_add_null_face' "$Tests\b250_add_null_face\B250Res.vbp" $b250Needles
    Test-Vbp 'b250_add_null_face_x86' "$Tests\b250_add_null_face\B250Res.vbp" $b250Needles -Arch "x86"
    # §11.228 第二百四十八刀: `&` 里 Null 的数组元素 / UDT 成员 / With 成员。
    # 真机 .temp/k233p/P358：一侧 Null 当空串（F1–F4）、两侧都 Null ⇒ Null（F5 True / F6 94）。
    $b251Needles = @(
    "F1|num=0|[x]",
    "F2|num=0|[y]",
    "F3|num=0|[x]",
    "F4|num=0|[x]",
    "F5|num=0|isnull=True",
    "F6|num=94|[Invalid use of Null]",
    "F7|num=0|[xa]",
    "F8|num=0|[xb]")
    Test-Vbp 'b251_amp_null_member' "$Tests\b251_amp_null_member\B251Res.vbp" $b251Needles
    Test-Vbp 'b251_amp_null_member_x86' "$Tests\b251_amp_null_member\B251Res.vbp" $b251Needles -Arch "x86"
    # §11.229 第二百四十七刀: `On Error GoTo 0` 也清 Err（真机 P357 9 格）。
    # 连带修好：Resume Next 不得跳过紧跟其后的 `On Error ...` 语句（真机 BCS 的 a=0）。
    $b252Needles = @(
    "A1|num=5|[Invalid procedure call or argument]|src=B252Res",
    "A2|num=0|[]|src=",
    "A3|num=0",
    "A4|num=6",
    "A5|num=0",
    "A6|num=7",
    "A7|num=0",
    "B2|num=5|[Invalid procedure call or argument]",
    "B1|num=0")
    Test-Vbp 'b252_onerror_goto0' "$Tests\b252_onerror_goto0\B252Res.vbp" $b252Needles
    Test-Vbp 'b252_onerror_goto0_x86' "$Tests\b252_onerror_goto0\B252Res.vbp" $b252Needles -Arch "x86"
    # §11.230 第二百四十八刀: Mid 语句的边角（真机 P359 14 格）。
    $b253Needles = @(
    "M1|num=5|[]",
    "M2|num=5|[]",
    "M3|num=5|[]",
    "M4|num=0|[abc]",
    "M5|num=0|[abc]",
    "M6|num=5|[abc]",
    "M7|num=5|[abc]",
    "M8|num=5|[abc]",
    "M9|num=0|[azc]",
    "M10|num=0|[azc]",
    "M11|num=5|[abc]",
    "M12|num=5|[abc]",
    "M13|num=94|isnull=True|vt=1",
    "M14|num=5|[]|vt=8")
    Test-Vbp 'b253_mid_stmt_edges' "$Tests\b253_mid_stmt_edges\B253Res.vbp" $b253Needles
    Test-Vbp 'b253_mid_stmt_edges_x86' "$Tests\b253_mid_stmt_edges\B253Res.vbp" $b253Needles -Arch "x86"
    # §11.231 第二百四十九刀: Mid 余下边角（定长串 / Empty / Null 替换串 / 长度不一致 / Mid$）。
    $b254Needles = @(
    "F2|num=0|[azcde]|len=5",
    "F3|num=0|[abcde]",
    "F4|num=0|[abcz ]",
    "F5|num=5|isempty=False|vt=8",
    "F6|num=94|[abc]",
    "F7|num=0|[abc]",
    "F8|num=0|[abx]",
    "F9|num=0|[axc]",
    "F10|num=0|[azc]")
    Test-Vbp 'b254_mid_stmt_edges2' "$Tests\b254_mid_stmt_edges2\B254Res.vbp" $b254Needles
    Test-Vbp 'b254_mid_stmt_edges2_x86' "$Tests\b254_mid_stmt_edges2\B254Res.vbp" $b254Needles -Arch "x86"
    # §11.232 第二百五十刀: 定长串的各条赋值路径 (局部/模块级/UDT 字段/一维二维数组元素)
    # 与收口 (短补空格、长截右)、Empty/Null 右值、未赋值元素 = N 个 NUL。
    $b255Needles = @(
    "A1|[abcde]|len=5|num=0",
    "A2|[ab   ]|len=5|cat=[ab   x]",
    "A3|[     ]|len=5",
    "A4|[123  ]|len=5|num=0",
    "A5|[12.7 ]|len=5",
    "A6|[True ]|len=5",
    "A7|[     ]|len=5|num=0",
    "A8|[abc  ]|len=5|num=94",
    "A9|[abcde]|len=5|num=0",
    "A10|[ab   ]|len=5",
    "A11|[     ]|len=5|num=0",
    "A12|[abc  ]|len=5|num=94",
    "A13|fy=[abc]|len=3",
    "A14|len=5|[abcde]",
    "A15|[abcde]|len=5|num=0",
    "A16|[ZZZZZ]|len=5",
    "A17|[abcde]|len=5",
    "A18|[abcde]|len=5|num=0",
    "A19|[ab   ]|len=5",
    "A20|[     ]|len=5",
    "A21|[     ]|len=5|num=0",
    "A22|[abc  ]|len=5|num=94",
    "A23|[123  ]|len=5",
    "A24|[azc  ]|len=5|num=0",
    "A25|[abcde]|len=5",
    "A26|[abcde]|len=5|num=0",
    "A27|[ab   ]|len=5",
    "A28|len=5|asc=0|vt=8",
    "A29|isempty=False|catlen=5",
    "A30|[abc  ]|len=5|num=94",
    "A31|[     ]|len=5|num=0",
    "A32|[abcd]|len=4|num=0",
    "A33|[ab  ]|len=4",
    "A34|[abcd]|len=4|num=0",
    "A35|[ab  ]|len=4",
    "A36|lb=1|ub=2|lb2=1|ub2=2")
    Test-Vbp 'b255_fixedstr_array' "$Tests\b255_fixedstr_array\B255Res.vbp" $b255Needles
    Test-Vbp 'b255_fixedstr_array_x86' "$Tests\b255_fixedstr_array\B255Res.vbp" $b255Needles -Arch "x86"
    # §11.233 第二百五十一刀: 字符串二元比较与 Select Case 的 VB6 口径 —— 按真实长度比而不是
    # wcscmp 截到 NUL（不补空格；NUL 是普通字符）。真机 P364b / P365 / P366 / P367。
    $b256Needles = @(
    "C1|False",
    "C2|False",
    "C3|False",
    "C4|False",
    "C5|False",
    "C6|1",
    "C7|True",
    "C8|False",
    "C9|True",
    "C10|False",
    "C11|-1",
    "C12|False",
    "C13|False",
    "C14|True",
    "C15|True",
    "C16|False",
    "C17|False",
    "C18|False|len=2",
    "C19|False|False",
    "C20|True|True",
    "C21|False",
    "D1|pad=MISS",
    "D3|emptyVsNul=MISS",
    "D4|range=HIT",
    "D5|varNul=MISS",
    "D6|varPad=MISS")
    Test-Vbp 'b256_strcmp_nul' "$Tests\b256_strcmp_nul\B256Res.vbp" $b256Needles
    Test-Vbp 'b256_strcmp_nul_x86' "$Tests\b256_strcmp_nul\B256Res.vbp" $b256Needles -Arch "x86"
    # §11.234 第二百五十二刀: Option Compare Text 档的同一族口径 —— 与 Binary 不同：内嵌 NUL
    # **剔掉**再比（`"a" = "a" & Chr$(0)` True），但一侧长度 0 而另一侧非 0 一律不等；
    # 空格依旧不补。真机 P368 / P369。
    $b257Needles = @(
    "T1|True",
    "T2|False",
    "T3|True",
    "T4|False",
    "T5|True",
    "T6|True",
    "T7|0",
    "T8|-1",
    "T9|0",
    "T10|1",
    "T11|True",
    "T12|False",
    "T13|False",
    "T14|varNul=HIT",
    "T15|varPad=MISS",
    "U1|True",
    "U2|False",
    "U3|False",
    "U4|True",
    "U5|False",
    "U6|True",
    "U7|False",
    "U8|-1",
    "U9|1",
    "U10|False",
    "U11|True",
    "U12|2",
    "U13|False",
    "U14|False")
    Test-Vbp 'b257_text_cmp_nul' "$Tests\b257_text_cmp_nul\B257Res.vbp" $b257Needles
    Test-Vbp 'b257_text_cmp_nul_x86' "$Tests\b257_text_cmp_nul\B257Res.vbp" $b257Needles -Arch "x86"
    # §11.235 第二百五十三刀: 搜索面遇内嵌 NUL —— InStr/InStrRev 不截断、Like 的 `?` `#` `*`
    # `[...]` 都把 NUL 当普通字符（源串与模式两侧都算）；空 haystack/needle 老口径不变。
    # 真机 P370 / P371。
    $b258Needles = @(
    "V1|1",
    "V2|2",
    "V3|3",
    "V4|0",
    "V5|3",
    "V6|2",
    "V7|3",
    "V8|False",
    "V9|True",
    "V10|1",
    "V11|0",
    "V12|3",
    "V13|1",
    "V14|3",
    "V15|2",
    "W1|True",
    "W2|False",
    "W3|True",
    "W4|True",
    "W5|True",
    "W6|False",
    "W7|False",
    "W8|True",
    "W9|True",
    "W10|True",
    "W11|False",
    "W12|True",
    "W13|True")
    Test-Vbp 'b258_search_nul' "$Tests\b258_search_nul\B258Res.vbp" $b258Needles
    Test-Vbp 'b258_search_nul_x86' "$Tests\b258_search_nul\B258Res.vbp" $b258Needles -Arch "x86"
    # §11.236 第二百五十四刀: Like / Is 的优先级 = 比较档（与 `=` 同档, 比 `&` 松），
    # 且非字符串操作数按 CStr 折串（`1 Like "1"`）。真机 P373 / P374 / P375。
    $b259Needles = @(
    "Y1|False",
    "Y2|True",
    "Y3|True",
    "Y4|11",
    "Y5|True",
    "Y6|True",
    "Y7|True",
    "Y8|11",
    "Y9|11",
    "Z1|True",
    "Z2|11",
    "Z3|11",
    "Z4|True",
    "N1|True",
    "N2|True",
    "N3|True",
    "N4|False",
    "N5|True",
    "N6|True",
    "N7|True",
    "N8|11")
    Test-Vbp 'b259_prec_like' "$Tests\b259_prec_like\B259Res.vbp" $b259Needles
    Test-Vbp 'b259_prec_like_x86' "$Tests\b259_prec_like\B259Res.vbp" $b259Needles -Arch "x86"
    # §11.237 第二百五十五刀: 搜索面的文本档 —— 文本档里 NUL **不剔**（位置照实报），
    # 只折叠大小写；binary 档（compare=0）仍区分大小写。真机 P376。
    $b260Needles = @(
    "K1|2",
    "K2|1",
    "K3|2",
    "K4|1",
    "K5|0",
    "K6|2",
    "K7|3",
    "K8|2",
    "K9|0",
    "K10|3",
    "K11|2",
    "K12|4",
    "K13|0",
    "K14|1")
    Test-Vbp 'b260_search_text_nul' "$Tests\b260_search_text_nul\B260Res.vbp" $b260Needles
    Test-Vbp 'b260_search_text_nul_x86' "$Tests\b260_search_text_nul\B260Res.vbp" $b260Needles -Arch "x86"
    # §11.238 第二百五十六刀: Replace / Split / Filter 与内嵌 NUL。
    # 二进制档**没命中时必须原样返回整串**（R2/B4/B5/B11/B13）—— 这一格曾把结果按 NUL 截断。
    $b261Needles = @(
    "R1|a~X",
    "R2|a~B",
    "R3|aX",
    "R4|aX",
    "R5|a~~X",
    "R6|AXC",
    "R7|ABC",
    "B3|3",
    "B4|a~B",
    "B5|a~B",
    "B6|a~X~B",
    "B7|a~X~B",
    "B8|~~",
    "B9|3",
    "B11|a~",
    "B12|~",
    "B13|3",
    "S1|2|1|1",
    "S2|2|",
    "S3|1|3",
    "S4|2|b~c",
    "F1|2",
    "F2|1",
    "F3|1",
    "F4|a~B",
    "F5|2")
    Test-Vbp 'b261_replace_nul' "$Tests\b261_replace_nul\B261Res.vbp" $b261Needles
    Test-Vbp 'b261_replace_nul_x86' "$Tests\b261_replace_nul\B261Res.vbp" $b261Needles -Arch "x86"
    # §11.239 第二百五十七刀: Like 的 `*` 跨中段 NUL 的回溯（含空串与 `*`、`?` 命中 NUL）。
    $b262Needles = @(
    "T1|True",
    "T2|True",
    "T3|True",
    "T4|True",
    "T5|True",
    "T6|True",
    "T7|True",
    "T8|False",
    "T9|True",
    "T10|True",
    "T11|True",
    "T12|False",
    "T13|True",
    "T14|True",
    "T15|True",
    "T16|True",
    "T17|True",
    "T18|True")
    Test-Vbp 'b262_like_star_nul' "$Tests\b262_like_star_nul\B262Res.vbp" $b262Needles
    Test-Vbp 'b262_like_star_nul_x86' "$Tests\b262_like_star_nul\B262Res.vbp" $b262Needles -Arch "x86"
    # §11.240 第二百五十八刀: Is 与逻辑运算混用（比较档高于逻辑档、布尔与数值位运算）。
    $b263Needles = @(
    "U1|True",
    "U2|False",
    "U3|True",
    "U4|True",
    "U5|False",
    "U6|False",
    "U7|True",
    "U8|False",
    "U9|False",
    "U10|True",
    "U11|True",
    "U12|False",
    "U13|True",
    "U14|True",
    "U15|False",
    "U16|False",
    "U17|1",
    "U18|0",
    "U19|False",
    "U20|big")
    Test-Vbp 'b263_is_logical' "$Tests\b263_is_logical\B263Res.vbp" $b263Needles
    Test-Vbp 'b263_is_logical_x86' "$Tests\b263_is_logical\B263Res.vbp" $b263Needles -Arch "x86"
    # §11.241 第二百五十九刀: Like 的字符组面（`]` 的两种身份、组内 NUL、文本档折叠）。
    $b264Needles = @(
    "K1|True",
    "K2|False",
    "K3|True",
    "K4|True",
    "K5|False",
    "K6|True",
    "K7|True",
    "K8|False",
    "K9|True",
    "K10|False",
    "K11|True",
    "K12|False",
    "K13|True",
    "K14|False",
    "K15|True",
    "K16|True",
    "K17|True",
    "M1|False",
    "M2|False",
    "M3|False",
    "M4|False",
    "M5|False",
    "M6|True",
    "M7|True",
    "M8|False",
    "M9|False",
    "M10|False",
    "M11|False",
    "M12|False",
    "M13|False",
    "M14|False",
    "L1|True",
    "L2|True",
    "L3|False",
    "L4|False",
    "L5|True",
    "L6|False",
    "L7|True",
    "L8|True",
    "L9|True",
    "L10|True",
    "L11|False",
    "L12|False",
    "L13|True",
    "L14|False")
    Test-Vbp 'b264_like_groups' "$Tests\b264_like_groups\B264Res.vbp" $b264Needles
    Test-Vbp 'b264_like_groups_x86' "$Tests\b264_like_groups\B264Res.vbp" $b264Needles -Arch "x86"
# §11.242 (第二百六十刀): Like 的退化区间与不可解析模式 —— 真机 P388/P389/P390/P391/P392/P394/P393。
    # ① 组尾/组首的 `-` 是字面成员（[a-] = {a,-}、[-a] = {-,a}）；② 反向区间 [c-a] / [a-9] / [a--]
    # 与未闭合组 [abc / [a- / [! 都是 **Err 93**（抛点在组被求值那刻：前面失配或输入已尽不抛；
    # 取反组已命中时先答 False —— R1/X1 = False、R2/X2 = E93）；③ 空组 `[]` 零宽（P1/P2 = True），
    # 取反的空组 `[!]` 谁也不匹配。文本档 T1..T8 由 B265Text 自己的 LKT 在 Option Compare Text 下求值。
    $b265Needles = @(
        "A1|T", "A2|T", "A3|F", "B1|T", "B2|F", "B3|F", "C1|F", "C2|T",
        "D1|T", "D2|T", "D3|F", "E1|T", "E2|F",
        "F1|E93", "F2|E93", "F3|E93", "F4|E93",
        "G1|E93", "G2|E93", "G3|E93",
        "H1|T", "H2|T", "H3|F",
        "I1|T", "I2|T", "I3|T", "I4|F",
        "J1|F", "J2|F", "J3|T",
        "K1|T", "K2|T", "K3|F",
        "L1|E93", "L2|E93", "L3|E93",
        "M1|T", "M2|F",
        "N1|F", "N2|F", "N3|T", "N4|T",
        "O1|E93", "O2|F", "O3|T", "O4|T",
        "P1|T", "P2|T", "P3|F", "P4|F",
        "Q1|F", "Q2|F",
        "R1|F", "R2|F", "R3|F",
        "S1|F", "S2|F", "S3|F",
        "U1|93|Invalid pattern string", "U2|93|Invalid pattern string",
        "T1|T", "T2|T", "T3|E93", "T4|E93", "T5|F", "T6|F", "T7|F", "T8|F")
    Test-Vbp 'b265_like_ranges' "$Tests\b265_like_ranges\B265Res.vbp" $b265Needles
    Test-Vbp 'b265_like_ranges_x86' "$Tests\b265_like_ranges\B265Res.vbp" $b265Needles -Arch "x86"
    # 账 §11.243 (第二百六十一刀): 字符组**内部**的 `?` / `*` / `#` 是字面成员（不是通配符）。
    # 真机 P395 (37 格) / P396 (31 格) / P397 (文本档 14 格)：NUL 那几格是决定性读数
    # （`Chr$(0) Like "[?]"` = False —— 若当通配符就是 True）；端点是通配符字符的区间按字符码比
    # （`[#-?]` = 0x23..0x3F、`[?-a]` = 0x3F..0x61），反向的 `[a-?]` 仍 Err 93；
    # 组内多个 `-` 左到右读（`[a-c-e]` = {a..c, -, e}）。文本档 W1..W14 由 B266Text 自己的 LKT 求值。
    $b266Needles = @(
        "A1|T", "A2|F", "A3|F", "A4|T", "A5|T", "A6|F", "A7|T", "B1|T",
        "B2|F", "B3|F", "B4|F", "B5|T", "C1|T", "C2|F", "C3|F", "C4|F",
        "C5|T", "C6|T", "D1|T", "D2|F", "D3|F", "D4|T", "D5|F", "D6|E93",
        "E1|T", "E2|F", "E3|F", "E4|F", "E5|T", "E6|F", "E7|T", "F1|T",
        "F2|T", "F3|F", "F4|F", "F5|T", "F6|T", "G1|T", "G2|T", "G3|T",
        "G4|T", "G5|F", "H1|T", "H2|T", "H3|F", "H4|T", "H5|T", "H6|F",
        "I1|T", "I2|F", "I3|T", "I4|T", "I5|T", "I6|F", "I7|E93", "I8|E93",
        "J1|E93", "J2|E93", "J3|T", "J4|T", "J5|F", "J6|E93", "K1|T", "K2|F",
        "K3|F", "K4|T", "K5|T", "K6|F", "W1|T", "W2|F", "W3|F", "W4|T",
        "W5|F", "W6|T", "W7|F", "W8|T", "W9|F", "W10|E93", "W11|T", "W12|T",
        "W13|T", "W14|F")
    Test-Vbp 'b266_like_group_wild' "$Tests\b266_like_group_wild\B266Res.vbp" $b266Needles
    Test-Vbp 'b266_like_group_wild_x86' "$Tests\b266_like_group_wild\B266Res.vbp" $b266Needles -Arch "x86"
    # 账 §11.244 (第二百六十二刀): Split 的边界参数（真机 P398 34 格 / P400 15 格 / P402 4 格）。
    # ① limit < -1 ⇒ Err 5（来源 = 工程名）；② limit = 0 ⇒ **空数组**（UB=-1）；
    # ③ 空分隔符不切、且**优先于 limit**（Split("abc","",0) = ["abc"]）；
    # ④ 空表达式 + 非空分隔符 ⇒ 空数组；⑤ Null（表达式或分隔符）⇒ Err 94；
    # ⑥ compare 参数真的生效。夹具一律 `Debug.Print "…" & helper(…)` 形状（见账 §11.245）。
    $b267Needles = @(
        "A1|UB=2|LB=0|[a]|[b]|[c]", "A2|UB=2|LB=0|[a]|[b]|[c]", "A3|UB=-1|LB=0", "A4|UB=0|LB=0|[a,b,c]", "A5|UB=1|LB=0|[a]|[b,c]", "A6|UB=2|LB=0|[a]|[b]|[c]", "A7|UB=2|LB=0|[a]|[b]|[c]", "A8|E5",
        "B1|UB=-1|LB=0", "B2|UB=0|LB=0|[abc]", "B3|UB=0|LB=0|[]", "B4|UB=0|LB=0|[a,b]", "C1|UB=1|LB=0|[]|[]", "C2|UB=2|LB=0|[a]|[]|[b]", "C3|UB=2|LB=0|[a]|[b]|[]", "C4|UB=3|LB=0|[]|[]|[]|[]",
        "D1|E94", "D2|UB=-1|LB=0", "D3|UB=0|LB=0|[a,b]", "D4|E94", "E1|UB=0|LB=0|[aXbXc]", "E2|UB=2|LB=0|[a]|[b]|[c]", "E3|UB=1|LB=0|[a]|[b]", "G1|[a-b-c]",
        "G2|[]", "L1|E5", "L2|E5", "L3|E5", "M1|UB=-1|LB=0", "M2|UB=-1|LB=0", "M3|UB=-1|LB=0", "M4|UB=0|LB=0|[]",
        "P1|UB=0|LB=0|[a]", "P2|UB=0|LB=0|[a]", "P3|UB=-1|LB=0", "Q1|UB=0|LB=0|[abc]", "Q2|UB=0|LB=0|[abc]", "Q3|UB=0|LB=0|[abc]", "S1|5|B267Res|Invalid procedure call or argument", "S2|0|UB=-1")
    Test-Vbp 'b267_split_edges' "$Tests\b267_split_edges\B267Res.vbp" $b267Needles
    Test-Vbp 'b267_split_edges_x86' "$Tests\b267_split_edges\B267Res.vbp" $b267Needles -Arch "x86"
    # C30-11 §11.245 (第二百六十三刀): 错误帧口径 —— callee 里被 On Error Resume Next 接住的错误
    # 不算调用方那条语句 raise: r = H(Null) 照常赋值、Print 照印; callee 自己那条语句仍中止。
    # 真机 22 格 (.temp/k245p 的 P405 / P406)。
    $b268Needles = @(
        "A1|E94", "A2|E94", "A3|E94", "A4|3", "A5|T", "A6|E94", "A7|E94",
        "B1|E94", "B2|E94", "B3|E94", "C1|UB=1", "C2|UB=1", "C3|E94", "C4|94",
        "D1|after-1-94", "D2|after-1-94", "D4|cont-1-94", "D5|7|13", "D6|8|11",
        "D7|E94|UB=1", "D8|E94|E94", "D9|OLD|13")
    Test-Vbp 'b268_err_resume_shapes' "$Tests\b268_err_resume_shapes\B268Res.vbp" $b268Needles
    Test-Vbp 'b268_err_resume_shapes_x86' "$Tests\b268_err_resume_shapes\B268Res.vbp" $b268Needles -Arch "x86"
    # C30-11 §11.246 (第二百六十四刀): Join/Filter 的源、分隔符、元素三档。
    # 真机 31 格 (.temp/k246p P407..P412)。
    $b269Needles = @(
        "J01=/13", "J02=/13", "J03=/13", "J04=/13", "J05=/0", "J06=ab/0", "J07=1|2|3/0", "J08=a b/0",
        "J09=a,/0", "J10=/94", "J11=/0", "J12=a5b/0", "J13=ab/0", "J14=/94", "J15=/94", "J16=/13",
        "J17=/5", "J18=/5", "U01=0/13", "U02=0/13",
        "F01=/13", "F02=/13", "F03=/94", "F04=/94", "F05=/94", "F06=UB=0|LB=0|[1]/0",
        "F07=UB=1|LB=0|[a]|[b]/0", "F08=UB=0|LB=0|[ab]/0", "F09=/13", "F10=/94", "F11=/13", "J19=/13")
    Test-Vbp 'b269_join_filter_null' "$Tests\b269_join_filter_null\B269Res.vbp" $b269Needles
    Test-Vbp 'b269_join_filter_null_x86' "$Tests\b269_join_filter_null\B269Res.vbp" $b269Needles -Arch "x86"
    # §11.247: Replace 只返回 start 起的后缀；省略 count 仍为 -1。
    $b270Needles = @(
        "R01=aaa/0", "R02=aa/0", "R03=/0", "R04=a~B|3/0", "R05=aa/0", "R06=bb/0",
        "R07=X|1/0", "R08=X|1/0", "R09=XB|2/0", "R10=B|1/0", "R11=AbA/0", "R12=bb/0",
        "R13=bb/0", "R14=aaa/0", "R15=AbA/0", "R16=bbb/0", "R17=baa/0", "R18=AbA/0", "R19=bb/0")
    Test-Vbp 'b270_replace_start_defaults' "$Tests\b270_replace_start_defaults\B270Res.vbp" $b270Needles
    Test-Vbp 'b270_replace_start_defaults_x86' "$Tests\b270_replace_start_defaults\B270Res.vbp" $b270Needles -Arch "x86"
    # §11.248: Replace 的 start < 1 / count < -1 报 5，赋值目标不动。
    $b271Needles = @(
        "A1=KEEP/5", "A2=KEEP/5", "A3=KEEP/5", "A4=KEEP/5", "A5=KEEP/5", "A6=KEEP/5",
        "V1=KEEP/5", "V2=KEEP/5", "L1=KEEP/5", "L2=KEEP/5", "N1=/0", "N2=/0", "N3=aaa/0", "N4=bbb/0", "L3=bb/0", "L4=aaa/0")
    Test-Vbp 'b271_replace_invalid_args' "$Tests\b271_replace_invalid_args\B271Res.vbp" $b271Needles
    Test-Vbp 'b271_replace_invalid_args_x86' "$Tests\b271_replace_invalid_args\B271Res.vbp" $b271Needles -Arch "x86"
    # §11.249: On Error GoTo -1 清 Err + 结异常态；没有未结异常时 Resume 报 20。
    $b272Needles = @(
        "G1a=5", "G1b=0", "G1c=swallowed/7", "G1d=0", "E1=reenter/2/9", "E1 done=0",
        "E2=resume/20", "E2 done=0", "E3=resume/20", "E3 done=0", "E4=in/5", "E4 done=0",
        "E5 done=0", "E6=resumed", "E6 done=20", "E7=in/7", "E7 done=7")
    Test-Vbp 'b272_err_goto_minus1' "$Tests\b272_err_goto_minus1\B272Res.vbp" $b272Needles
    Test-Vbp 'b272_err_goto_minus1_x86' "$Tests\b272_err_goto_minus1\B272Res.vbp" $b272Needles -Arch "x86"
    # §11.250: Option Compare Text 的搜索面/大小写面/Like 面折非 ASCII；比较面仍走 CompareStringW 区域语言序。
    $b273Needles = @(
        "K1=0", "K2=True", "K3=-1/1", "K4=0", "K5=0", "K6=2", "K7=0", "K8=2", "K9=1",
        "K10=0", "K11=True", "K12=True", "K13=196/228", "K14=223", "K15=65/97",
        "K16=True/True", "K17=1/True", "K18=done")
    Test-Vbp 'b273_text_fold_nonascii' "$Tests\b273_text_fold_nonascii\B273Res.vbp" $b273Needles
    Test-Vbp 'b273_text_fold_nonascii_x86' "$Tests\b273_text_fold_nonascii\B273Res.vbp" $b273Needles -Arch "x86"
    # §11.251: Join/Filter 的源元素类型门（Join 类型化数组 5、Filter 同源 13）、
    # 未分配动态数组 Join = ""、Null 元素 94、对象元素 450，且 raise 时目标不动。
    $b274Needles = @(
        "K1=SENT/5", "K2=/0", "K3=/0", "K4=SENT/94", "K5=1-2-3/0",
        "K6=a b c/0", "K7=abc/0", "K8=notarray/13", "K9=notarray/450", "K10=a-b-c/0")
    Test-Vbp 'b274_join_filter_types' "$Tests\b274_join_filter_types\B274Res.vbp" $b274Needles
    Test-Vbp 'b274_join_filter_types_x86' "$Tests\b274_join_filter_types\B274Res.vbp" $b274Needles -Arch "x86"
    # §11.252 (第二百七十刀): InStr/InStrRev 的空针交回查找起点、Mid 省略与显式负数之分、
    # String/Space 的负计数报 5，且任何一格 raise 时目标一个字都不写（Variant/String/Long 三档）。
    $b275Needles = @(
        "N1=4/0", "N2=5/0", "N3=SENT/94", "N4=SENT/94", "N5=SENT/94", "N6=0/0", "N7=0/0",
        "N8=0/0", "N9=2/0", "N10=[SENT]/5", "N11=[SENT]/5", "N12=[]/0", "N13=[SENT]/5",
        "N14=[SENT]/5", "N15=2/0/0", "N17=SENT/94",
        "X1=[SENT]/5", "X2=[]/0", "X3=[SENT]/5", "X4=[SENT]/5", "X5=[]/0", "X6=[]/0",
        "X7=SENT/5", "X8=SENT/5", "X10=[SENT]/5", "X11=[SENT]/5", "X12=SENT/5",
        "Y1=[KEEP]/5", "Y2=[KEEP]/5", "Y3=[KEEP]/5", "Y4=[KEEP]/5", "Y5=[]/0", "Y6=99/5", "Y7=[KEEP]/94")
    Test-Vbp 'b275_arg_edges' "$Tests\b275_arg_edges\B275Res.vbp" $b275Needles
    Test-Vbp 'b275_arg_edges_x86' "$Tests\b275_arg_edges\B275Res.vbp" $b275Needles -Arch "x86"
    # §11.253 (第二百七十一刀): Val 的整数字面量档（裸 & 八进制、mod 2^32 有符号、>64 位报 6）
    # 与 D 指数；Trim/LTrim/RTrim/UCase/LCase 对 Null 字面量「Null 进 Null 出」；Len 吃同族 V 出口。
    $b276Needles = @(
        "V1=12.5/0", "V2=16/0", "V3=15/0", "V4=15/0",
        "V5=-3.5/0", "V6=1000/0", "V7=0/0", "V8=0/0",
        "V9=SENT/94", "V10=0/0", "V11=0/0", "V12=12/0",
        "V13=7/0", "V14=0/0", "V15=-1/0", "V16=1000/0",
        "V17=0.5/0", "V18=5/0", "V19=1/0", "V20=1.2/0",
        "S1=[ 5]/0", "S2=[-5]/0", "S3=[ .5]/0", "S4=[ 1E+15]/0",
        "S5=[ 0]/0", "R1=[cba]/0", "R2=[]/0", "R3=[SENT]/94",
        "I1=2/0", "I2=2/0", "I3=4/0", "I4=0/0",
        "Z1=[NULL]/0", "Z2=[]/0", "A1=0/0", "A2=0/0",
        "A3=0/0", "A4=1/0", "A5=2147483647/0", "A6=-2147483648/0",
        "A7=0/0", "A8=0/0", "A9=15/0", "A10=16/0",
        "B1=150/0", "B2=1000/0", "B3=1/0", "B4=1/0",
        "B5=2/0", "B6=0/0", "B7=12/0", "B8=7/0",
        "B9=0/0", "B10=0/0", "T1=[NULL]/0", "T2=[NULL]/0",
        "T3=[NULL]/0", "T4=[]/0", "T5=[NULL]/0", "T6=[NULL]/0",
        "T7=[a]/0", "C1=1/0", "C2=1.5/0", "W1=[KEEP]/94",
        "W2=[KEEP]/94", "W3=[KEEP]/94", "W4=[]/0", "W5=[NULL]/0",
        "W6=[a]/0", "W7=True/0", "W10=255/0", "W11=16/0",
        "W12=-1/0", "W13=150/0", "W14=0/0", "M1=-1/0",
        "M2=1/0", "M3=-1/0", "M4=SENT/6", "M5=SENT/6",
        "M7=NULL/0", "M8=NULL/0", "M9=NULL/0")
    Test-Vbp 'b276_val_text' "$Tests\b276_val_text\B276Res.vbp" $b276Needles
    Test-Vbp 'b276_val_text_x86' "$Tests\b276_val_text\B276Res.vbp" $b276Needles -Arch "x86"
    # §11.254 (第二百七十二刀): 比较站吃「Variant 调用结果」时的 Null 传播
    # （`(Trim(Null) = "")` / `(x = Trim(Null))` / `(x = Null)` 一律 Null；String 目标仍 94）。
    $b277Needles = @(
        "C1=NULL/0", "C2=NULL/0", "C3=NULL/0", "C4=NULL/0",
        "C5=NULL/0", "C6=NULL/0", "C7=NULL/0", "C8=NULL/0",
        "C9=NULL/0", "C10=True/0", "C11=NULL/0", "C12=True/0",
        "C13=NULL/0", "C14=NULL/0", "C15=NULL/0", "S1=KEEP/94",
        "I2=F/0", "I3=F/0", "I4=T/0", "S2=KEEP/94",
        "V2=NULL/0", "V3=NULL/0", "V4=NULL/0", "E1=NULL/0",
        "E2=NULL/0", "E3=NULL/0", "E4=NULL/0", "W1=NULL/0")
    Test-Vbp 'b277_cmp_null_call' "$Tests\b277_cmp_null_call\B277Res.vbp" $b277Needles
    Test-Vbp 'b277_cmp_null_call_x86' "$Tests\b277_cmp_null_call\B277Res.vbp" $b277Needles -Arch "x86"
    # §11.255 (第二百七十三刀): Null 进「标量目标 / 条件位」—— 标量目标收 Null 可传播的
    #   比较/逻辑右值 ⇒ 94 且目标一字不动；条件位把 Null 当假。真机对照 .temp/k255p/P280+P282。
    $b278Needles = @(
        "B1=True/94", "B2=True/94", "B3=True/94", "L1=99/94",
        "L2=99/94", "L3=99/94", "M1=7/94", "M3=7/94",
        "Y1=7/94", "Y3=7/94", "D1=1.5/94", "D3=1.5/94",
        "C1=2.5/94", "S3=KEEP/94", "S4=KEEP/94", "S5=KEEP/94",
        "F1=F/0", "F2=F/0", "F3=0/0", "F4=E/0",
        "F5=0/0", "R1=NULL/0", "R2=SENT/94", "R3=SENT/94",
        "R4=SENT/94", "R5=True/0", "R6=1/0", "R7=Null/0")
    Test-Vbp 'b278_null_scalar' "$Tests\b278_null_scalar\B278Res.vbp" $b278Needles
    Test-Vbp 'b278_null_scalar_x86' "$Tests\b278_null_scalar\B278Res.vbp" $b278Needles -Arch "x86"
    # 账 §11.256 (第二百七十四刀): Null 落到「分支选择」的两处消费者 —— IIf 的条件位与
    # Select Case 的主语/标签。真机读数 (.temp/k256p 的 P283/P284/P285)：
    #   ① Select Case (Trim(Null)="") / (x="") / Null 三形**全落 Case Else**；
    #   ② IIf 的条件是 Null/Variant ⇒ 当假(2)；两支各自物化(IIf(True,Null,2) ⇒ Null)。
    # S 族是零回归护栏（非 Null 的 Select Case / IIf 逐字照旧）。
    $b279Needles = @(
        "A1|E|0", "A2|E|0", "A3|E|0",
        "H1|2|0", "H2|2|0", "H3|2|0", "H4|2|0", "H5|False|0", "H6|NULL|0",
        "S1|2|0", "S2|a|0", "S3|2|0", "S4|10|0", "S5|hit|0", "S6|miss|0")
    Test-Vbp 'b279_null_branch' "$Tests\b279_null_branch\B279Res.vbp" $b279Needles
    Test-Vbp 'b279_null_branch_x86' "$Tests\b279_null_branch\B279Res.vbp" $b279Needles -Arch "x86"
    # 账 §11.257 (第二百七十五刀): 三值逻辑 + `Case Null` 的 94 + IIf 答被选中那一支的子类型。
    # 真机读数 (.temp/k257p 的 P287/P288，VB6Mini)：
    #   G: Or 有真则真、And 有假则假、Xor 任一 Null 即 Null、Not Null = Null；
    #   A4/R6..R10: 定型主语 + `Case Null` ⇒ **进该支且 Err=94**；R6 是多值标签；
    #   R3/R4/R5: 主语是 Null 或 Variant ⇒ 落 Case Else、Err=0（不抛）；
    #   T: IIf 交回**被选中那一支自己的子类型**（Boolean 不许压成 -1）。
    $b280Needles = @(
        "A4|N|94",
        "G1|True|0", "G2|NULL|0", "G3|NULL|0", "G4|False|0", "G5|NULL|0",
        "G6|NULL|0", "G7|NULL|0", "G8|True|0", "G9|NULL|0", "G10|NULL|0",
        "T1|True|0", "T2|False|0", "T3|True|0", "T4|-1|0", "T5|T|0", "T6|5|0",
        "T7|1|0", "T8|True|0", "T9|2|0", "T10|True|0", "T11|True|0", "T12|True|0",
        "R1|hit|0", "R2|hit|0", "R3|E|0", "R4|E|0", "R5|E|0",
        "R6|hit|94", "R7|N|94", "R8|N|94", "R9|N|94", "R10|N|94")
    Test-Vbp 'b280_three_value_logic' "$Tests\b280_three_value_logic\B280Res.vbp" $b280Needles
    Test-Vbp 'b280_three_value_logic_x86' "$Tests\b280_three_value_logic\B280Res.vbp" $b280Needles -Arch "x86"
    # 账 §11.258 (第二百七十六刀): Null 标签不止裸 `Case Null` —— `Case Is <op> Null` 与
    #   `Case a To Null` 在**定型**主语上同样「进该支且 Err=94」（真机 .temp/k258p 的 P289/P290）。
    #   主语是 Null 或 Variant 时仍一动不动（C7/C9 的 `E/0`）；先命中的支获胜（D5 取 `Case 2`）。
    $b281Needles = @(
        "C1|is|94", "C2|is|94", "C3|hit|94", "C4|hit|94", "C5|is|94",
        "C6|is|94", "C7|E|0", "C8|is|94", "C9|E|0", "C10|is|94",
        "D1|is|94", "D2|hit|94", "D3|hit|94", "D4|is|94", "D5|2|0")
    Test-Vbp 'b281_null_is_label' "$Tests\b281_null_is_label\B281Res.vbp" $b281Needles
    Test-Vbp 'b281_null_is_label_x86' "$Tests\b281_null_is_label\B281Res.vbp" $b281Needles -Arch "x86"
    # 账 §11.259 (第二百七十七刀): Null 进字符串函数族 —— 「Null 进 Null 出」那一派
    #   (Len / Left / Right / Mid) 与「94 那一派」(Replace / InStrRev / Chr / AscW / CStr / Split)。
    #   真机 .temp/k259p 的 P291/P292/P294：L1..M4 是 Null/0，M3 的起点位仍是 94，
    #   P1/V1/C1/A1/S1/SP1 是 94，D 组非 Null 路径一字不动（G5 = Integer:-1）。
    $b282Needles = @(
        "L1|N|0", "L2|N|0", "L3|N|0", "R1|N|0", "M1|N|0", "M2|N|0", "M3|E|94",
        "M4|N|0", "L4|N|0", "T1|N|0", "U2|N|0", "P1|E|94", "V1|E|94", "C1|E|94",
        "A1|E|94", "S1|E|94", "SP1|err=94|isarr=False", "G1|String:ab|0", "G5|Integer:-1|0")
    Test-Vbp 'b282_null_str_family' "$Tests\b282_null_str_family\B282Res.vbp" $b282Needles
    Test-Vbp 'b282_null_str_family_x86' "$Tests\b282_null_str_family\B282Res.vbp" $b282Needles -Arch "x86"
    # §11.260: Str/StrComp 的首参 Null 字面量走 Null 进 Null 出；StrReverse(Null)
    # 真机是 Empty/94，仍走原路作回归。非 Null 路径作对照。
    $b283Needles = @(
        "N1|N|0", "N2|E|94", "N3|N|0",
        "G1|String: 5|0", "G2|String:cba|0", "G3|Integer:-1|0")
    Test-Vbp 'b283_null_str_conv' "$Tests\b283_null_str_conv\B283Res.vbp" $b283Needles
    Test-Vbp 'b283_null_str_conv_x86' "$Tests\b283_null_str_conv\B283Res.vbp" $b283Needles -Arch "x86"
    # §11.261: InStr 的两枚字符串位收到 Null 字面量/Variant 槽时走 Null 进 Null 出；
    # start/compare 仍是数值档（Null => 94），窄 Long 目标报错且不动，条件/比较/算术按 Null 传播。
    $b284Needles = @(
        "N1|N|0", "N2|N|0", "N3|N|0", "N4|N|0", "N5|N|0", "N6|N|0",
        "X1|E|94", "X2|E|94",
        "S1|N|0", "S2|N|0", "S3|N|0", "S4|N|0", "S5|N|0", "S6|N|0",
        "C1|99|94", "C2|F|0", "C3|N|0", "C4|N|0", "C5|N|0", "C6|N|0",
        "G1|Long:2|0", "G2|Long:3|0", "G3|Long:3|0")
    Test-Vbp 'b284_instr_null' "$Tests\b284_instr_null\B284Res.vbp" $b284Needles
    Test-Vbp 'b284_instr_null_x86' "$Tests\b284_instr_null\B284Res.vbp" $b284Needles -Arch "x86"
    # §11.262 (第二百八十刀): Like 的 Null 传播（Null/0、Boolean 目标 94、条件位当假、
    # Not/And 后仍是 Null）、Format 的 Null 两形（值位 Null ⇒ 空串/0，format 位 Null ⇒ 94，
    # 串值 + 纯数值格式原样交回）、Str(变体槽) 按子类型出字。
    # 真机 .temp/k260p/real/p296.txt + .temp/k262p/real2/p297.txt 逐行对过。
    # 欠格（**故意不在本夹具**）：InStr 三参形的首参位置规则 —— 真机 `InStr("ab", Null, 1)` /
    #   `InStr("ab", "b", Null)` 都是 **13**（首参按 start 位解），C3 仍按 (s1,s2,compare) 错位。
    #   那一格与 Null 传播无关，留在账里另开一刀。
    $b285Needles = @(
        "A1|N|0", "A2|N|0", "A3|False|94", "A4|F|0", "A5|N|0", "A6|N|0",
        "A7|Boolean:True|0",
        "C1|String:|0", "C2|E|94", "C3|E|94", "C4|String:|0", "C5|String:abc|0",
        "C6|String:5|0", "C7|String:5|0", "C8|String:|0",
        "D5|N|0", "D6|String: 5|0", "D7|String: 1.5|0", "D8|String: 0|0",
        "D9|String:True|0",
        "E1|F|0", "E2|F|0", "E3|F|0", "E4|N|0")
    Test-Vbp 'b285_null_like_format' "$Tests\b285_null_like_format\B285Res.vbp" $b285Needles
    Test-Vbp 'b285_null_like_format_x86' "$Tests\b285_null_like_format\B285Res.vbp" $b285Needles -Arch "x86"
    # §11.262 的发码形状针（--emit-c 逐行读数，两台同形）：
    #   前两枚 = Like 的两侧各交整只 VARIANT 进 vb6_LikeNullV（不是把 Null 先折成空串）；
    #   第三枚 = Boolean 目标改走严格赋值站（真机 94 且目标不动）；
    #   第四枚 = `And True` 交同表的按值入口（三值逻辑 ⇒ Null）；
    #   第五枚 = Str(变体槽) 改道到 vb6_StrV；第六枚 = 比较站认得这枚出口（Str(Null)="" ⇒ False）。
    Test-EmitcShape 'b285_like_null_shape' @(
        "$Tests\b285_null_like_format\B285Main.bas") @(
        'v = vb6_LikeNullV(vb6_VariantFromValue(vb6_BSTR_FromStr(L"a")), vb6_VariantNull(), 0);',
        'v = vb6_LikeNullV(vb6_VariantNull(), vb6_VariantFromValue(vb6_BSTR_FromStr(L"a")), 0);',
        'vb6_Bool_AssignFromVariant(&b, vb6_LikeNullV(',
        'vb6_VarLogicNullVB(1, vb6_LikeNullV(',
        'v = vb6_StrV(v2);',
        'vb6_VCmpNullVVal(vb6_StrV(vb6_VariantNull()),'
    )
    # 反针：Null 不许在到达出口前被宽松口折成空串（那会把 Null/0 变成 False/0）。
    Test-EmitcAbsent 'b285_like_null_lesion' @(
        "$Tests\b285_null_like_format\B285Main.bas") @(
        'vb6_LikeNullV(vb6_VariantToString(',
        'vb6_Like(vb6_VariantToString('
    )
    # §11.263 (第二百八十一刀): InStr 的位置权威。24 格读数全部是真机 P299
    # (.temp/k263p/real/p299.txt) 原句搬过来的 —— 三参形恒为 (Start, String1, String2)：
    #   首参是串 ⇒ 先折 CLng ⇒ 13 (B03/B13/B22)；Start 位 = CLng 口径
    #   (数值串收 B17、非数值串 13、Null 94 B07、Empty 5 B10、0/负数 5 B16/B19、
    #    超出长度 0 B20、1.9 取整 B18)；String1/String2 为 Null 照旧出 Null (B06/B08)；
    #   compare 位只认 0/1，其余 5 (B21)、Null 94 (B09)。
    $b286Needles = @(
        "B01|Long:2|0", "B02|Long:2|0", "B03|E|13", "B04|E|13", "B05|E|13",
        "B06|N|0", "B07|E|94", "B08|N|0", "B09|E|94", "B10|E|5",
        "B11|Long:2|0", "B12|Long:2|0", "B13|E|13", "B14|E|13", "B15|Long:2|0",
        "B16|E|5", "B17|Long:2|0", "B18|Long:2|0", "B19|E|5", "B20|Long:0|0",
        "B21|E|5", "B22|E|13", "B23|E|5", "B24|Long:3|0", "B286-DONE")
    Test-Vbp 'b286_instr_position' "$Tests\b286_instr_position\B286Res.vbp" $b286Needles
    Test-Vbp 'b286_instr_position_x86' "$Tests\b286_instr_position\B286Res.vbp" $b286Needles -Arch "x86"
    # §11.263 的发码形状针：
    #   前两枚 = 需要折档的 Start 提成一条独立语句 (start 本就最左求值 ⇒ 次序不变)，
    #            这样实参表里没有“调用”，§B164 的 gate ④ 还能提名 needle 的现造串；
    #   第三枚 = 四参形走 vb6_InStrC，compare 位原样交下去 (不再被截掉)；
    #   第四枚 = 整型 Start 不包任何转换 (b177 的 `_own_N` 形状因此不变)。
    Test-EmitcShape 'b286_instr_position_shape' @(
        "$Tests\b286_instr_position\B286Main.bas") @(
        'const int32_t _own_clng_',
        '= vb6_CLng(vb6_BSTR_FromStr(L"abc"));',
        'vb6_InStrC(2, vb6_BSTR_FromStr(L"abab"), vb6_BSTR_FromStr(L"B"), 1)',
        'vb6_InStr(2, vb6_CStrLong(1234), vb6_CStrLong(3))'
    )
    # 反针：Start 位绝不能收下一枚裸串（那就是“首参是串 ⇒ 按 (s1,s2,cmp) 重排”的老痐），
    #   也不能再出现「行内 vb6_CLng(」包 Start 的形状 (提不成语句的只剩条件里那几处)。
    Test-EmitcAbsent 'b286_instr_position_lesion' @(
        "$Tests\b286_instr_position\B286Main.bas") @(
        'vb6_InStr(vb6_BSTR_FromStr(',
        'vb6_InStrC(vb6_BSTR_FromStr(',
        'vb6_InStrV(vb6_BSTR_FromStr('
    )
    # §11.264 (第二百八十二刀): Str 的串槽 / Boolean 槽。27 格读数全部是真机 P300
    # (.temp/k264p/real/p300.txt) 原句搬过来的：
    #   串槽 = 严格数值解析（vb6_NumVal 的 oleaut32 口径）："5" ⇒ " 5"、"5.5" ⇒ " 5.5"、
    #     " 5 " ⇒ " 5"、" -5 " ⇒ "-5"、"1e3" ⇒ " 1000"、"&H10" ⇒ " 16"；
    #     非数值串 / 空串 / 纯空格 / 尾部垃圾 ⇒ **13** 且目标变量不动；
    #   Boolean 槽 = "True"/"False"（无前导空格）；Null ⇒ Null；Empty ⇒ " 0"。
    $b287Needles = @(
        "S01|String: 5|0", "S02|String: 5.5|0", "S03|String: 5|0", "S04|E|13",
        "S05|E|13", "S06|E|13", "S07|String: 1000|0", "S08|String: 16|0",
        "S09|String:True|0", "S10|N|0", "S11|String: 0|0", "S12|String: 5|0",
        "S13|E|13", "S14|String: 123|0", "S15|String:-123|0", "S16|String: 1.5|0",
        "S17|String: 5|0", "S18|E|13", "S19|String: 5|0", "S20|String:-5|0",
        "S21|String: 5|0", "S22|E|13", "S23|String: 5|0", "S24|String:-.5|0",
        "S25|String:False|0", "S26|String:True|0", "S27|String:False|0", "B287-DONE")
    Test-Vbp 'b287_str_string_slot' "$Tests\b287_str_string_slot\B287Res.vbp" $b287Needles
    Test-Vbp 'b287_str_string_slot_x86' "$Tests\b287_str_string_slot\B287Res.vbp" $b287Needles -Arch "x86"
    # §11.264 的发码形状针：
    #   前两枚 = 串槽改道到收串的出口（字面量那形先被 §B164 提名成临时串，变量形直接借）；
    #   第三四枚 = Boolean 槽走 vb6_StrBool（True/False 两头）；
    #   第五枚 = 整数槽与浮点槽的旧出口一字未动（证人）。
    Test-EmitcShape 'b287_str_string_slot_shape' @(
        "$Tests\b287_str_string_slot\B287Main.bas") @(
        'vb6_StrStr(_own_1)',
        'vb6_StrStr(s)',
        'vb6_StrBool((-1))',
        'vb6_StrBool(0)',
        'vb6_StrDbl(1.5)'
    )
    # 反针：串槽不许落回 `vb6_Str(int32_t)`（BSTR 是指针，与 int32_t 同宽 ⇒ 静默把地址当号），
    #   也不许回到 vb6_Val 的宽松口径（vb6_VariantToDouble 对非数值串静默给 0）。
    Test-EmitcAbsent 'b287_str_string_slot_lesion' @(
        "$Tests\b287_str_string_slot\B287Main.bas") @(
        'vb6_Str(_own_',
        'vb6_StrStr(vb6_VariantToDouble(',
        'vb6_StrStr(vb6_CStr('
    )
    # §11.265 (第二百八十三刀): 内置函数的**数值槽**收到 String 实参。25 格读数全部是真机
    # P301/P302/P303/P304 (.temp/k265p/real/p304.txt) 原句搬过来的：
    #   串实参 = CLng 那一档严格解析（vb6_NumVal 的 oleaut32 口径）：
    #     Space("3")/Space(" 3 ") = 3 空格、Space("-1") = **5**、Space("abc") = **13**；
    #     Chr("65") = "A"、Chr("abc") = 13；Hex("255") = "FF"、Oct("8") = "10"、Hex("abc") = 13；
    #     Mid("abcdef","2") = "bcdef"、Left("abc","2") = "ab"；
    #   浮点实参按半到偶收窄 —— Space(2.7) = 3 空格（旧形 C 截断答 2）；
    #   Variant 串同值（既有那一臂）；Null ⇒ 94、Empty ⇒ 0 那一档照旧。
    # 病形：BSTR 与 int32_t 同宽，裸交进形参 = 把串指针低位当号（Space(s) 于是去申请
    # 十亿个字符，P302 那一轮真的写出了 2.16GB 的单行文件）。
    $b288Needles = @(
        "N01|String:[   ]|0", "N02|String:[   ]|0", "N03|E|13", "N04|E|5",
        "N05|String:[   ]|0", "N06|String:[A]|0", "N07|E|13", "N08|String:[FF]|0",
        "N09|String:[10]|0", "N10|E|13", "N11|String:[bcdef]|0", "N12|String:[ab]|0",
        "N13|String:[xxx]|0", "N14|String:[   ]|0", "N15|String:[A]|0", "N16|String:[FF]|0",
        "N17|E|94", "N18|E|94", "N19|String:[]|0", "N20|String:[   ]|0",
        "N21|String:[A]|0", "N22|String:[FF]|0", "N23|Double:5|0", "N24|Long:6|0",
        "N25|Boolean:True|0", "B288-DONE")
    Test-Vbp 'b288_builtin_numeric_string_slot' "$Tests\b288_builtin_numeric_string_slot\B288Res.vbp" $b288Needles
    Test-Vbp 'b288_builtin_numeric_string_slot_x86' "$Tests\b288_builtin_numeric_string_slot\B288Res.vbp" $b288Needles -Arch "x86"
    # §11.265 的发码形状针：
    #   前二枚 = Space/Chr 的串槽过完 vb6_NumVal 再收窄（变量形，P302 C14 的崩溃格）；
    #   第三枚 = Hex 的串槽（§11.209 那一站，**一层**折算 —— 两站都开就是双层 numval）；
    #   第四枚 = 浮点槽按 CLng 收窄（Space(2.7)）；第五枚 = Mid 的起始槽。
    Test-EmitcShape 'b288_builtin_numeric_string_slot_shape' @(
        "$Tests\b288_builtin_numeric_string_slot\B288Main.bas") @(
        'vb6_Space(vb6_CLng(vb6_NumVal(s)))',
        'vb6_Chr(vb6_CLng(vb6_NumVal(s)))',
        'vb6_Hex(vb6_CLng(vb6_NumVal(s)))',
        'vb6_Space(vb6_CLng(2.7000000000000002))',
        'vb6_Mid(vb6_BSTR_FromStr(L"abcdef"), vb6_CLng(vb6_NumVal('
    )
    # 反针：串槽不许落回裸交（`vb6_Space(s)` / `vb6_Chr(s)` = BSTR 指针当 int32_t 号），
    #   也不许双层折算（`vb6_NumVal(vb6_CLng(` 实测 AV：内层已是 int32_t）。
    Test-EmitcAbsent 'b288_builtin_numeric_string_slot_lesion' @(
        "$Tests\b288_builtin_numeric_string_slot\B288Main.bas") @(
        'vb6_Space(s)',
        'vb6_Chr(s)',
        'vb6_NumVal(vb6_CLng(',
        'vb6_NumVal(2.7000000000000002)'
    )
    # 账 #305 §B190 (第一百九十刀): 类实例成员的动态数组与访问形状检查。
    # 验证: 类成员 Long 静态数组 (声明 Long) 的访问形状与模块级 Long 数组。
    # 目标确认 MG=8204 / MC=8204 (mod-vs-class VT 一致), x64 同形,
    # 3 宿主回归 EXIT=0, 8/8 探针形状通过。
    $b190MemberArrayExpected = @(
        "R1=100", "S1=100", "R2=200", "S2=200", "R3=300", "S3=300", "R4=400", "S4=400",
        "G1=T1", "H1=T1", "G2=T2", "H2=T2", "G3=T3", "H3=T3", "G4=T4", "H4=T4",
        "SUM=1000", "UB=4", "VT=8195", "V1=100", "V2=200", "V3=300", "V4=400",
        "C1=100", "C2=200", "C3=300", "C4=400", "CSUM=1000", "CUB=4",
        "Q1=hello", "Q2=42", "E1=4", "E2=300", "E3=999", "E4=8195",
        "L1=1", "L2=4", "L3=5", "L4=9", "MG=8195", "MC=8195", "DONE"
    )
    Test-Vbp 'b190_memberarray' "$Tests\b190_memberarray\B190.vbp" $b190MemberArrayExpected
    Test-Vbp 'b190_memberarray_x86' "$Tests\b190_memberarray\B190.vbp" $b190MemberArrayExpected -Arch "x86"
    # 账 #305 §B216 (第一百一十九刀): 「一枚工程类实例进后期绑定的槽」这一问今天只许有一个答案。
    # 九形同台、两架构各钉一遍 (读数在 .build/k845_*_run.txt, BASE = C3_k117 那一台):
    #   A1..A4 = 泛 Object 槽的四条 RHS 形 (行内 New / 局部类变量 / 模块级 As New / 返回工程类的函数),
    #            改前改后都交 tn=B216Impl + 晚绑定 42 —— 这一族是**不许动**的证人 (第一百一十八刀
    #            读数 X 的「通的那六形」在本夹具里就是它们, 归一不许把它们改坏)。
    #   V1/V2  = Variant 槽那一站 (#404, 格②) 的正靶: 改前那一站连表都不问, 发的是
    #            vb6_VariantFromValue(裸实例), _Generic 的指针臂投成 vt=9 而 pdispVal 是一枚
    #            vb6_cls_B216Impl* ⇒ tn=Object、stderr `vb6_ComCall: method "Twice" not found` +
    #            late 交空 (两台同形); 改后交的是包装器 ⇒ tn=B216Impl + late=42, 而 vt 照旧 9
    #            (钉 vt 那一手是为了别把这条改道读成"档也换了")。
    #   N1/N2  = 格① 的正靶: 同一枚**表外**类 B216Plain (与 B216Impl 只差 BEGIN/MultiUse 那一块)
    #            的两臂。改前 N1 (行内 New) 交 Nothing 而 N2 (模块级 As New 的变量) 交裸指针 ——
    #            一个问句两个答案; 归一之后两臂同答那枚裸实例 (tn=Object / isNothing=False,
    #            两条读数逐字相同)。⚠ 台账 #443 当初把坏法写成"归一成交 Nothing", 开工前的本机
    #            A/B 把它推翻了 (两处实物见 cgen_base_type.cpp 那一格的注释), 这两形钉的就是**改后**
    #            真正落地的方向。
    #   N3     = 表外那一档的 Variant 形, 本刀**没动** (照旧 tn=Object): 它欠的是「要不要给这类
    #            模块 mint 一枚最小 COM 档」那句口径 = #407 同一条, 别把它读成已修。
    $b216Needles = @("A1-inlineNew-tn=B216Impl late=42", "A2-classVar-tn=B216Impl late=42",
                     "A3-moduleNew-tn=B216Impl late=42", "A4-fnResult-tn=B216Impl late=42",
                     "V1-variant-inlineNew-vt=9 tn=B216Impl late=42",
                     "V2-variant-classVar-vt=9 tn=B216Impl late=42",
                     "N1-plain-inlineNew-tn=B216Plain isNothing=False",
                     "N2-plain-moduleNew-tn=B216Plain isNothing=False",
                     "N3-plain-variant-tn=B216Plain", "B216-DONE")
    Test-Vbp 'b216_slot_arm_answers' "$Tests\b216_slot\B216d.vbp" $b216Needles
    Test-Vbp 'b216_slot_arm_answers_x86' "$Tests\b216_slot\B216d.vbp" $b216Needles -Arch "x86"
    # 发码针 (同一问只许从唯一发码处出): 四形 + Variant 两形都问那一位主人。
    # §11.100 (第一百一十八刀): 缺省 Instancing 的 B216Plain 也进表 (registerable=false,
    # progId/clsid 空), 所以它的三形**同样要走这一位主人** —— 读数从 Object 变成类名，
    # 与 VB6 TypeName 一致。
    Test-EmitcShape 'b216_slot_stations_ask_one_owner' @("$Tests\b216_slot\B216d.vbp") @(
        '(void*)vb6_ComObject_FromInstance(vb6_FindCoClassDesc("B216Impl"), (void*)vb6_cls_B216Impl_New())',
        '(void*)vb6_ComObject_FromBorrowedInstance(vb6_FindCoClassDesc("B216Impl"), (void*)vb6_Main_MakeImpl())',
        'vb6_ReleaseObject((void**)&vo1); vo1 = _vref',
        'vb6_ReleaseObject((void**)&vo4); vo4 = _vref',
        'v1 = vb6_VariantFromValue((void*)vb6_ComObject_FromInstance(vb6_FindCoClassDesc("B216Impl"), (void*)vb6_cls_B216Impl_New()));',
        'v2 = vb6_VariantFromValue((void*)vb6_ComObject_FromBorrowedInstance(vb6_FindCoClassDesc("B216Impl"), (void*)a));',
        '(void*)vb6_ComObject_FromInstance(vb6_FindCoClassDesc("B216Plain"), (void*)vb6_cls_B216Plain_New())',
        '(void*)vb6_ComObject_FromBorrowedInstance(vb6_FindCoClassDesc("B216Plain"), (void*)mP)',
        'vb6_ReleaseObject((void**)&po1); po1 = _vref',
        'vb6_ReleaseObject((void**)&po2); po2 = _vref',
        'pv = vb6_VariantFromValue((void*)vb6_ComObject_FromInstance(vb6_FindCoClassDesc("B216Plain"), (void*)vb6_cls_B216Plain_New()));')
    Test-EmitcAbsent 'b216_slot_never_boxes_bare_instance' @("$Tests\b216_slot\B216d.vbp") @(
        'vb6_VariantFromValue((vb6_cls_B216Impl',
        'vb6_VariantFromValue((vb6_cls_B216Plain',
        '((void)(a), (void*)0)')
    # 账 #305 §B217 (第一百二十一刀): ByRef Variant 实参那一站每次调用取走**两枚**引用 —— 站点自己
    # 问 `vb6_ComObject_From*Instance` 取一枚, 装箱那一臂 `vb6_VariantObject` 又 AddRef 一枚
    # (vb6rtl_variant.h:243-248 的注释写明它为什么要 AddRef), 而站点 mint 的具名临时槽 `_vb6_vararg_N`
    # 全仓没人收回。本刀把**装箱多取的那一枚**在语句末收回, 走 emitStmtList 里与
    # `ansiOutParams_`/`ansiTempsToFree_` 同一条收尾道; 剩下那一枚(实例自己的)的归属 = §B187/#407
    # 那句没拍的口径, 本格刻意不动它 —— 所以读数是"行为一字不变、记账少一枚"。
    #   P1/P2 = 被调方**仍然看得见**那枚对象 (vt=9 / tn=类名) ⇒ 收回落在调用之后而不是之前。
    #           P2 是这条顺序的靶: 一条语句两枚装箱实参, 若把收回挂到 emitLine 的 postLines 队列上,
    #           第一条 clear 会被第二条声明冲出来 ⇒ 被调方读到空槽 (a-vt=0)。
    #   P4/P5/P6 = 调用方自己的实例在 see / 被调方 `Set Item = Nothing` / 被调方 `Item = 5` 之后
    #           都还活着、值也没被写脏 (a.n=7 twice=42, b.n=9) ⇒ 少收的那一枚确实是别人的。
    #   P7/P8 = If 头与 Debug.Print 实参那两形: P7 今天**不收** (声明与收回不同层 ⇒ 宁可不收也不许
    #           发成引用越界的 C), P8 收; 两形的读数都须是 9 ⇒ 这条限制没把行为改坏。
    $b444Needles = @("P1-see vt=9 tn=B444Impl", "P2-two a-vt=9 b-vt=9",
                    "P4-after-see n=7 twice=42", "P5-after-clear n=7 tn=B444Impl twice=42",
                    "P6-after-write n=9 tn=B444Impl", "P7-in-condition seen=9",
                    "P8-in-print vt=9", "P9-fresh=7", "B444-DONE")
    Test-Vbp 'b444_vararg_reclaim_after_call' "$Tests\b444_vararg\B444.vbp" $b444Needles
    Test-Vbp 'b444_vararg_reclaim_after_call_x86' "$Tests\b444_vararg\B444.vbp" $b444Needles -Arch "x86"
    # 发码针: 语句末的收回行必须与站点声明成对出现 (顺序与计数由哨兵
    # check_box_temp_reclaim.ps1 按行号钉, 这里只钉形状确实发出来了)。
    Test-EmitcShape 'b444_vararg_stmt_temps_are_reclaimed' @("$Tests\b444_vararg\B444.vbp") @(
        'vb6_Main_TakeTwo(&_vb6_vararg_1, &_vb6_vararg_2);',
        'vb6_VariantClear(&_vb6_vararg_1);',
        'vb6_VariantClear(&_vb6_vararg_2);',
        'vb6_VariantClear(&_vb6_vararg_8);')
    Test-EmitcAbsent 'b444_vararg_leaves_the_header_shape_uncleared' @("$Tests\b444_vararg\B444.vbp") @(
        'vb6_VariantClear(&_vb6_vararg_6);',
        'vb6_VariantAssign(&(_vb6_vararg_')
    # 账 #305 §B221/#449 (第一百二十五刀): 「视图还是实例」四站同台 —— 修复前三形全都编译不过
    #   (cl C2039: __iv_IB448 不是 vb6_cls_IB448 的成员 / Twice 不是 vb6_ivref_IB448 的成员
    #    + C2198 参数太少), 第四形 (被调方体内 Set <返回槽> = New <类>) 交出去的值本身就是坏的。
    #   读数: P1/P2 = 视图进接口槽再走 vtable 各答 43; P3 = 视图当实参 (Twice(30) = 61);
    #   P4/P5 = 具体类那条路不受影响 (11 / 一枚命中)。
    # 账 #305 §B218 第一百三十三刀 (W20): `Static sv20 As IB448` 那一档 —— 视图腿登记「出口放手」时
    #   缺了工程类那两腿都有的 `!var.isStatic && !inStaticProc_`, 槽跨调用还活着而出口照退:
    #   改前两台都在第三行就读到 term=1 (第二次的出口把还有人握着的实例退到 0), 第四调 0xC0000374;
    #   改后三行全 term=0、hits 连着涨 = 同一枚活实例一直服务。gMark48 只算这一格的命中 (P1..P5 也吃 Twice)。
    # 账 #305 §B218 第一百三十四刀 (W21 / W22): 视图腿② 交回接管来的那一枚 —— `Set <接口槽> = <返回该接口的
    #   工程内过程调用>` 那一站铸的 __ivrhsN 自带被调方移交的对价, QI 完不退 = 每调用净 +1 (W21 五枚全不销毁);
    #   退掉之后 W21 五枚当场销毁 (term=5), W22 = 借来的那一档 (`Set dst22 = src22`) 一字未动 (twice/src 两台同值),
    #   而 W22 那枚实例随两条腿各退一次后出厂 ⇒ W22-end 6 = 5 + 1。两台 (x64 / x86) 读数一字相同。
    $b448Needles = @("P1-setslot twice=43", "P2-inline twice=43", "P3-arg twice=61",
                    "P4-plain twice=11", "P5-hits=1", "B448-DONE",
                    "W20 twice=5 hits=0 term=0", "W20 twice=5 hits=1 term=0",
                    "W20 twice=5 hits=2 term=0", "W20-end term=0",
                    "W21-end term=5", "W22 twice=15 src=3", "W22-end term=6",
                    "W23-end term=5", "W24 hits=2", "W24-end term=1", "W25-end term=4")
    Test-Vbp 'b448_iface_view_not_instance' "$Tests\b448_iface_ret\B448.vbp" $b448Needles
    Test-Vbp 'b448_iface_view_not_instance_x86' "$Tests\b448_iface_ret\B448.vbp" $b448Needles -Arch "x86"
    # 发码针: 视图值的三个消费形状各钉一条 —— 视图进槽走 QueryInterface、成员调用走 vtable、
    # 视图进接口形参: 第一百三十七刀起先落本站临时量、调用行之后当场交回 (P3 的读数一字未动);
    # 第一百三十三刀再加两条正证人: static 那一格发的是 static 存储 (所以出口那枚不能退),
    # 而普通 Dim 那一格 (Sub Main 的 s) 出口照退 —— 反面针只撤 static 那一格。
    Test-EmitcShape 'b448_iface_view_consumers' @("$Tests\b448_iface_ret\B448.vbp") @(
        'vb6_iv_iid_IB448',
        '->vt->twice(',
        'vb6_Main_TakeByVal(vb6_argtmp_vb6_ivref_IB448_9);',
        # 账 #305 §B218 (甲) 第一百四十四刀 (形A): W24 那一格的实参 c24 是本过程的局部工程类变量 =
        #   **持有自己那一枚引用**的槽 ⇒ 地址原样交出，被调方那发 Set 当场落回调用者这一格并退旧。
        #   编号从 5 移到 4 = 这一站从此不铸临时量 (tempCounter_ 少切一刀)，站点顺序一字未动。
        'vb6_Main_TakeCls48Ref(&c24);',
        'static vb6_ivref_IB448* sv20 = NULL;',
        'if (s) s->vt->Release(s);  /* tB Interface B05: scope-exit release */')
    Test-EmitcAbsent 'b448_iface_view_never_mints_a_class_struct_for_an_interface' @(
        "$Tests\b448_iface_ret\B448.vbp") @(
        '(vb6_cls_IB448*)')
    Test-EmitcAbsent 'b448_static_view_keeps_no_exit_release' @(
        "$Tests\b448_iface_ret\B448.vbp") @(
        'if (sv20) sv20->vt->Release(sv20);')
    # 第一百三十四刀两面: 正面 = 视图腿② 那一格 QI 完必须交回接管来的临时量 (钉两处站点: W20 的
    #   __ivrhs6 与 Sub Main 的 __ivrhs11 —— 编号从 3/8 移到 6/11 是因为第一百三十七刀让实参那一站
    #   也吃同一枚 tempCounter_, 站点顺序没变; 反面 = 借来的那一档 (`Set dst22 = src22`) 不许交回 ——
    #   交回就是多退一枚, 现场会把还有人握着的实例拆掉。
    Test-EmitcShape 'b448_view_leg_returns_taken_ref' @("$Tests\b448_iface_ret\B448.vbp") @(
        'if (__ivrhs6) __ivrhs6->vt->Release(__ivrhs6);  /* 账 #305 (甲) 腿②: 交回接管来的那一枚 */',
        'if (__ivrhs11) __ivrhs11->vt->Release(__ivrhs11);  /* 账 #305 (甲) 腿②: 交回接管来的那一枚 */')
    Test-EmitcAbsent 'b448_view_leg_never_gives_back_a_borrowed_view' @(
        "$Tests\b448_iface_ret\B448.vbp") @(
        'if (src22) src22->vt->Release(src22);  /* 账 #305 (甲) 腿②',
        'if (dst22) dst22->vt->Release(dst22);  /* 账 #305 (甲) 腿②')
    # 账 #305 §B218 第一百三十七刀 (W23 / W24 / W25): 形参是工程类 / 视图的**实参那一站**。
    #   移交值 (`New <类>` 与被调方返回槽交回来的那一枚) 自带一枚对价, 而修前这一站一个字都不做 ——
    #   五枚 `New` 当实参一台都不销毁 (W23 两台 term=0), 改后当场销毁 (term=5)。
    #   W24 = 同一枚借来的实例分别走 ByVal 与 ByRef: hits=2 / term=1 两台修前后一字相同 = 反面证人;
    #   W25 = 视图那一档 (与 P3 同形) 四枚移交视图 term=0 → 4。两台 (x64 / x86) 读数一字相同。
    Test-EmitcShape 'b448_arg_station_returns_transferred_ref' @("$Tests\b448_iface_ret\B448.vbp") @(
        'if (vb6_argtmp_vb6_cls_CB448_1) vb6_cls_CB448_Release(vb6_argtmp_vb6_cls_CB448_1);  /* 账 #305 (甲) 腿⑤: 实参那一站交回 */',
        'if (vb6_argtmp_vb6_ivref_IB448_9) vb6_argtmp_vb6_ivref_IB448_9->vt->Release(vb6_argtmp_vb6_ivref_IB448_9);  /* 账 #305 (甲) 腿⑤: 实参那一站交回 */')
    Test-EmitcAbsent 'b448_arg_station_never_returns_a_borrowed_instance' @(
        "$Tests\b448_iface_ret\B448.vbp") @(
        'if (c24) vb6_cls_CB448_Release(c24);  /* 账 #305 (甲) 腿⑤',
        # 第一百四十四刀: 持有者那一格从此直传地址 —— 铸临时量那一形 (以及为它登记的交回) 在这站上消失。
        'vb6_Main_TakeCls48Ref(&vb6_argtmp')

    # 账 #305 §B218 (甲) 第一百二十七刀 = 刀1-a/b/c: 工程类实例的引用计数头扩到每一枚工程类,
    #   覆写 (腿②) / 置空 (腿③) / 过程出口 (腿④) 三条腿接到同一位主人 emitClassSlotRefSet。
    #   读数 (两台一字相同, 尺见下面 BASE 那两行):
    #   W1 置空 1 / W3 自赋值 1 / W4 覆写模块级槽 2 = 这一刀新出厂的次数;
    #   W2 别名 0 (置空 a 之后 b 还读得到 7) / W5 As New 只造一枚 / W6 工厂那枚还活着 /
    #   W7 形参里 Set = Nothing 没拆调用方那枚 / W9 返回槽那枚交出去还活着 = 反面证人;
    #   W8 = 腿④ 那一格: 循环 200 次现造现出, 出厂恰好 200 次 = (甲) 这一档的靶。
    #   W10 = 腿②' 那一格: 被调方现造一枚写进调用方的出参槽, 出口之后调用方还读得到 (n=7)
    #     且这一刻一次没出厂 (terms=0), 调用方自己置空时才出厂 (gone-terms=1)。这一格是门 #763
    #     三条红 (b187 两架构 + FlexGrid x86) 的靶: 出参槽不 claim, 被调方出口就拆了它。
    #   W11 = 腿④ 的第二道夹: 一格工程类局部的地址交给了外部 Declare (VB6 运行时
    #     __vbaObjSetAddref 那一族, 对工程内实例刻意不 AddRef) ⇒ 本过程手里没有这一枚的对价,
    #     出口不许退 (FlexGridX86 起窗期那一条红就是这个形状把活控件拆了)。
    #   BASE (= 账 #450 收线那台 CI 编的 exe, run 39212142582 的 c3-exe 工件) 的读数 =
    #   W1/W3/W4/W8 全 0 ⇒ 这四格出厂次数就是本刀的行为面; 其余五格两台同值 (尺:
    #   NEW .build/k1003_n64.txt + _n32.txt / BASE .build/k1003_b64.txt + _b32.txt)。
    $b445Needles = @("W1-terms=1 null=1", "W2-terms=0 n=7", "W3-terms=1 n=7",
                    "W4-terms=2 null=1", "W5-made=1 sum=14", "W6-terms=0 n=7",
                    "W7-terms=0 n=7", "W8-terms=200", "W9-terms=0 n=7 twice=7",
                    "W10-live-terms=0 n=7", "W10-gone-terms=1",
                    "W11-n=7 terms=0 owner-gone=1",
                    "W12-inner-made=1 inner-terms=1", "W12-holder-made=1 holder-terms=1",
                    "W13-terms=2", "W14-alive-terms=0 n=7", "W14-gone-terms=1",
                    "W15-made=50 terms=50", "W16-made=1 terms=1",
                    "W17-made=20 terms=20", "W18-made=1 terms=1",
                    "W19-field-alive-terms=0 n=7", "W19-field-gone-terms=1",
                    "W20-over-terms=1", "W21-terms=1 cleared=True",
                    "W22-side=2 terms=1",
                    "W23-over-terms=2", "W23-out-made=4 terms=4",
                    # 第一百四十四刀 (形A 那座桥): W24 局部实参 / W25 链形 / W26 置空 三格 = 写回落地 + 当场退旧;
                    #   W27 = **ByVal 那一格刻意不落地** (反面证人) 但副本先付一枚、调用行之后交回 ⇒ 计数守恒;
                    #   W28 = 移交值当实参: 被调方退的正是移交来的那一枚, 交回收的是留下的那一枚。
                    #   BASE (= 第一百三十七刀那台) 同五格 = W24 same=True/end=1, W25 same=True/end=0
                    #   (链形之后调用者那枚**再也拆不掉**), W26 False/0, W27 mid=0/end=1, W28 mid=0/end=0。
                    "W24-same=False mid-terms=0", "W24-made=1 end-terms=2",
                    "W25-same=False mid-terms=0", "W25-end-terms=2",
                    "W26-null=True terms=1",
                    "W27-same=True mid-terms=1", "W27-made=1 end-terms=2",
                    "W28-mid-terms=2", "W28-made=2 end-terms=2",
                    # 第一百四十六刀 (载体销毁那一族): W29 固定数组的 Erase / W30 动态数组的 Erase /
                    #   W31 ReDim 不带 Preserve 换载体 = 旧元素当场出厂 (修前三发全 0 枚);
                    #   W32 = 反面证人 Preserve 那一支: 元素是被搬走的 ⇒ 一格都不许多退, 且搬完还能用。
                    "W29-terms=2 cleared=True", "W30-terms=2", "W31-terms=2",
                    "W32-terms=0 kept=True",
                    #   W33 = 反面证人 (元素不是工程类: 泛对象包装器 / 裸值) ⇒ 一枚不退, 在册; W34 = 多维载体那一档, 第一百四十九刀量完、第一百五十刀补上 ⇒ 从反面证人翻成本体。
                    #   运行时读数: W34 修前 0 枚, 修后 2 枚 (2x2 载体里两格各握着 New 出来的一枚引用)。
                    "W33-terms=0", "W34-terms=2",
                    # 第一百五十二刀 (腿④ 与腿⑤ 合体 = 过程级类数组出作用域): W36 三轮 × (动态 2 + 固定 2 + 非类 0) = 12 枚。
#   修前 = 0 枚 (本机探针 A6 局部动态 / A7 局部固定 各退 0 枚, .build/k1650_p64.txt) ⇒ 这一格是那条漏在门禁里的第一枚证人;
#   非类那一档 (`Dim lg() As Long`) 是反面证人 = 一枚都不许多退。载体本身那一格 (内存) 刻意不吃 = 见发码注那句「载体不销毁」。
                    # 第一百四十八刀 (Preserve 收缩丢尾): W35 = 3 缩到 1 ⇒ 尾两枚当场出厂 (修前 = 0 枚),
                    #   保留那一枚照常可用; W32 (同尺寸 Preserve) 必须继续 = 0 = 搬走的不许多退。
                    "W35-terms=2 kept=True",
                    "W36-terms=12",
                    "W37-terms=2 kept=True",
                    "W38-alive-terms=0", "W39-terms=0 null=False",
                    "B445-DONE")
    Test-Vbp 'b445_class_slot_refcount' "$Tests\b445_refcount\B445.vbp" $b445Needles
    Test-Vbp 'b445_class_slot_refcount_x86' "$Tests\b445_refcount\B445.vbp" $b445Needles -Arch "x86"
    # 发码针: 出入口那一对的 mint / claim / release / 以及 R6 那条守卫仍是一枚裸赋值。
    Test-EmitcShape 'b445_slot_leg_shapes' @("$Tests\b445_refcount\B445.vbp") @(
        'unsigned long vb6_cls_C445_Release(void* instance) {',
        'if (b) vb6_cls_C445_AddRef(b);',
        'if (__clsold0) vb6_cls_C445_Release(__clsold0);',
        'if (!m_auto) m_auto = vb6_cls_C445_New();',
        'if (t) vb6_cls_C445_Release(t);',
        'if ((*p)) vb6_cls_C445_AddRef((*p));',
        '(void*)&(borrowed)',
        'if (me->mInner12) vb6_cls_C445_Release(me->mInner12);',
        # 8f4e4b24: 类槽赋值的三个臂统一过 vb6_ComObject_UnboxVb6Instance
        # （对裸实例/外部 IDispatch/HWND 原样交回），形状针跟着换成整句。
        't = (vb6_cls_C445*)vb6_ComObject_UnboxVb6Instance((void*)(vb6_C445H_prop_get_NewOne16((void*)me)));',
        # 刀4 的两形: 正证人 = 这两格确实发成一次调用 (反面针才有东西可钉);
        #   W19 = 数据字段那一档 (那一枚别人还握着) ⇒ claim 必须继续在, 两态同值。
        'c17 = (vb6_cls_C445*)vb6_ComObject_UnboxVb6Instance((void*)(vb6_C445H_Make17(hh17)));',
        'c18 = (vb6_cls_C445*)vb6_ComObject_UnboxVb6Instance((void*)(vb6_C445H_prop_get_Next18(hh18)));',
        'if (f19) vb6_cls_C445_AddRef(f19);')
    # 反面针 (腿⑤ 的边界): As Object 那一格是 void*, As Variant 那一格是槽 —— 两档都答不出
    #   工程类, 出厂这一站不许碰。钉形状 (mLate15 = 专属名) 而不是钉名字, 与门 #764 那条同口径。
    Test-EmitcAbsent 'b445_nonclass_object_slots_get_no_teardown_release' @(
        "$Tests\b445_refcount\B445.vbp") @(
        '_Release(me->mLate15)')
    # 账 #305 §B218 (甲) 第一百四十四刀 = 形A 那座桥的发码两面:
    #   正 = 持有者那一格 (局部 a / 链 q / 模块级 b / 置空 c) 一律发**地址**，出参槽那两站并入
    #     emitClassSlotRefSet 的普通那一臂 (腿② / 腿③ 的 target 打成 (*p) ⇒ 当场退旧)，
    #     借来的那一档 (ByVal 形参 x) 落临时量 + 先付一枚 + 调用行之后交回;
    #   反 = 第一百三十九刀量到的那两种裸写与那一枚交错型的打包，从此一发都不许再出现
    #     (`(&vb6_VARIANT)` = 链形把 vb6_VARIANT* 喂进 vb6_cls_C445** 的那一形)。
    Test-EmitcShape 'b445_out_param_bridge_shapes' @(
        "$Tests\b445_refcount\B445.vbp") @(
        'vb6_Main_OutOver24(&a);',
        'vb6_Main_ChainOut25(&b);',
        'vb6_Main_OutOver24(q);',
        'vb6_Main_OutNil26(&c);',
        '/* 账 #305 (甲) 腿②: Set (*p) */',
        '/* 账 #305 (甲) 腿③: Set (*p) */',
        '/* 账 #305 (甲) 腿⑤: 借来的实参在这一格先落一枚自有引用 */')
    Test-EmitcAbsent 'b445_out_param_never_bare_writes_or_boxes_a_variant' @(
        "$Tests\b445_refcount\B445.vbp") @(
        '(*p) = (vb6_cls_C445_New());  /* Set */',
        'vb6_Main_OutOver24((&(vb6_VARIANT){.vt=VT_DISPATCH',
        '(*p) = (*q);  /* Set */')
    # 反面针: borrowed 那一格的地址交给了外部 Declare (__vbaObjSetAddref) ⇒ 写它的主人在
    #   计数系统外面, 出口不许退它 (退 = 无对价的退, 门 #763 的 FlexGridX86 就死在这一句上)。
    Test-EmitcAbsent 'b445_foreign_written_slot_keeps_no_exit_release' @(
        "$Tests\b445_refcount\B445.vbp") @(
        'if (borrowed) vb6_cls_C445_Release(borrowed);')
    # 反面针: 形参那一档整个留在计数系统外面 (今天没有一站在实参处 claim, 让形参放手
    #   就是拆调用方还在用的那枚实例)。形参起名 oF = 专属名: 门 #764 上这条针红过一轮, 红得
    #   没有道理 —— 别的原因没有, 只是 W10 新加的那格局部也叫 o, 而反面针钉的是**名字**;
    #   同名局部在出口那一行 (Release(o)) 把它满足了。反面针要钉形状或专属名, 不钉常用名。
    Test-EmitcAbsent 'b445_class_formal_stays_out_of_count' @(
        "$Tests\b445_refcount\B445.vbp") @(
        'vb6_cls_C445_AddRef(oF)',
        'vb6_cls_C445_Release(oF)',
        'vb6_cls_C445_Release(vb6_ret_MakeOne)')
    # 反面针 (第一百三十一刀 = (甲) 刀3): 工程内过程交回来的那一枚**自带对价** (被调方在返回槽那一格
    #   claim 过、出口退的是它自己那枚局部)，所以接手这一格不许再 claim —— 再 claim = 每调用净 +1,
    #   那一枚永远没人退 (实测 BASE 的发码 = `if (c) vb6_cls_C445_AddRef(c);` 四处 + 形⑤ 的 property
    #   一处; NEW 两形都 0 处)。上面那条正证人 (`c = vb6_Main_MakeOne();` / `t = ...NewOne16(...)`) 在
    #   两态都存在，所以这两枚反面针不是空的。第一百三十二刀 = (甲) 刀4 把同一条问句扩到另两形
    #   (`hh17.Make17()` 与不带括号的 `hh18.Next18`)，两形各钉一枚专属名 (c17 / c18) —— 正证人见
    #   上面 b445_slot_leg_shapes 那三条, 其中 `f19` = 数据字段那一档, 它的 claim 是**反面**的正证人。
    Test-EmitcAbsent 'b445_transferred_call_rhs_is_adopted_not_claimed' @(
        "$Tests\b445_refcount\B445.vbp") @(
        'vb6_cls_C445_AddRef(c)',
        'vb6_cls_C445_AddRef(t)',
        'vb6_cls_C445_AddRef(c17)',
        'vb6_cls_C445_AddRef(c18)')

    # 账 #305 §B218 (甲) 第一百四十刀 = 下标槽那一档的三站 (腿②覆写 / 腿③置空 / 腿⑤ 数组档出厂)。
    #   形状 = 先把**元素地址**落一枚临时量 (void** __clsaddrN = &(VB6_SA_AT(...)))，读旧、写新、claim、退旧
    #   全走这一枚 ⇒「下标算术算几次」只剩一个答案 (W22-side=2 = 每发一次，修前修后一字相同)。
    #   反面针钉的是修前那份产物的**逐字形状** (BASE 上分别 2 / 3 / 1 处，NEW 全 0 ⇒ 两头发码针都真能红)：
    #   ① 裸赋值把旧值整格盖掉 (每覆写一枚净漏一枚)；② 置空那一发拿复合字面量 & 的地址交给
    #   vb6_ReleaseObject，而它认不出工程类裸结构体 (Fix 191) ⇒ 既不放手也不清槽 = 整条语句 no-op。
    #   W23 = 数组字段的出厂 (修前 made=4 / terms=0 = 四枚内层一枚没走 Class_Terminate)。
    Test-EmitcShape 'b445_index_slot_three_stations' @("$Tests\b445_refcount\B445.vbp") @(
        'void** __clsaddr49 = &(VB6_SA_AT(void*, mArr445, 1));',
        'void* __clsold48 = (*__clsaddr49);',
        'if (__clsold48) vb6_cls_C445_Release(__clsold48);',
        '(*__clsaddr53) = NULL;  /* Set Nothing (项目类实例) */',
        'void** __clsaddr59 = &(VB6_SA_AT(void*, mArr445, vb6_Main_Pick445()));',
        'vb6_SA_ReleaseElements(me->mKids23, vb6_cls_C445_Release);  /* 账 #305 (甲) 腿⑤ 数组档: 元素出厂逐枚交回 */')
    Test-EmitcAbsent 'b445_index_slot_never_bare_writes_or_fakes_a_release' @(
        "$Tests\b445_refcount\B445.vbp") @(
        'VB6_SA_AT(void*, mArr445, 1) = (vb6_cls_C445_New());  /* Set */',
        'VB6_SA_AT(void*, me->mKids23, 1) = (vb6_cls_C445_New());  /* Set */',
        'vb6_ReleaseObject((void**)(&(void*){VB6_SA_AT')
    # 账 #305 §B218 (甲) 第一百四十六刀 = 载体销毁那一族 (Erase / ReDim 不带 Preserve) 的发码两面:
    #   正 = 销毁载体那一发**之前**逐枚交回同一位主人 (固定数组走 vb6_EraseArrayVar 的 memset 支路、
    #     动态走 vb6_SafeArrayDestroy1D；两条都是裸销毁 ⇒ 元素那一枚引用没人放手)。
    #   反 = 三道闸拦下的那三档，从此一发都不许出现: `As Object` (槽里是包装器, 按实例拆 = 堆损坏)、
    #   反 = 两道闸拦下的那两档，从此一发都不许出现: `As Object` (槽里是包装器, 按实例拆 = 堆损坏)、`As Long` (裸值不是指针)。
    #     Preserve 那一支不吃 (元素被搬走不是被丢)，判据收在上面那条 W32-terms=0 的运行时证词里。
    Test-EmitcShape 'b445_carrier_destroy_handback_shapes' @(
        "$Tests\b445_refcount\B445.vbp") @(
        'vb6_SA_ReleaseElements(mArr445, vb6_cls_C445_Release);  /* 账 #305 (甲) 腿⑤ 数组档: 载体销毁前逐枚交回 */',
        'vb6_SA_ReleaseElements(mDyn445, vb6_cls_C445_Release);')
    Test-EmitcAbsent 'b445_carrier_destroy_skips_nonclass_carriers' @(
        "$Tests\b445_refcount\B445.vbp") @(
        'vb6_SA_ReleaseElements(mObjArr445',
        'vb6_SA_ReleaseElements(mLngArr445',
        'vb6_SA_ReleaseElements(mND445')   # ND 载体不许吃 1D 那一发 (步长错位) —— 多维那一档另有正面针
    # 账 #305 §B218 (甲) 第一百五十刀 = 多维那一档补上之后的发码正面: 站点仍只调同一位主人，由主人自己
    #   问「这枚载体几维」挑出口 (carrierIsMultidim) ⇒ 两发各钉一条，谁被改成另一种答案当场红：
    #   ① 多维 ReDim 之前那一发问的是**旧载体**那一档 (`Private mND445() As C445` = 一维 / 还没建 = 1D 那一支)，
    #   ② `Erase` 之前那一发才吃兄弟出口 `vb6_SA_ReleaseElementsND` (界表按代码顺序已登记成 2 维)。
    # 账 #305 §B218 (甲) 第一百五十二刀 = 过程级类数组出作用域: 那一发走的是同一位主人的**第三档**
    #   (登记口 = trackArrayCarrierForRelease, 发码口 = emitClassArrayElemHandback 的 "作用域出口" 那一读法)。
    #   动态 (`loc`) 与固定 (`lf`) 两形同一条臂 (都由主人问维度); 非类那一形 (`lg`) 交不回元素 ⇒ 元素那头仍是反面针。
    # 第一百五十六刀把这一档补完: 登记口放宽到**每一档**局部数组，出口除逐枚交回之外再销毁载体本身，
    #   闸 = 过程入口那一趟预扫说「本过程从没整体用掉它」。`loc`/`lf`/`lg` 三格都不逃逸 ⇒ 三发销毁都在，
    #   而 `lg` (As Long) 只多那一发销毁、一枚元素不退 = 两问各钉一头。
    Test-EmitcShape 'b445_local_array_scope_exit_handback' @(
        "$Tests\b445_refcount\B445.vbp") @(
        'vb6_SA_ReleaseElements(loc, vb6_cls_C445_Release);  /* 账 #305 (甲) 腿⑤ 数组档: 作用域出口逐枚交回 (载体随后销毁) */',
        'vb6_SA_ReleaseElements(lf, vb6_cls_C445_Release);  /* 账 #305 (甲) 腿⑤ 数组档: 作用域出口逐枚交回 (载体随后销毁) */',
        'vb6_SafeArrayDestroy1D(loc);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体 (本过程内它从没整体用掉) */',
        'vb6_SafeArrayDestroy1D(lf);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体 (本过程内它从没整体用掉) */',
        'vb6_SafeArrayDestroy1D(lg);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体 (本过程内它从没整体用掉) */')
    Test-EmitcAbsent 'b445_local_array_scope_exit_skips_nonclass' @(
        "$Tests\b445_refcount\B445.vbp") @(
        'vb6_SA_ReleaseElements(lg')
    # 账 #305 §B218 (甲) 第一百五十四刀 = 腿⑤ 第六格: 多维 Preserve **收缩**那一发认指针档 ⇒ 换带回调的本体
    # _Tr; 同格里的 As Long 那一发必须继续走不带回调的转调 = 反面证人。针只钉到界临时量的名字前面 —— 末尾
    # 那个序号随语句顺序漂 (§B156), 把它写进针里就是一枚会假红的钉。递不递 _Release 由臂本身保证:
    # 少一形参在 cl 上是 C2197, 这一档编不过比针先响。
    Test-EmitcShape 'b445_nd_preserve_shrink_handback' @(
        "$Tests\b445_refcount\B445.vbp") @(
        'vb6_SafeArrayReDimPreserveND_Tr(vb6_sa_ptr, (vb6_SafeArrayND*)mND445, 2, _redim_bounds_mND445')
    Test-EmitcAbsent 'b445_nd_preserve_keeps_plain_export_for_nonclass' @(
        "$Tests\b445_refcount\B445.vbp") @(
        'vb6_SafeArrayReDimPreserveND_Tr(vb6_sa_long')
    Test-EmitcShape 'b445_nd_carrier_destroy_handback_shape' @(
        "$Tests\b445_refcount\B445.vbp") @(
        'vb6_SA_ReleaseElements((vb6_SafeArrayND*)mND445, vb6_cls_C445_Release);',
        'vb6_SA_ReleaseElementsND((vb6_SafeArrayND*)mND445, vb6_cls_C445_Release);')
    # 账 #305 §B218 (甲) 第一百四十八刀 = Preserve 收缩丢尾那一格的发码两面:
    #   正 = 类数组的 Preserve 从此发那位**带回调的兄弟出口** (`...1D_Tr(vb6_sa_ptr, 载体, 下界, 上界,
    #     vb6_cls_X_Release)`) —— 界只算一次 (同一对文本进一发调用)，出厂在 RTL，搬移本身转调 _T；
    #   反 = 认不出的载体 (这里钉 `As Long` 那一档) 继续发今天那一发 `_T(...)`，一字不动 ⇒
    #     全语料的 Preserve 形状只有类数组那几格会动，别的一律不变 (形状门会证实这一点)。
    Test-EmitcShape 'b445_preserve_tail_release_shape' @(
        "$Tests\b445_refcount\B445.vbp") @(
        'mDyn445 = vb6_SafeArrayReDimPreserve1D_Tr(vb6_sa_ptr, mDyn445, 1, 1, vb6_cls_C445_Release);',
        'mDyn445 = vb6_SafeArrayReDimPreserve1D_Tr(vb6_sa_ptr, mDyn445, 1, 6, vb6_cls_C445_Release);')
    Test-EmitcAbsent 'b445_preserve_nonclass_carrier_keeps_the_plain_export' @(
        "$Tests\b445_refcount\B445.vbp") @(
        'vb6_SafeArrayReDimPreserve1D_Tr(vb6_sa_long',
        'vb6_SafeArrayReDimPreserve1D_Tr(vb6_sa_variant')
    # 账 #305 §B218 (甲) 第三百十四刀 = 腿②″: 泛对象档的**返回槽**从没主人 —— ComCtlsDemo
    #   Builds/ImageList/ImageList.ctl:562 `Set FListImageExtractIcon = UserControl.Picture` 发成裸拷贝
    #   = 交出去一枚借用, 原主紧接着 563 `Set UserControl.Picture = Nothing` 退掉唯一那一枚 ⇒ 调用方
    #   接手的是已回收的 IPictureDisp (运行期一点 Command2 就 0xC0000005, 写进 ole32 的 GetIDsOfNames)。
    #   行为针 W38 = 原主放手之后调用方手里那一枚还活着 (terms 差 0 枚)。负控 = 拿**关掉这一臂**的编译器
    #   编同一份夹具复跑 (本机 x86): 49 行读数里只有 W38 这一行翻成 1, 其余一字不动
    #   (尺 .local/k314/out314_neg_x86.txt 对 out314_fixed_x86.txt; 修后两台 x64/x86 都答 0)。
    #   W39 = 反面那一形 (右值是本过程**局部**那格对象, 见 localSlotHandsOverRef): 那一枚今天靠裸拷贝移交
    #   (§B164 那族在册) ⇒ claim = 每调用净 +1 且永远没人退 (实测 Common.bas PictureFromHandle 每发一张图
    #   漏一只 IPicture)。两态行为一字相同 (terms=0 null=False), 所以它的判据只在下面那两枚发码针上。
    Test-EmitcShape 'b445_late_return_slot_claims_a_slot_read' @(
        "$Tests\b445_refcount\B445.vbp") @(
        '{  /* 账 #305 (甲) 腿②″: Set 泛对象槽 vb6_ret_HandOff38 */',
        'vb6_ComAddRefDispatch((void*)vb6_ret_HandOff38);',
        'vb6_ReleaseObject((void**)&vb6_ret_PassThru39); vb6_ret_PassThru39 = _vref')
    Test-EmitcAbsent 'b445_late_return_slot_never_bare_writes_or_claims_a_local' @(
        "$Tests\b445_refcount\B445.vbp") @(
        'vb6_ret_HandOff38 = mSlot38;  /* Set */',
        'vb6_ComAddRefDispatch((void*)vb6_ret_PassThru39)',
        '腿②″: Set 泛对象槽 vb6_ret_PassThru39')

    # 账 #305 §B218 (甲) 第一百五十六刀 = 局部数组**载体本身**在过程出口销毁 (腿⑤ 补完)。
    #   尺 = tests/test_local_array_carrier.bas: 该收的六档 (定长 / 动态 / 多维 / 第一百五十八刀起
    #   加上整数组赋值的左值 —— `l = mg` 那一发现走复制, 槽里握的是自己新克隆的那一枚 / 第一百五十九刀
    #   起再加上 dst 退旧那一档 `q` 与「只被复制走」的源那一档 `s`+`q2`) 每次调用净 0，
    #   不该收的四档 (整枚进模块 Variant / 只被 UBound 借过 / `w()` 交给调用方 / 装箱借走之后又被整体
    #   赋值换掉的 `t`) 必须继续漏 —— 判的都是每次调用的增量带宽 (页粒度会抖，口径同第五十六刀那把尺)。
    #   两台各钉一头。
    #   改法一验就红的两头 (本机 x64，改回常量的那发): free 恒 false ⇒ fix/dyn/nd 三针全 N;
    #   free 恒 true ⇒ alias/bound/give/dst-borrowed 四针全 0。注意恒 true 那一发下元素值照旧读对
    #   (Release 版里刚 free 还没被复用的块保留原字节)，所以读数是同向证人、不是判据。
    #   第一百五十九刀那一头的负控 = 拿第一百五十八刀的二进制编同一份新夹具 (本机两台):
    #   B226 与 B227 两针同时翻 1 (每调用净漏 346/323 与 102/88 字节，读数 .build/k2086_x64.txt
    #   / k2086_x86.txt)，其余八行一字不动 ⇒ 新针吃得到这一刀的改动。
    # 账 #305 §B218 (甲) 第一百五十六刀: test_local_array_carrier 的运行期注册**本刀不带进门**
    #   (门 #860 实测 x86 腿 `B218-fix-ok=N`, 本机 x64/x86 都是 Y —— 那枚 PagefileUsage 增量尺
    #   的机台敏感格, 与该夹具的清单行无关, 本机复算一字未动)。它原在这条 vbp 块里的位置照旧,
    #   EMITC 形状侧 (下面 b156_* 两枚) 仍在 vbp 分片上验; 运行期尺的去留留给专账。
    # 发码两面: 该销毁的六形各发一条 (1D 各形 + ND 那一形带兄弟出口与转型)，
    #   逃逸的四形一条都不许有 —— 反面针钉的是「带注释那一发」的形状, 因为 ReDim 换载体那一发
    #   长得一模一样、只是没有注释 (少了这个限定, 反面针在修前就红了)。
    Test-EmitcShape 'b156_local_carrier_destroy_shapes' @(
        "$Tests\test_local_array_carrier.bas") @(
        'vb6_SafeArrayDestroy1D(f);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体 (本过程内它从没整体用掉) */',
        'vb6_SafeArrayDestroy1D(d);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体 (本过程内它从没整体用掉) */',
        'vb6_SafeArrayDestroyND((vb6_SafeArrayND*)m);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体 (本过程内它从没整体用掉) */',
        'vb6_SafeArrayDestroy1D(l);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体 (本过程内它从没整体用掉) */',
        'vb6_SafeArrayDestroy1D(q);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体 (本过程内它从没整体用掉) */',
        'vb6_SafeArrayDestroy1D(s);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体 (本过程内它从没整体用掉) */',
        'vb6_SafeArrayDestroy1D(q2);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体 (本过程内它从没整体用掉) */')
    Test-EmitcAbsent 'b156_escaped_carriers_never_destroyed_at_exit' @(
        "$Tests\test_local_array_carrier.bas") @(
        'vb6_SafeArrayDestroy1D(a);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体',
        'vb6_SafeArrayDestroy1D(u);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体',
        'vb6_SafeArrayDestroy1D(w);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体',
        'vb6_SafeArrayDestroy1D(t);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体')
    # 账 #460 (第一百五十八刀) = VB6 的**整体数组赋值**是复制, 而裸名那一形 (`d = b`, 不带括号) 今天
    #   发的是载体移交: `d = b;` (两名一载体 = 别名) 与 `pv = vb6_ChkLong(b)` (指针走 int32 =
    #   x64 当场 AV、x86 静默别名)。真语料 125 处 (定长←任何 0 / 动态←动态 51 / 动态←未定 74)。
    #   尺 = tests/test_whole_array_copy.bas 六格: 复制不退成别名 (B259/B261)、定长那一形不再截指针
    #   (B260, 修前 x64 交 error 6 后中止)、从 Variant 取回也复制 (B262)、而**装箱借走载体那一枚**必须照旧读对
    #   (B263)。两台各钉一头, 期望串一字相同。
    #   第一百五十九刀把 dst 那一问接上: 左值是**本过程顶层那条 Dim 的数组**且预扫说它没被整体用掉
    #   ⇒ dst 交实参 = 旧载体当场退掉 (定长那档的描述符也是堆上的, 同一把闸一起管);
    #   其余 (模块级 `mFix` / 已经借出去的 `loc` / 只出现在 `UBound(d)` 那种实参位的 `d`) 照旧 NULL。
    #   判据两头都钉: 正面 = 三形交实参 (p / e / 第一百五十六刀夹具的 q、l、q2), 反面 = 那一发 NULL
    #   还在 (mFix / loc / d) 且借出去那一枚的出口销毁仍然缺席 —— 只放该放的那一格。
    # (注册已归位到 bas 块的「七份运行期夹具」段 —— 账 #475 第一百七十九刀。)
    Test-EmitcShape 'b158_whole_array_assign_goes_through_the_copy' @(
        "$Tests\test_whole_array_copy.bas") @(
        'd = vb6_ArrayAssign1D(NULL, b);',
        'mFix = vb6_ArrayAssign1D(NULL, b);',
        'p = vb6_ArrayAssign1D(p, b);',
        'e = vb6_ArrayAssign1D(e, vb6_VariantToSafeArray1D(v));',
        'loc = vb6_ArrayAssign1D(NULL, src);')
    Test-EmitcShape 'b159_local_dst_reclaims_the_old_carrier' @(
        "$Tests\test_whole_array_copy.bas") @(
        'vb6_SafeArrayDestroy1D(b);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体 (本过程内它从没整体用掉) */',
        'vb6_SafeArrayDestroy1D(p);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体 (本过程内它从没整体用掉) */',
        'vb6_SafeArrayDestroy1D(e);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体 (本过程内它从没整体用掉) */')
    Test-EmitcAbsent 'b159_borrowed_carrier_still_never_touched' @(
        "$Tests\test_whole_array_copy.bas") @(
        'vb6_SafeArrayDestroy1D(loc);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体',
        'vb6_SafeArrayDestroy1D(d);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体',
        'vb6_SafeArrayDestroy1D(mFix);',
        'p = vb6_ArrayAssign1D(NULL, b);',
        'e = vb6_ArrayAssign1D(NULL, vb6_VariantToSafeArray1D(v));')
    Test-EmitcAbsent 'b158_no_bare_carrier_handover_left' @(
        "$Tests\test_whole_array_copy.bas") @(
        'd = b;',
        'p = b;',
        'mFix = vb6_ChkLong(b);',
        'loc = src;')

    # 账 #305 §B218 (甲) 第一百六十刀 = `Static` 局部数组那一档从来没吃到 C 的 static 存储：只有标量那一路
    #   问 `var.isStatic || inStaticProc_`，数组那三支各发各的自动存储 ⇒ 每次进来换一块。尺 =
    #   tests/test_static_array.bas 五格，每格「第一次调用写、第二次调用读」，两台各钉一头：
    #     fix / dyn / nd / copy / ptr = 静态那一格必须跨调用活着 (VB6 口径)；ptr 那一格钉的是同一枚缓冲的地址
    #     (门禁输入 VBFlexGridDemo UserEditingForm.frm:412 就是把 VarPtr(CustomColors(0)) 交给 OS 的 CHOOSECOLOR，
    #     地址每次换 = 用户的自定义色板静默清空)；fresh / freshnd = 同一过程里用普通 Dim 声明的兄弟，必须照旧
    #     每调用归零 —— 那道闸没被放红的反面证人。erase 那一钉的是「静态定长档被 Erase 之后载体还在」
    #     (RTL 对定长保留存储、不把指针置 NULL ⇒ 元素归零而 UBound 照旧答，不交错误 9)。修法的形状：动态那一支
    #     初值本来就是常量 NULL ⇒ 只加 static 前缀、不发守卫；定长 1D / 多维那两支的初值是运行时调用 ⇒
    #     `static T* x = NULL;` + 一发拿指针本身当首轮守卫 (C 不许静态局部用非常量初始化器，Fix 084aa 那条老规矩)。
    #     inStaticProc_ 那一档今天判不了：parser 从不给过程头传 isStatic (parser_decl.cpp:35/40/95/100 全传 false)，
    #     实测 `Static Sub Foo()` 交 VB2001 ⇒ 另开一条账，本刀的针只覆盖显式 Static 那一形。
    # (注册已归位到 bas 块的「七份运行期夹具」段 —— 账 #475 第一百七十九刀。)
    # 发码两面：静态那六形各发一条 static 声明；同一过程里普通 Dim 那三形一条都不许带上前缀，
    #   而动态那一支 (初值本来就是 NULL) 不许多发一发守卫 —— 发了就挡住用户 ReDim 那一发的退旧。
    Test-EmitcShape 'b160_static_array_decls_get_static_storage' @(
        "$Tests\test_static_array.bas") @(
        'static vb6_SafeArray1D* sf = NULL;',
        'static vb6_SafeArray1D* cs = NULL;',
        'static vb6_SafeArray1D* es = NULL;',
        'static vb6_SafeArray1D* pc = NULL;',
        'static vb6_SafeArrayND* sn = NULL;',
        'static vb6_SafeArray1D* d = NULL;')
    Test-EmitcAbsent 'b160_plain_dim_arrays_stay_automatic' @(
        "$Tests\test_static_array.bas") @(
        'static vb6_SafeArray1D* f = NULL;',
        'static vb6_SafeArrayND* nd = NULL;',
        'static vb6_SafeArray1D* src = NULL;',
        'if (d == NULL) {')
    # 账 #305 §B218 (甲) 第一百六十一刀: 语法面接通 `Static Sub` / `Static Function` 头之后，
    #   Static 过程里的每一条局部声明都落 C 的 static 存储 —— 这一问的主人 (wantsStaticLocalStorage) 与
    #   那一形状 (emitArrayCarrierDecl) 都是第一百六十刀立的，本刀只把语法面缺的那一位读者接上。
    #   夹具五格: cnt = Static Sub 里标量跨三次调用累加 / fa = 同一过程里定长数组第一次写第二次读 /
    #   a1 a2 a3 = Static Function 里那枚标量 (3 6 9，逐条各打一行的原因是同一条 Print 里三个调用
    #   的发码求值序是反的，读数会成 9/6/3) / plain = 反面证人 (普通 Sub 的同形状标量每次归零) /
    #   mg = 模块级 Static 数组那一档不受本刀影响 (Static 后面跟标识符，仍走变量声明那条老路)。
    #   负控 = 拿门 #830 那台二进制 (gh run download 取的 CI 产物) 编同一份夹具：两条 VB2001
    #   expected variable name (行 12 与行 22 那两个过程头)，压根进不了发码阶段。
    # (注册已归位到 bas 块的「七份运行期夹具」段 —— 账 #475 第一百七十九刀。)
    # 账 #464 §B164 (第一百六十四刀): 「一条语句里现造的带权临时量」提成具名临时量 `_own_N`
    #   之后**语句末按档收回**（BSTR ⇒ vb6_BSTR_Free / VARIANT ⇒ vb6_VariantClear）。
    #   夹具九格: T1 整枚实参 = 拼接 / T2 拼接站的右操作数 / T3 双实参另一格是纯字面量 /
    #   T4 双实参那一格在头 / T5 **拼接站暗道**（mint 在左操作数里 ⇒ 不许提名, 读数不许动）/
    #   T6 赋值站（那一格归赋值站管, 不归本刀）/ T7 链式拼接 / T8 更大的表达式里的一枚 /
    #   T9 拼接站**自己**放掉左操作数（账 #469 §B164：左操作数整枚是一枚现造的带权临时量
    #      ⇒ 拼接站放它一次 ⇒ 值不动, 双放会崩）。
    #   T10 `+` 当拼接那一站（Fix 092i）的**右操作数**也要有人放（账 #473 §B164：补上
    #      #465 只改了 `&` 站的那一格）；T10b 用 2000 条同形语句压双放/悬空（崩或值变都红）。
    #   T12 是**耦合**负控：左操作数整枚是 mint（文本含调用）⇒ 门 ⑩ 挡住右提名，左那一枚
    #      仍由拼接站自己放一次（ConcatFree）；右那一枚保持内联。等门学会分纯 mint / 真调用
    #      时，这一格要跟着翻成正控。
    #   T11 是门 ⑩ 的**负控**：左操作数里有调用 ⇒ 右操作数不许被提名 ⇒ 那两枚调用必须
    #      **同一条发码行内联**（下面 b164_add_gate10_left_call_keeps_inline 那一针钉死）。
    #      日志读数 "21" 是 C3/MSVC 的现状（实参从右往左），VB 参考是 "12" —— 那条差异
    #      早于本刀、另账；这里只钉「本刀没有把它挪动」。
    #   x64 与 x86 读数必须**逐行相同**（提了名只是把回收提前, 值不许变）。
    # (注册已归位到 bas 块的「七份运行期夹具」段 —— 账 #475 第一百七十九刀。)
    # 发码两面（账 #473）：`+` 当拼接站的右操作数现在提成 `_own_N`（正向），旧的
    #   裸传形状 `vb6_BSTR_Concat(a, vb6_CStrLong(n))` 必须消失（反向）。
    #   同一条 `+` 站的门 ⑩ 负控：左操作数有调用 ⇒ 右操作数不许提名 ⇒ 两枚调用仍内联。
    Test-EmitcShape 'b164_add_right_operand_reclaimed' @(
        "$Tests\test_b164_owned_temp.bas") @(
        'vb6_BSTR_Concat(a, _own_',
        '= vb6_CStrLong(n);',
        '= vb6_CStrLong(i);')
    Test-EmitcAbsent 'b164_add_right_operand_raw_gone' @(
        "$Tests\test_b164_owned_temp.bas") @(
        'vb6_BSTR_Concat(a, vb6_CStrLong(n))')
    Test-EmitcShape 'b164_add_left_mint_blocks_right_hoist' @(
        "$Tests\test_b164_owned_temp.bas") @(
        'vb6_BSTR_ConcatFree(vb6_BSTR_Concat(a, b), vb6_CStrLong(n))')
    Test-EmitcAbsent 'b164_add_left_mint_right_not_hoisted' @(
        "$Tests\test_b164_owned_temp.bas") @(
        'vb6_BSTR_ConcatFree(vb6_BSTR_Concat(a, b), _own_')
    Test-EmitcShape 'b164_add_gate10_left_call_keeps_inline' @(
        "$Tests\test_b164_owned_temp.bas") @(
        'vb6_BSTR_Concat(vb6_Mark164(1), vb6_CStrLong(vb6_MarkNum164(2, 7)))')
    Test-EmitcAbsent 'b164_add_gate10_left_call_no_hoist' @(
        "$Tests\test_b164_owned_temp.bas") @(
        'BSTR _own_ = vb6_CStrLong(vb6_MarkNum164')
    # 发码两面: Static 过程里那三枚局部 (两枚标量 + 一枚定长数组载体) 各带 static 前缀，
    #   而同一份夹具里普通 Sub 的那枚标量不许带上 —— 反面针钉的是「这一问只认过程头那一位主人」。
    #   动态数组那一支在本夹具里没出现: 它由模块级那一档 (mg) 代表，形状只有前缀、没有守卫。
    Test-EmitcShape 'b161_static_proc_header_lands_static_storage' @(
        "$Tests\test_static_proc.bas") @(
        'static int32_t n = 0;',
        'static vb6_SafeArray1D* fa = NULL;',
        'static int32_t t = 0;',
        'if (fa == NULL) {',
        'static vb6_SafeArray1D* mg = NULL;')
    Test-EmitcAbsent 'b161_plain_proc_locals_stay_automatic' @(
        "$Tests\test_static_proc.bas") @(
        'static int32_t n2 = 0;',
        'if (mg == NULL) {')
    # 账 #475 §B220 (第一百七十九刀): UDT 成员动态数组 (`ReDim t.Numbers(...)`) 的元素档改问
    #   成员表。诊断口径 = VarType(数组) (它读描述符自己的档, 不是访问宏的假设): 修前一律 8204
    #   (vtArray|vtVariant), 修后按声明 vtArray|vt<type> —— Long 8195 / Integer 8194 /
    #   Double 8197 / String 8200, UDT 成员仍 8204 (那一档原本就对)。complex 那一格钉住
    #   `ReDim arr(1).Longs(...)` 的 node.varName 只是基数组名, 裸名回退不许再命中基数组元素 UDT。
    #   两台 (x64 / x86) 读数必须逐行相同。
    # (注册已归位到 bas 块的「七份运行期夹具」段 —— 账 #475 第一百七十九刀。)
    # 发码两面 (账 #475): 点号链与复杂目标的分配档按成员声明走; 旧的 vb6_sa_variant 兜底绝迹。
    Test-EmitcShape 'k483_member_elem_flavour_by_declaration' @(
        "$Tests\k483_redim_member_elem.bas") @(
        's.Longs = vb6_SafeArrayReDim1D(vb6_sa_long, 1, 3);',
        's.Ints = vb6_SafeArrayReDim1D(vb6_sa_int, 1, 2);',
        's.Doubles = vb6_SafeArrayReDim1D(vb6_sa_double, 1, 2);',
        't.Names = vb6_SafeArrayReDim1D(vb6_sa_bstr, 1, 2);',
        'VB6_SA_AT(vb6_type_TScalars, arr, 1).Longs = vb6_SafeArrayReDim1D(vb6_sa_long, 1, 2);')
    Test-EmitcShape 'k483_udt_member_elem_still_udt' @(
        "$Tests\k483_redim_member_elem.bas") @(
        'o.Items = vb6_SafeArrayReDim1D_Udt((int32_t)sizeof(vb6_type_TItem), 1, 2);')
    Test-EmitcAbsent 'k483_member_elem_no_variant_fallback' @(
        "$Tests\k483_redim_member_elem.bas") @(
        'vb6_SafeArrayReDim1D(vb6_sa_variant')

    # 账 #305 §B218 (甲) 第一百六十四刀: 嵌在 If / For / Select 括号里那几档数组载体 —— 要动的不是「销毁发
    #   在哪个括号」, 而是「这枚载体的名字住在哪一层」。声明提到过程序言 (创建留在原位, 带第一百六十刀为
    #   Static 立的那一发「指针本身当首建守卫」), 出口那一发就够得着了; 闸① 那一问从「位置」换成「名字在
    #   不在场」, 由提升那一位主人答 (C3_NO_HOIST 关掉提升 ⇒ 这一问跟着答否, 门 #821 那一形立刻回来)。
    #   尺 = tests/test_nested_array.bas 七格, 两台 (x64 / x86) 期望串一字相同:
    #     twice = 块进两次只建一枚、第二次读到第一次写的值 (14/2; 没有守卫 ⇒ 第二次进来归零 = 7/2);
    #     nd = 多维那一档嵌在 For 体里, 同一格形状 (10); dyn = 动态那一档嵌在 For 体里 (名字本来就在序言,
    #       本刀补的是闸① 那一问 ⇒ 出口收尾; 每轮 ReDim 各自退旧 ⇒ 2);
    #     never = 块一次都不进, 出口那一发拿 NULL 空转不崩 (RTL 两发销毁第一句都吃 NULL);
    #     multi = 逗号声明里嵌在块里那两档数组, 名字各自都进序言 (4/6);
    #     top / esc = 两条反面证人 —— 体顶层那条 Dim 形状一个字没动 (8)，整枚交给 UBound 的那一档仍算
    #       逃逸、出口照旧不碰 (2)。
    #   负控 = 同一台新二进制带 C3_NO_HOIST=1 发码: 序言那五枚指针一枚都不发、守卫一发都不发、出口那一发
    #     对 q / m / z / p / r 全不点名 (读数 .build/k2191_emit164_nohoist.c) = 闸① 跟着提升那一位主人答。
    # (注册已归位到 bas 块的「七份运行期夹具」段 —— 账 #475 第一百七十九刀。)
    Test-EmitcShape 'b164_nested_carrier_decl_lands_in_prelude' @(
        "$Tests\test_nested_array.bas") @(
        'vb6_SafeArray1D* q = NULL;',
        'vb6_SafeArrayND* m = NULL;',
        'vb6_SafeArray1D* z = NULL;',
        'vb6_SafeArray1D* p = NULL;',
        'vb6_SafeArray1D* r = NULL;',
        'if (q == NULL) {',
        'if (m == NULL) {',
        'vb6_SafeArrayDestroy1D(q);  /* 账 #305 (甲) 腿⑤: 作用域出口销毁载体 (本过程内它从没整体用掉) */',
        'vb6_SafeArrayDestroyND((vb6_SafeArrayND*)m);',
        'vb6_SafeArrayDestroy1D(d);',
        'vb6_SafeArrayDestroy1D(z);',
        'vb6_SafeArrayDestroy1D(t);')
    Test-EmitcAbsent 'b164_top_level_shape_and_escaped_carrier_untouched' @(
        "$Tests\test_nested_array.bas") @(
        'vb6_SafeArray1D* t = NULL;',
        'if (t == NULL) {',
        'vb6_SafeArrayDestroy1D(e2);',
        'vb6_SafeArray1D* q = vb6_SafeArrayCreate1D')
    # 账 #305 §B218 (甲) 第一百六十五刀: 「这一格槽装的是不是 legacy 那一档接口视图」收成一处
    # slotIsLegacyIfaceView。腿②/腿③ 那两站从前先问类名 (inferClassTypeOfExpr 把接口名也答出来)，
    # 于是铸出一枚声明侧从没造过的 `vb6_cls_K165Iface*` = cl C2440 (两台同形，基线 = 门 #831 那台
    # CI 二进制编同一份夹具: 九发错，其中 C2440 四发 / C2172 两发 / C2083 两发 / void*→struct 一发)。
    # 视图那一档的正答案 = 覆写走 wrap、置空走整枚零化 (第二百一十七刀之前发的是 vb6_ReleaseObject，
    # 那一发把值结构体的地址交给一枚 IUnknown** 槽) —— 与**局部**声明那一路今天发的一字
    # 相同 (P14/P15 实测)；`mi` 那两枚针钉的是**具体类槽照旧归工程类那位主人**，本刀一条没松。
    # 第一百六十六刀 (新账 #464) 之后这三枚 wrap 针都带上了实现者名 (`_wrap_K165Impl`) ——
    # 一枚接口的表是工程级一份, 而包装必须一枚实现类一份, 名字不带实现者就会撞成 N 份同名函数。
    $b165Expected = @("K165-new=9", "K165-over=12", "K165-local=18", "K165-afternothing=21",
                     "K165-mi=16", "K165-DONE=1")
    Test-Vbp 'b165_iface_view_slot' "$Tests\k165_iface_slot\K165Slot.vbp" $b165Expected
    Test-Vbp 'b165_iface_view_slot_x86' "$Tests\k165_iface_slot\K165Slot.vbp" $b165Expected -Arch "x86"
    $b165Shapes = @(
        'mv = &((vb6_cls_K165Impl_New()))->__iv_K165Iface;',
        'mv = ((mi) ? &(mi)->__iv_K165Iface : NULL);',
        'lv = &((vb6_cls_K165Impl_New()))->__iv_K165Iface;',
        # 账 #305 第二百一十七刀: 视图槽的置空从前发 `vb6_ReleaseObject((void**)&mv)` —— 那把整枚
        # 值结构体的地址交给一枚 IUnknown** 槽 (它读的首字段是那张函数指针表)。现在的正答案 =
        # 整枚零化；`mv = NULL;` 那枚反面针早在第一百六十五刀就在册 (值结构体没有 NULL 这一形)。
        'mv = NULL;  /* Set Nothing (tB Interface 值) */',
        'mv->vt->bar(mv, 3)',
        'vb6_cls_K165Impl* __clsold',
        # 8f4e4b24: 类槽那一支统一过解包（裸实例原样交回），形状针跟着换整句。
        'mi = (vb6_cls_K165Impl*)vb6_ComObject_UnboxVb6Instance((void*)((vb6_cls_K165Impl_New())));',
        'vb6_cls_K165Impl_Release(__clsold')
    Test-EmitcShape 'b165_view_slot_set_and_clear_take_the_view_shapes' @(
        "$Tests\k165_iface_slot\K165Slot.vbp") $b165Shapes
    $b165Absent = @(
        'vb6_cls_K165Iface* __clsold',
        'vb6_cls_K165Iface_AddRef(mv)',
        'vb6_cls_K165Iface_Release(__clsold',
        'memset(&mv, 0, sizeof(mv));',        # R4 收口: 薄指针档不许退回结构体零化
        'vb6_ReleaseObject((void**)&mv)')   # 第二百一十七刀的病灶 (结构体地址进 IUnknown** 槽)
    Test-EmitcAbsent 'b165_no_phantom_class_holder_for_a_view_slot' @(
        "$Tests\k165_iface_slot\K165Slot.vbp") $b165Absent
    # 账 #305 §B188 ④ (第九十刀): 出厂那一腿的**尾巴**。`Class_Terminate` 抛错时, `_Destroy` 里体之后
    # 那三截(字段 BSTR / 数组字段 / vb6_Free(me))曾被 ComObj_Release 的帧一起 longjmp 跳掉 —— 实测每枚
    # 抛错的出厂漏一份实例资源: x64 每枚 35~37 字节、x86 每枚 17 字节, 多一枚 20 字符 String 字段就涨到
    # 120~123 字节, 而出厂干净那枚恒 0 (尺已搬进仓 = tests/tools/leak_probe.c, 当年读数 .build/k108_*.txt +
    # .build/k109_x64.txt; 改后两台四档全 0 = .build/k117_x64.txt / .build/k117_x86.txt)。
    # 改法 = 帧装在 `_Destroy` 自己身上(新出口 vb6_RunVbProtected, 出厂两腿都汇到这一处), 尾巴走完才把
    # 号交回外层帧: COM 出厂那层照旧记一条 [C3_COM] 诊断、进程内的 `Set x = Nothing` 照旧由调用方的
    # On Error 接住 —— 两台跑完客户端都不死。(那条诊断自第九十一刀起**同一枚类只记一次**, 原先每枚出厂一行。)
    Test-EmitcShape "b188_destroy_tail_is_reachable" @("$Tests\b188_term\B188d.vbp") @(
        'vb6_termErr = vb6_RunVbProtected((void(*)(void*))vb6_T88Boom_Class_Terminate, me);',
        'if (vb6_termErr) vb6_RaiseError(vb6_termErr, vb6_ErrDescription());')
    Test-EmitcAbsent "b188_destroy_keeps_no_bare_terminate_call" @("$Tests\b188_term\B188d.vbp") @(
        'vb6_T88Boom_Class_Terminate(me);',
        'vb6_T88Good_Class_Terminate(me);')
    # 运行期那一头（任务 #414 的判据升格）: 两台各跑一遍「抛错那枚 vs 干净那枚」各造各放 5000 次,
    # 两头都要 verdict=OK —— 抛错那枚钉的是本刀修的漏, 干净那枚是反面证人 (它一直 OK 才说明读数不是别的
    # 形状带来的)。`verdict=LEAK` 同时钉成 Absent: 工具自己判的红也看得见。
    Test-InstanceLeak "b188_way_out_tail_releases" "$Tests\b188_term\B188d.vbp" "B188d" `
        "{11112222-3333-4444-5555-6666777788D1}" "{11112222-3333-4444-5555-6666777788D2}" 5000 `
        @("LEAK-BOOM verdict=OK", "LEAK-GOOD verdict=OK", "LEAK-DONE") @("verdict=LEAK", "verdict=BROKEN")
    Test-InstanceLeak "b188_way_out_tail_releases_x86" "$Tests\b188_term\B188d.vbp" "B188d" `
        "{11112222-3333-4444-5555-6666777788D1}" "{11112222-3333-4444-5555-6666777788D2}" 5000 `
        @("LEAK-BOOM verdict=OK", "LEAK-GOOD verdict=OK", "LEAK-DONE") @("verdict=LEAK", "verdict=BROKEN") `
        -Arch "x86"

    # <vbeclipse> 回归夹子 (b416_convstr, 账 #305 #416 第九十三刀): 文本进严格转换的那一句解析。
    # 改前 C3 对非数字文本一律静默给 0 —— CInt("abc")=0、CInt("")=0、CInt("123abc")=123(吞尾巴)，
    # 而 VB6 三句全是 13 Type mismatch；越界那一支本来就报 6，那是 vb6_OvfChk 的答案，本刀一字没动。
    # 两台实测读数逐行相同 (.build/k208_run64.txt 与 .build/k208_run32.txt)。
    # 负控 = BASE 那台编译器编的同一份夹具 (.build/k208_run64_base.txt)：01/02/03/12/13/14 答 0、
    # 11 答 False，其余十行两台一致 —— 那十行是「别把对的答改成错的」的证人 (Val 仍宽松、
    # &H 前缀仍认、Empty 仍答 0 且不许开始报错)。
    $b416Expected = @(
        "B416-01=13",
        "B416-02=13",
        "B416-03=13",
        "B416-04=6",
        "B416-05=255",
        "B416-06=123",
        "B416-07=255",
        "B416-08=42",
        "B416-09=123",
        "B416-10=0",
        "B416-11=True",
        "B416-12=13",
        "B416-13=13",
        "B416-14=13",
        "B416-15=42",
        "B416-16=0/0",
        "B416-DONE")
    Test-Vbp 'b416_conv_strict' "$Tests\b416\B416.vbp" $b416Expected
    Test-Vbp 'b416_conv_strict_x86' "$Tests\b416\B416.vbp" $b416Expected -Arch "x86"
    # 发码那一头: 两位桥各归各的档 —— 数值族吃 vb6_NumVal, Boolean 那一档吃 vb6_BoolVal,
    # Val 那一枚证人继续吃 vb6_Val (宽松是它的口径, 不是漏的帧)。
    Test-EmitcShape 'b416_conv_bridge_split' @("$Tests\b416\B416Main.bas") @(
        'vb6_CBool(vb6_BoolVal(',
        'vb6_CInt(vb6_NumVal(',
        'vb6_CLng(vb6_NumVal(',
        'vb6_CStrDbl(vb6_Val(')
    Test-EmitcAbsent 'b416_cbool_no_longer_asks_the_number' @("$Tests\b416\B416Main.bas") @(
        'vb6_CBool(vb6_NumVal(')

    # <vbeclipse> 回归夹子 (b417_dateconv, 账 #305 #417 第九十四刀): 文本进日期转换的那一句解析。
    # 改前 vb6_CDate 收文本那一支问的是**数值**解析 (它自己那行注释写的却是「字符串按日期解析」)，
    # 而日期那三位主人 (vb6_DateValue / vb6_TimeValue / CStr(日期形文本) 入口) 各自抄了一份
    # VarDateFromStr、解析不出全静默返 0。两台实测读数逐行相同 (.build/k239_run64.txt 与
    # .build/k239_run32.txt)；负控 = 本刀之前那台编译器 (C3_k212_merged.exe) 编的同一份夹具
    # (.build/k242_runbase.txt)：01 与 15 答 2026 (那一年、不是那一天)，02/03 答 0，
    # 06/07/08/11/12 答 0 且 Err 也是 0，17 答 1905-7-18；其余八行两台一致 —— 那八行是
    # 「别把对的答改成错的」的证人 (CDate 的纯数字串兜底两档、DateValue 砍成整天、
    # TimeValue 只留小数、Val 仍宽松、Date 进槽再 CDate 那一路、认得出的文本不许报错)。
    # 夹具用 12:45 而不是 14:30: 14:30 的一天小数在二进制里落不整，而 Hour/Minute/Second 三枚
    # getter 直接截断乘积 (本机 VB-family 运行期答 30，本仓答 29 —— 尺 .build/k240_minute.vbs)，
    # 那是另一格 (新账 #418)，不许混进本针的判据里。
    $b417Expected = @(
        "B417-01=46023",
        "B417-02=12",
        "B417-03=45",
        "B417-04=46000",
        "B417-05=1",
        "B417-06=13",
        "B417-07=13",
        "B417-08=13",
        "B417-09=46023",
        "B417-10=12",
        "B417-11=13",
        "B417-12=13",
        "B417-13=46023",
        "B417-14=123",
        "B417-15=46023",
        "B417-16=0",
        "B417-17=2026-1-1",
        "B417-DONE")
    Test-Vbp 'b417_date_conv' "$Tests\b417\B417.vbp" $b417Expected
    Test-Vbp 'b417_date_conv_x86' "$Tests\b417\B417.vbp" $b417Expected -Arch "x86"

    # <vbeclipse> 回归夹子 (b418_ispred, 账 #305 #418 第九十五刀): IsDate / IsNumeric 那两问
    # 以前只看 Variant 的 vt 标签 ⇒ 文本一律答否 (IsNumeric("123")=False、IsDate("2026/1/1")=False)，
    # 而 VB6 两句都吃「这串折不折得出来」。改后问的是第九十三/九十四刀那两位主人的**成功与否**，
    # 所以既不报错、也不许再长出第二份解析。两台实测读数逐行相同 (.build/k263_run64.txt 与
    # .build/k263_run32.txt)；负控 = 本刀之前那台编译器 (C3_k259_base) 编同一份夹具
    # (.build/k263_runbase.txt)：01/02/08/09/14/15 全答 False、17 答 -1 (那扇门根本没开)，
    # 其余十一行两台一致 —— 那十一行是「别把对的答改成错的」的证人：非文本档 (06/07/12/13)、
    # 认不出的文本 (03/04/05/10/11 = 含「日期串不是数」这一条两档确实不同的读数)、
    # 判据不许报错 (16)、以及 DONE。17 那一针是给 VBFlexGrid 那形 If IsDate(Text) Then CDate(Text)
    # 开的门 (第九十四刀修好了 CDate，可门一直没开) —— 承面尺 .build/k254_isnum_census.py。
    $b418Expected = @(
        "B418-01=True",
        "B418-02=True",
        "B418-03=False",
        "B418-04=False",
        "B418-05=False",
        "B418-06=True",
        "B418-07=False",
        "B418-08=True",
        "B418-09=True",
        "B418-10=False",
        "B418-11=False",
        "B418-12=True",
        "B418-13=False",
        "B418-14=True/True",
        "B418-15=True/True",
        "B418-16=0/0",
        "B418-17=46023",
        "B418-DONE")
    Test-Vbp 'b418_ispred_text' "$Tests\b418\B418.vbp" $b418Expected
    Test-Vbp 'b418_ispred_text_x86' "$Tests\b418\B418.vbp" $b418Expected -Arch "x86"

    # <vbeclipse> 回归夹子 (b419_time_split, 账 #305 #419 第九十六刀): DATE 的小数半边怎么拆。
    # 以前三枚 getter 与 DateAdd 分解站各自抄一份「小数 * 24/1440/86400 然后截断」，而 14:30 那种
    # 分数在二进制里落不整 => 本仓 Minute(CDate("2026/1/1 14:30")) 答 29、Second(…23:59:59) 答 58，
    # 一天 86400 秒按截断算 43136 个落错一档。本机 VB-family 运行期实测是**四舍五入到整秒**
    # (+0.4/+0.5 不进位、+0.6/+0.99 进位; 尺 .build/k272_timeparts.vbs + k277_round.vbs +
    # k278_roll.vbs)，收成一条唯一出口 vb6_SecondsOfDay，三枚 getter 与 DateAdd 都问它
    # (DatePart 的 h/n/s 三档本来就转调那三枚 getter，跟着一起好)。
    # 两台实测读数逐行相同 (.build/k289_run64.txt 与 k289_run32.txt)。负控 = 本刀之前那台编译器
    # (C3_k270_base.exe) 编同一份夹具 (.build/k289_runbase.txt): 移动 10 行
    # (02/03/04/09/11/12/13/14/15/16)，其余 6 行 (01/05/06/07/08/10) 两台一致 = 「别把对的答改成
    # 错的」的证人 (12:45 那种落得整的分数、14:30:45、纯日期、+0.4 不进位、Hour 那一半本来就对)。
    # 刻意不钉的两形 (各自另立一格账): 23:59:59.9 那格运行期连**日期**半边也进一天 (本刀只把日内秒
    # 归零)，以及 1899-12-30 之前那种负数序列的分数符号口径。
    $b419Expected = @(
        "B419-01=14",
        "B419-02=30",
        "B419-03=0",
        "B419-04=23/59/59",
        "B419-05=14/30/45",
        "B419-06=45/0",
        "B419-07=0/0/0",
        "B419-08=2026-1-1",
        "B419-09=46",
        "B419-10=45",
        "B419-11=14/30",
        "B419-12=15/30/0",
        "B419-13=23/30 day=31-12-2025",
        "B419-14=0/0/0 day=2",
        "B419-15=30/0",
        "B419-16=6/15/30",
        "B419-DONE")
    Test-Vbp 'b419_time_split' "$Tests\b419\B419.vbp" $b419Expected
    Test-Vbp 'b419_time_split_x86' "$Tests\b419\B419.vbp" $b419Expected -Arch "x86"

    # <vbeclipse> 回归夹子 (b422_datepart_arms, 账 #305 #422 第九十七刀): vb6_DatePart 的两条臂。
    # ① case vb6_di_day 直接掉进「一年里第几天」那条臂 => DatePart(「d」, 2026/3/1) 本仓答 60、
    # 本机运行期答 1 (答 60 的那一档叫「y」; 尺 .build/k309_datepart.vbs)。②「ww」那一臂就地抄了
    # 一条 (dayOfYear-1)/7+1 且把 firstDayOfWeek / firstWeekOfYear 用 (void) 丢掉 => 与运行期逐日
    # 比对 2026 年 365 天里 208 天不同、2024 年 366 天里 52 天不同 (.build/k310_ww.vbs)，而语料那
    # 4 处「ww」全在 ComCtlsDemo 的 DTPicker/MonthView 里、四处分节符都把 vbFirstFourDays 传出来。
    # 收成一条唯一出口 vb6_WeekOfYear: 口径 = 运行期 14 年 × 21 组合 = 107394 天逐日拟合零失配
    # (尺 .build/k321/k324/k330_ww_grid*.vbs，拟合与复核 k323_ww_fit.py，报告 k329/k330)。
    # B422-14..16 是闰年那半的证人: 2023-12-29 是周五 (fdow=6 的周首)，它那一周在 2024 里有 4 天，
    # 本该算来年的第 1 周，运行期却把周首那一天自己留在 2023 的末周里 —— 因为来年是闰年 (实测)。
    # 刻意不钉: DateDiff(「ww」) 还在数整段七天、同样不吃那两条形参 (自成一格账)。
    $b422Expected = @(
        "B422-01=1/1",
        "B422-02=60",
        "B422-03=3",
        "B422-04=1",
        "B422-05=2026",
        "B422-06=1",
        "B422-07=1",
        "B422-08=2",
        "B422-09=2",
        "B422-10=10",
        "B422-11=24",
        "B422-12=53/1/52",
        "B422-13=53/1/52",
        "B422-14=53",
        "B422-15=1",
        "B422-16=1/53",
        "B422-17=1/53/52",
        "B422-18=53",
        "B422-19=53",
        "B422-20=9/9",
        "B422-21=9",
        "B422-22=53",
        "B422-23=53",
        "B422-24=9/9",
        "B422-DONE")
    Test-Vbp 'b422_datepart_arms' "$Tests\b422\B422.vbp" $b422Expected
    Test-Vbp 'b422_datepart_arms_x86' "$Tests\b422\B422.vbp" $b422Expected -Arch "x86"
    # <vbeclipse> 回归夹子 (b426_format_ampm, 账 #305 #426 第九十八刀): Format 的日期面三格。
    # ① h/hh 恒按 12 小时报 (那条算式无条件走 st.wHour % 12) => 语料把「hh:mm:ss」「yyyy-mm-dd
    # hh:mm:ss」当**时间戳**用 (真语料 1693 处日期类格式串里各占 70 / 101, 尺 .build/k392_fmt_census.py),
    # 一整个下午被写进日志与报表成了半个下午。②「AM/PM」令牌被逐字符循环当成月份吃掉 => Format(d,
    # 「AM/PM」) 交 A1/P1 —— 那两枚 1 / 7 就是两个月号 (两枚探针时间分别在 1 月与 7 月, 尺 k391_run.txt,
    # 台账里原先那句「数值段分隔吃掉」是错的, 同日订正)。③ 只写记号、不带日期字母的串 (「A/P」「AMPM」)
    # 过不了 vb6_fmtIsDateFormat => 掉回数值臂交裸序列号 46027.6046875。收成一处三枚: vb6_fmtAmPmLenAt
    # (在哪 / 几长 / 哪一形) + vb6_fmtHasAmPm (有没有, 同时就是「小时走 12 还是 24」的判据) +
    # vb6_fmtAppendAmPm (大小写跟随串里写的那一种; 交**不变英文**记号, 与本函数已有的 January/Sunday
    # 同一档, 不跟 locale)。
    # ⚠ 这一格没有运行期 oracle: VBScript 不带 Format、oleaut32 VarTokenizeFormatString 在本机每串返
    # E_INVALIDARG (尺 k388_varfmt.c)、.NET Strings.Format 走它自己的令牌表 (尺 k390_vbnet.txt) =>
    # 下面 17 行期望值 = 文档那张表 + 语料自身写法 (先按口径手推、再两台复算全合), **不是运行期实测**。
    # B426-14/17 是证人: mm 的两问 (月 vs 分) 与「没有日期字母的串走数值」都不许被本刀牵动。
    # 负控 (.build/k408_negctl.txt, 同一份夹具两台编译器): 16 行移动、B426-17 与 DONE 两行不动。
    $b426Expected = @(
        "B426-01=14:30:45|00:05:00",
        "B426-02=14:30|0:05",
        "B426-03=2026-01-05 14:30:45|2026-07-04 00:05:00",
        "B426-04=02:30 PM|12:05 AM",
        "B426-05=2:30:45 p|12:05:00 a",
        "B426-06=2:30 PM|12:05 AM",
        "B426-07=023045 PM|120500 AM",
        "B426-08=2:30 pm|12:05 am",
        "B426-09=PM|AM",
        "B426-10=P|A",
        "B426-11=pm|am",
        "B426-12=5-Jan-26 2:30 PM|4-Jul-26 12:05 AM",
        "B426-13=2026-01-05 02:30:45 PM|2026-07-04 12:05:00 AM",
        "B426-14=2026-01-05|01/05/2026|14:30",
        "B426-15=12:00 PM|12:00 AM|12:00|00:00",
        "B426-16=11:00 PM|13",
        "B426-17=1234.50|-1234.50",
        "B426-DONE")
    Test-Vbp 'b426_format_ampm' "$Tests\b426\B426.vbp" $b426Expected
    Test-Vbp 'b426_format_ampm_x86' "$Tests\b426\B426.vbp" $b426Expected -Arch "x86"
    # <vbeclipse> 回归夹子 (b429_emitted_declared, 账 #305 #428 第九十九刀): FormatDateTime 在 x64 上
    # 第一发就 0xC0000005。根因不在口径: vb6_FormatDateTime 住 vb6rtl_system.c:46，被内置表点名、
    # 发码把它直接写进用户 TU，可 src/rtl 全树的 .h 里没有它的声明 ⇒ C 走隐式声明(假定返回 int)，
    # x64 把返回的 BSTR 指针折成 32 位再交 vb6_BSTR_AssignMove ⇒ 解引用就死；x86 指针本来 32 位所以看着全对
    # （同一份源 x86 七发全跑完，五档答案还与本机 VBScript 逐档相同 —— 尺 .build/k423_proj -> k424_run.txt）。
    # 这一格从发码形状上看不见（隐式声明只是 cl 的忠告，两台都照编照链），所以判据面选了两枚:
    #   · B429-16 问 VarType(FormatDateTime(…)) —— 缺声明时答 3(VT_I4)、补上才答 8，BASE 机上 x86 也读 False/False
    #     （尺 .build/k472_x86_run.txt）⇒ 这一针在两台上都会移，不只靠 x64 崩。
    #   · 能跑到 B429-DONE 本身就是 x64 那条腿活着的证人。
    # 命名格式五档走 LOCALE_USER_DEFAULT，字串随机器 locale 变（本机 zh-CN、CI 是 en-US）⇒ 期望值只钉
    # 关系与标签，不钉字面串: general date 以 short date 开头、里面含 long time、长/短格式互不相等。
    # 负控 (.build/k472_*.txt，同一份夹具两台编译器): BASE 的 x64 只打印两行就死、x86 只有第 16 行不同。
    $b429Expected = @(
        "B429-01=8",
        "B429-02=8/8/8/8",
        "B429-03=True/True/True",
        "B429-04=True/True",
        "B429-05=True",
        "B429-06=True",
        "B429-07=True",
        "B429-08=True",
        "B429-09=True",
        "B429-10=True",
        "B429-11=True",
        "B429-12=True",
        "B429-13=True",
        "B429-14=True",
        "B429-15=8/True",
        "B429-16=True/True",
        "B429-17=True",
        "B429-DONE")
    Test-Vbp 'b429_formatdatetime' "$Tests\b429\B429.vbp" $b429Expected
    Test-Vbp 'b429_formatdatetime_x86' "$Tests\b429\B429.vbp" $b429Expected -Arch "x86"

    # 账 #305 #427 (§B201) 第一百刀: Format 的日期面还欠 w / ww / q / ttttt 四枚门票 + ddddd 那一档。
    # 修前读数 (尺 .build/k504_proj -> k504_x64_run.txt): 前四枚交**裸序列号** 46027.6046875、
    #   ddddd 交 Monday (日档 cnt>=4 把第五枚 d 当成长周名), 而语料把 ddddd ttttt 写了 36 处。
    # 命名格式那五档走 LOCALE_USER_DEFAULT ⇒ 字串随机器 locale 变 (本机 zh-CN / CI en-US) ⇒ 期望值只钉
    # 关系: w/ww/q 与 DatePart 同答、ttttl 与 FormatDateTime(vbLongTime) 同答、ddddd 与 vbShortDate 同答,
    # 外加两枚与 locale 无关的字面证人 (自家不变英文的周名表 + ISO 串里那枚字面 t)。
    # 反面的爆炸半径证人 (B430-24/25): 数值臂那条不许被新字母拖进日期臂 —— 语料的「数值 + 单位」串
    # (#,##0 Twip / T0 / #### Byte, 15 处) 仍交那个数; 门票的 allowWQT + 「串里有 0/# 就不算日期」两条闸
    # 就是为这一格钉的 (尺 .build/k496_census.txt + k497_wqt_where.txt)。
    # 负控 = 本刀之前那台冷编 (C3_k100_base.exe) 编同一份夹具: 20 针红、只有 DONE 与 5 针不红
    # (.build/k512_x64_run.txt vs .build/k511_x64_run.txt)。
    $b430Expected = @(
        "B430-01=True/True",
        "B430-02=True",
        "B430-03=True",
        "B430-04=True",
        "B430-05=True",
        "B430-06=True",
        "B430-07=True",
        "B430-08=True",
        "B430-09=True",
        "B430-10=True",
        "B430-11=True",
        "B430-12=True",
        "B430-13=True",
        "B430-14=True",
        "B430-15=True",
        "B430-16=True/True/True",
        "B430-17=True",
        "B430-18=True",
        "B430-19=True",
        "B430-20=True",
        "B430-21=True",
        "B430-22=True",
        "B430-23=True",
        "B430-24=True/True",
        "B430-25=True/True",
        "B430-26=True/True",
        "B430-27=True/True",
        "B430-DONE")
    Test-Vbp 'b430_format_date' "$Tests\b430\B430.vbp" $b430Expected
    Test-Vbp 'b430_format_date_x86' "$Tests\b430\B430.vbp" $b430Expected -Arch "x86"

    # <vbeclipse> 第一百零一刀 (账 #429 ①+④ / §B203): 「general date 这一档到底给不给时间」以前有三位主人、三个答案。
    # 改前三户对同一枚零头为 0 的日期各答一次 (尺 .build/k541_proj -> k541_x64_run.txt / k541_x86_run.txt, 两台同读):
    #   FormatDateTime(d0, vbGeneralDate) = "2026/1/5 "        len 9  (一枚孤儿尾随空格)
    #   Format(d0, "General Date")        = "2026/1/5 0:00:00" len 16
    #   CStr(d0)                          = "2026/1/5"         len 8  (只有这一条与引擎一字不差)
    # 机制: vb6_FormatDateTime 里那句 `buf[len - 1] = 空格` 是**无条件**做的, 而 GetDateFormatW 交回的长度含结束符
    #   => 那一句把结束符改成了空格; 只有拼时间那一段才判零头。conv.c 又另抄一份 1e-9 容差 (Fix 175) 住在第二家。
    # 判据口径: 本机 zh-CN、CI en-US 交回同一份 .out (第一百/九十九刀两台逐字节验过这条纪律), 所以这里只钉关系式 ——
    #   尾随空格、冒号有无、长度、以及「三户交同一枚串」与「= 短日期 + 一枚空格 + 长时间」; 一枚日期拼写都不钉。
    # B431-07/08/09/14/15 钉引擎本人那条闸 (尺 .build/k559_out.txt 二十行 + k564_out.txt 十九行, **两发合起来**):
    #   零头四入到整秒之后**当日时分秒全为零**就不给时间段 —— 50/200/400/499/500 毫秒只给日期, 600 毫秒起才给;
    #   而**午夜前一毫秒**交的是次日短日期且整段不给 (四入越过午夜) ⇒ 「零头 != 0」(system.c 那条) 与任何亚秒容差
    #   (conv.c 的 1e-9) 两条一起判死。渲染那一段也是四入的 (VariantTimeToSystemTime 已四入) ⇒ 判与渲染同一个问。
    # B431-12/13 是反面的爆炸半径证人: 数值那一臂 (Format(1234, "0")) 与第一百刀的 ddddd / ttttt 双生不许被牵连。
    $b431Expected = @(
        "B431-01=True/True",
        "B431-02=True/True",
        "B431-03=True/True/True",
        "B431-04=True/True",
        "B431-05=True/True",
        "B431-06=True/True/True",
        "B431-07=True/True",
        "B431-08=True/True",
        "B431-09=True/True",
        "B431-10=True/True",
        "B431-11=True/True/True",
        "B431-12=True/True/True",
        "B431-13=True/True",
        "B431-14=True/True",
        "B431-15=True/True",
        "B431-DONE")
    Test-Vbp 'b431_general_date' "$Tests\b431\B431.vbp" $b431Expected
    Test-Vbp 'b431_general_date_x86' "$Tests\b431\B431.vbp" $b431Expected -Arch "x86"


    # 账 #305 §B205 第一百零二刀 (#431): DateSerial 的返回档 = 语义表那一格说了算。
    # 改前那张表里九枚日期构造函数只有它写 Vb6Type::Double ⇒ 进槽贴 VT_R8，六档与引擎相反
    # (VarType 5 / TypeName "Double" / IsDate False / IsNumeric True / CStr [46027] / Len 5，
    # 尺 .build/k607_run_x64.txt vs 同机 oracle .build/k607_oracle_out.txt)。
    # 针面全关系式: 标签与数值钉死、串面只与同一出口的另一枚日期比 (两台 .out 逐字节相同，
    # 尺 .build/k620_x64_run.txt / k620_x86_run.txt，md5 7550f32d...)；B432-05..10/14/16 是证人
    # (那些档改前就与引擎同答，换档不许把它们弄坏)，B432-17/18 各钉一格: 17 = Date 进窄整型目标
    # 要过同一份取整出口 (BASE 在 CDate 那一形上就是红的)，18 = 槽里那枚日期交给无格式串的
    # Format 之后与第一百零一刀的 general date 出口接上 (改前交 [46027]、改后交 [2026/1/5])；
    # 18 的第二格是**故意钉下的错答案** (label witness): As Date 局部直接交给 Format 仍走数值臂，
    # 因为首参由新账 #430 那张手抄装箱表决定 ⇒ 谁修 #430 谁回来把它翻成 True。
    # (尺 .build/k636_charts_diff.txt / k639_b432_newemit.txt)。
    $b432Expected = @(
        "B432-01=True/True/True/True",
        "B432-02=True/True",
        "B432-03=True/True",
        "B432-04=True/True",
        "B432-05=True/True",
        "B432-06=True/True",
        "B432-07=True/True",
        "B432-08=True/True",
        "B432-09=True/True",
        "B432-10=True/True/True/True",
        "B432-11=True/True",
        "B432-12=True/True/True",
        "B432-13=True/True",
        "B432-14=True/True/True/True",
        "B432-15=True/True",
        "B432-16=True/True",
        "B432-17=True/True",
        "B432-18=True/True",
        "B432-DONE")
    Test-Vbp 'b432_dateserial_tag' "$Tests\b432\B432.vbp" $b432Expected
    Test-Vbp 'b432_dateserial_tag_x86' "$Tests\b432\B432.vbp" $b432Expected -Arch "x86"

    # 账 #305 §B206 第一百零三刀 (#432): FormatDateTime 的两条形参现在问那一位唯一权威。
    # 改前 kNoTableFormalKinds176 与 getRuntimeParamCType 两级都没 vb6_FormatDateTime 那一行
    # ⇒ rtParamType 空 ⇒ 不包 ⇒ 整枚 vb6_VARIANT 裸交进 double / int32_t = cl C2440，**整份工程
    # 编不过** (BASE 那台 14 条 C2440、两台同一行集，尺 .build/k691_base_read.txt)。这一族十二形
    # 逐形真编译 = 八形硬错误 / 四形编得过 (.build/k672_k103_readings.md)，夹具把其中七形各钉一针，
    # 今天编得过的那四形当证人 (B433-04)。
    # 口径与 b431/b432 同一套: 每针要么关系式、要么 locale-free —— 本机 zh-CN、CI 那台 en-US，
    # 拼出来的日期从不与字面量比，只与「同一枚已经通得过的值问同一档」比 (尺 .build/k689_x64_run.txt
    # / k689_x86_run.txt，两台 .out 逐字节相同 = md5 54714ae9efc018fb71ee39660691d3ee)。
    # 文本那一形 (As String 交进来) 刻意不在这里: 它改完仍是硬错误，且正确答案是「按日期解析文本」
    # 不是「折成数值」⇒ 新账 #433，与 #417 (CDate 收文本) 同批。
    $b433Expected = @(
        "B433-01=True/True",
        "B433-02=True/True",
        "B433-03=True",
        "B433-04=True/True/True/True",
        "B433-05=True/True",
        "B433-06=True",
        "B433-07=True/True",
        "B433-08=True",
        "B433-09=True",
        "B433-10=True/True",
        "B433-11=True/True/True",
        "B433-DONE")
    Test-Vbp 'b433_formatdatetime_args' "$Tests\b433\B433.vbp" $b433Expected
    Test-Vbp 'b433_formatdatetime_args_x86' "$Tests\b433\B433.vbp" $b433Expected -Arch "x86"

    # 账 #305 第二百六十二刀 (丙): 晚绑定出口的**非 IDispatch 接收者**护栏。
    #   RTL 侧: vb6com_invoke.c 的 7 个晚绑定出口 (ComCall / ComCallByDispid / ComGetProp /
    #   ComGetPropArg / ComSetProp / ComSetPropArg / ComSetRef) 每个入口都问一次
    #   「这个接收者可不可以走 IDispatch」; 不可且又不是宿主伪对象 (Font / Extender /
    #   HostObject) ⇒ 往 stderr 打一行 [C3_LATEBIND_MISS #N] 并把计数器 +1。
    #   判据 = **非 IDispatch 进入晚绑定出口的次数为 0** (默认期望 0; 名单里写的是**确切的条数**,
    #   不是开关 ⇒ 一枚故意的负控必须恰好响一次, 多一次少一次都红)。
    #   本夹具三形 (B446Main.bas):
    #     甲 (反面证人): RTL 的 Collection 进 As Object 槽 ⇒ 宿主伪对象那一路, **0 响**;
    #     乙 (反面证人): 工程类实例进 As Object 槽 ⇒ 真 IDispatch, **0 响**;
    #     丙 (负控): Nothing 接收者 ⇒ 恰好 **1 响** (名单 'B446' = 1)。
    #   本机读数 (x64): stdout 三行全中 / stderr 恰好 1 条 `[C3_LATEBIND_MISS #1] site=ComCall
    #   name="Ping" disp=0000000000000000 kind=null`。
    $b446Expected = @("B446-coll=0", "B446-ping=pong", "B446-DONE")
    Test-Vbp 'b446_latebind_guard' "$Tests\b446_latebind\B446.vbp" $b446Expected
    Test-Vbp 'b446_latebind_guard_x86' "$Tests\b446_latebind\B446.vbp" $b446Expected -Arch "x86"

    # B7 回归: `On <expr> GoTo/GoSub 100, 200` —— 计算跳转的数字标签入口分派。
    # 前缀一直是 `On <expr> GoTo …` 时仅认 On 后第一枚 token (Error/GoTo/GoSub/local) ⇒ 报
    # "expected 'Error GoTo'…"，两枚前瞻 (cur_/next_) 看不到表达式后的 GoTo。入口改在读完索引
    # 表达式后按 cur_ 分派 (parseOnComputedJumpStmt)。断言写死 VB6 语义:
    #   k=1/2 命中对应标签；k=0 与 k=3 (越界) 落 On 的下一条；GoSub 返回后继续。
    $b594Expected = @("L100", "L300", "F0", "F3",
                      "SUB900", "AFTER-SUB1", "SUB1000", "AFTER-SUB2",
                      "HITS=2", "DONE")
    Test-Vbp 'b594_ongoto_numeric' "$Tests\b594_ongoto_numeric\B594.vbp" $b594Expected -ExpectExitCode 0

    # B5 回归: 本工程类实例**变量**传进晚绑定 COM 实参 (Dictionary.Add).
    # 修复前实测 `Dim h As bHello: d.Add "x", h` → 0xC0000005 (裸 vb6_cls_bHello*
    # 被当作 VT_DISPATCH, 对端 AddRef 读首字段 __comObj 当 vtable).
    # 断言钉死借用语义: d.Remove 之后 h.Ping 仍可调 —— 若误用 FromInstance
    # (所有权转移), Remove 就会销毁实例, 这里必崩.
    $b595Expected = @("ADD-OK", "REMOVED", "PING", "HOST-ALIVE",
                      "ADD2-OK", "ECHO=echo:ok", "PING", "HOST2-ALIVE", "DONE")
    Test-Vbp 'b595_b5_classarg' "$Tests\b595_b5_classarg\B595.vbp" $b595Expected -ExpectExitCode 0

    # B11 回归: Print # 的 String 判定改为**表达式类型**优先 (旧判据是发射形状名单).
    # 修复前实测 b596_out.txt 里 ByRef String 形参写成 -1092513192 (BSTR 指针被
    # `(int32_t)` 截断); 字面量/拼接/Format$ 当时在名单内, 一并钉住. 数字 12345 是
    # 反向用例: 必须按数值写盘. 断言走"写盘后逐行读回", 行内容逐字写死.
    # Print # 数值按 VB6 Str 语义写盘 (前导/尾空格), 见 .temp/m4/vb6num/p05_long_var.txt
    # = " 123456 " ⇒ 12345 那行读回是 " 12345 ", 不是 "12345"。
    $b596Expected = @("[LIT]", "[AB]", "[CD]", "[EF]", "[1234.50]", "[ 12345 ]",
                      "COUNT=6", "DONE")
    Test-Vbp 'b596_print_string' "$Tests\b596_print_string\B596.vbp" $b596Expected -ExpectExitCode 0

    # ByRef 工程类形参 (C 侧 `vb6_cls_bHello**`) 作为晚绑定 COM 实参.
    # 修复前实测 d.Add 处 0xC0000005: OLEAUT32.dll +0x9FF30, 故障读地址 0x8
    # (裸 `(*obj)` 当 VT_DISPATCH, 对端 AddRef 读首字段 __comObj 当 vtable).
    # 修复 = 解一层后借用打包; 断言钉死 Remove 后宿主槽仍可 Ping (所有权未转移).
    $b597Expected = @("S1 before call", "S2 after add", "S3 got object", "PING",
                      "S4 after remove", "PING", "DONE")
    Test-Vbp 'b597_byref_class_arg' "$Tests\b597_byref_class_arg\B597.vbp" $b597Expected -ExpectExitCode 0

    # Print # 数值语义 (VB6 实测口径, 参照工程 .temp/m4/vb6num):
    #   非负一个前导空格、负数由 '-' 占位、尾部恒一个空格; Single 7 位/Double 15 位有效数字;
    #   定点 [1e-15,1e15) 之外用大写 E 指数; Date 是本地化 CStr + 尾空格 ([0,1) 只有时间);
    #   Boolean True/False; Empty 空行; Null "Null"; ';' 直接续写, ',' 补到下一 14 列区。
    # 修复前实测 3.25 → "3"、1E+20 → "-2147483648"、Date → "43832"、True → "-1"。
    # 方括号包住读回行, 前导/尾随空格一眼可见。
    $b598Expected = @("[ 123 ]", "[-123 ]", "[ 0 ]", "[ 3.25 ]", "[ 3.1415926535 ]",
                      "[ 1.2345 ]", "[ 3.25 ]", "[ 1E+20 ]", "[ 1E-20 ]",
                      "DATE_TIME=OK", "DATE_ONLY=OK", "TIME_ONLY=OK",
                      "[True]", "[False]", "[]", "[Null]", "[ 1  2 ]",
                      "[ 1             2 ]", "COUNT=21", "DONE")
    Test-Vbp 'b598_print_numeric' "$Tests\b598_print_numeric\B598.vbp" $b598Expected -ExpectExitCode 0

    # Write # 是独立的一套语义 (不与 Print # 共用格式化):
    #   数值去 Str 前导空格、|x|<1 去前导 0 (.25 / -.25); Date 恒 "#YYYY-MM-DD HH:MM:SS#"
    #   (只有时间时落在 1899-12-30); Boolean #TRUE#/#FALSE#; Null #NULL#; Empty 写空;
    #   字符串加引号且内部 " 双写; 项间恒逗号 (源码里 ';' 也输出 ','); 语句末一个 CRLF。
    # 修复前实测 "3", (带引号/逗号, 且没有 CRLF)。
    $b599Expected = @("[123]", "[-123]", "[3.25]", "[.25]", "[-.25]",
                      "[.333333333333333]", "[1E+20]", "[#2020-01-02 15:04:05#]",
                      "[#1899-12-30 15:04:05#]", "[#TRUE#]", "[#NULL#]", "[]",
                      '["A""B"]', '[1,"x"]', "COUNT=14", "DONE")
    Test-Vbp 'b599_write_numeric' "$Tests\b599_write_numeric\B599.vbp" $b599Expected -ExpectExitCode 0

    # 第二步 (删 34 名 C 出口名表) 的回归: 曾经靠名字兜底的 builtin 逐个走字符串路径,
    # 末尾两项是反用例 (数值实参仍走数值路径, 保留 Str 的前导/尾随空格)。
    $b600Expected = @("[AB]", "[DE]", "[BC]", "[ABC]", "[abc]", "[x]", "[x]", "[x]",
                      "[A]", "[3.25]", "[123]", "[1234.50]", "[FF]", "[10]", "[aXc]",
                      "[   ]", "[xxx]", "[cba]", "[yes]", "[B600 Title]", "[ 123 ]", "[ 3.25 ]",
                      "COUNT=22", "DONE")
    Test-Vbp 'b600_print_string_dispatch' "$Tests\b600_print_string_dispatch\B600.vbp" $b600Expected -ExpectExitCode 0



    # 账 #305 SB186 第二头: VB 客户那一头　「口径」的唯一读数面　—— 探针是 C 客户, 它只能读 hr;
    # 「服务端自己那条错折回原号」还是「一律 429」这一问, 只有真的 VB 客户点得到。
    # BC1 = 抛错的那枚: 客户活着(rc=0)且 On Error 拿到 123(不是 429, 也不是 exit(123)), 对象仍是 Nothing;
    # BC2 = 干净的那枚: twice=42 / seed=12345(构造真跑过 Class_Initialize)/ num=0(不残留错误);
    # BC3 = 体里自带 On Error 的那枚: handled=123 证它接住了自己的错, twice=8 证构造成功、成员点得通。
    Test-ComActivateClient "b186_create_client" "$Tests\b186_srv\B186d.vbp" "B186d" `
        "{11112222-3333-4444-5555-6666777788B1}" "B186d.Boom" "$Tests\b186_srv\B186Client.vbp" @(
        "BC1:num=123",
        "BC1:null=yes",
        "BC2:twice=42 seed=12345 num=0",
        "BC3:handled=123 twice=8",
        "BC-DONE")
    Test-ComActivateClient "b186_create_client_x86" "$Tests\b186_srv\B186d.vbp" "B186d" `
        "{11112222-3333-4444-5555-6666777788B1}" "B186d.Boom" "$Tests\b186_srv\B186Client.vbp" @(
        "BC1:num=123",
        "BC1:null=yes",
        "BC2:twice=42 seed=12345 num=0",
        "BC3:handled=123 twice=8",
        "BC-DONE") -Arch "x86"

    # --- ai/022 B17: 外部激活（注册 -> 系统那条路 -> 反注册后不留键）---
    # 上面两条走的是**进程内**独立客户端（LoadLibrary + DllGetClassObject，刻意不查注册表）；
    # 这两条走的是系统那条路：DllRegisterServer 真写注册表，再按 CLSID/ProgID 让 COM 自己去找
    # InprocServer32、装载 DLL —— 也就是 CreateObject / CoCreateInstance 客户实际走的链路。
    # 断言的形状与理由（读数见 ai/022 D64）：
    #   - REG_* 四项 + REG_TYPELIB_PATH：CLSID/ProgID/InprocServer32/ThreadingModel 与
    #     "按 LIBID 找得到类型库"都成立（B17 修掉两条真缺陷才走到这一步：rc.exe 发现面太窄
    #     ⇒ 库根本没嵌进 DLL；反注册的实参顺序写反 ⇒ 整棵 TypeLib 键静默留着）
    #   - NAMES=Twice + CALL=Twice result=42：晚绑定按名调用**类的公有成员**（CreateObject 那半）
    #   - NAMES=Ping hr=0x80020006：契约成员是 Private，类的默认面上点不到 —— 这一条是
    #     **VB6 语义的应有读数**，不是缺陷；接口成员走下面的早绑定那条
    #   - COCREATE_IFACE + VTBL_GET_AFTER=42：接口 IID 的 QI/激活交薄指针，按库里 oVft 直调契约槽
    #   - CLEAN_*=gone：反注册之后 CLSID/ProgID/TypeLib 三类键都不留（用例可重复跑、不脏机器）
    $comActNeedles = @(
        "REGSVR hr=0x00000000",
        "REG_INPROC_PATH=OK",
        "REG_THREADING=OK Apartment",
        "REG_PROGID_CLSID=OK {11112222-3333-4444-5555-666677778888}",
        "REG_TYPELIB_PATH=OK",
        "PROGID_LOOKUP hr=0x00000000 same=yes",
        "COCREATE_DISP hr=0x00000000 ptr=OK",
        "NAMES=Twice hr=0x00000000 dispid=1",
        "CALL=Twice hr=0x00000000 result=42",
        "NAMES=Ping hr=0x80020006 dispid=-1",
        "COCREATE_IFACE hr=0x00000000 ptr=OK",
        "VTBL_GET_AFTER=42",
        "UNREGSVR hr=0x00000000",
        "CLEAN_CLSID=gone",
        "CLEAN_PROGID=gone",
        "CLEAN_TYPELIB=gone",
        "DONE")
    Test-ComActivate "cc_dll_external_activate" "$Tests\cc_dll\CoDll.vbp" "CoDll" `
        "{11112222-3333-4444-5555-666677778888}" "CoDll.CImpl" `
        "{F5CEF988-3217-6173-94B7-BB99C4B8CB81}" $comActNeedles
    Test-ComActivate "cc_dll_external_activate_x86" "$Tests\cc_dll\CoDll.vbp" "CoDll" `
        "{11112222-3333-4444-5555-666677778888}" "CoDll.CImpl" `
        "{F5CEF988-3217-6173-94B7-BB99C4B8CB81}" $comActNeedles "x86"
    # 真正的外部客户是个**别的进程**：C3 编译的 `tests\cc_dll_client` 不引用 DLL，
    # CreateObject + 按名调用全走注册表 → IDispatch 晚绑定（test_p613_typelib 那一族的做法）。
    Test-ComActivateClient "cc_dll_late_client" "$Tests\cc_dll\CoDll.vbp" "CoDll" `
        "{11112222-3333-4444-5555-666677778888}" "CoDll.CImpl" `
        "$Tests\cc_dll_client\LateClient.vbp" @("EXT1:OK", "EXT2:OK", "EXT-DONE")

    # --- ai/022 B18 端到端示例（收口批）: 同一个源集合编成 EXE 与 DLL 两种形态 ---
    # EXE 形态: 语言层全用一遍（Interface/Implements(+Via 委托)/Inherits/Overrides/Protected/
    # MyBase/CoClass 块/`As <块名>`/`New <块名>`/工程内 CreateObject 改写/TypeOf），
    # DEMO1..DEMO12 各自钉一个行为；x64 与 x86 各跑一遍（继承来的字段与槽布局只有 x86 才暴露）。
    # DLL 形态: 同一个源集合 + [ComCreatable(True)] 的块，注册后由**另一个进程**的 C3 客户
    # CreateObject 激活（B17 的外部那条路）。
    $demoNeedles = @(
        "DEMO1:OK", "DEMO2:OK", "DEMO3:OK", "DEMO4:OK", "DEMO5:OK", "DEMO6:OK",
        "DEMO7:OK", "DEMO8:OK", "DEMO9:OK", "DEMO10:OK", "DEMO11:OK", "DEMO12:OK", "DEMO-DONE")
    Test-Vbp "cc_demo_exe" "$Tests\cc_demo\DemoExe.vbp" $demoNeedles
    Test-Vbp "cc_demo_exe_x86" "$Tests\cc_demo\DemoExe.vbp" $demoNeedles -Arch "x86"
    Test-ComActivateClient "cc_demo_dll_external" "$Tests\cc_demo\DemoDll.vbp" "DemoDll" `
        "{993BE038-BBA4-7804-FEB0-E65927384CA7}" "DemoDll.Shape" `
        "$Tests\cc_demo\DemoClient.vbp" @("DEMOEXT1:OK", "DEMOEXT-DONE")
    Test-ComActivateClient "cc_demo_dll_external_x86" "$Tests\cc_demo\DemoDll.vbp" "DemoDll" `
        "{993BE038-BBA4-7804-FEB0-E65927384CA7}" "DemoDll.Shape" `
        "$Tests\cc_demo\DemoClient.vbp" @("DEMOEXT1:OK", "DEMOEXT-DONE") "x86"
    # --- ai/022 B19: 控制台输出的编码（四语种）---
    # 控制台那条路走 WriteConsoleW，渲染与 chcp 无关（实测 936/65001/437 逐字相同）；
    # 重定向那条走“控制台代码页”的字节（装不下才退回 UTF-8）。两条都真跑真读。
    $cnSample = Join-Path $Tests "cc_cn\CnMain.bas"
    $cnNeedles = @("中文", "日本語 テスト", "한국어 테스트", "English test")
    Test-CnConsoleOutput "cc_cn_console" $cnSample $cnNeedles
    Test-CnConsoleOutput "cc_cn_console_x86" $cnSample $cnNeedles "x86"
    Test-CnRedirectOutput "cc_cn_redirect_gbk" $cnSample 936
    Test-Vbp "test_vbman" "$Tests\test_vbman\test_vbman.vbp" @("P24-04a:OK", "P24-04b:OK", "P24-04:2/2") -Arch "x86" -RequiresCom "VBMANLIB.cVBMAN"
    # ai/029 C29-9b: 这两条放在**整组最后**。它们会多开两个窗体 + 真模态对话框，而
    # frmevents 的拖放点是**按窗口位置现算**的 —— 实测每次启动级联偏移约 26 px
    # (单跑 X=-40；把我的探针用例跑在它前面 → -118；连跑三次 → -144/-170/-196)。
    # 偏移累积到 GA 的桌面几何上就足以让拖放落不进目标窗 ⇒ EV24/EV25 整条不出现。
    # 跑在最后 = 我引入的偏移不再影响任何用例。测试本体的脆弱点(没把窗口位置钉住)
    # 不在本批范围，已记进 029 §九 C29-9b 那一格。
    # ai/029 C29-9b：上面那两条**不弹框**（恒假守卫），真弹框由这两条补 —— 环境变量
    # C3_CDPROBE=1 才走弹框那条路（夹具里 `If Environ("C3_CDPROBE")="1"`），RTL 侧的一次性
    # 线程只认本线程创建的 #32770，发 WM_COMMAND/IDCANCEL 等价于"用户点了取消"。于是
    # DL11(取消报 32755) / DL12(取消不改进数) / DL13(模态循环真跑过 ≥30ms) / DL14
    # (CancelError=False 时静默返回) 四条能断。不设 env 时这四行根本不打印，上面那 10 条
    # 的形状逐字不变 —— 卡死风险也只在这两条里，而它们由 -RunTimeoutSec 兜底。
    $dlProbeNeedles = @("CTRLDLG-DONE") + (1..14 | ForEach-Object { "DL$_=Y" })
    Test-Vbp "ctrldlg_probe" "$Tests\ctrldlg\DlApp.vbp" $dlProbeNeedles -Env "C3_CDPROBE=1"
    Test-Vbp "ctrldlg_probe_x86" "$Tests\ctrldlg\DlApp.vbp" $dlProbeNeedles -Env "C3_CDPROBE=1" -Arch "x86"

    # ai/029 C29-WS-a/b/c/d：Winsock 走原生 Winsock2（不加载 MSWINSCK.OCX）。判据 = 同进程几枚控件
    # 的 **UDP 回环一来一回** + **TCP 一整轮**（Listen / ConnectionRequest / Accept / Connect），
    # 端口一律交给系统挑：Bind 0 后读 LocalPort；地址写死 127.0.0.1 / localhost，
    # 所以既不碰外网、也不跟 CI 上别的作业抢固定端口。等事件一律"一步一个 Timer tick"
    # （第一版拿 DoEvents 连泵 60 次等包到，本机就假红过一次 —— 见 029 §九 本格）。
    # 注册放在整个 vbp 块**最后**：这条会真的建窗（不可见的身份窗 + 一枚窗体），而 C29-9b
    # 量过"多开一窗就让后面的按位置算点心的用例翻红"，排最后就不会再影响任何用例。
    $wsNeedles = @("CTRLWINSOCK-DONE") + (1..65 | ForEach-Object { "WS$_=Y" })
    Test-Vbp "ctrlwinsock" "$Tests\ctrlwinsock\WsApp.vbp" $wsNeedles
    Test-Vbp "ctrlwinsock_x86" "$Tests\ctrlwinsock\WsApp.vbp" $wsNeedles -Arch "x86"
    # 发码正面：类名 + 不可见 0x0 的创建参数（与 Timer 同一枚 style 值）+ 设计期 Create/Init
    # 三条 + 事件回调注册的序号 + 四条方法的发码形状（含 GetData 出参取址、缺省 type/maxLen）。
    Test-EmitcShape "ws_emitc_shape" @("$Tests\ctrlwinsock\WsApp.vbp") @(
        '"VB6_WINSOCK", "",',
        '1140850688L, 0L,',
        'vb6_RegisterWinsockClass((void*)hInstance);',
        'vb6_Ws_Create((void*)vb6_hwnd_wsA);',
        'vb6_Ws_SetProtocol((void*)vb6_hwnd_wsA, 1);',
        'vb6_Ws_SetProtocol((void*)vb6_hwnd_wsC, 0);',
        'vb6_Ws_SetRemoteHost((void*)vb6_hwnd_wsA, L"");',
        'vb6_Ws_SetEventHandler((void*)vb6_hwnd_wsA, 2, (void*)vb6_wsA_DataArrival); }',
        'vb6_Ws_SetEventHandler((void*)vb6_hwnd_wsB, 6, (void*)vb6_wsB_StateChanged); }',
        'vb6_Ws_Bind((void*)vb6_hwnd_wsA, (int32_t)0, L"");',
        'vb6_Ws_SendData((void*)vb6_hwnd_wsA, vb6_BSTR_FromStr(L"hello-B"));',
        'vb6_Ws_GetData((void*)vb6_hwnd_wsB, &gGotB, 0, (-1));',
        'vb6_Ws_PeekData((void*)vb6_hwnd_wsB, &gPeek, 0, (-1));',
        'vb6_Ws_Close((void*)vb6_hwnd_wsA);',
        'vb6_Ws_Listen((void*)vb6_hwnd_wsS);',
        'vb6_Ws_Connect((void*)vb6_hwnd_wsT);',
        'vb6_Ws_Accept((void*)vb6_hwnd_wsS, (int32_t)gReq1);',
        'vb6_Ws_SetEventHandler((void*)vb6_hwnd_wsS, 3, (void*)vb6_wsS_ConnectionRequest); }',
        'vb6_Ws_GetState(vb6_hwnd_wsC',
        'vb6_Ws_GetLocalPort(vb6_hwnd_wsB',
        # Error 那一格七参数，形状本身就是一条针：ByRef 的两格（Description / CancelDisplay）
        # 必须是指针 —— 写成按值在 x64 上照样"读得像对的"，只有这条发码针 + x86 真跑拦得住。
        'static void vb6_wsD_Error(int16_t Number, BSTR* Description, int32_t Scode, BSTR Source, BSTR HelpFile, int32_t HelpContext, int16_t* CancelDisplay)',
        'vb6_Ws_SetEventHandler((void*)vb6_hwnd_wsD, 7, (void*)vb6_wsD_Error); }',
        # WS-d：发送侧两条事件的注册序号（4 = SendComplete、5 = SendProgress）
        'vb6_Ws_SetEventHandler((void*)vb6_hwnd_wsT, 4, (void*)vb6_wsT_SendComplete); }',
        'vb6_Ws_SetEventHandler((void*)vb6_hwnd_wsT, 5, (void*)vb6_wsT_SendProgress); }',
        'vb6_Ws_SetEventHandler((void*)vb6_hwnd_wsE, 3, (void*)vb6_wsE_ConnectionRequest); }',
        'vb6_Ws_GetData((void*)vb6_hwnd_wsB, &gBytes, (int32_t)8209, (-1))',
        'vb6_Ws_GetData((void*)vb6_hwnd_wsB, &gPart, (int32_t)8209, (int32_t)3)',
        'vb6_Ws_Accept((void*)vb6_hwnd_wsE, (int32_t)gReqEId2)',
        'vb6_Ws_Accept((void*)vb6_hwnd_wsE, (int32_t)gReqE3)',
        'vb6_Ws_Connect((void*)vb6_hwnd_wsT2)',
        'vb6_Ws_GetData((void*)vb6_hwnd_wsT2, &gGotG, 0, (-1))',
        'vb6_Ws_SetEventHandler((void*)vb6_hwnd_wsE, 1, (void*)vb6_wsE_Close); }'
    )
    # 反面：一条都不许落回"把 HWND 当 IDispatch 用"那条假路（本线踩过三次的那声不响），
    # LocalPort / LocalIP 也**不许有写口** —— 那两格在 VB6 就是运行期只读（端口归 Bind 管、
    # 地址归系统定），发一条"写得动但什么都不改"的 setter 比不发更难查（RT-a 的 ScrollBars 同口径）。
    Test-EmitcAbsent "ws_emitc_no_com_fallback" @("$Tests\ctrlwinsock\WsApp.vbp") @(
        'vb6_ComCall(vb6_hwnd_wsA, L"close"',
        'vb6_ComCall(vb6_hwnd_wsA, L"SendData"',
        'vb6_ComCall(vb6_hwnd_wsB, L"GetData"',
        'vb6_ComCall(vb6_hwnd_wsS, L"Listen"',
        'vb6_ComCall(vb6_hwnd_wsT, L"Connect"',
        'vb6_ComCall(vb6_hwnd_wsS, L"Accept"',
        'vb6_ComGetObjectProp(vb6_hwnd_wsB, L"LocalPort")',
        'vb6_Ws_SetLocalPort',
        'vb6_Ws_SetLocalIP',
        'vb6_Ws_TraceCmd',
        'vb6_ComCall(vb6_hwnd_wsD, L"Bind"'
    )
    $vbpSw.Stop()
    Write-Host "  (vbp/gui tests took $([Math]::Round($vbpSw.Elapsed.TotalSeconds))s)"
# 分片时把"本片跑了几个/让给别人几个"打出来: 四个 shard 的 ran+skipped 之和必须等于不分片时的
# TOTAL。哪一片的数对不上, 一眼能看出来 —— 分片漏跑是静默的, 没有这行就只能靠猜。
if ($VbpShardTotal -gt 1) {
    Write-Host "  (vbp shard ${VbpShard}/${VbpShardTotal}: ran $script:VbpCaseNo, skipped $script:VbpSkipped)" -ForegroundColor Cyan
}
    Write-Host ""
}

# === 文本对照: 内置正则引擎（C30-10） vs 真组件 / Python re ===
# 不把「能编」当「跑了」: 这两条是真的把两侧都跑起来再逐行 diff。
#   退出码契约（由测试脚本自己给）: 0=PASS, 2=SKIP（本机缺 cscript 的 VBScript 引擎/缺 python）, 其它=FAIL。
#   SKIP 会进汇总行的 skip 计数，不算 PASS —— 但也不为此把判据降成「只编不跑」。
function Test-TextCompare {
    param([string]$Name, [string]$ScriptFile, [string]$SubDir = "regexp_native")
    $script:total++
    Write-Host -NoNewline ("  [TEXT] {0} ... " -f $Name)
    $psExe = "powershell"
    $ps7 = Get-Command pwsh -ErrorAction SilentlyContinue
    if ($ps7) { $psExe = $ps7.Source }
    $out = & $psExe -NoProfile -ExecutionPolicy Bypass -File (Join-Path (Join-Path $Tests $SubDir) $ScriptFile) -C3 $C3 2>&1
    $code = $LASTEXITCODE
    $line = @($out | ForEach-Object { $_.ToString() } | Where-Object { $_ -match '^(PASS|FAIL|SKIP) ' } | Select-Object -First 1)
    if ($code -eq 0) {
        $script:pass++
        Write-Host ("PASS  " + $line) -ForegroundColor Green
    } elseif ($code -eq 2) {
        $script:skip++
        Write-Host (("SKIP  " + $line)) -ForegroundColor Yellow
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        $out | Select-Object -Last 14 | ForEach-Object { Write-Host ("    " + $_) }
    }
}

if ($Category -in @("all", "compile")) {
    # --- 静态对表: DI 桩 census (只许增, 不许静默减) ---
    # 见 scripts/check_di_stubs.ps1 头注释: 重生成 di 桩是按"跑它那次会话的引用面"发桩的,
    # 换个工程会话重跑就会**静默丢掉**上次的桩 (本批实测丢 9 个 + winspool.lib), 而只有
    # 某个工程恰好 Declare 到它时才在链接期以 LNK2019 暴露 —— 那是门里"看运气"才发现的红。
    # 这里改成每次 compile 段都静态对一遍基线 (不编译、不跑程序)。
    Write-Host "--- Static Checks ---" -ForegroundColor Yellow
    if (Enter-StaticShard) { Test-DiStubCensus }
    if (Enter-StaticShard) { Test-DiStubBooleanMap }
    if (Enter-StaticShard) { Test-BuiltinComSigs }
    if (Enter-StaticShard) { Test-ByValStrCopy }
    if (Enter-StaticShard) { Test-MouseEnterIndex }
    if (Enter-StaticShard) { Test-VarArrInbound }
    if (Enter-StaticShard) { Test-VbpFixtureCensus }
    if (Enter-StaticShard) { Test-UcScaleUnitsCensus }
    if (Enter-StaticShard) { Test-FormIconCensus }
    if (Enter-StaticShard) { Test-HostPseudoTableCensus }
    if (Enter-StaticShard) { Test-FileOutBstrGateCensus }
    if (Enter-StaticShard) { Test-AddressOfThunkSites }
    if (Enter-StaticShard) { Test-FloatLiteralShape }
    if (Enter-StaticShard) { Test-IntLiteralShape }
    if (Enter-StaticShard) { Test-IntSuffixSites }
    if (Enter-StaticShard) { Test-RadixTierSites }
    if (Enter-StaticShard) { Test-AppTitleAuthority }
    if (Enter-StaticShard) { Test-SelectLabelOwner }
    if (Enter-StaticShard) { Test-ScaleModeWriters }
    if (Enter-StaticShard) { Test-TypelibPayloadWriters }
    if (Enter-StaticShard) { Test-TypelibScaleSentinel }
    if (Enter-StaticShard) { Test-VbpSourceExt }
    if (Enter-StaticShard) { Test-ExtenderEmitChannel }
    if (Enter-StaticShard) { Test-ExtenderPushPop }
    if (Enter-StaticShard) { Test-ExtenderGlobalCensus }
    if (Enter-StaticShard) { Test-FormatDateArgArm }
    if (Enter-StaticShard) { Test-B433DateFormalAuthority }
    if (Enter-StaticShard) { Test-B440SerialSplitAuthority }
    if (Enter-StaticShard) { Test-B423IntervalPerBuiltin }
    if (Enter-StaticShard) { Test-B436FdtBounds }
    if (Enter-StaticShard) { Test-NoLocaleNeedles }
    if (Enter-StaticShard) { Test-B438VoidParamCensus }
    if (Enter-StaticShard) { Test-B437FormatLeadingGroup }
    if (Enter-StaticShard) { Test-B439FormatUseParens }
    if (Enter-StaticShard) { Test-B442DateaddInterval }
    if (Enter-StaticShard) { Test-B425DateserialDomain }
    if (Enter-StaticShard) { Test-B424DatedPartParams }
    if (Enter-StaticShard) { Test-ControlDC }
    if (Enter-StaticShard) { Test-ColorRefAuthority }
    if (Enter-StaticShard) { Test-ToolTipAuthority }
    if (Enter-StaticShard) { Test-UcTreeViewAuthority }
    if (Enter-StaticShard) { Test-SaAccess }
    if (Enter-StaticShard) { Test-BitwiseAuthority }
    if (Enter-StaticShard) { Test-BodyDeclShape }
    if (Enter-StaticShard) { Test-CaseIsShape }
    if (Enter-StaticShard) { Test-DocHostAuthority }
    if (Enter-StaticShard) { Test-RtlNakedNames }
    if (Enter-StaticShard) { Test-RtlResourceIds }
    if (Enter-StaticShard) { Test-BuiltinSlotReturns }
    if (Enter-StaticShard) { Test-BuiltinOptDefaults }
    if (Enter-StaticShard) { Test-RtlProtoArity }
    if (Enter-StaticShard) { Test-RsRecordsetShape }
    if (Enter-StaticShard) { Test-SbPanelHm }
    if (Enter-StaticShard) { Test-Ps51JoinPath }
    if (Enter-StaticShard) { Test-NoRawTab }
    if (Enter-StaticShard) { Test-UcArrayEventSites }
    if (Enter-StaticShard) { Test-SubclassSlotSites }
    if (Enter-StaticShard) { Test-CtrlArrayMemberSites }
    if (Enter-StaticShard) { Test-G4ReceiverClassGate }
    if (Enter-StaticShard) { Test-G4EventIndexForward }
    if (Enter-StaticShard) { Test-G4UdtMemberNd }
    if (Enter-StaticShard) { Test-G4NegFirstArg }
    if (Enter-StaticShard) { Test-G4ValueMemberParen }
    if (Enter-StaticShard) { Test-M3BuiltinOptDefaults }
    if (Enter-StaticShard) { Test-NpCallFirstArgBinop }
    if (Enter-StaticShard) { Test-UcDefaultMember }
    if (Enter-StaticShard) { Test-OnErrorGotoZero }
    if (Enter-StaticShard) { Test-CreatedObjectTypeName }
    if (Enter-StaticShard) { Test-ByRefVariantElemArg }
    if (Enter-StaticShard) { Test-UdtCallretNoparens }
    if (Enter-StaticShard) { Test-VariantUnbox }
    if (Enter-StaticShard) { Test-CtrlPropTypeAuthority }
    if (Enter-StaticShard) { Test-FormDrawState }
    if (Enter-StaticShard) { Test-ComPropTypeAuthority }
    if (Enter-StaticShard) { Test-ComSigCollisionPolicy }
    # --- 文本对照 (C30-10): 真跑两侧再 diff，不是静态查表 ---
    if (Enter-StaticShard) { Test-TextCompare "regexp_native" "run_compare.ps1" }
    if (Enter-StaticShard) { Test-TextCompare "regexp_ext" "run_ext_compare.ps1" }
    # 夹具登记（census 要 run_tests.ps1 里出现字面路径）：tests\dict_native\DictApp.vbp
    # 同上（C30-10 第三十刀）：tests\dict_native\NewBind.vbp
    if (Enter-StaticShard) { Test-TextCompare "dict_native" "run_compare.ps1" "dict_native" }
    if (Enter-StaticShard) { Test-TextCompare "newbinding" "run_newbinding.ps1" "dict_native" }
    if (Enter-StaticShard) { Test-BuiltinConstAuthority }
    if (Enter-StaticShard) { Test-TestHelperIntegrity }
    if (Enter-StaticShard) { Test-ModuleOrderAuthority }
    if (Enter-StaticShard) { Test-ManifestCoverage }
    if (Enter-StaticShard) { Test-RtlEmbedded }
    if (Enter-StaticShard) { Test-ComSigFieldDefaults }
    if (Enter-StaticShard) { Test-DiagIdExclusivity }
    if (Enter-StaticShard) { Test-ProjectConstVisibility }
    if (Enter-StaticShard) { Test-BuiltinGlobalObjects }
    if (Enter-StaticShard) { Test-FormPseudoTable }
    if (Enter-StaticShard) { Test-ProjectFormNames }
    if (Enter-StaticShard) { Test-ComLatebindGuard }

    if (Enter-StaticShard) { Test-EmitcArtifactCaliber }
    if (Enter-StaticShard) { Test-CtrlGeomCache }
    if (Enter-StaticShard) { Test-FloatToIntRound }
    if (Enter-StaticShard) { Test-FixtureTimerClose }
    if (Enter-StaticShard) { Test-VariantCmpBoxing }
    if (Enter-StaticShard) { Test-RunBudget }
    if (Enter-StaticShard) { Test-VariantI8Coverage }
    if (Enter-StaticShard) { Test-VariantSlotStore }
    if (Enter-StaticShard) { Test-ImplicitCstrStation }
    if (Enter-StaticShard) { Test-ParamArrayReclaim }
    if (Enter-StaticShard) { Test-BstrBorrowSlot }
    if (Enter-StaticShard) { Test-EventHandlerNames }
    if (Enter-StaticShard) { Test-DiagMessageText }
    if (Enter-StaticShard) { Test-ComVariantOutRef }
    if (Enter-StaticShard) { Test-UcInstanceExit }
    if (Enter-StaticShard) { Test-StaticSentinelRegistration }
    if (Enter-StaticShard) { Test-QuitPumpInvariant }
    if (Enter-StaticShard) { Test-ComMarkerWriteSites }
    if (Enter-StaticShard) { Test-SetRhsObjectContext }
    if (Enter-StaticShard) { Test-UdtMemberDims }
    if (Enter-StaticShard) { Test-ComServerErrorFrame }
    if (Enter-StaticShard) { Test-ProjClassScanBound }
    if (Enter-StaticShard) { Test-ObjectSlotBoxing }
    if (Enter-StaticShard) { Test-PropWriteValueSlot }
    if (Enter-StaticShard) { Test-DeclAliasGuard }
    if (Enter-StaticShard) { Test-CrossmodUdtMembers }
    if (Enter-StaticShard) { Test-LegacyViewArgOwners }
    if (Enter-StaticShard) { Test-LegacySlotKeyOwners }
    if (Enter-StaticShard) { Test-BoxTempReclaim }
    if (Enter-StaticShard) { Test-IfaceViewAuthority }
    if (Enter-StaticShard) { Test-DispInboundArgvtAuthority }
    if (Enter-StaticShard) { Test-ClassFieldReleaseOrder }
    if (Enter-StaticShard) { Test-SaDestroyRankAware }
    if (Enter-StaticShard) { Test-ArraySlotWriteBack }
    if (Enter-StaticShard) { Test-ByRefScalarWriteBack }
    if (Enter-StaticShard) { Test-VariantToStringAuthority }
    if (Enter-StaticShard) { Test-ByRefArgPackAuthority }
    if (Enter-StaticShard) { Test-CurrencyRoundStation }
    if (Enter-StaticShard) { Test-ConditionTruthAuthority }
    if (Enter-StaticShard) { Test-SelectCarrierAuthority }
    if (Enter-StaticShard) { Test-EventParamAbiAuthority }
    if (Enter-StaticShard) { Test-ComValueTwinAuthority }
    if (Enter-StaticShard) { Test-ByRefElementAddressAuthority }
    if (Enter-StaticShard) { Test-ArrayLiteralVariants }
    if (Enter-StaticShard) { Test-NDVariantComRoundTrip }
    if (Enter-StaticShard) { Test-ClsidSyncAllCopies }
    if (Enter-StaticShard) { Test-OwnedTempKeeps }
    if (Enter-StaticShard) { Test-OwnedTempSemantics }
    if (Enter-StaticShard) { Test-OwnedTempReclaim }
    if (Enter-StaticShard) { Test-ClassRefcountAuthority }
    if (Enter-StaticShard) { Test-ConvStrictParse }
    if (Enter-StaticShard) { Test-DateConv }
    if (Enter-StaticShard) { Test-IsPredText }
    if (Enter-StaticShard) { Test-TimeSplit }
    if (Enter-StaticShard) { Test-DatePartArms }
    Test-FormatAmPm
    if (Enter-StaticShard) { Test-EmittedDeclared }
    # 这 4 条**不包**入 Enter-StaticShard: 它们各自的检查脚本里有一条「本哨兵在 runner 里是
    # 独占一行的裸调用」的规则(R5/R7 sentinel called, 其中两条还把行尾钉成空白类) —— 包进
    # if 之后行首就不是裸调用了, 判据当场红。代价是这 4 条每片都跑一次(双跑, 各约 2s)。
    # (注释里刻意不写脚本名: 那些脚本另有一条「自己必须在本文件被登记恰一次」的规则。)
    Test-FormatDateTokens
    Test-GeneralDateOutlets
    Test-DateSerialTag
    Test-FormatDateTimeArgs

    Write-Host ""

    # --- 综合测试与 P7 窗体夹具: **真构建**（cl + link 出 exe, 不跑）---
    # 账 #78: 这两趟以前被同名助手遮成了只发码（见 Test-CodegenOk 上面那段）。本轮把它们接回
    # 构建那枚，并实测这 10 份夹具在今天的编译器上 10/10 都真出 exe（rc=0、零条 error C，
    # 见 ai/C3_FIX_HANDOFF.md §B98）⇒ 恢复构建不会带进假红。
    # 分片时只有首片做这 10 例真编：objcache 的键含 job 名，第二片拿不到第一片编出来的 obj，
    # 会从零重编那 65 个 RTL .c（~2.3 min），比省下的 17s 还多。理由见 param 里 $SkipRealCompile。
    if (-not $SkipRealCompile) {
        Write-Host "--- Compile Tests ---" -ForegroundColor Yellow
    
        Test-Compile "test_comprehensive" "$Tests\test_comprehensive.bas"
        Test-Compile "test_comprehensive2" "$Tests\test_comprehensive2.bas"
        Write-Host ""
    
        # --- P7 窗体测试 (GUI 验证: 窗体正常加载即可) ---
        Write-Host "--- Form Compile Tests (P7) ---" -ForegroundColor Yellow
    
        $formTests = @(
            "test_form\empty_form.frm",
            "test_form\form_test_p74.frm",
            "form_test_p75.frm",
            "form_test_p76.frm",
            "form_test_p78.frm",
            "form_test_p79.frm",
            "form_test_m8.frm",
            "form_mdi_parent.frm"
        )
    
        foreach ($t in $formTests) {
            $path = Join-Path $Tests $t
            if (Test-Path $path) {
                $name = [System.IO.Path]::GetFileNameWithoutExtension($t)
                Test-Compile $name $path
            }
        }
        Write-Host ""
    } else {
        Write-Host "--- Compile Tests --- (skipped: this shard does not own the real builds)" -ForegroundColor DarkGray
    }
}

if ($Category -in @("all", "syntax")) {
    # --- 生成物 / 输出目录说明 ---
    Write-Host "--- Syntax/Semantic Tests ---" -ForegroundColor Yellow
    
    # T0 拆分: 11 个用例移入 tests_github\t0_cases\; test_onerror 留 tests\ (run 类双登记, 不可挪)
    # test_goto / test_gosub 已升级为「编译+运行+输出比对」用例, 移入 bas 队列
    $syntaxTests = @(
        "$GHTests\test_basic.bas",
        "$GHTests\test_for.bas", "$GHTests\test_for2.bas",
        "$GHTests\test_select.bas",
        "$Tests\test_onerror.bas",
        "$GHTests\test_redim.bas",
        "$GHTests\test_setlet.bas", "$GHTests\test_setonly.bas",
        "$GHTests\test_assign.bas",
        "$GHTests\test_sem_minimal.bas", "$GHTests\test_sem_proc.bas", "$GHTests\test_semantic.bas"
    )

    foreach ($t in $syntaxTests) {
        $path = $t
        if (Test-Path $path) {
            $name = [System.IO.Path]::GetFileNameWithoutExtension($t)
            Test-Syntax $name $path
        }
    }
    # tB extension (ai/022 B01): Interface contract-block diagnostics must fire.
    $itfNeg = @(
        @("itf_n01_member_body", "$Tests\itf_neg\n01_member_body.bas", "must not contain an implementation body"),
        @("itf_n02_visibility", "$Tests\itf_neg\n02_visibility.bas", "must not carry an access modifier"),
        @("itf_n03_field", "$Tests\itf_neg\n03_field.bas", "accepts only Sub/Function/Property signatures"),
        @("itf_n04_missing_end", "$Tests\itf_neg\n04_missing_end.bas", "expected 'End Interface'"),
        @("itf_n05_unknown_attr", "$Tests\itf_neg\n05_unknown_attr.bas", "Unrecognized attribute line [NotAnAttr]"),
        @("itf_n06_attr_no_target", "$Tests\itf_neg\n06_attr_no_target.bas", "Attribute line must precede an Interface or CoClass declaration"),
        @("itf_n07_generic", "$Tests\itf_neg\n07_generic.bas", "does not support generic type parameters"),
        # ai/022 B02 (semantic layer): stage 2.7 contract registry + Implements checks
        @("itf_n08_missing_slot", "$Tests\itf_neg\n08_missing_slot.cls", "is not implemented by class"),
        @("itf_n09_sig_mismatch", "$Tests\itf_neg\n09_sig_mismatch.cls", "signature mismatch"),
        @("itf_n10_unknown_parent", "$Tests\itf_neg\n10_unknown_parent.bas", "extends unknown interface"),
        @("itf_n11_extends_cycle", "$Tests\itf_neg\n11_extends_cycle.bas", "Circular Extends chain"),
        @("itf_n12_dup_member", "$Tests\itf_neg\n12_dup_member.bas", "cannot be overloaded"),
        @("itf_n13_module_collision", "$Tests\itf_neg\n13_module_collision.bas", "collides with a module of the same name"),
        # ai/022 B02b: member-level Implements I.M[, I.N] trailing clause
        @("itf_n14_clause_no_member", "$Tests\itf_neg\n14_clause_no_member.cls", "has no member"),
        @("itf_n15_clause_not_implemented", "$Tests\itf_neg\n15_clause_not_implemented.cls", "does not implement interface"),
        @("itf_n16_clause_in_bas", "$Tests\itf_neg\n16_clause_in_bas.bas", "only valid in a class module"),
        @("itf_n17_clause_unqualified", "$Tests\itf_neg\n17_clause_unqualified.bas", "needs a qualified name"),
        @("itf_n18_clause_sig_mismatch", "$Tests\itf_neg\n18_clause_sig_mismatch.cls", "signature mismatch"),
        @("itf_n19_iface_in_generic", "$Tests\itf_neg\n19_iface_in_generic.cls", "not allowed inside a generic class template"),
        # ai/022 B03: Interface head-line host form (.cls named after its single block)
        @("itf_n20_host_extra_decl", "$Tests\itf_neg\n20_host_extra_decl.cls", "may contain only the Interface block"),
        # ai/022 B10 (Implements .. Via): the delegate clause is resolved in stage 2.7
        # Pass D, and both rejection reasons are error-level.
        @("itf_n21_via_no_field", "$Tests\itf_neg\n21_via_no_field.cls", "is not a module-level field"),
        @("itf_n23_via_not_iface", "$Tests\itf_neg\n23_via_not_iface.cls", "not an Interface block"),
        @("itf_n24_via_in_bas", "$Tests\itf_neg\n24_via_in_bas.bas", "only allowed in a class module"),
        # ai/022 B11/C01 (CoClass block, syntax layer): malformed clauses must be refused
        # at the parser -- C01 does no validation beyond block structure.
        @("itf_n25_coclass_no_name", "$Tests\itf_neg\n25_coclass_no_name.bas", "expected CoClass name"),
        @("itf_n26_coclass_missing_end", "$Tests\itf_neg\n26_coclass_missing_end.bas", "expected 'End CoClass'"),
        @("itf_n27_coclass_bad_member", "$Tests\itf_neg\n27_coclass_bad_member.bas", "CoClass block accepts only attribute lines"),
        @("itf_n28_coclass_ref_no_name", "$Tests\itf_neg\n28_coclass_ref_no_name.bas", "expected interface name after 'Interface' in CoClass block"),
        # ai/022 B11/C03a (CoClass shape + name validation, stage 2.7 Pass F): every refused
        # shape must report its own reason, and none of them may be silent any more.
        @("itf_n29_coclass_dup_name", "$Tests\itf_neg\n29_coclass_dup_name.bas", "is declared twice"),
        @("itf_n30_coclass_unknown_iface", "$Tests\itf_neg\n30_coclass_unknown_iface.bas", "is not an Interface block in this project"),
        @("itf_n31_coclass_two_defaults", "$Tests\itf_neg\n31_coclass_two_defaults.bas", "marks 2 interfaces [Default]"),
        @("itf_n32_coclass_dup_entry", "$Tests\itf_neg\n32_coclass_dup_entry.bas", "more than once (the contract set is a set)"),
        @("itf_n33_coclass_impl_missing", "$Tests\itf_neg\n33_coclass_impl_missing.bas", "is not a class module of this project"),
        @("itf_n34_coclass_exe_creatable", "$Tests\itf_neg\n34_coclass_exe_creatable.bas", "marks [ComCreatable(True)] in an EXE project"),
        # ai/022 B11/C03b (CoClass contract aggregation, stage 3.4c): the block binds a
        # class, and every slot of every listed interface must be met by that class or an
        # ancestor -- same VB3012/VB3017 family the Implements checker uses.
        @("itf_n37_coclass_missing_slot", "$Tests\itf_neg\n37_coclass_missing_slot.cls", "is not implemented by class"),
        @("itf_n38_coclass_sig_mismatch", "$Tests\itf_neg\n38_coclass_sig_mismatch.cls", "signature mismatch (interface:")
    )
    foreach ($c in $itfNeg) {
        if (Test-Path $c[1]) { Test-SyntaxFail $c[0] $c[1] $c[2] }
        else { Write-Host "  [SYNTAX-FAIL] $($c[0]) ... SKIP (missing case file)" -ForegroundColor DarkGray }
    }
    # ai/022 B10: the Via holder field must name a class that implements the interface
    # itself -- a same-named member is not enough (there is no slot field to delegate to).
    Test-SyntaxFailMulti "itf_n22_via_holder_not_impl" @("$Tests\itf_neg\n22_via_base.cls", "$Tests\itf_neg\n22_via_deleg.cls") "does not implement interface"
    # ai/022 B11/C03a: two more refusals only exist once a second module is in scope --
    # a class used as an interface (VB6 habit), and a block name shadowing another module.
    Test-SyntaxFailMulti "itf_n35_coclass_legacy_cls" @("$Tests\itf_neg\n35_legacy_cls_iface.bas", "$Tests\itf_neg\n35_cls.cls") "but that is a class module"
    Test-SyntaxFailMulti "itf_n36_coclass_vs_module" @("$Tests\itf_neg\n36_coclass_vs_module.bas", "$Tests\itf_neg\n36_other.bas") "collides with a module of the same name"
    # ai/022 B11/C03b: inheriting a CoClass block name was already refused, but the sentence
    # blamed a name that does exist in the project; the new wording names the real mistake.
    Test-SyntaxFailMulti "itf_n39_inherits_coclass" @("$Tests\itf_neg\n39_coclass_as_base.bas", "$Tests\itf_neg\n39_coclass_as_base_der.cls") "which is a CoClass block"
    # <vbeclipse>: `UBound(vbNull)` 首参是 VarType 常量 —— 真 VB6 编译期就拒 (提示缺少数组)。
    if (Test-Path "$Tests\arr_neg\n01_ubound_vbnull.bas") { Test-SyntaxFail "arr_n01_ubound_vbnull" "$Tests\arr_neg\n01_ubound_vbnull.bas" "VB3043" }
    # 第二百六十四刀 §11.246 反向订正: `Join(vbNull, ",")` 真 VB6 编得过（运行期 13）。旧口径把它当
    # VB3043 编译期拒 —— 那是拿 UBound 的规矩套 Join。负例只剩 UBound 那一枚, Join 换成编译正例。
    if (Test-Path "$Tests\arr_pos\p01_join_vbnull.bas") { Test-Syntax "arr_p01_join_vbnull" "$Tests\arr_pos\p01_join_vbnull.bas" }
    # Positive guard (ai/022 B02): a class satisfying a new-style contract (
    # Extends-inherited slot + property tri-slot keys) must stay silent.
    if (Test-Path "$Tests\itf_pos\p01_contract_ok.cls") { Test-Syntax "itf_p01_contract_ok" "$Tests\itf_pos\p01_contract_ok.cls" }
    # ai/022 B02b positive guard: explicit clause binding (cross-interface slot, inherited
    # slot named via child interface, property tri-slot keys, arbitrary member names).
    if (Test-Path "$Tests\itf_pos\p02_clause_binding.cls") { Test-Syntax "itf_p02_clause_binding" "$Tests\itf_pos\p02_clause_binding.cls" }
    # ai/022 B03 positive guard: a host module name is no longer a name collision.
    if (Test-Path "$Tests\itf_pos\p03_headline_host.cls") { Test-Syntax "itf_p03_headline_host" "$Tests\itf_pos\p03_headline_host.cls" }
    # ai/022 B10 positive guard: Via is registered as a SOFT keyword, so an existing
    # program that uses Via as a variable name still parses.
    if (Test-Path "$Tests\itf_pos\p04_via_soft_ident.bas") { Test-Syntax "itf_p04_via_soft_ident" "$Tests\itf_pos\p04_via_soft_ident.bas" }
    # ai/022 B11/C01 positive guards: the CoClass block form parses end to end, and CoClass
    # stays usable as an ordinary identifier (soft keyword registration).
    if (Test-Path "$Tests\itf_pos\p05_coclass_block.bas") { Test-Syntax "itf_p05_coclass_block" "$Tests\itf_pos\p05_coclass_block.bas" }
    if (Test-Path "$Tests\itf_pos\p06_coclass_soft_ident.bas") { Test-Syntax "itf_p06_coclass_soft_ident" "$Tests\itf_pos\p06_coclass_soft_ident.bas" }
    if (Test-Path "$Tests\itf_pos\p07_coclass_cls_host.cls") { Test-Syntax "itf_p07_coclass_cls_host" "$Tests\itf_pos\p07_coclass_cls_host.cls" }
    # ai/022 B11/C03b positive guards: the contract may be met by an ancestor that merely
    # declares the members (p08), or delegated whole to a holder object (p09, B10 x B11).
    if (Test-Path "$Tests\itf_pos\p08_coclass_base.cls") {
        Test-SyntaxMulti "itf_p08_coclass_via_ancestor" @("$Tests\itf_pos\p08_coclass_ancestor_contract.cls", "$Tests\itf_pos\p08_coclass_base.cls", "$Tests\itf_pos\p08_coclass_der.cls")
    }
    if (Test-Path "$Tests\itf_pos\p09_coclass_holder.cls") {
        Test-SyntaxMulti "itf_p09_coclass_via_delegated" @("$Tests\itf_pos\p09_coclass_holder.cls", "$Tests\itf_pos\p09_coclass_impl.cls")
    }
    # ai/022 B11/C04 (026 section 6, D52): a VB6 class module that never says "CoClass".
    # Its header attribute lines fold into one CoClass record, solved by the SAME Pass E, and
    # the fold must stay read-only: VB_Creatable=True in an EXE project is the corpus' normal
    # shape (134 of 143 lines) and must NOT inherit C03a's VB3033; a folded name used as an
    # Inherits base must NOT get the "that is a CoClass block" wording (D52-3). C05 adds the
    # third file: the folded name used as a TYPE must still mean the class, so it must also
    # produce no activation line (D54-3).
    if (Test-Path "$Tests\itf_pos\p10_coclass_fold_base.cls") {
        Test-SyntaxNote "itf_p10_coclass_fold" @("$Tests\itf_pos\p10_coclass_fold_base.cls", "$Tests\itf_pos\p10_coclass_fold_der.cls", "$Tests\itf_pos\p10_coclass_fold_use.bas") @(
            "C3: CoClass 'FoldBase' identity: CLSID={96466C30-E240-55A4-9434-24F1C884C2AB} (minted) IID=- (missing) ProgID=VB6EXE.FoldBase (minted) impl='FoldBase' comCreatable=True folded-from-legacy: VB_Creatable=True VB_Exposed=False VB_PredeclaredId=False VB_GlobalNameSpace=False",
            "C3: CoClass 'FoldDer' identity:") @("VB_VarHelpID", "VB_Description", "is a CoClass block", "VB3033", "activated in-project")
    }
    # Both shapes in one module: the hand-written block wins, so the record carries no fold
    # tag and [ComCreatable(False)] -- not VB_Creatable=True -- is what reaches the identity.
    if (Test-Path "$Tests\itf_pos\p11_coclass_block_wins.cls") {
        Test-SyntaxNote "itf_p11_coclass_block_wins" @("$Tests\itf_pos\p11_coclass_block_wins.cls") @(
            "C3: class 'FoldWins' has both a CoClass block and 4 legacy header attribute line(s): the block wins, the attributes are not folded",
            "CoClass 'FoldWins' identity: CLSID={EA2B2FD6-E5C6-5192-D0C9-A13BC6FC7859} (minted) IID=- (missing) ProgID=VB6EXE.FoldWins (minted) impl='' comCreatable=False") @("folded-from-legacy")
    }
    # ai/022 B11/C05 (ai/026 section 5, items 3-5): the observable face of in-project
    # activation is one information line per block that is ACTUALLY USED as a type -- and no
    # line at all for a block nobody binds to (cc_id declares three and uses none, see the
    # byte guard). Asserting the line rather than the exit code, because the stage succeeds.
    Test-SyntaxNote "cc_act_group_names" @("$Tests\cc_act\Act.vbp") @(
        "CoClass 'Circle' activated in-project: type name -> class 'ShapeAct'",
        "CoClass 'Ring' activated in-project: type name -> class 'RingAct'",
        "ProgID=ActApp.Circle") @("declares no [Implementation]", "VB3039")
    # A block without [Implementation] stays legal, but binding a variable to it has no
    # answer -- the use site is where the refusal lands (D54-2: today that shape is a silent
    # late-bound call on a null pointer, which is worse than an error).
    Test-SyntaxFail "itf_n40_coclass_type_no_impl" "$Tests\itf_neg\n40_coclass_type_no_impl.bas" "declares no [Implementation] class"
    # ai/022 B11/C02: the three identity tiers, asserted against expected GUIDs computed by an
    # independent FNV-1a re-implementation of the seed strings "coc:<proj>.<coclass>" and
    # "itf:<proj>.<iface>" (both lowered) -- NOT scraped from this compiler's own output, or the
    # test could only ever re-state the implementation (ai/022 D46).
    $ccShapes = "$Tests\cc_id\Id.vbp"
    $ccOther = "$Tests\cc_id\Id2.vbp"
    Test-IdentityNote "cc_id_explicit_tier" $ccShapes @(
        "CoClass 'CCCircle' identity: CLSID={11111111-1111-1111-1111-111111111111} (explicit) IID={22222222-3333-4444-5555-666666666666} (explicit) ProgID=Shapes.Circle (explicit) impl='CircleImpl' comCreatable=False",
        "CoClass 'CCVbp' identity: CLSID={33333333-4444-5555-6666-777777777777} (vbp) IID={62D63A9A-7316-DAB9-B2D1-5DDFB57EDB17} (minted) ProgID=ShapesApp.CCVbp (minted) impl='VbpImpl' comCreatable=False",
        "CoClass 'CCMint' identity: CLSID={A5B36375-4E3A-D5F9-D2A2-1912F3EDC498} (minted) IID={62D63A9A-7316-DAB9-B2D1-5DDFB57EDB17} (minted) ProgID=ShapesApp.CCMint (minted) impl='' comCreatable=False")
    # Same sources, only the vbp Name= differs: the minted tier moves while the explicit line
    # stays character-identical to the case above -- that split IS the reproducibility claim.
    Test-IdentityNote "cc_id_project_name_scope" $ccOther @(
        "CoClass 'CCCircle' identity: CLSID={11111111-1111-1111-1111-111111111111} (explicit)",
        "CoClass 'CCVbp' identity: CLSID={33333333-4444-5555-6666-777777777777} (vbp) IID={28519764-65C8-D639-C831-604BAD706603} (minted) ProgID=OtherApp.CCVbp (minted) impl='VbpImpl' comCreatable=False",
        "CoClass 'CCMint' identity: CLSID={CE88DE91-E77D-563D-D74F-5CA0DF3902D2} (minted) IID={28519764-65C8-D639-C831-604BAD706603} (minted) ProgID=OtherApp.CCMint (minted)")
    Test-IdentityStable "cc_id_repeatable" $ccShapes
    # 账 §B97: 模块级 init 的**调用序**以前是哈希桶的函数 —— 同一份 .vbp 换一台编译器就换一种
    # 序（HEAD 交 IdMain,VbpImpl,CircleImpl,IdIfaces,IdBlocks）。现在名单由 driver 按 modules_ 的
    # 下标序交出（那是 runParse 末尾「类模块前移」之后的序，理由见 driver_frontend.cpp:327-339；
    # 要点是**确定**，不是照抄 .vbp 的字面行序），发码只照它逐行发。判据把五行当**一枚 needle**：
    # 行与行之间的顺序本身就是读数（Test-EmitcShape 故意不折叠空白）。
    Test-EmitcShape "ccid_emitc_init_order" $ccShapes @(
        ((@("    vb6_mod_IdMain_init();",
             "    vb6_mod_CircleImpl_init();",
             "    vb6_mod_VbpImpl_init();",
             "    vb6_mod_IdIfaces_init();",
             "    vb6_mod_IdBlocks_init();") -join "`r`n")))
    # ai/022 B11/C04: a class that writes NO block but is listed in the .vbp the VB6 way
    # (Class=Name; file.cls; {CLSID}). Folding has to hand that entry to the same resolver,
    # so the vbp tier lights up for legacy projects too -- the proof that there is still only
    # one identity channel (D47) rather than a legacy side door.
    Test-IdentityNote "cc_id_fold_vbp_tier" "$Tests\cc_id\IdFold.vbp" @(
        "CoClass 'FoldVbp' identity: CLSID={77777777-8888-9999-AAAABBBBBBBBBBBB} (vbp) IID=- (missing) ProgID=FoldApp.FoldVbp (minted) impl='FoldVbp' comCreatable=True folded-from-legacy: VB_Creatable=True VB_Exposed=False VB_PredeclaredId=False VB_GlobalNameSpace=False")
    Test-IdentityStable "cc_id_fold_repeatable" "$Tests\cc_id\IdFold.vbp"
    # ai/022 B13d: 规范 IUnknown —— 薄指针的 QI 认 IID_IUnknown 时必须回“本类实现序里第一个
    # 接口”的薄指针（两处 QI 回同一个值），不再是各自的 self。XWriter 的 CWriter 同时实现
    # IWriter + ILog = 最小可用形状；真跑那一半由 itf_xmod_writer（QI1..QI4）钉住兄弟/本接口分支没坏。
    Test-CanonicalIUnknownShape "itf_canonical_iunknown" @("$Tests\itf_xmod\XWriter.vbp") "void* canon = &me->__iv_IWriter;" 2
    # ai/022 B07a (class Inherits, P3): chain diagnostics must fire. Single-file cases ride
    # the existing Test-SyntaxFail path; the two-module cases need Test-SyntaxFailMulti.
    $clsInhNeg = @(
        @("ci_n01_unknown_base", "$Tests\cls_neg\ci_n01_unknown_base.cls", "inherits unknown base class"),
        @("ci_n02_not_class", "$Tests\cls_neg\ci_n02_not_class.bas", "only allowed in a class module"),
        @("ci_n03_duplicate_clause", "$Tests\cls_neg\ci_n03_duplicate_clause.cls", "more than one Inherits clause"),
        @("ci_n04_self_cycle", "$Tests\cls_neg\ci_n04_self_cycle.cls", "Circular Inherits chain"),
        @("ci_n05_generic_template", "$Tests\cls_neg\ci_n05_generic_template.cls", "not allowed inside a generic class template"),
        @("ci_n11_protected_in_interface", "$Tests\cls_neg\ci_n11_protected_in_interface.bas", "must not carry an access modifier")
    )
    foreach ($c in $clsInhNeg) {
        if (Test-Path $c[1]) { Test-SyntaxFail $c[0] $c[1] $c[2] }
        else { Write-Host "  [SYNTAX-FAIL] $($c[0]) ... SKIP (missing case file)" -ForegroundColor DarkGray }
    }
    if (Test-Path "$Tests\cls_neg\ci_n06_pair_a.cls") {
        Test-SyntaxFailMulti "ci_n06_pair_cycle" @("$Tests\cls_neg\ci_n06_pair_a.cls", "$Tests\cls_neg\ci_n06_pair_b.cls") "Circular Inherits chain"
    }
    if (Test-Path "$Tests\cls_neg\ci_n07_iface_host.cls") {
        Test-SyntaxFailMulti "ci_n07_base_is_iface_host" @("$Tests\cls_neg\ci_n07_iface_host.cls", "$Tests\cls_neg\ci_n07_derives_host.cls") "inherits unknown base class"
    }
    # ai/022 B07b (v1 boundaries): unqualified inherited call, inherited field redeclared,
    # and an event-bearing base. All three are two-module cases -> Test-SyntaxFailMulti.
    if (Test-Path "$Tests\cls_neg\ci_n08_base.cls") {
        Test-SyntaxFailMulti "ci_n08_bare_inherited_call" @("$Tests\cls_neg\ci_n08_base.cls", "$Tests\cls_neg\ci_n08_derived.cls") "cannot be called unqualified"
    }
    if (Test-Path "$Tests\cls_neg\ci_n09_base.cls") {
        Test-SyntaxFailMulti "ci_n09_redeclared_field" @("$Tests\cls_neg\ci_n09_base.cls", "$Tests\cls_neg\ci_n09_derived.cls") "redeclares inherited field"
    }
    if (Test-Path "$Tests\cls_neg\ci_n10_base.cls") {
        Test-SyntaxFailMulti "ci_n10_event_base" @("$Tests\cls_neg\ci_n10_base.cls", "$Tests\cls_neg\ci_n10_derived.cls") "declares an Event"
    }
    # ai/022 B08b/B08d (Overridable/Overrides): the contract shapes are two-module cases,
    # the three placement cases are single-file. All ride the existing helpers.
    $ovNeg = @(
        @("ci_n12_override_ghost", "ci_n12", "no matching member in the inherited class chain"),
        @("ci_n13_not_overridable", "ci_n13", "not declared Overridable"),
        @("ci_n14_override_signature", "ci_n14", "does not match the Overridable member"),
        @("ci_n19_propertylet_virtual", "ci_n19", "is a Property Let/Set, which this build cannot dispatch"),
        @("ci_n20_bare_virtual_call", "ci_n20", "Bare (unqualified) call to overridable member")
    )
    foreach ($c in $ovNeg) {
        $a = "$Tests\cls_neg\" + $c[1] + "_base.cls"
        $b = "$Tests\cls_neg\" + $c[1] + "_derived.cls"
        if ((Test-Path $a) -and (Test-Path $b)) {
            Test-SyntaxFailMulti $c[0] @($a, $b) $c[2]
        } else {
            Write-Host "  [SYNTAX-FAIL] $($c[0]) ... SKIP (missing case files)" -ForegroundColor DarkGray
        }
    }
    if (Test-Path "$Tests\cls_neg\ci_n16_override_no_inherits.cls") {
        Test-SyntaxFail "ci_n16_override_no_base" "$Tests\cls_neg\ci_n16_override_no_inherits.cls" "has no base class to override"
    }
    if (Test-Path "$Tests\cls_neg\ci_n17_overridable_in_bas.bas") {
        Test-SyntaxFail "ci_n17_overridable_in_bas" "$Tests\cls_neg\ci_n17_overridable_in_bas.bas" "only allowed in a class module"
    }
    if (Test-Path "$Tests\cls_neg\ci_n18_overridable_in_interface.bas") {
        Test-SyntaxFail "ci_n18_overridable_in_iface" "$Tests\cls_neg\ci_n18_overridable_in_interface.bas" "must not carry a virtual modifier"
    }
    # ai/028 V1 负例: 未闭合的反引号串 (表达式位与 Attribute 行两个入口) 与三枚反引号
    # (想写一枚字面反引号但少写闭合符) 都报 1007。最后一条是 R1 的钉子 —— 普通的 "" 串
    # 一律不许跨行、不许插值, 老诊断 1002 必须继续报, 否则就是新语法吃掉老语法。
    $rsNeg = @(
        @("rs_n1_unclosed", "rs_n1_unclosed.bas", "VB1007"),
        @("rs_n2_three_backticks", "rs_n2_three_backticks.bas", "VB1007"),
        @("rs_n3_plain_quote_oneline", "rs_n3_plain_quote_still_oneline.bas", "VB1002"),
        @("rs_n4_unclosed_on_attr", "rs_n4_unclosed_on_attr.bas", "VB1007")
    )
    foreach ($c in $rsNeg) {
        $rsNegPath = "$Tests\rawstr_neg\" + $c[1]
        if (Test-Path $rsNegPath) {
            Test-SyntaxFail $c[0] $rsNegPath $c[2]
        } else {
            Write-Host "  [SYNTAX-FAIL] $($c[0]) ... SKIP (missing case file)" -ForegroundColor DarkGray
        }
    }
    # 发码形状判据: 字面量独占一行、行界以 \r\n 转义出现、非 ASCII 一律 \uXXXX
    # (⇒ 与 cl.exe 的源码编码假设无关)。
    # ai/028 V2 负例。前两条在词法层 (1008 = 孔没等到闭合的右花括号, 含"孔跨行"这种写法;
    # 1009 = 空孔), --syntax-only 就够。后两条是 R2 的钉子: 孔里的表达式就是普通表达式,
    # 未声明的名字照报既有的 VB3001。in_n4 特意让**第二个孔**出错 —— 报在 (8,7) 才证明
    # 子扫描的窗口把行列播种做对了 (指回原文件, 不需要事后平移 AST)。
    $inNeg = @(
        @("in_n1_unclosed_hole", "in_n1_unclosed_hole.bas", "VB1008"),
        @("in_n2_empty_hole", "in_n2_empty_hole.bas", "VB1009")
    )
    foreach ($c in $inNeg) {
        $inNegPath = "$Tests\interp_neg\" + $c[1]
        if (Test-Path $inNegPath) {
            Test-SyntaxFail $c[0] $inNegPath $c[2]
        } else {
            Write-Host "  [SYNTAX-FAIL] $($c[0]) ... SKIP (missing case file)" -ForegroundColor DarkGray
        }
    }
    Test-CodegenNote "in_n3_undeclared_in_hole" @("$Tests\interp_neg\in_n3_undeclared_in_hole.bas") @("VB3001", "nopeHere")
    Test-CodegenNote "in_n4_second_hole_line" @("$Tests\interp_neg\in_n4_second_hole_line.bas") @("VB3001", "alsoNope", "(8,7)")
    # <vbeclipse> 账 #215 的另一面: 数值针看不出 Variant 与 Long 的差别(TypeName 装箱后都打 Long)，
    # 所以这里钉发码里的声明行，并用 Absent 钉诊断 —— 改前同一份夹具是 7 条 VB3001。
    Test-CodegenNote "bodydecl_one_per_declarator" @("$Tests\test_bodydecl.bas") @(
        "int32_t u1 = 0;", "int32_t u2 = 0;",
        "const int32_t c2 = 4;", "static int32_t st2 = 0;") @("VB3001")
    # <vbeclipse> 账 #217 的诊断两面。neg 这份同时写着 `Case Is > 2` 和一枚真没声明过的名字:
    # 'Is' 必须不再出现(改前每形一条)，nopeHereIsNotAName 必须继续出现 —— 拦「把整条诊断关掉」
    # 那种修法。implicit 那份故意不写 Option Explicit，钉的是改前那枚没人引用的隐式局部。
    Test-CodegenNote "caseis_is_not_an_identifier" @("$Tests\test_caseis_neg.bas") @(
        "VB3001", "nopeHereIsNotAName") @("'Is'")
    Test-CodegenNote "caseis_no_phantom_local" @("$Tests\test_caseis_implicit.bas") @(
        "int32_t _vb6_select_0", "BSTR _vb6_select_1") @("vb6_VARIANT Is")
    # <vbeclipse> 账 #220 的位置那一头 + 账 #221 的改道: Line 尾部的 B/C/F 只在 **style 格**
    # (color 之后) 折成位数值 (B=1 / C=2 / F=4 ⇒ BF=5), 写在 color 格时必须还是用户自己的变量;
    # 折好之后整条调用必须由 controlCanvasMethod 那张表改成原生 vb6_ControlLine(...)。
    # 改前两格都发裸名、由 RTL 的 const int32_t B / BF 接住 (语料实测 vb6_ComPackValue(BF)),
    # 而 Line 本身没人应答: Absent 那两条钉的就是"又退回兜底 / 名字又回来"这两件。
    # 账 #232⑤: PictureBox.Line 随 vb6_ControlLine 转发 vb6_Form_Line 改成 12 参 has 位形
    # (step1=0, has1=1[这四条都显式起点], step2=0, has2=1, …, hasColor, col, style) —— 4 条全是
    # 显式起点 ⇒ has1=1, 与改前 7 参形语义逐字同 (起点终点都给); 起点省略那一形由 FD28/FD29 钉。
    Test-CodegenNote "pcline_flag_folded" @("$Tests\pcline\PcForm.frm") @(
        "vb6_ControlLine((void*)vb6_hwnd_picA, (int32_t)0, (int32_t)1, (double)10, (double)10, (int32_t)0, (int32_t)1, (double)50, (double)50, (int32_t)1, (int32_t)255, (int32_t)5)",
        "vb6_ControlLine((void*)vb6_hwnd_picA, (int32_t)0, (int32_t)1, (double)0, (double)0, (int32_t)0, (int32_t)1, (double)20, (double)20, (int32_t)1, (int32_t)16711680, (int32_t)1)",
        "vb6_ControlLine((void*)vb6_hwnd_picA, (int32_t)0, (int32_t)1, (double)5, (double)5, (int32_t)0, (int32_t)1, (double)15, (double)15, (int32_t)1, (int32_t)B, (int32_t)0)",
        "vb6_ControlLine((void*)vb6_hwnd_picA, (int32_t)0, (int32_t)1, (double)6, (double)6, (int32_t)0, (int32_t)1, (double)16, (double)16, (int32_t)1, (int32_t)BF, (int32_t)0)") @(
        "vb6_ComGetObjectProp(vb6_hwnd_picA, L" + [char]34 + "Line" + [char]34 + ")",
        "vb6_ComPackValue(BF)", "vb6_ComPackValue(B)")
    # <vbeclipse> 账 #217 第二刀: 文档隐式对象 (UserControl / PropertyPage / Extender / Ambient)
    # 与全局库前缀 VBA 现在语义层也认识 (判据 = Module::docKind 一处写、两处读)。两份真工程的
    # 发码语料实测: VB3001 全仓 2934→158 (grid 499→19、Charts 主工程 499→34)，而宿主符号一个没动
    # (vb6_UserControl_ScaleWidth 436=436 / vb6_Ambient_UserMode 94=94 / vb6_PropertyPage_hWnd 16=16)。
    # dhExp 钉"诊断清零 + 符号照旧"，dhImp 故意不写 Option Explicit 钉"不再发死局部"。
    Test-CodegenNote "dochost_ctl_no_undeclared" @("$Tests\dochost\dhExp.ctl") @(
        "vb6_UserControl_ScaleWidth", "vb6_UserControl_hWnd",
        "vb6_Ambient_UserMode", "vb6_UC_SetExtenderMember", "vb6_UCase") @("VB3001")
    Test-CodegenNote "dochost_no_phantom_locals" @("$Tests\dochost\dhImp.ctl") @(
        "vb6_UserControl_ScaleWidth", "vb6_Ambient_UserMode", "vb6_UCase") @(
        "vb6_VARIANT UserControl", "vb6_VARIANT Ambient", "vb6_VARIANT VBA")
    # 账 #219 (裸写的文档成员): 语义层以前不问 kHostPseudoRows, 于是每条合法裸写配一句 VB3001
    # (语料实测 Changed 24 条 / hDC 24 条), 而发码那侧从来是对的 (vb6_PropertyPage_Changed 186 处、
    # 裸名 0 处)。判据收到那张表的 HPF_BARE 一列: 表里有的一个都不许报 (两份夹子), 表里没有的
    # 必须照报 (dhTypo) —— 否则"放行"就成了"文档里写什么都行"。
    Test-CodegenNote "dochost_bare_ctl_symbols" @("$Tests\dochost\dhBare.ctl") @(
        "vb6_UserControl_ScaleWidth", "vb6_UserControl_hDC", "vb6_UserControl_hWnd") @("VB3001")
    Test-CodegenNote "dochost_bare_pag_dirty_flag" @("$Tests\dochost\dhBare.pag") @(
        "vb6_PropertyPage_Changed = (-1);") @("VB3001")
    Test-CodegenNote "dochost_bare_typo_still_reported" @("$Tests\dochost\dhTypo.pag") @(
        "'Changd'") @("'Changed'", "vb6_PropertyPage_Changed")
    # §38 探针 (PhotoDemon C2064 主族): UDT 的**动态数组字段**被下标访问时, member 站
    # (obj.arr(i,j)) 与 With 站 (.arr(i,j)) 以前都只写死"实参正好 1 枚", 秩 2 整条落空,
    # 退回通用调用路发成 `field(0, 0)` ⇒ cl C2064 + 同站 C2197 (全工程 48 + 32 条)。
    # 正面钉: 秩 2 走 VB6_SA_ND_AT2 (含数组元素 UDT 与 With 两站), 秩 1 仍是 VB6_SA_AT,
    # 定长 2 维成员仍是 C 多维数组 `[2][1]` —— 后两条是负控 (防一刀把存量形状改掉)。
    Test-CodegenNote "pd_udtmem_nd_rank2" @(
        "$Tests\b606_udtmem_nd\ModNd.bas", "$Tests\b606_udtmem_nd\Frames.cls") @(
        "VB6_SA_ND_AT2(uint8_t, (vb6_SafeArrayND*)(*ch).cBytes, 1, 2)",
        "VB6_SA_ND_AT2(uint8_t, (vb6_SafeArrayND*)VB6_SA_AT(vb6_type_Frame, me->m_allFrames, frameIndex).pixelData, 0, 0)",
        "VB6_SA_ND_AT2(uint8_t, (vb6_SafeArrayND*)_vb6_with_0->pixelData, 1, 1)",
        "VB6_SA_ND_AT2(uint8_t, (vb6_SafeArrayND*)(*ly).lMask.cBytes, 0, 0)",
        "VB6_SA_AT(uint8_t, (*ch).cLine, 5)",
        "(*ch).cFixed[2][1]",
        "vb6_Frames_Pick(me, 1, 2)") @("cBytes(1, 2)", "pixelData(0, 0)")

    # §B93 探针: 语句级无括号调用的**首参是负数**。右操作数是二元乘 (`-1 * w`) 或标识符
    # (`-x`) 时, 旧判据 (只认 LiteralExpr) 落空 ⇒ 整句发成 `(callee - (1*w))(args)`
    # ⇒ cl C2064 (PhotoDemon 9 处 / 7 TU)。正面钉折叠后的三形 (含存量字面数那一形),
    # 反面钉赋值右侧的减法**不许**被折叠 (那是真减法, 不是调用首参)。
    Test-CodegenNote "pd_neg_first_arg" @(
        "$Tests\b607_neg_first_arg\ModNeg.bas", "$Tests\b607_neg_first_arg\Mover.cls") @(
        "vb6_Mover_Move((*o), (-(1 * w)), h)",
        "vb6_Mover_Move((*o), (-x), (y + 1))",
        "vb6_Mover_Move((*o), (-30), (-40))",
        "vb6_ret_UseVal = (vb6_Mover_prop_get_Val((*o)) - 1)") @(
        "(vb6_Mover_Move((*o)) - ")

    # §B94 探针: 值成员被写成"带空括号"。成员读已产出完整 C 表达式, 再追 `()` 就是
    # "调用非函数" ⇒ C2064 (PhotoDemon 9 条 = options_Updates 4 + SelectionFilters 4 +
    # pdCommandBarMini 1)。正面钉三条读法尾注都不再跟 `()`, 反面钉同一批成员的普通读法
    # (无括号/带参写) 与真方法调用逐字不变。
    Test-CodegenNote "pd_value_member_paren" @(
        "$Tests\b608_value_member_paren\ValForm.frm",
        "$Tests\b608_value_member_paren\PDImages.bas",
        "$Tests\b608_value_member_paren\Img.cls") @(
        "n = vb6_CtrlArr_UBound(&vb6_arr_cboUpdates) /* ctrl array UBound */;",
        "n = vb6_CtrlArr_LBound(&vb6_arr_cboUpdates) /* ctrl array LBound */;",
        "vb6_GetControlFontSize(vb6_hwnd_cmdOK) /* ctrl prop read */)",
        "->Width /* class var .Width field */;",
        "vb6_SetControlFontSize(vb6_hwnd_cmdOK, 12);",
        "vb6_CtrlArr_GetCount(&vb6_arr_cboUpdates) /* ctrl array Count */)") @(
        "/* ctrl array UBound */()",
        "/* ctrl prop read */()",
        "field */()")

    # PhotoDemon R2/R3 探针: 数组类型的"数组性"以前记在三处不同地方 ——
    # 局部动态数组只记符号 isArray、函数返回 `As Byte()` 与 ByRef 形参 `dst() As Byte`
    # 记在类型 Array 位上。两类表达式相遇时赋值相容性判成"元素类型 vs 数组"(打印成 `?`)，
    # 于是真代码里出现成批假告警 (PhotoDemon 全工程 548 条 VB3003 里 499 条带 `?`)。
    # 夹具钉的是: 数组整体赋值(函数返回/整体拷贝)与数组下标取元素都不许再报 VB3003。
    Test-CodegenNote "pd_arrtype_element_type" @("$Tests\pd_arrtype\p01_array_elem.bas") @(
        "vb6_SafeArray1D* vb6_MakeArr(void);", "void vb6_FillArr(vb6_SafeArray1D** dst);") @("VB3003")
    # PhotoDemon R1 探针: 标准模块的模块级 Public 变量是**工程级裸名可见** (VB6 全局),
    # 语义层过去没有这一档名字表 ⇒ 跨模块引用各配一条假 VB3001 (PhotoDemon 3693 条)。
    # 正面: gX 读写 / Public 数组 / Public UDT 成员 / 同名 Private 遮蔽 (ModC) 都不许再报。
    # 负控 (防"把告警关掉"): 拼错的 gXX、别的模块的 Private pvLocal、标准模块里的 Friend fFr
    # 必须照旧报 VB3001 —— 名字表只做精确匹配 (仅大小写折叠), 不做前缀/驼峰放宽。
    Test-CodegenNote "pd_globals_public_var_visibility" @(
        "$Tests\pd_globals\ModA.bas", "$Tests\pd_globals\ModB.bas", "$Tests\pd_globals\ModC.bas") @(
        "未声明的标识符: 'gXX'", "未声明的标识符: 'pvLocal'", "未声明的标识符: 'fFr'") @(
        "未声明的标识符: 'gX'", "未声明的标识符: 'gArr'", "未声明的标识符: 'gColor'")
    # Pass A2 过去只认 VB_Creatable = False, 于是 ISubclass 这类「空体签名 + 被 Implements」
    # 的宿主不进接口登记表 ⇒ 语义层退回 legacy 只发 VB3044 warn, 发码层每个实现类各发一份
    # 同名 vtable (C2011 撞名)。`VB_Creatable` 只管 `New X` 能不能建, 与 `Implements X` 无关。
    # 判据: 不许再报 VB3044, 且发码必须走 tB 那条 canonical 面 (接口自己的槽表 + 每实现一张表)。
    Test-CodegenNote "pd_iface_creatable_host" @(
        "$Tests\pd_iface\IThing.cls", "$Tests\pd_iface\Impl.cls", "$Tests\pd_iface\Entry.bas") @(
        "typedef struct vb6_ivtbl_IThing {",
        "static const vb6_ivtbl_IThing vb6_ivtbl_IThing_for_Impl = {") @("VB3044")
    # PhotoDemon C2039 族② 探针: 链式接收者是**标准模块函数**返回的项目类
    # (`PDImages.GetImageByID(id).GetNumOfLayers`)。接收者类推断过去只认类实例/类模块
    # PropertyGet —— 限定符是标准模块名时直接答空, 下游把 `.Member` 当结构体字段发,
    # 交出 `vb6_PDImages_GetImageByID(x).GetNumOfLayers` ⇒ cl C2039 (整编实测 47 条,
    # 接收者全是 PDImages.GetImageByID/GetActiveImage 的链)。
    # 正面钉「链解对」(自由函数 + 实例作首参), 反面钉旧坏形状不出现。
    Test-CodegenNote "pd_modret_class_chain" @(
        "$Tests\pd_modret\PDImages.bas", "$Tests\pd_modret\pdImage.cls",
        "$Tests\pd_modret\pdLayer.cls", "$Tests\pd_modret\pdDIB.cls",
        "$Tests\pd_modret\Mod.frm") @(
        "vb6_pdImage_GetNumOfLayers((void*)vb6_PDImages_GetImageByID(",
        "vb6_pdLayer_prop_get_GetLayerDIB((void*)vb6_pdImage_GetLayerByID(") @(
        ").GetNumOfLayers", ").GetLayerByID")
    # §56 (C2065 `_vcmp_N` ×5): **后测循环**（`Do … Loop While/Until`）的条件里出现需要
    # 物化的 Variant 比较时，物化语句落在 `}` 之前、do 体内，而 C 的 `} while (expr)`
    # 那颗 expr 已出块作用域 ⇒ 声明的 `_vcmp_N` 在条件里看不见。
    # 正面钉新形状（条件进体内 + `} while (1);`），反面钉旧坏形状不出现。
    #   §11.255 起条件位的比较还多一层 Null 守卫（`if (!(vb6_VariantToBool(vb6_VCmpNullV(`），
    #   物化那一句照样在体内 —— 判据仍钉「条件在体内 + while(1)」，反面多钉一条不变量在 while 里。
    Test-CodegenNote "pd_post_test_loop_vcmp" @(
        "$Tests\pd_loopcond\p01_post_test_vcmp.bas") @(
        "if (!(vb6_VariantToBool(vb6_VCmpNullV(&_vcmp_0", "vb6_VarCmpLongGt(&_vcmp_0, n)",
        "} while (1);") @("} while (vb6_VarCmp", "} while (vb6_VariantToBool")
    # §45 (C2065 族②): 类模块内 `Private Type` 的动态数组, `LenB(arr(i).串字段)`
    # 必须问 BSTR 的字节长度 (落 vb6_LenB), 且整枚元素的 sizeof 必须带 vb6_type_ 前缀。
    Test-CodegenNote "pd_udt_field_lenb" @(
        "$Tests\pd_udtlen\clsHash.cls", "$Tests\pd_udtlen\Main.bas") @(
        "vb6_LenB(VB6_SA_AT(vb6_type_MergedEntry, me->m_hashTable, 0).sKey)",
        "sizeof(vb6_type_MergedEntry)") @(
        "sizeof(MergedEntry)")
    # C2065 族①: 窗体自有过程用 `Me.` 显式限定 (`Me.ApplySepiaEffect ..., pdFxPreview`)。
    # 修前落进「未知 Form 成员 → COM dispatch」, 实参里的设计期 UC 控件名被晚绑定打包
    # 裸发 ⇒ C2065 'pdFxPreview' (整编实测 39 条, 与源码里 39 处 `Me.` 调用一一对应)。
    # 正面钉「直接调用 + §42 UC 实参站」, 反面钉旧坏形状。
    Test-CodegenNote "pd_me_own_proc" @(
        "$Tests\pd_meform\MeForm.frm", "$Tests\pd_meform\pdFxPreviewCtl.ctl") @(
        "vb6_MeForm_ApplySepiaEffect(_ag1, (-1), &vb6_argtmp_vb6_cls_pdFxPreviewCtl_2, 1, 1);",
        "vb6_argtmp_vb6_cls_pdFxPreviewCtl_2 = (vb6_cls_pdFxPreviewCtl*)vb6_UC_InstanceOf(vb6_hwnd_pdFxPreview);") @(
        "vb6_ComPackObject(pdFxPreview)", 'L"ApplySepiaEffect"), NULL')
    # C2197 主族 (整编 68 条, Compression.bas:348 `Plugin_libdeflate.GetDefaultCompressionLevel()`):
    # `Mod.Proc(...)` 的形参表**不许借本模块的同名过程** —— 限定符不是本模块时按裸名
    # lookupModule 会先命中本模块那枚同名符号, 缺省/必填补齐照它的形参个数补, 于是实参
    # 比真正的被调方多一枚 ⇒ MSVC C2197。夹具: ModB 有一枚 1 参 `GetLevel`, ModA 那枚 0 参,
    # `ModA.GetLevel()` 必须发成 0 实参。正面钉正确调用, 反面钉多补的 `(0)`。
    Test-CodegenNote "pd_modqual_no_borrow" @(
        "$Tests\pd_modqual\ModA.bas", "$Tests\pd_modqual\ModB.bas") @(
        "int32_t vb6_ModA_GetLevel(void);",
        "vb6_ret_Probe = vb6_ModA_GetLevel();") @(
        "vb6_ModA_GetLevel(0)")
    # C2197 同一族的另一半（整编 22 条, pdCanvas.c:1667..2102 Tools_*.NotifyMouse*）:
    # 限定的 `Mod.Proc` 借到的外部副本来自**另一个模块**（跨模块注入按裸名去重, 先注册者留）,
    # 4 参那家按 6 参那家的表补两枚缺省 ⇒ C2197。夹具里 ToolsB 注册在前且 6 参。
    Test-CodegenNote "pd_modqual_no_borrow_crossmod" @(
        "$Tests\pd_modqual\ToolsB.bas", "$Tests\pd_modqual\ToolsA.bas",
        "$Tests\pd_modqual\ModA.bas", "$Tests\pd_modqual\ModB.bas") @(
        "vb6_ToolsA_NotifyMouseMove(down, sh, x, y);") @(
        "vb6_ToolsA_NotifyMouseMove(down, sh, x, y, 0.0, 0.0)")
    # C2197 第三族（整编 6 条, pdMBM.c:1194/2122 + SelectionFilters.c:1250）:
    # 语句级无括号调用, 首参是括号分组且后面还有实参 —— `obj.M (a + b), c`。
    # 修前 `, c` 被挂到**调用结果**上（发 `_own_1, 1` 两枚多余实参）⇒ C2197。
    Test-CodegenNote "pd_modqual_parenless_paren_arg" @(
        "$Tests\pd_modqual\ProbeCls.cls") @(
        "vb6_ProbeCls_SetPos(me, (me->m_X + me->m_Y), 1, 1);") @(
        "vb6_ProbeCls_SetPos(me, (me->m_X + me->m_Y), 0, 0, _own_")
    # C2197 §56.29 族① (整编 42 条, options_*/layerpanel_*/toolbar_* 同名过程):
    # **语句级无括号的跨窗体调用** `frmX.Proc`。语句路此前不查 `<form>_<proc>`
    # 模块限定二级键, 直接 lookupModule(裸名) 命中注册最早那家 (FormB, 1 枚 Optional)
    # ⇒ 0 参的 FormA.UACT 被补成 (0, 0) C2197。正面钉 FormA 裸 0 实参 + FormB 按
    # 自己的表补 (0, 0); 反面钉 FormA 多补的旧形状。
    Test-CodegenNote "pd_form_qualified_call" @(
        "$Tests\pd_formcall\FormB.frm", "$Tests\pd_formcall\FormA.frm",
        "$Tests\pd_formcall\ModC.bas") @(
        "void vb6_FormA_UACT(void);",
        "vb6_FormA_UACT();",
        "vb6_FormB_UACT(0, 0);") @(
        "vb6_FormA_UACT(0, 0)")
    # C2197 §56.29 族② (整编 68 条, Image_Metadata `With m_AllTags(...)` 内
    # `.DB_StackIDs.GetString(i)`): UDT 字段声明成工程类时 `With` 块推不出字段的类,
    # 外层调用落裸名表借到 Ser/pdSerialize.GetString 的 3 参 ⇒ 多补缺省实参。
    # 正面钉类感知后的 1 实参调用; 反面钉借表后的 `(&(BSTR){0}), _own_` 尾巴。
    Test-CodegenNote "pd_udtfield_class_call" @(
        "$Tests\pd_udtfield_call\Ser.cls", "$Tests\pd_udtfield_call\Stack.cls",
        "$Tests\pd_udtfield_call\TagMod.bas") @(
        "BSTR vb6_Stack_GetString(vb6_cls_Stack* me, int32_t strIndex);",
        "vb6_Stack_GetString((void*)_vb6_with_0->IDs, 0)",
        "vb6_Stack_GetString((void*)VB6_SA_AT(vb6_type_TagRec, arr, 0).IDs, 0)") @(
        "->IDs, (&(BSTR){0})",
        "VB6_SA_AT(vb6_type_TagRec, arr, 0).IDs, (&(BSTR){0})")
    # C2440 §56.30 (整编 RectF 一族, pdPSPShape/pdCompositor/WIC/pdPalette/Drawing):
    # 类方法返回工程 UDT 直接作 ByRef 实参 (`b.SetRect p.GetRect()`)。§56.27 只认
    # `Mod.Fn` 限定符, `obj.Method()` 落 intptr_t 兜底 `(intptr_t)(struct)`。
    # 正面钉按成员返回表承接的 UDT 临时; 反面钉 intptr_t 兜底旧形状。
    Test-CodegenNote "udt_ret_byref_class_method" @(
        "$Tests\udtret_byref\URetMod.bas", "$Tests\udtret_byref\UBrush.cls",
        "$Tests\udtret_byref\UPath.cls") @(
        "vb6_type_URect _vb6_anytmp1 = vb6_UPath_GetRect(p);",
        "vb6_UBrush_SetRect(b, (void*)&_vb6_anytmp1);") @(
        "intptr_t _vb6_anytmp0 = (intptr_t)(vb6_UPath_GetRect(p))")
    # C2440/C2172/C2083 §56.31 (整编 pdGIF/pdPNG/pdRecentFiles/pdImageStrip 共 110 条):
    # `Set m_allFrames(i).frameDIB = …` 的目标是 `VB6_SA_AT(<UDT>, …).<类字段>`。
    # classArraySlotElemType 只读得到宏第一实参 (整枚 UDT 档), 腿② 的地址临时量按它落 ⇒
    # deref 出整枚 struct: `vb6_type_* __clsoldN` + `if (…) Release(…)` = C2083+C2172(+C2440)。
    # 正面钉这一格按类主人口径的 `vb6_cls_<类>**`/`vb6_cls_<类>*`; 反面钉整枚 UDT 旧形状。
    Test-CodegenNote "udt_elem_clsfld_set" @(
        "$Tests\pd_udtelem_clsfld\ElemObj.cls", "$Tests\pd_udtelem_clsfld\ElemMod.bas") @(
        "vb6_cls_ElemObj** __clsaddr",
        "vb6_cls_ElemObj* __clsold",
        "= &(VB6_SA_AT(vb6_type_ElemRec, m_frames, 0).DIB") @(
        "vb6_type_ElemRec __clsold")
    # 账 #305 §56.35: 两个**标准模块**里的同名过程（Tools_Pencil / Tools_Clone 各一枚
    # GetModifiedUpdateRectF，形参表不同、返回同一 UDT）。裸键只注入第一份时，
    # `Tools_Clone.GetModifiedUpdateRectF()` 借到 Pencil 的表 ⇒ 缺省实参按 4 枚补
    # (或干脆不补 ⇒ C2198)，返回 UDT 推断落空走 `intptr_t` 兜底 ⇒ C2440。
    # 正面钉：两家各自按**自家**形参表补缺省（Pencil 两个 Optional → 4 实参；
    # Clone 一个 Optional → 2 实参），且都发成 `vb6_type_RectF` 临时量；
    # 反面钉：本语料里不该再出现 intptr_t 兜底。
    Test-CodegenNote "qualproc_same_name_module" @(
        "$Tests\pd_qualproc\GDI.bas", "$Tests\pd_qualproc\Pencil.bas",
        "$Tests\pd_qualproc\Clone.bas", "$Tests\pd_qualproc\QualMod.bas") @(
        "= vb6_Tools_Pencil_GetModifiedUpdateRectF(-1, 0, 0, 0)",
        "= vb6_Tools_Clone_GetModifiedUpdateRectF(-1, 0)",
        "vb6_type_RectF _vb6_anytmp") @(
        "intptr_t _vb6_anytmp")
    # C2065 族① (cmdFlyoutLock): 整枚**控件数组**作 `ByRef v As Variant` 实参
    # (`UserControls.ThemeFlyoutControls cmdFlyoutLock`, 13 个 Toolpanel 各一处)。
    # 修前按「单枚控件」口径包装: 数组描述符被当实例、且名字裸发成 `cmdFlyoutLock`
    # (C 里只有 `vb6_arr_cmdFlyoutLock`) ⇒ 整编 13 条 C2065。正面钉两行: 载体出口
    # 收原拼写数组名 + 调用点收该 Variant 临时; 反面钉旧坏形状。
    Test-CodegenNote "pd_ctrlarr_variant" @(
        "$Tests\pd_ctrlarrvar\frmArrVar.frm", "$Tests\pd_ctrlarrvar\pdButtonToolbox.ctl",
        "$Tests\pd_ctrlarrvar\ArrVar.bas") @(
        'vb6_CtrlArrToVariantArray(&_vb6_vararg_0, &vb6_arr_cmdFlyoutLock, "pdButtonToolbox");',
        "vb6_ArrVar_ThemeFlyoutControls(&_vb6_vararg_0);") @(
        "(void*)(cmdFlyoutLock)")
    # C2065 族① (Units.c 的 `_pa_19.._pa_30` 12 条): `Select Case` 的 Case 标签里调
    # ParamArray 过程。标签求值要落一枚 `SAFEARRAY* _pa_N = NULL;`; 旧发码「边建条件
    # 边发 if 链」把它发进**上一条 Case 的体内** ⇒ `} else if` 行看不到它。
    # 正面钉「声明紧贴 if 链之前」(空白已被 Invoke-CodegenProj 折成单空格);
    # 反面钉旧坏形状（赋值语句后面直接跟着下一枚 Case 的声明）。
    Test-CodegenNote "pd_select_paramarray" @(
        "$Tests\pd_selparama\SelPa.bas") @(
        'SAFEARRAY* _pa_3 = NULL; if (',
        'vb6_Tr(vb6_BSTR_FromStr(L"px"), _pa_2)') @(
        'vb6_ret_UnitId = 0; SAFEARRAY* _pa_2 = NULL;')
    # C2065 族① (WindowState ×4): 跨窗体内建属性 WindowState 的**写**侧。
    # 读侧 form_pseudo 表有 windowstate → vb6_GetWindowState; 写侧没登记 ⇒
    # 落 Module.var 回退，发裸 `WindowState = 2` (Interface.c 2 条 +
    # Tools_ScreenVideo.c / Tools_ScreenVideoPrefs.c 各 1 条)。
    Test-CodegenNote "pd_form_windowstate_write" @(
        "$Tests\pd_formstate\frmWriter.frm", "$Tests\pd_formstate\frmOther.frm") @(
        "vb6_SetWindowState(vb6_form_hwnd_frmOther(), 2); /* external form prop write */") @(
        "WindowState = 2")
    # C2065 族① (`OLEDropMode` ×2, Processor.c 1176/1185): 窗体本体的 OLEDropMode
    # 写侧从来没有配对出口, 落 Module.var 回退发裸名字。写侧登记后走 RTL 的放置
    # 目标开关 (0 → Revoke / 非 0 → Register); 设计期非 0 的窗体在 load 里顺带把
    # Form_OLEDragOver/Drop 挂成回调并注册, 否则运行期切模式是空转。
    Test-CodegenNote "pd_form_oledropmode" @(
        "$Tests\pd_oledrop\FormMain.frm", "$Tests\pd_oledrop\Proc.bas") @(
        "vb6_SetOLEDropMode(vb6_form_hwnd_FormMain(), 0); /* external form prop write */",
        "vb6_OLEDrop_SetHandler((void*)vb6_hwnd_FormMain, 1, (void*)vb6_FormMain_Form_OLEDragDrop);",
        "vb6_OLEDrop_Register((void*)vb6_hwnd_FormMain); /* 设计期 OLEDropMode=1 */") @(
        "OLEDropMode = 0;")
    # C2065 族① (`HotkeyManager` ×1, FormMain.c 2455): `Is` 比对象同一性, 不触发
    # 默认成员 ⇒ 裸控件名要交句柄槽。以前和普通值一样原样交裸名 ⇒ `HotkeyManager == NULL`。
    Test-CodegenNote "pd_ctrl_is_nothing" @(
        "$Tests\pd_ctrlisnothing\FrmIsNothing.frm") @(
        "vb6_hwnd_txtDummy == NULL") @(
        "(txtDummy == NULL)")
    # C2065 族① (`cmdExportSettings` ×1, FormExportLayers.c 754): UC 上没建模的方法
    # 退化成空操作, 但"保留接收者引用"那格直接把裸控件名当 C 标识符交出去。
    Test-CodegenNote "pd_uc_unmodeled_noop_receiver" @(
        "$Tests\pd_ucnoop\FrmUcNoop.frm", "$Tests\pd_ucnoop\UcNoop.ctl") @(
        "(void)vb6_hwnd_ucTest; /* vbeclipse: SetFocus 未建模于 UcNoop") @(
        "(void)ucTest;")
    # C2065 族① (`fi_HandleCopy` ×1, Dialogs.c 625): 跨窗体**用户自定义** Property Let
    # 不在窗体内建属性表里, 以前落 Module.var 回退发裸 `fi_HandleCopy = …;`。
    Test-CodegenNote "pd_form_prop_let" @(
        "$Tests\pd_formproplet\Dialog_ToneMapping.frm",
        "$Tests\pd_formproplet\DialogManager.bas") @(
        "vb6_dialog_ToneMapping_prop_let_fi_HandleCopy(fi_Handle); /* external form prop let */") @(
        "/* Module.fi_HandleCopy */")
    # C2065 族① (`vb6_UserControl_cmbWidthUnit/cmbHeightUnit` ×4, pdResize.c):
    # `UserControl.<本 UC 的设计期控件>` 与 `Me.<控件>` 同义; 旧发码走宿主伪成员表,
    # 拼成没人声明的 `vb6_UserControl_<控件名>`。这里钉**限定符 + 成员读写**两层:
    # 接收者必须是控件槽, 成员读写必须与裸 `cmbWidthUnit.ListIndex` 同形 (COM)。
    Test-CodegenNote "pd_uc_self_qualified_control" @(
        "$Tests\pd_uctrlqual\UcQual.ctl") @(
        "vb6_ChkLong(vb6_ComGetIntProp(vb6_hwnd_cmbWidthUnit, L""ListIndex""))") @(
        "vb6_UserControl_cmbWidthUnit", "vb6_hwnd_cmbWidthUnit.ListIndex")
    # 写侧 (pdResize.ctl:733/734/736/737): 只折内层接收者会发出
    # `vb6_hwnd_cmbWidthUnit.ListIndex = 3` (void* 取成员, C2224)。
    Test-CodegenNote "pd_uc_self_qualified_control_write" @(
        "$Tests\pd_uctrlqual\UcQual.ctl") @(
        "vb6_ComSetProp(vb6_hwnd_cmbWidthUnit, L""ListIndex"", vb6_ComPackInt(newIndex))") @(
        "vb6_hwnd_cmbWidthUnit.ListIndex")
    # C2440 (FormLevels.c / dialog_ToneMapping.c): 工程内 UC 的**控件数组元素**在值上下文
    # 就是该 UC 的默认成员。旧发码 `vb6_CtrlArr_GetAt(&vb6_arr_slt, 0) = 2.2`（double → void*）
    # 与读侧 `x = GetAt(...)`（void* → double）都 C2440。两条腿都收在 ctrlDefaultPropOf。
    Test-CodegenNote "pd_uc_ctrlarr_default_prop" @(
        "$Tests\pd_ucctrlarr\PdUcSlider.ctl",
        "$Tests\pd_ucctrlarr\PdUcArr.frm") @(
        "vb6_ComSetProp(vb6_CtrlArr_GetAt(&vb6_arr_slt, 0), L""Value"", vb6_ComPackDouble(",
        "vb6_ComSetProp(vb6_CtrlArr_GetAt(&vb6_arr_slt, idx), L""Value"", vb6_ComPackDouble(newValue))",
        "vb6_ret_ReadSecond = vb6_ComGetDoubleProp(vb6_CtrlArr_GetAt(&vb6_arr_slt, 1), L""Value"")",
        "vb6_ComGetDoubleProp(vb6_hwnd_sltSingle, L""Value"")") @(
        "vb6_arr_slt, 0) = ",
        "o = vb6_ComGetDoubleProp")
    # C2063 (pdResize.c:277): `Not UserControl.Controls(name) Is ctl` —— 显式限定
    # `UserControl.Controls(...)` = 集合默认成员 Item, 返回 Object。
    Test-CodegenNote "pd_uc_controls_item_call" @(
        "$Tests\pd_uctrlqual\UcQual.ctl") @(
        "vb6_ComCallObject((void*)vb6_UC_Controls(), L""Item""") @(
        "vb6_UserControl_Controls")
    # C2440 (pdResize.c:1226/1227): VB6 默认 ByRef 的 `Property Let ResizeWidth(newWidth
    # As Double)` ⇒ C 形参 `double*`, 右值是值。取址必须在 COM 结果解箱之后,
    # 否则 `&(double){void*}` 仍 C2440。
    Test-CodegenNote "pd_prop_let_byref_scalar" @(
        "$Tests\pd_proplet\PdPropLet.cls") @(
        "vb6_PdPropLet_prop_let_ResizeWidth((void*)me, (&(double){(vb6_VariantToDouble(",
        "vb6_PdPropLet_prop_let_ResizeWidth((void*)me, (&(double){(42.5)}))") @(
        "vb6_PdPropLet_prop_let_ResizeWidth((void*)me, (vb6_VariantToDouble(")
    # C2143 (Layers.c:672/673): 类字段链尾上「无括号零参方法（返回 UDT）」再读字段 ——
    # `…MainSelection.GetCompositeBoundaryRect.Left`。尾注 (`/* class var .X field */`)
    # 只认**整串末尾**那一枚: 它此刻躺在内层调用的实参里, 截断会把调用切开。
    Test-CodegenNote "pd_udt_chain_noparens_field" @(
        "$Tests\pd_udtchain\PdChainTypes.bas", "$Tests\pd_udtchain\PdChainSel.cls",
        "$Tests\pd_udtchain\PdChainImg.cls", "$Tests\pd_udtchain\PdChainUse.bas") @(
        "vb6_PdChainSel_GetBounds((void*)m_Img->Selection /* class var .Selection field */).Left",
        "vb6_PdChainSel_GetBounds((void*)m_Img->Selection /* class var .Selection field */).Top") @(
        "->Selection->Left", "->Selection->Top")
    # C2440 'type cast' (PhotoDemon Filters_Area.c 3673…, FormDroste.c 1044…):
    # 工程内**返回 UDT 的函数** (ComplexNumbers.c_add/c_mul) 作 ByRef UDT 实参 ——
    # 右值必须先落一枚 UDT 临时再取址。修前 funcUdtRetCType_ 只登记 Declare,
    # 内部函数落 intptr_t 兜底 ⇒ `intptr_t t = (intptr_t)(vb6_Cx_c_add(...))`。
    Test-CodegenNote "udt_ret_byref_arg" @("$Tests\udtbyref\udtbyref.vbp") @(
        "vb6_type_Cpx _vb6_anytmp0 = vb6_Cx_c_add(",
        "vb6_Cx_c_mul((void*)&_vb6_anytmp0") @(
        "(intptr_t)(vb6_Cx_c_add(")
    # 同族补口 (§56.27): 上面那刀只认**裸名** callee —— `Mod.Fn(...)` 返回 UDT 时
    # inferUdtTypeOfExpr 的 IndexOrCallExpr 分支落空, 实参仍掉回 intptr_t 兜底:
    # PhotoDemon `c_add(b(j), ComplexNumbers.c_mul(...))` ⇒ Filters_Area.c 3673…
    # / FormDroste.c 1044… / Drawing.c 1248、1378 的 `(intptr_t)(struct)` C2440。
    Test-CodegenNote "udt_ret_byref_arg_modqual" @("$Tests\cxmodqual\cxmodqual.vbp") @(
        "vb6_type_Cpx _vb6_anytmp0 = vb6_CxMod_c_add(",
        "vb6_CxMod_c_mul((void*)&_vb6_anytmp0",
        "vb6_type_Cpx _vb6_anytmp1 = vb6_CxMod_c_mul(") @(
        "(intptr_t)(vb6_CxMod_")
    # F2 (C2440 族, PhotoDemon Tools_Crop / Tools_Fill / pdPSPShape / WIC / Drawing 11 条):
    # 「零参函数/方法**不写括号**」当值用 —— `GUID_NULL`、`m_Brush.GetBrushColorRGBA`、
    # `m_Outline.GetPathBoundariesF`、`srcImg.GetBoundaryRectF`。AST 里分别是
    # IdentifierExpr / MemberAccessExpr (不是 IndexOrCallExpr), 旧 inferUdtTypeOfExpr 两条
    # 分支都不认 ⇒ ByRef UDT 实参掉回 `(intptr_t)(struct)`、With 目标落 `(void*)` 右值取址
    # (C2102)。判据收在 udtReturnOfClassMember 这一枚 (有/无括号两个形状共用)。
    Test-CodegenNote "udt_callret_noparens" @(
        "$Tests\pd_udtcallret\UdGeom.bas", "$Tests\pd_udtcallret\UdImg.cls",
        "$Tests\pd_udtcallret\UdHolder.bas", "$Tests\pd_udtcallret\UdBrush.cls",
        "$Tests\pd_udtcallret\UdPen.cls", "$Tests\pd_udtcallret\UdShape.cls",
        "$Tests\pd_udtcallret\UdWic.bas", "$Tests\pd_udtcallret\UdUse.bas",
        "$Tests\pd_udtcallret\UdTools.bas") @(
        "vb6_type_Guid _vb6_anytmp0 = vb6_pdWic_GUID_NULL();",
        "vb6_type_RGBQuad _vb6_anytmp0 = vb6_pdBrush_GetBrushColorRGBA(me->m_Brush)",
        "vb6_type_RectF _vb6_anytmp0 = vb6_pdImg_GetBoundaryRectF((void*)vb6_pdHolder_GetImg())",
        "= vb6_Tools_Pencil_GetRect(-1, 0);",
        "vb6_type_RectF _vb6_withret",
        "/* With obj ref (fn ret copy) */") @(
        "(intptr_t)(vb6_pdWic_GUID_NULL(",
        "(intptr_t)(vb6_pdBrush_GetBrushColorRGBA(",
        "(intptr_t)(vb6_pdImg_GetBoundaryRectF(",
        "(intptr_t)(vb6_Tools_Pencil_GetRect(",
        "= &(vb6_pdImg_GetBoundaryRectF(",
        "(void*)vb6_pdImg_GetBoundaryRectF(srcImg)")
    # §56.28: ParamArray 元素回写那一站的承接临时必须是 vb6_VARIANT。
    # boxToVariant 交的是 vb6_VariantFromValue(...) (返回 vb6_VARIANT), 声明成
    # Win32 VARIANT 就是 `initializing` C2440 (PhotoDemon PDMath.c 825/831/837/843)。
    Test-CodegenNote "paramarray_variant_temp" @("$Tests\pa_variant_slot\pa_variant_slot.vbp") @(
        "{ vb6_VARIANT _pav_",
        "vb6_PA_SetVariant(vals, i, (VARIANT*)&_pav_") @(
        "{ VARIANT _pav_")
    # C2440 'function': cannot convert from 'void *' to 'float' (PhotoDemon
    # pdDropDown.c 985/986、pdSlider.c 1114… 共 30 + 13 条): 每个 UserControl 的
    # UserControl_ReadProperties 都是 `With PropBag` 里 `FontSize = .ReadProperty(...)`。
    # 裸属性写的 RHS 是裸晚绑定调用 (ComCall 交回 void* 承载的 COM VARIANT*),
    # packLetValueArg 的 ByVal 档必须按 Variant 同口径解箱。
    Test-CodegenNote "prop_let_comresult" @("$Tests\propcomlet\propcomlet.vbp") @(
        "vb6_CtlBox_prop_let_FontSize((void*)me, (float)vb6_VariantToDouble(vb6_VariantFromComResult(") @(
        "prop_let_FontSize((void*)me, vb6_ComCall(")
    # C2224 "左侧必须具有结构/联合类型" (PhotoDemon 整编 16 条): 接收者是**窗体值表达式** ——
    #   Interface.GetModalOwner()  (`Public Function GetModalOwner() As Form`, 15 处)
    #   Forms(0&)                  (内置 Forms 集合元素, OS.bas:1250)
    # 修前拼 `vb6_Interface_GetModalOwner().hWnd` / `vb6_Forms_Item(0).hWnd`。
    # 窗体值的 C 类型只有 HWND void*, 属性读唯一出口是窗体属性表 (getControlPropReadFn)。
    Test-CodegenNote "form_value_hwnd" @("$Tests\formhwndval\formhwndval.vbp") @(
        "vb6_GetControlHwnd(vb6_FormB_GetModalOwner())",
        "vb6_GetControlHwnd(vb6_FormB_GetOwnerForm())",
        "vb6_GetControlHwnd(vb6_Forms_Item(") @(
        ".hWnd);")
    # C2374 'redefinition; multiple initialization' (PhotoDemon MainWindow.frm 42 条):
    # 菜单**控件数组** (`Begin VB.Menu MnuFile ... Index = 1`) 里几枚带子菜单的元素,
    # 生成名此前只有 controlName ⇒ 同一函数里重复 `HMENU hPopup_MnuFile = CreatePopupMenu();`
    # (MnuEffectUpper 14 枚 / MnuLayer 11 枚 / MnuAdjustments 8 枚 …)。数组元素把 Index
    # 缀进名字, 非数组 (index = -1) 保持原名 (MnuFileTop / MnuEditTop)。
    Test-CodegenNote "menu_array_popup_var" @("$Tests\menuarr\menuarr.vbp") @(
        "HMENU hPopup_MnuFile_1 = CreatePopupMenu();",
        "HMENU hPopup_MnuFile_2 = CreatePopupMenu();",
        "HMENU hPopup_MnuFileTop = CreatePopupMenu();") @(
        "HMENU hPopup_MnuFile = CreatePopupMenu();")
    # C2045 'label redefined' (PhotoDemon 整编 50 条): For 方向拆分是逐层的,
    # 修前副本位只是一枚 int (labelCopyIdx_), 内层拆分把外层覆盖+清零 ⇒ 内层标签在
    # 外层两份里都发 _d2; 外层循环体里内层 For 之后的标签两份都不带后缀。
    # 修后副本路径逐层编码: (外层1,内层1)="" / (1,2)="_d1_d2" / (2,1)="_d2" / (2,2)="_d2_d2"。
    Test-CodegenNote "split_label_nest" @("$Tests\lblnest\lblnest.vbp") @(
        "vb6_label_SkipPixel_d1_d2:;",
        "vb6_label_SkipPixel_d2_d2:;",
        "goto vb6_label_SkipPixel_d1_d2;",
        "vb6_label_NextPixel_d2:;")
    # C2224 "左侧必须具有结构/联合类型" 的**类数组形参**一族 (PhotoDemon 整编 22 条,
    # 全在 ImageFormats_PSP.c): `ByRef srcChannels() As pdPSPChannel` 这类形参此前只登记
    # knownArrays_ / arrayElemTypes_, 没登记 arrayClassElemTypes_ ⇒ `srcChannels(i).Method`
    # 推断不出类, 通用成员访问发成 `VB6_SA_AT(void*, (*srcChannels), i).IsChannelOK`
    # (void* 取成员). 修后按类方法调用发, 接收者强转 void* 入参。
    # 反向钉: 同一位置上裸 `.IsChannelOK` 不许再出现; 顺带钉住 _vcmp_ 不再包 (类型已知)。
    Test-CodegenNote "class_array_param_member" @("$Tests\pd_clsarrparam\pd_clsarrparam.vbp") @(
        "vb6_PdChannel_IsChannelOK((void*)VB6_SA_AT(void*, (*srcChannels), i))",
        "vb6_PdChannel_GetChannelDIBType((void*)VB6_SA_AT(void*, (*srcChannels), i))") @(
        "VB6_SA_AT(void*, (*srcChannels), i).IsChannelOK")
    # C2224 Printer/Printers 数据属性族: .DeviceName/.Port/.Copies/.PrintQuality 是
    # **数据属性**。修前落通用 COM 绑定 ⇒ `vb6_Printer_Object().DeviceName` (void* 取字段);
    # `Printers(i)` 落索引路径 ⇒ `vb6_Printers_Collection(i).DeviceName` (0 参函数塞实参
    # + void* 取字段)。修后默认打印机走具名存取器, 集合元素按 vb6_PrinterInfo 结构体值
    # 返回 (外层 .DeviceName 就是普通字段读)。反向钉住这两种坏形状不许复活。
    Test-CodegenNote "pd_printer_data_props" @("$Tests\pd_printer_props\pd_printer_props.vbp") @(
        "vb6_BSTR_Assign(&s, vb6_Printer_DeviceName());",
        "vb6_BSTR_Assign(&s, vb6_Printer_Port());",
        "vb6_Printer_SetCopies((int32_t)(2));",
        "vb6_Printer_SetPrintQuality((int32_t)((-1)));",
        "i = vb6_ChkLong(vb6_Printers_Count());",
        "vb6_BSTR_Assign(&s, vb6_Printers_Item((int32_t)(0)).DeviceName);",
        "vb6_BSTR_Assign(&s, vb6_Printers_Item((int32_t)(i)).Port);",
        "i = vb6_ChkLong(vb6_Printer_ScaleMode());") @(
        "vb6_Printer_Object().DeviceName",
        "vb6_Printer_Object().ScaleMode",
        "vb6_Printer_Object().Copies",
        "vb6_Printer_Object().PrintQuality",
        "vb6_Printers_Collection(0)",
        "vb6_Printers_Collection(i)")
    # PhotoDemon 剩余 VB3001 里的 7 条 (pdCommandBar.ctl): 裸 `Parent.Controls`。
    # VB6 的 `UserControl.Parent` 是**宿主容器对象** (窗体/容器控件), 不是容器窗口;
    # `Parent.Controls` 就是父容器的控件集合, 与 `UserControl.ParentControls` 同一件事。
    # 修前通用路径把裸 `Parent` 拼成未声明符号 `vb6_Parent_Controls` 并配一条假 VB3001。
    Test-CodegenNote "pd_parent_controls_ctl" @("$Tests\pd_parentctl\PdParentCtl.vbp") @(
        "vb6_ForEach_Init(vb6_UserControl_ParentControls)",
        "vb6_UC_ParentObject()") @("VB3001", "vb6_Parent_Controls")
    # 限定写法 `UserControl.Parent.<成员>`: 与裸 `Parent.<成员>` 同一口径, 由宿主模型按名答。
    # 修前这一形落到通用路径, 把成员挂在 void* 上 (C2224; 整编 pdCommandBar*.c 6 条)。
    Test-CodegenNote "pd_usercontrol_parent_extender" @("$Tests\pd_parentctl\PdParentCtl.vbp") @(
        'vb6_ComGetStringProp((void*)vb6_UC_ParentObject(), L"Caption")',
        'vb6_ComGetStringProp((void*)vb6_UC_ParentObject(), L"Name")',
        'vb6_ComGetIntProp((void*)vb6_UC_ParentObject(), L"Visible")',
        'vb6_ComSetProp(vb6_UC_ParentObject(), L"Visible", vb6_ComPackBool(0))',
        'vb6_ComCall(vb6_UC_ParentObject(), L"Hide", NULL, 0)') @(
        "vb6_UC_ParentObject().Caption",
        "vb6_UC_ParentObject().Name",
        "vb6_UC_ParentObject().Visible",
        "vb6_UC_ParentObject().Hide")
    # 负控: 只放行 `Parent` 这一枚。`Paren` 拼错必须照旧报 VB3001 (精确匹配, 不做前缀放宽)。
    Test-CodegenNote "pd_parent_typo_still_reported" @("$Tests\pd_parentctl\PdParentTypo.vbp") @(
        "未声明的标识符: 'Paren'") @("vb6_UC_ParentObject()")
    # 账 #184 的形状面: 被 AddressOf 取址的过程 → Private 的发 static 桩、Public 的发外链桩,
    # 桩体逐字转调本体 (参数个数/宽度/顺序与本体一致, 只有约定不同); AddressOf 站点取桩地址;
    # 本体**保持 cdecl** (直接调用那条路与 RTL 的 cdecl 登记面都不受牵连)。
    # 两条 Absent 就是负控: BASE 的发码里取址点写的是 (void*)vb6_CountWin, 本体没有 __stdcall。
    Test-CodegenNote "addrof_cb_shape" @("$Tests\test_addrof_cb.bas") @(
        "static int32_t __stdcall aoThunk_vb6_CountWin(intptr_t hWnd, intptr_t lParam) { return vb6_CountWin(hWnd, lParam); }",
        "int32_t __stdcall aoThunk_vb6_StopWin(intptr_t hWnd, intptr_t lParam) { return vb6_StopWin(hWnd, lParam); }",
        "EnumWindows((void*)aoThunk_vb6_CountWin, 4242);") @(
        "EnumWindows((void*)vb6_CountWin, 4242);",
        "__stdcall vb6_CountWin(intptr_t hWnd, intptr_t lParam) {")
    # 账 #188: 设计期字号是**整数**时, 发码以前会拼出 C 里的非法字面量 `12f` (C2059 bad suffix),
    # 而 VB6 的默认字号 8.25 带小数点 ⇒ 门禁里从来没响过。钉在真实工程上 (Charts 2020/ucChartBar 的
    # BeginProperty TitleFont Size=12): 改后必须是 `12.0f`, 且 8.25 那一族**一个字节都不许变**
    # (证人不抖)。Absent 那条就是负控 —— HEAD 的发码里正是 `->Size = 12f;`。
    Test-CodegenNote "fontsize_literal" @("$Tests\Charts 2020\ucChartBar\Proyecto1.vbp") @(
        "->Size = 12.0f;", "->Size = 8.25f;") @(
        "->Size = 12f;")

    # 账 #191 的发码形状针: 控件数组元素的方法调用必须与单枚同走"直发生成函数"那条出口,
    # 不能落 vb6_ComCall 兜底 (宿主值不是 IDispatch ⇒ 交回空值, 编得过、静默不干活)。
    # 修前实测同一条语句发成 vb6_ComCall(vb6_CtrlArr_GetAt(&vb6_arr_uArr, aj), L"SW", NULL, 0)。
    Test-CodegenNote "ucarr_member_call" @("$Tests\ve_units\Units.vbp") @(
        "vb6_ucUnitPix_SW((vb6_cls_ucUnitPix*)vb6_UC_InstanceOf(vb6_CtrlArr_GetAt(&vb6_arr_uArr, aj)))") @(
        "vb6_ComCall(vb6_CtrlArr_GetAt(&vb6_arr_uArr, aj)"
    # 账 #191-b 的发码形状针 (钉在真实工程 Charts 2020/ucChartBar 的 Form2.frm:223 那一条上):
    # 「对象型属性再往下一层的写」`ucChartBar1(i).Font.Size = ...` 必须发成
    #   vb6_ComSetProp(vb6_ucChartBar_prop_get_Font(直发的实例), L"Size", pack(...)) —— 取回那枚
    # StdFont 再对它写一层 (StdFont 本身是真 IDispatch)。修前实测两形都坏: 左值折叠那一路只取
    # prop_get_ 那一段、把尾巴 `.Size` 整段丢掉 ⇒ 发成 prop_let_Font(elem, <double>), 值实参的槽
    # 是 vb6_ComIface_Font*, Form2.c 471-477 四条 C2440, 整个工程编不过; 基线那台走 ComGetObjectProp
    # 虽然编得过, 但 UC 不可分发时那条恒 NULL, 写上去是静默无效 (#191 要治的正是这一半)。
    Test-CodegenNote "ucobj_chain_write" @("$Tests\Charts 2020\ucChartBar\Proyecto1.vbp") @(
        "vb6_ComSetProp(vb6_ucChartBar_prop_get_Font((vb6_cls_ucChartBar*)vb6_UC_InstanceOf(vb6_CtrlArr_GetAt(&vb6_arr_ucChartBar1, i)))") @(
        "vb6_ucChartBar_prop_let_Font((vb6_cls_ucChartBar*)vb6_UC_InstanceOf(vb6_CtrlArr_GetAt(&vb6_arr_ucChartBar1, i)), ((double")

    # 账 #194 的发码形状针: Optional 默认值那几条必须按**数值**发。Absent 是抄源码文本那一形。
    Test-CodegenNote "optdef_default_shape" @("$Tests\optdef\OptDef.vbp") @(
        "aL = 12L;",
        "aH = 16L;",
        "aZ = 0L;") @(
        "aL = 12&",
        "aH = &H10&",
        "aZ = 0&")

    # 同一刀钉在**真工程**上 (ucTreeMaps 的 PropPagFMR：`Optional ... As Long = 0&` 两处)。
    # 这个工程今天还红着 (#192 那一族 C2039)，但发码面已过 —— 所以这条针现在就能红能绿。
    Test-CodegenNote "optdef_default_shape_real" @("$Tests\Charts 2020\ucTreeMaps\Proyecto1.vbp") @(
        "if (!_has_FontIndex) (*FontIndex) = 0L;") @(
        "(*FontIndex) = 0&;")

    # 形状针 (账 #192): With 那枚控件的属性读写与方法必须走两张表各自的出口，
    # 不许再出现 tempVar + "." + 成员名 那一形（HWND__ 是结构体指针，那是编译错）。
    Test-CodegenNote "with_ctrl_cursor_clear" @("$Tests\piccur\PicCur.vbp") @(
        "vb6_SetCurrentY(_vb6_with_",
        "vb6_ClearList((void*)_vb6_with_",
        "vb6_GetCurrentX(vb6_hwnd_picA") @(
        "_vb6_with_0.CurrentX",
        "_vb6_with_0.CurrentY",
        "_vb6_with_1.Clear()")

    # 形状针 (账 #197): 设计块的 ScaleMode 必须发成那一句；读的那一头必须落回 #175 的单位权威
    # (vb6_WindowScaleModeSelf)，不许再出现 HWND 取成员那一形（那是编译错，不是静默空转）。
    Test-CodegenNote "scalemode_design_write" @("$Tests\scalemode\ScaleMode.vbp") @(
        "vb6_SetScaleMode((void*)vb6_hwnd_picPix, 3);",
        "vb6_SetScaleMode((void*)vb6_hwnd_picTwip, 1);",
        "vb6_SetScaleMode((void*)hwnd, 3);",
        "vb6_WindowScaleModeSelf(_vb6_with_") @(
        "_vb6_with_0.ScaleMode",
        "vb6_hwnd_picPix.ScaleMode",
        "vb6_hwnd_picNest.ScaleMode")

    # 同一刀钉在**真工程**上: ucTreeMaps 的 PropPagFMR.pag:256-266 `With Picture1 : .ScaleMode` ——
    # 这一形以前是 PropPagFMR.c(74) 两条 C2039 的来源（本轮实测 C2039 4→2，剩 hDC/TextHeight = #196）。
    Test-CodegenNote "scalemode_read_real" @("$Tests\Charts 2020\ucTreeMaps\Proyecto1.vbp") @(
        "vb6_WindowScaleModeSelf(_vb6_with_0)") @(
        "_vb6_with_0.ScaleMode")

    # 形状针 (账 #196): `.hDC` 两形都必须落在那一个绘图 DC 出口上，不许再出现 HWND 取成员
    # (那是编译错，With 形那一半的真红)，也不许再走晚绑定那条 `ComGetLongPtrProp(X, L"hDC")` ——
    # 那条**实测是能用的 DC**（改前那台探针：HDC=671159075、DPI=96），但每读一次新取一张、从不归还，
    # 与 VB6 的"一个对象一张"不符（.build/b196probe）。两条都钉住 = 两形同归一处口径。
    Test-CodegenNote "dcsurf_dc_shape" @("$Tests\dcsurf\DcSurf.vbp") @(
        "vb6_GetControlHDC(vb6_hwnd_picA)",
        "vb6_GetControlHDC(_vb6_with_") @(
        "_vb6_with_0.hDC",
        "vb6_hwnd_picA.hDC",
        'vb6_ComGetLongPtrProp(vb6_hwnd_picA, L"hDC")')

    # 同一刀钉在**真工程**上: ucTreeMaps 的 PropPagFMR.pag:258 `With Picture1 : TextOut .hDC` ——
    # 这一形以前是 PropPagFMR.c(74) 那条 C2039 的来源 (与 #197 那条 ScaleMode 同处，本轮实测
    # C2039 由 2 条降到 1 条，只剩 TextHeight = #196 欠的那一半)。
    Test-CodegenNote "dc_read_real" @("$Tests\Charts 2020\ucTreeMaps\Proyecto1.vbp") @(
        "vb6_GetControlHDC(_vb6_with_0)") @(
        "_vb6_with_0.hDC")

    # 形状针 (账 #196 第二条): 按 HWND 的 TextHeight/TextWidth 两形都落在那两个出口上，
    # 实参表由码头拼 —— With 形走「裸名 + pendingChainObj_」那套协议(前置句柄)，裸形直接成串。
    Test-CodegenNote "dcsurf_text_measure" @("$Tests\dcsurf\DcSurf.vbp") @(
        "vb6_ControlTextHeight((void*)vb6_hwnd_picB,",
        "vb6_ControlTextWidth((void*)vb6_hwnd_picB,",
        "vb6_ControlTextHeight((void*)_vb6_with_1") @(
        "_vb6_with_0.TextHeight",
        "vb6_hwnd_picB.TextHeight",
        'vb6_ComCall(vb6_hwnd_picB, L"TextHeight"')

    # 同一刀钉在真工程上: ucTreeMaps 的 PropPagFMR.pag:265 `With Picture1 : .CurrentY + .TextHeight(Text)`
    # —— 这是 #196 收完 hDC 之后 ucTreeMaps 仅剩的那条 C2039。
    Test-CodegenNote "text_measure_real" @("$Tests\Charts 2020\ucTreeMaps\Proyecto1.vbp") @(
        "vb6_ControlTextHeight((void*)_vb6_with_0,") @(
        "_vb6_with_0.TextHeight")

    # 形状针 (账 #196 第三条): 窗体型接收者的 ScaleX/ScaleY **四形**都落在同一处换算上。
    # absent 那一头钉的是接上之前的三种真形状: 假 IDispatch 调用 (编得过、跑起来回 0)、
    # `hwnd.ScaleX(...)` (编译不过)、裸写 `= ScaleX(` (隐式声明, 真工程里今天靠 /OPT:REF 才没响)。
    Test-CodegenNote "dcsurf_scale_units" @("$Tests\dcsurf\DcSurf.vbp") @(
        "sx1 = vb6_ScaleUnitX(1440, 1, 3)",
        "sx2 = vb6_ScaleUnitX(1440, 1, 3)",
        "sx3 = vb6_ScaleUnitX(1440, 1, 3)",
        "sx4 = vb6_ScaleUnitX(1440, 1, 3)",
        "sy1 = vb6_ScaleUnitY(1440, 1, 3)") @(
        'vb6_ComCallDouble(vb6_hwnd_picB, L"ScaleX"',
        'vb6_ComCallDouble(vb6_hwnd_DcForm, L"ScaleX"',
        ".ScaleX(1440, 1, 3)",
        "= ScaleX(1440, 1, 3)")

    # 同一刀钉在真工程上: PropPagFMR.pag:259 那个 TextOutW 的坐标换算, 以前是裸 `ScaleX(`。
    Test-CodegenNote "scale_units_real" @("$Tests\Charts 2020\ucTreeMaps\Proyecto1.vbp") @(
        "vb6_ScaleUnitX(vb6_GetCurrentX(_vb6_with_0)") @(
        '", ScaleX(vb6_GetCurrentX(_vb6_with_0)"',
        'L"ScaleX"')

    # 账 #195: VB 的 Integer 类型后缀 `%` 以前在词法层就被拒 (case '%' 那一支只吃字符不置标志,
    # 于是 `3%` 落回「无后缀十进制按数值大小定档」那一段, 残留的 % 让 parseIntLit 报「超出 64 位」并级联出
    # 9-13 条诊断)。补上标志 + 三种进制扫描器认下这个后缀 + radixDigits 的剥离表加 %。
    # 正例: 十进制/%H%/O%/B%/负数/表达式/参数默认值 七形都要过得了语法 (修前连一条 `y = 3%` 都过不去)。
    Test-SyntaxMulti "int_suffix_forms" @("$Tests\intsuffix\IntSuffix.bas")

    # 形状针: 三种进制的 % 必须按**数值**落地 (255 / 15 / 5), 参数默认值那形要接上 #194 那一处权威。
    # Absent 是后缀漏进生成 C 那一形 (#194 修前实测) —— 两条规则钉在同一枚夹具上。
    Test-CodegenNote "int_suffix_shape" @("$Tests\intsuffix\IntSuffix.bas") @(
        "z = vb6_ChkInt(255);",
        "z = vb6_ChkInt(15);",
        "z = vb6_ChkInt(5);",
        "if (!_has_a) a = 3;") @(
        "a = 3%")

    # 账 #305 第313刀的发码形状针: 16 位那一档要在**发码之前**折进值里 (发码侧只按数值重打)。
    # absent 五条全是从 BASE 那台的 --emit-c 逐条抄来的旧形状 —— 正面针每一条都先在改前二进制上
    # 数过「它当时是红的」, 免得钉成假绿针 (第294刀那条教训)。mask 那条钉的是位运算操作数带的是
    # 折叠后的负数; w-amp / w-h32 两条是**证人**, 改前后都在, 拦「把后缀那两支也一起折了」这种过头。
    Test-CodegenNote "radix_tier_shape" @("$Tests\b591_radixtier.bas") @(
        "i = vb6_ChkInt(-16590);",
        'L"RT-hffff="), vb6_CStrLong(-1)',
        'L"RT-mask="), vb6_CStrLong(((int32_t)(255) | (int32_t)(-256))))',
        'L"RT-w-h32="), vb6_CStrLong(-1)',
        'L"RT-w-amp="), vb6_CStrLong(65535L)') @(
        "vb6_ChkInt(48946)",
        'L"RT-hffff="), vb6_CStrLong(65535)',
        'L"RT-mask="), vb6_CStrLong(((int32_t)(255) | (int32_t)(65280)))',
        'L"RT-o177777="), vb6_CStrLong(65535)',
        'L"RT-b16ones="), vb6_CStrLong(65535)')

    # 边界负例: 显式 `%` 就是 Integer 档 (-32768..32767)，超出必须报 —— 按 int32 收下再让 int16
    # 去截是把值改错 (2147483648 静默回绕成 -2147483648)。针取消息里的 ASCII 片段 (GBK 口径)。
    Test-SyntaxFailMulti "int_suffix_neg_range" @("$Tests\intsuffix_neg\IntSuffixNeg.bas") `
        "(-32768..32767)"
)

    # 账 #189 的发码形状针: 控件数组的整体成员必须发成 vb6_CtrlArr_*, 一条都不许再落在
    # 句柄变量的 COM 属性读上 (修前 `uArr.Count` 就是 vb6_ComGetIntProp(vb6_hwnd_uArr, L"Count"))。
    Test-CodegenNote "ctrlarr_member" @("$Tests\ve_units\Units.vbp") @(
        "vb6_CtrlArr_GetCount(&vb6_arr_uArr)",
        "vb6_CtrlArr_LBound(&vb6_arr_uArr)",
        "vb6_CtrlArr_UBound(&vb6_arr_uArr)") @(
        "vb6_ComGetIntProp(vb6_hwnd_uArr")

    # 账 #222/#226 的发码形状针: UC 控件数组的事件臂必须**每元素一套** thunk 与 sink, 并把设计期
    # Index 交给那枚共享处理器; 处理器原型全产物只许一份, 且按事件 ABI (ByVal) 发。
    # 三条 Absent 都是改前产物里真实存在的形状 (零形参声明 / 同名 thunk / 共享 sink 槽),
    # 任何一条回来这枚针就红 —— 实测 ucProgressCircular 那 25 条 C2198+C2084 就是这么来的。
    Test-CodegenNote "ucarr_evt_thunk_per_element" @("$Tests\ve_units\Units.vbp") @(
        "static void vb6_frmUnits_uArr_Hit(int16_t Index);",
        "vb6_frmUnits_evtThunk_uArr_Hit_1(void* handler) { vb6_frmUnits_uArr_Hit(1); }",
        "((vb6_cls_ucUnitPix*)vb6_UC_InstanceOf(vb6_CtrlArr_GetAt(&vb6_arr_uArr, 1)))->events = &_sink_uArr_1;",
        "vb6_ucUnitPix_ucHostClick") @(
        "static void vb6_frmUnits_uArr_Hit();",
        "_sink_uArr.onHit",
        "vb6_frmUnits_evtThunk_uArr_Hit(void* handler)")
    # 账 #222 的门 #350 回归 (charts_ucTreeMaps 两档 C2440) 的形状针: 事件形参的 C 类型
    # 三处必须同源 —— 回调 typedef / 容器侧处理器原型 / prelude 那枚 thunk。修法是把 prelude
    # 自带的第二张类型表撤掉、改问 mapTypeRef (见 check_uc_array_event_sites.ps1 的 E5)。
    # Absent 那条是**改前产物里真实存在**的形状, 表一回来它就红。
    Test-CodegenNote "ucevt_thunk_type_same_authority" @("$Tests\Charts 2020\ucTreeMaps\Proyecto1.vbp") @(
        "typedef void (*vb6_evt_ucTreeMaps_ItemClick_cb)(void* handler, vb6_VARIANT Key);",
        "static void vb6_Form2_evtThunk_ucTreeMaps1_ItemClick(void* handler, vb6_VARIANT a0) { vb6_Form2_ucTreeMaps1_ItemClick(a0); }") @(
        "static void vb6_Form2_evtThunk_ucTreeMaps1_ItemClick(void* handler, int32_t a0)")

    # 账 #228: 同一个 VB 类型写成两种拼法必须给出**同一种 C 类型**。库里限定的
    # `stdole.OLE_COLOR` 以前一路掉到 mapTypeRef 末尾的兜底 void*, 而裸名 OLE_COLOR 答
    # int32_t —— 同一枚 VBFlexGrid 事件 (.ctl 写裸名 / 容器写限定名) 于是发送侧交 4 字节、
    # 处理器收 8 字节指针。修完反过来还要钉住**不该折的不折**: StdFont 是真外部类型
    # (工程里没有同名符号), 两种拼法都得留 void* —— 只钉前一半的话, "把所有点号都剥掉"
    # 这种过折照样绿。
    Test-CodegenNote "varcmp_scalar_boxed" @("$Tests\test_varcmp_scalar.bas") @(
        "vb6_VariantFromValue(d)",
        "vb6_VariantFromValue(gD)",
        "vb6_VarCmpEq(&v, ") @(
        "vb6_VarCmpEq(&v, &d)",
        "vb6_VarCmpEq(&d, &v)",
        "vb6_VarCmpEq(&gV, &gD)",
        "vb6_VarCmpGt(&v, &d)",
        "vb6_VarCmpLt(&d, &v)")

    # 交接 §7.8 缺陷 A 的两头针: `Split(s, ",")(1)` 的外层括号是**对返回数组的下标**，
    # 不是内层 Split 的第 5 个实参。Needles 钉"外层下标落在内层调用之外"（绑定层），
    # Absent 钉修前那一条**8 实参**形状（实参个数）—— 两条都是拿改前 emit 逐字取回的，
    # 所以这枚针两头都能红。第三条 Absent 是同族的 `Array(...)(i)` 不许并进 ArrayCreate。
    Test-CodegenNote "split_result_subscript" @("$Tests\test_split_result_subscript.bas") @(
        'VB6_SA_AT(BSTR, vb6_Split(vb6_BSTR_FromStr(L"a,b,c"), vb6_BSTR_FromStr(L","), -1, 0), 1)',
        'VB6_SA_AT(BSTR, vb6_Split(vb6_BSTR_FromStr(L"x,y"), vb6_BSTR_FromStr(L","), -1, 0), 0)',
        'VB6_SA_AT(vb6_VARIANT, _arr_0, 1)') @(
        'vb6_Split(vb6_BSTR_FromStr(L"a,b,c"), vb6_BSTR_FromStr(L","), -1, 0, 1',
        'vb6_Split(vb6_BSTR_FromStr(L"x,y"), vb6_BSTR_FromStr(L","), -1, 0, 0',
        '-1, 0, 1, NULL',
        '_arr_0(1)')

    # 交接 §7.8 缺陷 B 的两头针: 同名内置 + 显式 Declare ⇒ Declare 赢（存在性 + 形参表 +
    # Lib/Alias 三件齐）。Absent 钉的就是修前落进内置出口的那一形（3 个实参 ⇒ C2197）。
    # 紧接着那条对照针证明**真内置站点没有被顺带改掉**：没有 Declare 的
    # `GetObject(, "Excel.Application")` 必须继续走 vb6_GetObject。
    Test-CodegenNote "declare_shadows_builtin" @("$Tests\test_declare_shadows_builtin.bas") @(
        # 第九十六刀：`Len(<整枚 UDT>)` 已按真机口径折成常量（Σ成员，定长串按 N），
        # BITMAP 全是有宽成员 ⇒ 24（= 原来的 sizeof(bmp)，数值不变，只是不再写 sizeof）。
        "vb6_lwa_GetObjectA(0L, ((int32_t)24), (void*)&(bmp))") @(
        "vb6_GetObject(")
    Test-CodegenNote "getobject_builtin_kept" @("$Tests\test_p24_04b\test_getobject.bas") @(
        "vb6_GetObject(0L, ")

    # 账 #248 的发码形状针: 浮点→整数目标的**四条来路**都必须穿那一份取整出口 ——
    # 变量源 / 字面量源 / 除法表达式源 / **Single 变量源** (最后这一条以前连溢出检查都进不
    # 去: cgenIntBits(Single)=32 与 Long 目标"装得下"就放过，截得更彻底)。必须不出现的那几条
    # 就是改之前的形状本身 (拿 BASE 那台 emit 逐条验过都在)，所以这枚针两头都能红。
    #
    # 账 #261 把同一枚针推到**目标侧**: 成员 (Long / Integer / Byte 三档)、本模块数组元素
    # (静态 / 动态)、数组元素的字段 —— 六形在改前都是裸赋值 (右边那份浮点直接进整数槽)，
    # 下面那六条 Absent 就是 BASE emit 里逐字节取回的原始形状，所以这一半也是两头红的。
    Test-CodegenNote "f2lng_round" @("$Tests\test_f2lng.bas") @(
        "l = vb6_ChkLong(vb6_FltToLng(d));",
        "l = vb6_ChkLong(vb6_FltToLng(s));",
        "l = vb6_ChkLong(vb6_FltToLng(vb6_Num_Div((double)(7), (double)(2))));",
        "i = vb6_ChkInt(vb6_FltToLng(6.7300000000000004));",
        "r.Px = vb6_ChkLong(vb6_FltToLng(6.7300000000000004));",
        # C30-10 第四十六刀: 这条里的 `(4 * 1) + 3` 两侧都是 Integer 档 ⇒ 发码改成
        # 每一步 `vb6_ChkInt(...)`（VB6 的 Integer ⊕ Integer 仍是 Integer、越界即错误 6）。
        # 钉的是**取整出口没变**（`vb6_FltToLng` / `vb6_ChkInt` 那层原样），只跟发码形状。
        "r.Pi = vb6_ChkInt(vb6_FltToLng(vb6_Num_Div((double)(vb6_ChkInt((int32_t)(vb6_ChkInt((int32_t)(4) * (int32_t)(1))) + (int32_t)(3))), (double)(4))));",
        "r.Pb = vb6_ChkByte(vb6_FltToLng(6.7300000000000004));",
        "VB6_SA_AT(int32_t, arr, 0) = vb6_ChkLong(vb6_FltToLng(6.7300000000000004));",
        "VB6_SA_AT(uint8_t, bArr, 1) = vb6_ChkByte(vb6_FltToLng(6.7300000000000004));",
        "VB6_SA_AT(vb6_type_RectF2L, ur, 0).Px = vb6_ChkLong(vb6_FltToLng(6.7300000000000004));",
        # F2L27 的那道闸: 空下标是**整体数组赋值** (Fix 170)，发的是数组描述符指针而不是元素值。
        # 这一条必须保持裸形 —— 给它套上标量检查 = rev36 那枚 error 6 换一条入口 (实测漏闸时
        # test_array.bas EXIT=0x00000006、四条 wa-* 判据整片不打印)。
        "dst2 = vb6_ArrayAssign1D(dst2, src2);",
        # F2L29/30 那一格 (账 #261 的自伤负控): 成员数组的**整体赋值**左边是描述符指针。
        # 只把 `Data() As Byte` 的元素档当档位来认 ⇒ 给它套上 ChkByte = VbQRCodegen 的
        # Project1 启动期 error 6 (BUILD-RC=0 而进程自己弹 Unhandled VB6 Error #6)。
        "p.Nums = vb6_ArrayAssign1D(p.Nums, src3);",
        # F2L28/31/32 这三格（账 #261 留的边界、账 #262 落地那天一起翻）：成员数组的**元素**
        # 现在和别的窄槽同一条出口 —— 6.73 存进 Byte 元素得 7，而 `Grid(0, 1)` 与 `Grid(0, 0)`
        # 是两个格子（#262 之前它们是一格，那条取整针根本分不开"会舍"和"会并"）。
        # 反过来，成员数组的**整体**赋值仍必须裸形（见上面那两条 Absent）。
        "p.Pixels[0] = vb6_ChkByte(vb6_FltToLng(6.7300000000000004));",
        "p.Grid[1][0] = vb6_ChkByte(vb6_FltToLng(6.7300000000000004));",
        "p.Grid[0][0] = vb6_ChkByte(vb6_FltToLng(2.3999999999999999));") @(
        "vb6_ChkLong(d);",
        "vb6_ChkLong(s);",
        "vb6_ChkLong(vb6_Num_Div",
        "vb6_ChkInt(6.7300000000000004);",
        "r.Px = 6.7300000000000004;",
        "r.Pb = 6.7300000000000004;",
        "VB6_SA_AT(int32_t, arr, 0) = 6.7300000000000004;",
        "VB6_SA_AT(uint8_t, bArr, 1) = 6.7300000000000004;",
        "VB6_SA_AT(vb6_type_RectF2L, ur, 0).Px = 6.7300000000000004;",
        "dst2 = vb6_ChkLong(vb6_ArrayAssign1D(dst2, src2));",
        "p.Nums = vb6_ChkLong(vb6_ArrayAssign1D(p.Nums, src3));",
        # 账 #262 之前那三形的残留必须一个不剩: 元素裸存 (截断)、多维被折成一格、结构体少维。
        # `uint8_t Grid[2];` 与 `p.Grid[0] = 6.73…` 都是**整串**比 (结尾的 `;` 不一样)，
        # 所以它们不会误伤 `Grid[2][2]` / `Grid[1][0]` 那两条正确形。
        "p.Pixels[0] = 6.7300000000000004;",
        "p.Grid[0] = 6.7300000000000004;",
        "uint8_t Grid[2];")

    # 账 #262 + #263 的发码形状针（两头都钉）。真流量 = Charts 2020 LabelPlus 的 GDI+ 色彩矩阵
    # `M(0 To 4, 0 To 4) As Single` —— 以前那枚结构体只有 20 字节而 GDI+ 从里面读 100 字节。
    Test-CodegenNote "memdim_layout" @("$Tests\test_memdim.bas") @(
        # 布局: 每维自己折一档，几维就几层括号 (步长归 C 算，不留第二份"每行几格"的表)。
        "int32_t M[4][4];", "float K[3][5];", "int32_t T[4][3][2];", "BSTR S[3][2];",
        # 两条下标路（obj.M(i, j) 与 With 里的 .M(i, j)）都问同一个出口，必须答同一串下标。
        # 账 #477: 列主序 ⇒ `M(0,1)` 是 `M[1][0]`、`T(0,0,3)` 是 `T[3][0][0]`。
        "m.M[1][0] = 11;", "m.M[2][0] = 22;", "s.K[2][1] = 222;", "t.T[3][0][0] = 3;",
        "_vb6_with_0->M[2][0] = 77;", "g_m.M[1][0] = 44;",
        'w.S[1][0] = vb6_BSTR_FromStr(L"ab");',
        # 账 #263: 含所有权元素的定长成员数组逐格走扁平元素指针 —— 先声明 _i 才用它，
        # 格数由 C 按元素类型算，与秩无关。
        "int32_t _i; int32_t _n = (int32_t)(sizeof(d->S) / sizeof(*_dp));") @(
        # 旧折法的三种残留: 少一维的结构体、少一层括号的下标，以及那句把 _i 用在它自己
        # 那条声明里的 sizeof —— 那正是 #263 的 C2065（BASE 实测一条 error 就编不过）。
        "int32_t M[4];", "float K[5];", "BSTR S[2];",
        "m.M[0] = 11;", "m.M[1] = 22;", "_vb6_with_0->M[2] = 77;",
        "sizeof(d->S[_i])", "d->S[_i]")


    # 账 #232② + 账 #224⑤: 窗体绘图家族的发码形状针 —— 语料里那一族的**每一条**都必须
    # 落在 RTL 真出口上，一条都不许留在 COM 兜底里（兜底对一枚 HWND 发 Invoke = 编得过、
    # 链接过、跑起来一笔不画，正是本线踩过四次的同一味）。Absent 面把整条兜底钉死：
    # 这一份产物里压根不该出现针对窗体槽的 ComCall / ComGetObjectProp，也不该出现 ComCallObject。
    Test-CodegenNote "form_canvas_family" @("$Tests\fdraw\FDemo.vbp") @(
        "vb6_ControlCls((void*)vb6_hwnd_FDForm); /* Form.Cls */",
        "vb6_ControlPrint((void*)vb6_hwnd_FDForm,",
        "vb6_Form_Print(vb6_hwnd_FDForm",
        "vb6_Form_PSet((void*)vb6_hwnd_FDForm",
        "vb6_ControlTextHeight((void*)vb6_hwnd_FDForm") @(
        "vb6_ComCall(vb6_hwnd_FDForm",
        "vb6_ComGetObjectProp(vb6_hwnd_FDForm",
        "vb6_ComCallObject(")

    # 账 #232①: 同一批绘图动词**不带接收者**裸写（Cls / PSet (x, y)）。发码以前把裸名当"未定义的
    # 标识符"（VB3001）照原样发成一个 C 调用 —— 到 cl 那边是 C2065/隐式声明，到链接是 LNK2019
    # （实测基线编译器在同一份夹具上：`无法解析的外部函数 Cls（在 vb6_tmrF_Timer 中被引用）`）。
    # 修法在语义层：来这条通知时这个名字压根不是工程级符号 ⇒ 折成 `Me.<名>`，于是走上面那条
    # 已经收好的唯一出口。Absent 那两条是**基线产物里逐字存在**的形状（--emit-c 对同一份夹具，
    # 前后只差这两行），所以这一枚针真会红；VB3001 一条是语义层留下的疤，折完之后整份产物里
    # 一条都不该有。
    # 第四、五条钉的是折叠的**边界**：模块里自己写了 `Sub Point(x, y)` 时那枚过程该赢（VB6 的
    # 模块内作用域），无条件折就是"修一处静默、造一处调错函数"—— 产物里必须看见 `vb6_Point(...)`
    # 而压根看不见窗体那枚 `vb6_Form_Point`。（这一枚用 Point 而不是 Circle，因为下面
    # form_canvas_tail 那条针要拿裸写的 `Circle (x, y), r` 真画一个圆 —— 同名过程会把它吃掉。）
    Test-CodegenNote "form_canvas_bare" @("$Tests\fdraw\FDemo.vbp") @(
        "vb6_ControlCls((void*)vb6_hwnd_FDForm); /* Form.Cls */",
        "vb6_Form_PSet((void*)vb6_hwnd_FDForm, 0, 1, 170, 130, 0, 0); /* Form.PSet */",
        "vb6_Point((&(int32_t){7}), (&(int32_t){9}));") @(
        "Cls();",
        "PSet(170, 130);",
        "VB3001",
        "vb6_Form_Point((void*)vb6_hwnd_FDForm")

    # 账 #232③: 裸写动词**带尾巴**那一形。尾巴是 VB6 语法的一部分，不是第二个参数：
    #   `Circle (x, y), radius[, color...]`   `PSet (x, y), color`   `Line (x1,y1)-(x2,y2)[, color][, B|BF|F]`
    # 改前 parser 的那两趟吸收只认带接收者那一形（callee 必须是 MemberAccessExpr），于是裸写的
    # 尾巴漏到外层表达式：`Circle (20, 21), 22` 发成 `Circle(20, 21, vb6_VariantEmpty(), 22);`
    # （探针 `.build/b494_probe2/emit_new.txt` 里逐字存在的那条 BASE 产物 —— 半径看着在、
    # 其实位置错了，而且整条调用是个未声明的裸名），而 `Line (300, 40)-(300, 120)` 连解析都过不去
    # （基线台对这一份夹具直接 exit 1，三条 VB2001/VB2003/VB2002）。
    Test-CodegenNote "form_canvas_tail" @("$Tests\fdraw\FDemo.vbp") @(
        "vb6_Form_Circle((void*)vb6_hwnd_FDForm, 0, 1, 240, 90, 30, 0, 0, 0, 0, 0, 0, 0, 0); /* Form.Circle */",
        "vb6_Form_Line((void*)vb6_hwnd_FDForm, 0, 1, 300, 40, 0, 1, 300, 120, 0, 0, 0); /* Form.Line */",
        "vb6_Point((&(int32_t){7}), (&(int32_t){9}));") @(
        "vb6_VariantEmpty()",
        "Circle(240, 90")
    # 账 #232④: `Line -(x, y)` —— **起点省略**那一形。两件事一起钉，缺一件都过不去:
    #   (1) parser 必须把这一形收成一次调用。改前它在**语句分发层**就被拒 (parser_stmt.cpp
    #       的 `TokenKind::Line` 只把 `=` / `(` / `.` 交回调用路，`-` 落进 `Line Input`
    #       那一支 ⇒ VB2001)，随后 `-(460` 又被 Pratt 当中缀减法读 ⇒ 一串级联，整个工程
    #       exit 1 —— 这枚针的两条 needle 在改前那台上压根产不出来。
    #   (2) 第一对坐标必须带 has=0 交出去 (RTL 那一头 vb6forms_draw.c:201 见 has1==0 就取
    #       CurrentX/CurrentY)。发码侧以前是**按实参个数猜**的 (">= 4 就当起点也给")，
    #       而起点省略 + color + style 恰好也是 4 格 ⇒ `Line -(x, y), vbRed, BF` 的颜色与
    #       样式直接落进第二点的两格（实测发成 (…, 340, 80, 0, 1, 255, 5, …)）。现在起点
    #       给没给由 parser 记在 AST 上（canvasStartOmitted），发码侧读旗标不猜。
    # Absent 那一条钉死"错位"这一族形状：把给的两格当起点 ⇒ has=1 且第一格就是那两格。
    Test-CodegenNote "form_canvas_tail_start" @("$Tests\fdraw\FDemo.vbp") @(
        "vb6_Form_Line((void*)vb6_hwnd_FDForm, 0, 0, 0, 0, 0, 1, 120, 100, 0, 0, 0); /* Form.Line */",
        "vb6_Form_Line((void*)vb6_hwnd_FDForm, 0, 0, 0, 0, 0, 1, 120, 190, 0, 0, 0); /* Form.Line */") @(
        "vb6_Form_Line((void*)vb6_hwnd_FDForm, 0, 1, 120, 100",
        "vb6_Form_Line((void*)vb6_hwnd_FDForm, 0, 1, 120, 190")
    # 账 #232⑥: `Step` 前缀。改前这一族连解析都过不去, 所以这三条 needle 在改前那台上
    # **压根产不出来** (exit=1)。三枚分别钉三条码头: Form.PSet / Form.Line (两个 Step 前缀
    # 各一位) / PictureBox.Line。Absent 那两条钉死「旗标被写死成 0」—— 那一格编得过、跑得起、
    # 画到别处去, 正是本线反复栽的那味; pen 半 (FD30/31/32) 是它的运行期证人。
    Test-CodegenNote "form_canvas_step" @("$Tests\fdraw\FDemo.vbp") @(
        "vb6_Form_PSet((void*)vb6_hwnd_FDForm, 1, 1, 40, 30, 0, 0); /* Form.PSet */",
        "vb6_Form_Line((void*)vb6_hwnd_FDForm, 1, 1, 40, 0, 1, 1, 20, (-50), 0, 0, 0); /* Form.Line */",
        "vb6_ControlLine((void*)vb6_hwnd_picP, (int32_t)1, (int32_t)1, (double)10, (double)5, (int32_t)1, (int32_t)1, (double)20, (double)0, (int32_t)0, (int32_t)0, (int32_t)0); /* PictureBox.Line */") @(
        "vb6_Form_PSet((void*)vb6_hwnd_FDForm, 0, 1, 40, 30",
        "vb6_Form_Line((void*)vb6_hwnd_FDForm, 0, 1, 40, 0, 1, 1, 20")
    # 账 #278 §B113: `Load/Unload <窗体名>` 的实参站在**对象位**，不许折成默认属性。
    #   夹具里那枚没人调的 UsOwnNameProbe 写 `Unload FDForm`（VB6 里与 `Unload Me` 同义）。
    #   改前那一台在这一形里交的是 `vb6_GetControlText(vb6_hwnd_FDForm)`（Caption 的 BSTR）
    #   塞进 `vb6_UnloadForm` 的 void* 槽 ⇒ 两头钉：对象位的答案必须在、默认属性那一形不许回来。
    #   只认工程内窗体名（`Unload Picture1` 那种控件名不在本账范围，今天交什么继续交什么）。
    Test-CodegenNote "form_unload_ownname" @("$Tests\fdraw\FDemo.vbp") @(
        "vb6_UnloadForm(vb6_hwnd_FDForm);") @(
        "vb6_UnloadForm(vb6_GetControlText(vb6_hwnd_FDForm)")
    # 账 #305 §B227: 画布动词**不写括号**那一形 (`Me.Scale` / 裸 `Scale` = 复位坐标系)。
    # 改前这一形走的是语句码头 (parser 对行尾无参数的成员调用交 CallStmt(callee=MemberAccessExpr)),
    # 而那条码头的画布闸门写死成 `cls` / `print` 两个字面量 ⇒ `Scale` 没人接,
    # 落到 vb6_ComCall(hwnd, L"Scale", NULL, 0) —— 假 IDispatch, 运行期 no-op。
    # 四种写法现在必须**逐字同形**: 带坐标两枚 (has=1) 与不写括号两枚 (has=0, 全零)。
    # Absent 那一条钉死"退回 COM 兜底" —— 那一形编得过、链接过、跑起来一声不响,
    # 不能靠编译判据抓, 只能钉生成串 (运行期证人是 FD33/FD34)。
    Test-CodegenNote "form_canvas_parenless" @("$Tests\fdraw\FDemo.vbp") @(
        "vb6_Form_Scale((void*)vb6_hwnd_FDForm, 1, 10, 20, 100, 100); /* Form.Scale */",
        "vb6_Form_Scale((void*)vb6_hwnd_FDForm, 0, 0, 0, 0, 0); /* Form.Scale */",
        "vb6_Form_Scale((void*)vb6_hwnd_FDForm, 1, 30, 40, 200, 200); /* Form.Scale */") @(
        'vb6_ComCall(vb6_hwnd_FDForm, L"Scale"')


    Test-CodegenNote "alias_type_spelling_same_ctype" @("$Tests\test_alias_spellings.bas") @(
        "void vb6_BareColor(int32_t c);",
        "void vb6_QualColor(int32_t c);",
        "void vb6_BareFont(void* f);",
        "void vb6_QualFont(void* f);") @(
        "void vb6_QualColor(void* c)",
        "void vb6_BareFont(int32_t f)")

    # 账 #305 第二百六十七刀: **库前缀不是类型名的一部分**。语义层那条「首两字母 = vb ⇒ 枚举 ⇒ Long」
    # 的启发式看不见点, 而有些库自己的名字就以 vb 开头 —— `VBRUN.` 是 ComCtls 那套 OCX 的类型库名。
    # 实测靶工程 D:\vb_yqt4qPac\ComCtlsDemo 写 `Public Property Get ContainedControls() As
    # VBRUN.ContainedControls`（CoolBar.ctl:2879 与 :1073）⇒ 整串吃这一条 ⇒ Long ⇒ 那 13 枚属性
    # getter 的 C 返回档成 int32_t, 而它们交回的是 RTL 的 void* 集合地址（= 一枚 singleton 指针）⇒
    # **x64 把指针折成 32 位** ⇒ 「按指针比身份」那一问认不出 ⇒ 落进 IDispatch 通道, For Each 拿野值
    # 调 GetIDsOfNames ⇒ 起窗期未处理 AV（0xC000041D, 整条链在子类化窗口过程 = 内核模式回调里）。
    # 前五条针两头钉: 裸写与限定写必须同一答案（void*）, 改前那一形（int32_t）不许回来;
    # 后两条钉的是**顺序** —— 按整串的规则（`*Enum` ⇒ Long、`MSDATASRC.*` ⇒ String）必须仍走在
    # leaf 重问之前: 把那一问提到前头就把 Fix 160-G 的 String 折成 Unknown, VBFlexGrid.ctl:2030
    # 那格 C2440 会复发。改前/改后同一夹具的发码差 = 5 行（针脚 2 + 返回槽 2 + 定义 1）,
    # 其余四条针一字未动; 承面与读数见台账行 5024/5025。
    Test-CodegenNote "alias_lib_prefix_not_scalar" @("$Tests\test_alias_spellings.bas") @(
        "void* vb6_BareCollEnum(void);",
        "void* vb6_QualCollEnum(void);",
        "void vb6_TakeQualColl(void* c);",
        "int32_t vb6_QualSheetEnum(void);",
        "BSTR vb6_QualDataMember(void);") @(
        "int32_t vb6_QualCollEnum(",
        "void vb6_TakeQualColl(int32_t c)",
        "void* vb6_QualSheetEnum(",
        "void* vb6_QualDataMember(")

    # 账 #305 第二百六十九刀: `With <本类的一枚 Function>` —— 裸名进不了任何「按名登记」的名册
    # (那些表记的是变量/形参/字段, 这一格是个**过程**), 于是分类落 Unknown → 行尾兜底 COMObject
    # → 体内每一发成员调用发成 vb6_ComCall(_vb6_with_N, L"…"), 而 _vb6_with_N 是裸的
    # vb6_cls_<类>* —— 拿结构体指针当 IDispatch 问 ⇒ 每一档静默不落地。实证 = 靶工程
    # ComCtlsDemo 的 LvwListSubItem.cls:89/103/125/135/142 那五块 `With ShadowListView`
    # (:33 `Private Function ShadowListView() As ListView`), x86 运行期名册 7040 次空转
    # (台账行 5026); 同一条 VB 写在体外 (LvwListItem.cls:133) 发的一直是直调
    # vb6_ListView_FListItemVerify(...) ⇒ 同一事实两形两答。
    # 这一枚针钉的就是**两形同归**: 体内 (q1) 与体外 (q2) 都走 vb6_WithMemberHost_ScaleFactor
    # 那一发直调, With 临时量是类指针而不是 void*, 晚绑定出口一行都不许出现。
    # 两条 Absent 是反面证人 (BASE 编译器跑同一夹具两头数过: 各 1 在场 / 修后各 0):
    # 「void* _vb6_with_0 =」就是改前那一形; 「vb6_ComCall」用**裸词干**才咬得住 ——
    # 改前那一发实际是 vb6_ComCallDouble(...) (按返回档改名的兄弟), 写成
    # "vb6_ComCall(_vb6_with_0" 在改前也数不到 1, 那一条就成了一条永远不会红的死针。
    Test-CodegenNote "with_same_class_fn_calls_direct" @("$Tests\test_with_member_call.cls") @(
        "vb6_cls_WithMemberHost* _vb6_with_0 = (vb6_cls_WithMemberHost*)",
        "q1 = vb6_WithMemberHost_ScaleFactor((void*)_vb6_with_0, 3.0);",
        "q2 = vb6_WithMemberHost_ScaleFactor(") @(
        "vb6_ComCall",
        "void* _vb6_with_0 =")

    # 账 §56.40 (C2440 VARIANT 族): 「Variant 表达式 → 具体型」的读腿。
    # 夹具两个 .cls (不进形状门清单, 所以这一刀不改 emit-manifest):
    #   VbUdtField   —— UDT 字段声明为 Variant, 读进 String/Double/Long
    #   VbVariantOps —— 类方法返回 Variant, 进 Like / Mod / ^ / ParamArray / 形参
    # 改前这一族**一律不拆箱**: 整只 vb6_VARIANT 结构体直接递给 BSTR / double /
    # int32_t 形参 = C2440 (PhotoDemon pdDictionary.c 239/248、
    # Evaluator.c 474/494/514、pdSpinner.c 919、TextSupport.c 357/370/386/398、
    # toolpanel_TextBasic.c 1811)。
    # 三条 Absent 是反面证人 (改前 BASE 的读数, 两头都数过): 裸 BSTR 赋值 /
    # 裸 (int32_t)() 强转 / 没拆箱的 Like 操作数。
    Test-CodegenNote "variant_unbox_shapes" @("$Tests\pd_variant_unbox\VbUdtField.cls",
                                              "$Tests\pd_variant_unbox\VbVariantOps.cls") @(
        # 第七十三刀 (§B221): 同一格改走严格出口 (Variant 右值 ⇒ .Null 报 94 且目标不变)
        "vb6_BSTR_AssignFromVariant(&s, VB6_SA_AT(vb6_type_VbEntry, me->m_Entries, 0).dItem)",
        "vb6_BSTR_AssignFromVariant(&vb6_ret_ReadToReturnString, VB6_SA_AT(vb6_type_VbEntry, me->m_Entries, 0).dItem)",
        # 第七十六刀 (§B224): Double 目标改走「Null ⇒ 94 且目标不变」的严格出口
        "vb6_Dbl_AssignFromVariant(&d, VB6_SA_AT(vb6_type_VbEntry, me->m_Entries, 0).dItem);",
        "l = vb6_ChkLong(vb6_VariantToLong(VB6_SA_AT(vb6_type_VbEntry, me->m_Entries, 0).dItem));",
        # §11.262 (第二百八十刀): Variant 操作数的 Like 改走 Null 感知入口 —— 拆箱（CStr 宽口径）
        # 从发码站搬进了 RTL 的 vb6_LikeNullV，所以这一针从 `vb6_LikeX(vb6_VariantToString(`
        # 换成新形状。旧针在 b19aa8d5 首跑就红（[CODEGEN-NOTE] variant_unbox_shapes missing）；
        # 口径没改宽：Absent 里「裸 vb6_Like( + 未拆箱操作数」仍然钉着（vb6_LikeNullV 收的是
        # vb6_VARIANT，自己调 vb6_CStrStrict，C2440 族不会回来）。
        "vb6_LikeNullV(vb6_VbVariantOps_GetS(",
        "vb6_Num_Mod(vb6_VariantToLong(",
        "vb6_Pow(vb6_VariantToDouble(",
        "vb6_PA_SetLong(_pa_1, 0, vb6_VariantToLong(") @(
        "vb6_BSTR_Assign(&s, VB6_SA_AT(",
        "vb6_Num_Mod((int32_t)(",
        "vb6_Like(vb6_VbVariantOps_GetS(")

    # 账 #305 第二百七十一刀: VB6 的 out-param 惯用写法是「把**本过程的返回变量**当实参递出去」——
    # 实证 = 靶工程 Common/Common.bas:1017 `Public Function CloneOLEFont(ByVal Font As IFont)
    # As StdFont / If Not Font Is Nothing Then Font.Clone CloneOLEFont`。返回槽在 C 里叫
    # vb6_ret_<过程名>, 不进 knownObjectVars_/knownTypedComVars_ 那两张按名表 ⇒ 这一形以前退化成
    # 按值打包 vb6_ComPackObject(vb6_ret_CloneOLEFont): callee 写不进调用者的槽 ⇒ **返回恒 NULL**
    # ⇒ 下游 13 处 `TempFont.Bold/Underline = True` 全打在虚空里 (ListView 分组表头 / StatusBar
    # 面板 / LinkLabel 的下划线字体与正文同形)。
    # 夹具 K271.vbp 带 stdole2.tlb 的 Reference= (类型库那一条 FUNCDESC 签名是这一问的权威来源,
    # 语料里 tests/asm/*.vbp 早已同款引用), 两枚过程 = 同一句话写在两种槽上:
    #   ① 返回槽 (CloneByReturnSlot) ② 普通局部 (CloneByLocalVar)。两条 Present 钉「两形同归同一个
    # 打包器」, 一条 Absent 钉「按值降级那一形不许回来」(它就是改前 BASE 的读数, 两头都数过:
    # BASE = missing=1 unexpected=1 / 修后 = 0/0)。局部那一臂是**存量证人**: 它在 BASE 上就已经绿,
    # 所以它不是负控, 只是防本刀把站点改窄。
    Test-CodegenNote "com_byref_outparam_return_slot" @("$Tests\combyref271\K271.vbp") @(
        "vb6_ComPackObjectRef((void**)&vb6_ret_CloneByReturnSlot)",
        "vb6_ComPackObjectRef((void**)&g)") @(
        "vb6_ComPackObject(vb6_ret_CloneByReturnSlot)")

    # 第二百七十三刀: 同一站点的**运行期**那一腿 (发码针看不见写回有没有落地)。
    # Clone 在 stdole2.tlb 里是 method + 一枚 [out] 参, 而发码把这一发当语句发、
    # 返回值就地丢弃 ⇒ 结果只可能从实参那枚 VT_DISPATCH|VT_BYREF 回到调用方槽。
    # 改前实测 (门 #963 那台编译器 + 靶工程留的 stderr): 十发全 vt=0、槽恒 0 ⇒ 两枚都 True。
    # aliased 那一枚钉的是「Clone 交回的不是接收者自己」(VB6 = 独立副本, 调用方随后往副本写 Bold)。
    Test-Vbp "com_byref_clone_font" "$Tests\combyref271\K271.vbp" @(
        "K271:no-slot=False",
        "K271:local-slot=False",
        "K271:aliased=False",
        "K271-DONE",
        "K276:normal-weight-400=True",
        "K276:height-measured=True",
        "K276:face-M=True",
        "K276:bold-weight-700=True",
        "K276:underlined=True",
        "K276:face-still-M=True",
        "K276:height-trunc=True",
        "K276-DONE")


    # ai/028 V2 的发码形状: 插值必须** literally ** 发成手写的 & CStr() / Format$ 形状 ——
    # 注意第二枚读数挑的是 vb6_CStrLong (按实参类型改发专用 CStr), 这正是"降级成真 AST"
    # 才继承得到的东西 (计划书 R2/R3 的实测面)。
    # de67e089 之后 vb6_Format 走 VB 完整 4 形 (expr, fmt, fdow, fwoy), 2 参 VB 调用
    # 会补 `, 1, 1` (vbSunday / vbFirstJan1) —— 与 VBFlexGrid.ctl:20425 的
    # `Format$(Text, Col.Format, vbUseSystemDayOfWeek, vbUseSystem)` 共用一张签名, 否则
    # cl 19.51 C2197 too many args。这里第二枚针一起带四参尾巴, 才与 emit 对齐。
    # 账 #468 §B164: 拼接站**自己**放掉左操作数（那一枚左操作数是「整枚就是一个 owned BSTR 档的 mint」
    #   ⇒ 那一站的发法从 Concat 变成 ConcatFree：值一个字没变，只是那一枚终于有人放了）⇒ 这几针随刀改钉。
    Test-EmitcShape "ri_emitc_shape" @("$Tests\test_interp.bas") @(
        'vb6_BSTR_ConcatFree(vb6_BSTR_FromStr(L"n="), vb6_CStrLong(n))',
        'vb6_Format(vb6_VariantLong(n), vb6_BSTR_FromStr(L"#,##0"), 1, 1)')
    Test-EmitcShape "rs_emitc_shape" @("$Tests\test_rawstr.bas") @(
        'vb6_BSTR_FromStr(L"line1\r\nline2")',
        '#define RS_CONST (vb6_BSTR_FromStr(L"k1\r\nk2 = \"v\""))',
        'vb6_BSTR_FromStr(L"\u59D3\u540D: \u5F20\u4E09\r\n\u5907\u6CE8: \"vip\"")',
        'vb6_BSTR_FromStr(L"C:\\note\\{x}\\n")')

    # 账 #174: 属性页里裸名 `SelectedControls(i)` 必须走宿主内建那张表 (cgen_expr_ident_builtin.inc 的
    # kPropertyPageHostMembers)，发射成 RTL 出口 vb6_PropertyPage_SelectedControls(...)。
    # 钉这一格的理由不是「值对不对」，而是 **发射成裸名 = 隐式函数声明**：cl 只给 C4013
    # 「未定义；假设外部返回 int」就编过，而 x86 cdecl 的 double 返回值放在 ST0 —— 调用方
    # 按 int 取值就**永不弹 x87 栈**，八次之后栈满，之后任何浮点取值得 QNaN（账 #173 的
    # Charts 2020 启动即 error 6「Overflow」就是这么炸的，见 vb6com_internal.h 那条注释）。
    # 发射面单文件就能验，所以用 emitc 形状针而不是运行产物。**红侧实测过**：基线编译器
    # 编同一份 .pag 发射 `= SelectedControls(0);` 且没有这根针。
    Test-EmitcShape "pp_selctrl_hostmember" @("$Tests\Charts 2020\LabelPlus\PropPagLP.pag") @(
        'vb6_PropertyPage_SelectedControls(0)')

    # B07a positive guard: a base class in another module resolves and stays silent.
    if (Test-Path "$Tests\cls_neg\ci_pos_base.cls") {
        Test-SyntaxMulti "ci_pos_pair" @("$Tests\cls_neg\ci_pos_base.cls", "$Tests\cls_neg\ci_pos_derived.cls")
    }
    # ai/022 B08c (Protected access from outside the class family): the three out-of-family
    # shapes below must be rejected at the call site, while in-family access (a base-typed
    # variable used from the derived class, and from the declaring class itself) stays silent.
    $protNeg = @(
        @("ci_n21_prot_field_write", "ci_n21_base.cls", "ci_n21_stranger.cls"),
        @("ci_n22_prot_sub_stdmod", "ci_n22_base.cls", "ci_n22_outsider.bas"),
        @("ci_n23_prot_property_get", "ci_n23_base.cls", "ci_n23_stranger.cls")
    )
    foreach ($c in $protNeg) {
        $a = "$Tests\cls_neg\" + $c[1]
        $b = "$Tests\cls_neg\" + $c[2]
        if ((Test-Path $a) -and (Test-Path $b)) {
            Test-SyntaxFailMulti $c[0] @($a, $b) "is Protected"
        } else {
            Write-Host "  [SYNTAX-FAIL] $($c[0]) ... SKIP (missing case files)" -ForegroundColor DarkGray
        }
    }
    if (Test-Path "$Tests\cls_neg\ci_pos2_base.cls") {
        Test-SyntaxMulti "ci_pos2_prot_in_family" @("$Tests\cls_neg\ci_pos2_base.cls", "$Tests\cls_neg\ci_pos2_derived.cls")
    }
    # ai/022 B08e-6 (class-vtable dispatch map, codegen stage): the three shapes below carry a
    # call inside the receiver, so a virtual call there would need the receiver twice. Sites 12
    # and 10 used to compile and bind statically to the base body; they now report VB3027. Site
    # 8 already reported it through the priority-2 dispatcher -- pinned here so a refactor
    # cannot lose it. Site 9's receiver is a plain return variable, so it must still compile.
    $cgenVirtNeg = @(
        @("ci_n24_chain_receiver", "ci_n24", "cannot be dispatched in this build"),
        @("ci_n25_prop_chain_receiver", "ci_n25", "cannot be dispatched in this build"),
        @("ci_n26_prop_receiver", "ci_n26", "cannot be dispatched in this build"),
        # ai/022 B09: `MyBase` where there is no base class, and `MyBase.<name>` the base face
        # does not have -> VB3028. Both used to compile into an undefined `vb6_MyBase_<name>`.
        @("ci_n27_mybase_no_inherits", "ci_n27", "has no Inherits clause"),
        @("ci_n28_mybase_no_such_member", "ci_n28", "has no such member")
    )
    foreach ($c in $cgenVirtNeg) {
        $a = "$Tests\cls_neg\" + $c[1] + "_base.cls"
        $b = "$Tests\cls_neg\" + $c[1] + "_derived.cls"
        if ((Test-Path $a) -and (Test-Path $b)) {
            Test-CompileFail $c[0] @($a, $b) $c[2]
        } else {
            Write-Host "  [COMPILE-FAIL] $($c[0]) ... SKIP (missing case files)" -ForegroundColor DarkGray
        }
    }
    if (Test-Path "$Tests\cls_neg\ci_pos3_base.cls") {
        Test-CodegenOk "ci_pos3_retval_receiver" @("$Tests\cls_neg\ci_pos3_base.cls", "$Tests\cls_neg\ci_pos3_derived.cls")
    }
    Write-Host ""
    
    # --- 生成环境检查与汇总 (冒烟+语法+VBP+run 计数) ---
    Write-Host "--- Preprocessor Tests ---" -ForegroundColor Yellow
    
    # T0 拆分: pp 系列全部移入 tests_github\t0_cases\, 跨目录引用
    $ppTests = @(
        "$GHTests\test_preprocess.bas",
        "$GHTests\test_pp_minimal.bas",
        "$GHTests\test_pp2.bas", "$GHTests\test_pp3.bas", "$GHTests\test_pp4.bas", "$GHTests\test_pp5.bas",
        "$GHTests\test_pp6.bas", "$GHTests\test_pp7.bas", "$GHTests\test_pp8.bas", "$GHTests\test_pp9.bas",
        "$GHTests\test_pp10.bas", "$GHTests\test_pp11.bas", "$GHTests\test_pp12.bas", "$GHTests\test_pp13.bas",
        "$GHTests\test_pp14.bas", "$GHTests\test_pp15.bas", "$GHTests\test_pp16.bas", "$GHTests\test_pp17.bas",
        "$GHTests\test_pp18.bas"
    )

    foreach ($t in $ppTests) {
        $path = $t
        if (Test-Path $path) {
            $name = [System.IO.Path]::GetFileNameWithoutExtension($t)
            Test-Syntax $name $path
        }
    }
    Write-Host ""
}

# ai/023 S01: package/project-reference hard checks (diagnostics only, no codegen).
# Negatives ride --syntax-only (stage-0 checks fire before the pipeline); positives
# build+run the host to prove the checks don't break a normal build (D7: warnings
# never reject a build).
if ($Category -in @("all", "pkg")) {
    Write-Host "--- Package Reference Tests (ai/023 S01) ---" -ForegroundColor Yellow
    Test-VbpFail "pkg_n01_not_found"    "$Tests\pkg_neg\n01_not_found.vbp"    "package not found in any search root"
    Test-VbpFail "pkg_n02_escape_name"  "$Tests\pkg_neg\n02_escape_name.vbp"  "package name contains path characters"
    Test-VbpFail "pkg_n03_conflict"     "$Tests\pkg_neg\n03_conflict.vbp"     "package name conflicts with project name"
    Test-VbpFail "pkg_n04_bad_manifest" "$Tests\pkg_neg\n04_bad_manifest.vbp" "unknown key in [C3Package]"
    Test-VbpFail "pkg_n05_name_mismatch" "$Tests\pkg_neg\n05_name_mismatch.vbp" "manifest Name mismatch"
    # ai/023 S02: package source loading — a package module may not collide with a
    # host module name (checked at load time, before the pipeline).
    Test-VbpFail "pkg_n06_module_conflict" "$Tests\pkg_neg\n06_module_conflict.vbp" "package module name conflicts with host module"
    if (Test-Path "$Tests\pkg_pos\p01_ok.vbp") {
        Test-Vbp "pkg_p01_ok" "$Tests\pkg_pos\p01_ok.vbp" @("PKG-S01:OK")
    }
    if (Test-Path "$Tests\pkg_pos\p02_missing_file_warn.vbp") {
        Test-Vbp "pkg_p02_missing_file_warn" "$Tests\pkg_pos\p02_missing_file_warn.vbp" @("PKG-S01:OK")
    }
    # ai/023 S02: host calls a package Function and Property Get across modules.
    if (Test-Path "$Tests\pkg_xmod\pkg_xmod_ok.vbp") {
        Test-Vbp "pkg_s02_xmod" "$Tests\pkg_xmod\pkg_xmod_ok.vbp" @("PKG-XMOD:42", "PKG-XMOD:XM")
    }
    # ai/023 S03: package export boundary — Friend member invisible to host (VB7006),
    # visible again with manifest Friend=True.
    if (Test-Path "$Tests\pkg_xmod\friend_bad.vbp") {
        Test-VbpBuildFail "pkg_s03_friend_blocked" "$Tests\pkg_xmod\friend_bad.vbp" "is not exported by package"
    }
    if (Test-Path "$Tests\pkg_xmod\friend_open_ok.vbp") {
        Test-Vbp "pkg_s03_friend_open" "$Tests\pkg_xmod\friend_open_ok.vbp" @("PKG-FRIEND-OK")
    }
    # ai/023 S04: class modules across the package boundary. An exported class binds
    # statically (PKG-C1 = New + method + property); a class the manifest does not
    # export must be a hard VB7006 error, not a silent late-bound COM fallback
    # (codegen emits vb6_NewObject(L"Cls") when the class symbol is missing).
    if (Test-Path "$Tests\pkg_cls\cls_ok.vbp") {
        Test-Vbp "pkg_s04_cls_ok" "$Tests\pkg_cls\cls_ok.vbp" @("PKG-C1:42")
    }
    if (Test-Path "$Tests\pkg_cls\cls_neg.vbp") {
        Test-VbpBuildFail "pkg_s04_cls_blocked" "$Tests\pkg_cls\cls_neg.vbp" "does not export it"
    }
    if (Test-Path "$Tests\pkg_cls\dimonly.vbp") {
        # `Dim x As Cls` alone (no New) must also be rejected — otherwise the type
        # silently degrades to Object/void*.
        Test-VbpBuildFail "pkg_s04_cls_dim_only" "$Tests\pkg_cls\dimonly.vbp" "does not export it"
    }
    # ai/084a M3: member-level Friend boundary on exported package classes —
    # obj.<Friend member> from the host is a hard 7008 unless the manifest
    # declares Friend=True (same-package / package-to-package stay unrestricted).
    if (Test-Path "$Tests\pkg_cls\cls_friend_obj_bad.vbp") {
        Test-VbpBuildFail "acc_m3_pkg_friend_obj_blocked" "$Tests\pkg_cls\cls_friend_obj_bad.vbp" "Friend"
    }
    if (Test-Path "$Tests\pkg_cls\cls_friend_obj_open_ok.vbp") {
        Test-Vbp "acc_m3_pkg_friend_obj_open" "$Tests\pkg_cls\cls_friend_obj_open_ok.vbp" @("FR-OPEN:12")
    }
    if (Test-Path "$Tests\pkg_cls\samepkg_ok.vbp") {        # Same-package module uses the non-exported class: must NOT be blocked.
        Test-Vbp "pkg_s04_cls_same_package" "$Tests\pkg_cls\samepkg_ok.vbp" @("PKG-C3:OK")
    }
    # ai/023 S05: per-file sha1/size verification. Clean package = no warning;
    # tampered byte = warning VB7007 and build CONTINUES (D7 校验不拒收);
    # --check-packages prints resolution read-only (OK / MISMATCH) and exits.
    if (Test-Path "$Tests\pkg_chk\chk_ok.vbp") {
        Test-Vbp "pkg_s05_chk_ok" "$Tests\pkg_chk\chk_ok.vbp" @("PKG-S05:55")
        Test-CliOk "pkg_s05_check_packages_ok" @('"' + "$Tests\pkg_chk\chk_ok.vbp" + '"', "--check-packages") "sha1=OK"
    }
    if (Test-Path "$Tests\pkg_chk\tamper.vbp") {
        Test-VbpWarn "pkg_s05_tamper_warn_builds" "$Tests\pkg_chk\tamper.vbp" "hash mismatch"
        Test-CliOk "pkg_s05_check_packages_tampered" @('"' + "$Tests\pkg_chk\tamper.vbp" + '"', "--check-packages") "sha1=MISMATCH"
    }
    # ai/023 S06: pack -> unpack roundtrip must be byte-identical.
    if (Test-Path "$Tests\pkg_chk\packages\ChkPkg-1.0\package.c3d") {
        Test-PackRoundtrip "pkg_s06_pack_roundtrip" "$Tests\pkg_chk\packages\ChkPkg-1.0"
    }
    Write-Host ""
}

# ai/084a M1/M2: class member access levels. Positives prove same-class (Me. /
# other instance), Friend-same-project and inherited-Private-field access stay
# legal; the negative proves Private proc access from outside the class is a
# hard 3028 (previously a silent C2129 at MSVC stage).
if ($Category -in @("all", "acc")) {
    Write-Host "--- Member Access Level Tests (ai/084a M1/M2) ---" -ForegroundColor Yellow
    if (Test-Path "$Tests\acc\acc_ok.vbp") {
        Test-Vbp "acc_m2_ok" "$Tests\acc\acc_ok.vbp" @("ACC-USE:6", "ACC-OK")
    }
    if (Test-Path "$Tests\acc\acc_fam.vbp") {
        Test-Vbp "acc_m2_family_field" "$Tests\acc\acc_fam.vbp" @("ACC-FAM:3")
    }
    if (Test-Path "$Tests\acc\acc_neg.vbp") {
        Test-VbpBuildFail "acc_m2_private_blocked" "$Tests\acc\acc_neg.vbp" "Private"
    }
    # ai/084a: Protected — family-internal access (Me. and obj.) stays legal, a
    # stranger reaching a Protected member is a hard 3023 (placeholder now landed).
    if (Test-Path "$Tests\acc\acc_prot_ok.vbp") {
        Test-Vbp "acc_prot_family_ok" "$Tests\acc\acc_prot_ok.vbp" @("PROT:fam")
    }
    if (Test-Path "$Tests\acc\acc_prot_neg.vbp") {
        Test-VbpBuildFail "acc_prot_stranger_blocked" "$Tests\acc\acc_prot_neg.vbp" "Protected"
    }
    Write-Host ""
}

# =============================================
# ctor: ai/084c 类构造函数 — 带参 (New Cls(args) → _NewParams) 与无参 (Class_Initialize)
# =============================================
if ($Category -in @("all", "ctor")) {
    Write-Host "--- ctor (ai/084c class constructors) ---" -ForegroundColor Yellow
    if (Test-Path "$Tests\ctor\ctor_ok.vbp") {
        Test-Vbp "ctor_ok" "$Tests\ctor\ctor_ok.vbp" @("amt:42", "CNT:7")
    }
    if (Test-Path "$Tests\ctor\ctor_neg.vbp") {
        Test-VbpBuildFail "ctor_neg_arity" "$Tests\ctor\ctor_neg.vbp" "3035"
    }
    if (Test-Path "$Tests\ctor\ctor_neg2.vbp") {
        Test-VbpBuildFail "ctor_neg2_no_params" "$Tests\ctor\ctor_neg2.vbp" "3035"
    }
    Write-Host ""
}

# =============================================
# asm: ai/vb-asm-extension-spec — Asm 块完整形态
#   x64: 生成 .asm → ml64 → 链接 (基本块/ByRef/Naked/自动保存/Clobber/单行)
#   x86: __asm{} 内联块 (同一份语法换后端)
#   混排 (项2/项3): Asm 片段与 VB 语句混排 + 片段内引用 VB 局部变量
#   负例: 3037 (类方法里的 Asm) / 3036 (x86 <Naked> 引用参数) / 2012 (<Naked> 修饰非过程) /
#         2014 (Clobber 参数非字符串) / 3040 ([X] 解析不到) / 3041 (x64 引用 >4 个变量)
# =============================================
if ($Category -in @("all", "asm")) {
    Write-Host "--- Asm Block Tests (ai/vb-asm-extension-spec) ---" -ForegroundColor Yellow
    if (Test-Path "$Tests\asm\asm_ok.vbp") {
        Test-Vbp "asm_ok" "$Tests\asm\asm_ok.vbp" @(
            "ASM-ADD:42", "ASM-ATOMIC-OLD:10", "ASM-ATOMIC-NEW:15",
            "ASM-KEEP-RBX:37", "ASM-CLOBBER:12", "ASM-NAKED:100", "ASM-ONELINE:1234",
            # 项4 x64 浮点 (XMM0/xmm1 + xmm0 返回) / 项5 x64 栈传参 (shadow space 之后) /
            # 项6 x64 int64 返回 (RAX) —— 见 spec §12.1/12.2
            "ASM-DBL:3.75", "ASM-SUM6:21", "ASM-BIG64:4000000000", "ASM-DONE")
    }
    if (Test-Path "$Tests\asm\asm_x86.vbp") {
        Test-Vbp "asm_x86_inline" "$Tests\asm\asm_x86.vbp" @(
            "X86-ADD:42", "X86-KEEP-EBX:37", "X86-CLOBBER:12",
            "X86-NAKED:5", "X86-ONELINE:1234",
            # 项4 x86 浮点返回 (ST0 → fstp) / 项5 x86 全栈参数按名解析 /
            # 项6 x86 int64 返回 (EDX:EAX + [Function+4]) —— 见 spec §12.1/12.3
            "X86-DBL:3.75", "X86-SUM5:15", "X86-BIG:4000000000",
            "X86-MAKE64:4294967297", "X86-DONE") -Arch "x86"
    }
    # --- 项2/项3 混排 + 片段引用 VB 局部变量 (spec §12.5) ---
    if (Test-Path "$Tests\asm\asm_mixed_basic.vbp") {
        # 最小混排: 片段 + 一条 VB 语句; VB 语句覆盖片段写的返回值
        Test-Vbp "asm_mixed_basic" "$Tests\asm\asm_mixed_basic.vbp" @("MIXED:1")
    }
    if (Test-Path "$Tests\asm\asm_mixed.vbp") {
        # x64: 片段降级为独立 MASM 过程, 变量以地址传入 ([X] → [rcx])
        #   局部变量读写 / 多片段 / ByRef 参数 / [Function] / callee-saved 自动保存 /
        #   Clobber / [X+4] 偏移形态
        Test-Vbp "asm_mixed_x64" "$Tests\asm\asm_mixed.vbp" @(
            "MIX-ACC:175", "MIX-TWO:22", "MIX-BUMP:15", "MIX-RET:42",
            "MIX-KEEP-RBX:80", "MIX-CLOBBER:11", "MIX-OFFSET:4294967297",
            "MIX-GLOBAL:1005", "MIX-DONE")
    }
    if (Test-Path "$Tests\asm\asm_mixed_x86.vbp") {
        # x86: 片段就地发 __asm{} 内联块, [X] 按名解析 (ByRef 参数经本地副本对齐 x64 语义);
        #      另加一例引用 5 个变量 (x86 无 4 个上限)
        Test-Vbp "asm_mixed_x86_inline" "$Tests\asm\asm_mixed_x86.vbp" @(
            "XMIX-ACC:175", "XMIX-TWO:22", "XMIX-BUMP:15", "XMIX-RET:42",
            "XMIX-KEEP-EBX:80", "XMIX-CLOBBER:11", "XMIX-OFFSET:4294967297",
            "XMIX-SUMMIX:1006", "XMIX-GLOBAL:1005", "XMIX-DONE") -Arch "x86"
    }
    if (Test-Path "$Tests\asm\asm_mixed_neg.vbp") {
        # 3040: [X] 既不是寄存器也不是可见的 VB 变量 (两个架构都触发)
        # 3041: x64 单个片段引用 >4 个 VB 变量 (x64 专属, 见下)
        Test-VbpBuildFail "asm_mixed_neg_unresolved_ref" "$Tests\asm\asm_mixed_neg.vbp" "3040"
    }
    if (Test-Path "$Tests\asm\asm_mixed_neg.vbp") {
        # 3041 只在 x64 出现 (x86 名字解析走栈帧, 不占参数寄存器)
        $script:total++
        Write-Host -NoNewline "  [VBP-BUILD-FAIL] asm_mixed_neg_ref_limit ... "
        $result = & cmd /c ('"' + $C3 + '" "' + "$Tests\asm\asm_mixed_neg.vbp" + '" --output-dir "' + $OutDir + '" 2>&1')
        $text = (($result | Out-String) -replace '\s+', ' ')
        if ($LASTEXITCODE -ne 0 -and $text.Contains("3041")) {
            $script:pass++
            Write-Host "PASS" -ForegroundColor Green
        } else {
            $script:fail++
            Write-Host "FAIL" -ForegroundColor Red
            Write-Host "  expected failing build containing: 3041" -ForegroundColor DarkGray
            if ($Verbose) { Write-Host $text }
        }
    }
    if (Test-Path "$Tests\asm\asm_alias_neg.vbp") {
        # 项1: cmpxchg/mul 的隐含累加器与指针/基址同族 (RAX/EAX) → 3042
        # (实测的静默死循环/段错误, 现在编译期拦住)
        Test-VbpBuildFail "asm_neg_accum_alias" "$Tests\asm\asm_alias_neg.vbp" "3042"
    }
    if (Test-Path "$Tests\asm\asm_alias_x86_neg.vbp") {
        # 同上, x86 内联块 (Test-VbpBuildFail 不带自定义参数, 就地内联判据)
        $script:total++
        Write-Host -NoNewline "  [VBP-BUILD-FAIL] asm_neg_accum_alias_x86 ... "
        $result = & cmd /c ('"' + $C3 + '" "' + "$Tests\asm\asm_alias_x86_neg.vbp" + '" --arch x86 --output-dir "' + $OutDir + '" 2>&1')
        $text = (($result | Out-String) -replace '\s+', ' ')
        if ($text -match "3042") { $script:passed++; Write-Host "PASS" -ForegroundColor Green }
        else { $script:failed++; Write-Host "FAIL (expected 3042)" -ForegroundColor Red }
    }
    if (Test-Path "$Tests\asm\asm_width_neg.vbp") {
        # 宽度不一致 (mov rax, edx) → 3038 (宽度校验前移, 不再漏到 ml64 的 A2022)
        Test-VbpBuildFail "asm_neg_operand_width" "$Tests\asm\asm_width_neg.vbp" "3038"
    }
    if (Test-Path "$Tests\asm\asm_cls_neg.vbp") {
        # 类方法里的 Asm 块 → 3037 (v2 边界: 只支持标准模块过程)
        Test-VbpBuildFail "asm_neg_class_method" "$Tests\asm\asm_cls_neg.vbp" "3037"
    }
    if (Test-Path "$Tests\asm\asm_attr_neg.vbp") {
        Test-VbpBuildFail "asm_neg_naked_on_nonproc" "$Tests\asm\asm_attr_neg.vbp" "2012"
        Test-VbpBuildFail "asm_neg_clobber_nonstring" "$Tests\asm\asm_attr_neg.vbp" "2014"
    }
    if (Test-Path "$Tests\asm\asm_x86_neg.vbp") {
        # x86 负例需要额外 --arch x86, Test-VbpBuildFail 不带自定义参数, 就地内联同款判据
        $script:total++
        Write-Host -NoNewline "  [VBP-BUILD-FAIL] asm_x86_neg ... "
        $result = & cmd /c ('"' + $C3 + '" "' + "$Tests\asm\asm_x86_neg.vbp" + '" --arch x86 --output-dir "' + $OutDir + '" 2>&1')
        $text = (($result | Out-String) -replace '\s+', ' ')
        if ($LASTEXITCODE -ne 0 -and $text.Contains("3036")) {
            $script:pass++
            Write-Host "PASS" -ForegroundColor Green
        } else {
            $script:fail++
            Write-Host "FAIL" -ForegroundColor Red
            Write-Host "  expected failing build containing: 3036" -ForegroundColor DarkGray
            if ($Verbose) { Write-Host $text }
        }
    }
    Write-Host ""
}

# =============================================
# 若需调试单用例, 可设置 \$Verbose 后调用 Test-Run/Test-Compile/Test-Gui 子函数
# =============================================
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  Results: PASS=$script:pass FAIL=$script:fail SKIP=$script:skip TOTAL=$script:total" -ForegroundColor $(if ($script:fail -gt 0) { "Red" } else { "Green" })
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# 退出码口径: 0 = 全 PASS/SKIP 之外无异常; 1 = 有 FAIL; **2 = 只有 SKIP、没有 FAIL**。
# 2 是给"资产缺失"这一种情形用的 (本批: Codejock 类型库): 既不许把缺资产当 PASS 混过去,
# 也不许把 CI 染红 —— .github/workflows/ci.yml 的 run 步骤见到 2 只出 ::warning:: 并 exit 0
# (与 Baseline (M1) 的 exit 2 口径一致)。SKIP 之外还有 FAIL 时仍是 1, 不进这条通道。
if ($script:fail -gt 0) { exit 1 } elseif ($script:skip -gt 0) { exit 2 } else { exit 0 }
