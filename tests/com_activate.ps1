# ============================================================
# ai/022 B17: 外部激活用例（run_tests.ps1 用 `. $PSScriptRoot\com_activate.ps1` 引入）
#
# B13–B16 四格把 DLL 那条对外管线验到了"进程内真客户端"（disp_probe 不查注册表）与"库里的
# 形状"（tlb_slots）。**没有一个真注册客户碰过它**：CreateObject 走注册表、早绑定客户按库里
# 的 oVft 直调 —— 这两条路此前只在本机临时产物上被探针模拟过。本文件的两个助手就是那条外部
# 通路：`tests\tools\com_act_probe.c` 自己调 DllRegisterServer，然后
#   ① 按 CLSID `CoCreateInstance` 拿 IDispatch（= CreateObject 走的那条路）+ 按名调用公有成员；
#   ② 按**接口 IID** `CoCreateInstance` 拿薄指针 + 按库里 oVft 直调契约槽；
#   ③ 反注册后三类键（CLSID / ProgID / TypeLib）都不许留 —— 用例要能重复跑、不脏机器。
# 第二个助手把"另一个进程才是被测客户"那半接上：探针只做注册/反注册，
# 中间跑一个 C3 编译出来的客户 EXE（`tests\cc_dll_client\`，CreateObject + 晚绑定调用）。
#
# 为什么注册能免管理员跑：写的是 HKCR，非管理员被 Windows 重定向到 HKCU\Software\Classes；
# 反注册走同一个入口（`DllUnregisterServer`），两边对称。
# ============================================================

function Get-ComActProbeExe {
    param([string]$Arch = "")     # "" = 默认(x64) | x86
    $src = Join-Path $Tests "tools\com_act_probe.c"
    $name = "com_act_probe.exe"
    if ($Arch -eq "x86") { $name = "com_act_probe_x86.exe" }
    $exe = Join-Path $OutDir $name
    if ((Test-Path $exe) -and ((Get-Item $src).LastWriteTime -le (Get-Item $exe).LastWriteTime)) { return $exe }
    $prev = (Get-Location).Path
    Set-Location $OutDir          # cl 把 .obj 落在当前目录，跟着产物走就不会脏工作树
    if ($Arch -eq "x86") {
        # LIB 顺序坑：$env:LIB 是 x64 在前，x86 链接会挑走 x64 的 ole32.lib（LNK4272）⇒ 临时换掉
        $cl = Join-Path $msvc.BinX86 "cl.exe"
        $savedLib = $env:LIB
        $env:LIB = $msvc.LibX86
        & $cl /nologo /W3 /O1 /utf-8 $src /Fe:$exe /link ole32.lib oleaut32.lib advapi32.lib *> $null
        $env:LIB = $savedLib
    } else {
        & cl /nologo /W3 /O1 /utf-8 $src /Fe:$exe /link ole32.lib oleaut32.lib advapi32.lib *> $null
    }
    Set-Location $prev
    if (-not (Test-Path $exe)) { return $null }
    return $exe
}

# 编译 DLL 工程, 返回 DLL 路径（外部激活的靶子）。失败返回 $null。
function Build-ComActDll {
    param([string]$VbpFile, [string]$DllName, [string]$Arch = "")
    $c3args = @($VbpFile, "--output-dir", $OutDir)
    if ($Arch) { $c3args = @($VbpFile, "--arch", $Arch, "--output-dir", $OutDir) }
    $out = & $C3 @c3args 2>&1
    if ($LASTEXITCODE -ne 0) { return @{ Dll = $null; Log = ($out | Out-String) } }
    $dll = Join-Path $OutDir "$DllName.dll"
    if (-not (Test-Path $dll)) { return @{ Dll = $null; Log = "no dll: $dll" } }
    return @{ Dll = $dll; Log = ($out | Out-String) }
}

function Test-ComActivate {
    param(
        [string]$Name,
        [string]$VbpFile,
        [string]$DllName,             # 产出 DLL 的文件名主体（= 工程输出名）
        [string]$Clsid,               # 带花括号
        [string]$ProgId,
        [string]$IfaceIid,            # 新式接口的 IID
        [string[]]$Needles,
        [string[]]$Absent = @(),
        [string]$Arch = ""            # "" = 默认(x64) | x86
    )
    # vbp 分片: 本片不跑这例 (闸门在 run_tests.ps1 里定义)。
    if (-not (Enter-VbpShard)) { return }
    $script:total++
    Write-Host -NoNewline "  [COMACT] $Name ... "

    $built = Build-ComActDll -VbpFile $VbpFile -DllName $DllName -Arch $Arch
    if (-not $built.Dll) {
        $script:fail++
        Write-Host "FAIL (compile)" -ForegroundColor Red
        if ($Verbose) { Write-Host $built.Log }
        return
    }
    $probe = Get-ComActProbeExe $Arch
    if (-not $probe) {
        $script:fail++
        Write-Host "FAIL (no probe $Arch)" -ForegroundColor Red
        return
    }
    $text = ((& $probe $built.Dll $Clsid $ProgId $IfaceIid) | Out-String)
    $flat = $text -replace '\s+', ' '

    $detail = @()
    foreach ($n in $Needles) { if (-not $flat.Contains($n)) { $detail += "missing: $n" } }
    foreach ($a in $Absent)  { if ($flat.Contains($a))     { $detail += "unexpected: $a" } }
    if ($detail.Count -eq 0) {
        $script:pass++
        Write-Host "PASS (registered, activated, cleaned up)" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        if ($Verbose) { foreach ($d in $detail) { Write-Host "        $d" -ForegroundColor DarkGray } }
        else { Write-Host ("        " + ($detail -join '; ')) -ForegroundColor DarkGray }
        Write-Host ("        " + $flat.Trim()) -ForegroundColor DarkGray
    }
}

function Test-ComActivateClient {
    param(
        [string]$Name,
        [string]$VbpFile,
        [string]$DllName,
        [string]$Clsid,
        [string]$ProgId,
        [string]$ClientVbp,           # 客户 EXE 工程（不引用 DLL, 走真实注册表链路）
        [string[]]$Needles,
        [string]$Arch = ""
    )
    # vbp 分片: 本片不跑这例 (闸门在 run_tests.ps1 里定义)。
    if (-not (Enter-VbpShard)) { return }
    $script:total++
    Write-Host -NoNewline "  [COMACT] $Name ... "

    $built = Build-ComActDll -VbpFile $VbpFile -DllName $DllName -Arch $Arch
    if (-not $built.Dll) {
        $script:fail++
        Write-Host "FAIL (compile dll)" -ForegroundColor Red
        if ($Verbose) { Write-Host $built.Log }
        return
    }
    $probe = Get-ComActProbeExe $Arch
    if (-not $probe) {
        $script:fail++
        Write-Host "FAIL (no probe $Arch)" -ForegroundColor Red
        return
    }

    $c3args = @($ClientVbp, "--output-dir", $OutDir)
    if ($Arch) { $c3args = @($ClientVbp, "--arch", $Arch, "--output-dir", $OutDir) }
    $clientLog = & $C3 @c3args 2>&1
    $clientExe = Join-Path $OutDir ([System.IO.Path]::GetFileNameWithoutExtension($ClientVbp) + ".exe")
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path $clientExe)) {
        $script:fail++
        Write-Host "FAIL (compile client)" -ForegroundColor Red
        if ($Verbose) { Write-Host ($clientLog | Out-String) }
        return
    }

    # 注册 -> 跑客户 -> 反注册: 中间那步失败也必须走到反注册, 否则机器上留键
    $detail = @()
    $clientOut = @()
    try {
        $regText = ((& $probe $built.Dll $Clsid $ProgId "reg") | Out-String)
        if (-not ($regText -replace '\s+', ' ').Contains("REGSVR hr=0x00000000")) {
            $detail += "register failed: $($regText.Trim())"
        } else {
            $run = Invoke-TestExe -ExePath $clientExe -WorkDir $OutDir -Name ([System.IO.Path]::GetFileNameWithoutExtension($ClientVbp))
            $clientOut = $run.Output
            if (-not $run.Ok) { $detail += "client run error: $($run.Detail)" }
            # #44: 客户进程"跑了却一条输出都没有"是这类红最难查的一种 —— 退出码/通道/
            # 原始字节一律进 detail, 免得只看到"missing: xxx"三行却不知道进程发生了什么。
            # (实证: 宿主把 Remove-Item 换成 fail-closed 版本时, 客户一次都没被启动,
            #  detail 里原先连异常痕迹都没有。)
            if ($clientOut.Count -eq 0 -or $run.ExitCode -ne 0) {
                $rawOut = Join-Path $OutDir "$([System.IO.Path]::GetFileNameWithoutExtension($ClientVbp)).out"
                $rawErr = Join-Path $OutDir "$([System.IO.Path]::GetFileNameWithoutExtension($ClientVbp)).err"
                $snip = "out=<no file>"
                if (Test-Path $rawOut) { $snip = "out=[$(((Get-Content $rawOut -Raw) -replace '\s+',' ').Trim())]" }
                if (Test-Path $rawErr) { $snip += " err=[$(((Get-Content $rawErr -Raw) -replace '\s+',' ').Trim())]" }
                $detail += "client silent: exit=$($run.ExitCode) via=$($run.Detail) lines=$($clientOut.Count) $snip"
            }
        }
    } finally {
        $unregText = ((& $probe $built.Dll $Clsid $ProgId "unreg") | Out-String)
        $unregFlat = $unregText -replace '\s+', ' '
        foreach ($needle in @("UNREGSVR hr=0x00000000", "CLEAN_CLSID=gone", "CLEAN_PROGID=gone", "CLEAN_TYPELIB=gone")) {
            if (-not $unregFlat.Contains($needle)) { $detail += "cleanup: missing $needle" }
        }
    }

    $joined = ($clientOut -join "`n")
    foreach ($n in $Needles) { if (-not $joined.Contains($n)) { $detail += "missing: $n" } }

    if ($detail.Count -eq 0) {
        $script:pass++
        Write-Host "PASS (external CreateObject client + cleanup)" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        if ($Verbose) { foreach ($d in $detail) { Write-Host "        $d" -ForegroundColor DarkGray } }
        else { Write-Host ("        " + ($detail -join '; ')) -ForegroundColor DarkGray }
    }
}

# ============================================================
# 账 #305 第51刀 (blade-451): typelib 纯 vtable sink 的 headless 假 server 验证。
#
# 账 #305 第50刀把 typelib 纯 vtable 接口 (Implements IVBWebView2*) 做成能被外部
# server 按真 IID QI 命中的薄 vtable, 并发出 B3d 转调 (raw COM Invoke -> VB 成员)。
# 之前只能靠真 WebView2Loader 观察, 但那条路卡在 loader 自己的 Evergreen 运行时发现
# (C3 进程里查错 EdgeUpdate 客户端 GUID → 80070002), 属 SDK/运行时侧, 与桥无关, 端到端
# 观察被挡。本用例用**自己写的原生假 server**绕开 WebView2Loader: 拿桥交出的规范薄指针
# → QI 真 IID {4E8A3389-...} → 调 Invoke 槽 → 断言 VB _Invoke 真的跑了 (m_nInvoke=1,
# 比 [C3_INVOKE] trace 更硬) + refcount 平衡。环境无关、可进 CI。
#
#   靶子: tests\b451_tv_sink\ (B451Tv.vbp, cSink.cls, mod451.bas, VBWebView2Impl.tlb)
#   宿主: tests\tools\b451host.c (+ .def, 导出 undecorated FakeSrv=_FakeSrv@4)
#   接线: mod451.bas 里 Declare Sub FakeSrv(... (x As IVB...Handler)) 触发账#305第50刀
#         路1 的 类实例→sink 薄指针转换 (与 WebView2 把 oHandler 交出去完全同源)。
# ============================================================
function Test-B451TypelibSinkServer {
    param(
        [string]$Vbp,                      # 靶子 .vbp (调用点给字面路径, 供 vbp_fixture_census 认账)
        [string]$Name = "b451_tv_sink_headless",
        [string]$Arch = "x86")
    if (-not (Enter-VbpShard)) { return }
    $script:total++
    Write-Host -NoNewline "  [TVSINK] $Name ... "

    $fx      = Split-Path -Parent $Vbp
    $tlb     = Join-Path $fx "VBWebView2Impl.tlb"
    $vbp     = $Vbp
    $hostSrc = Join-Path $Tests "tools\b451host.c"
    $hostDef = Join-Path $Tests "tools\b451host.def"
    $hostDll = Join-Path $OutDir "b451host.dll"

    # 1) 原生假 server 编成 x86 DLL, 落在 $OutDir (与被测 exe 同目录, 供 di 加载)
    $cl = Join-Path $msvc.BinX86 "cl.exe"
    $prevLoc = (Get-Location).Path; Set-Location $OutDir
    $savedInc = $env:INCLUDE; $savedLib = $env:LIB
    $env:INCLUDE = $msvc.Include; $env:LIB = $msvc.LibX86
    & $cl /nologo /W3 /O1 /utf-8 $hostSrc /Fe:$hostDll /link /DEF:$hostDef *> $null
    $env:INCLUDE = $savedInc; $env:LIB = $savedLib
    Set-Location $prevLoc
    if (-not (Test-Path $hostDll)) {
        $script:fail++; Write-Host "FAIL (no host dll)" -ForegroundColor Red; return
    }

    # 2) 编靶子 exe (x86 + --typelib, 显式 typelib 才会建 typelibSinks_)
    $bld = & $C3 $vbp --arch $Arch --typelib $tlb --output-dir $OutDir 2>&1
    $exe = Join-Path $OutDir "B451Tv.exe"
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path $exe)) {
        $script:fail++; Write-Host "FAIL (compile)" -ForegroundColor Red
        if ($Verbose) { ($bld | Out-String) | Write-Host }
        return
    }

    # 3) 带 C3_QI_TRACE 跑, 收 stdout + stderr
    $oF = Join-Path $OutDir "b451.out"; $eF = Join-Path $OutDir "b451.err"
    Remove-Item $oF, $eF -EA SilentlyContinue
    $env:C3_QI_TRACE = "1"
    try {
        $p = Start-Process -FilePath $exe -WorkingDirectory $OutDir -PassThru `
                -RedirectStandardOutput $oF -RedirectStandardError $eF
        $p.WaitForExit(30000) | Out-Null
        if (-not $p.HasExited) { Stop-Process -Id $p.Id -Force -EA SilentlyContinue }
    } finally {
        Remove-Item Env:\C3_QI_TRACE -EA SilentlyContinue
    }
    $text = (((Get-Content $oF -EA SilentlyContinue) + (Get-Content $eF -EA SilentlyContinue)) -join "`n")
    $flat = $text -replace '\s+', ' '

    $needles = @(
        "THIN=OK",
        "QI_HR=0x00000000",
        "same=yes",
        "delta=1",
        "INVOKED=1",
        "[C3_INVOKE] IVBWebView2CreateEnvironmentCompletedHandler -> vb6_cSink_IVBWebView2CreateEnvironmentCompletedHandler_Invoke")
    $detail = @()
    foreach ($n in $needles) { if (-not $flat.Contains($n)) { $detail += "missing: $n" } }
    if ($detail.Count -eq 0) {
        $script:pass++
        Write-Host "PASS (real-IID QI + Invoke trans-call into VB + refcount balanced)" -ForegroundColor Green
    } else {
        $script:fail++
        Write-Host "FAIL" -ForegroundColor Red
        if ($Verbose) { foreach ($d in $detail) { Write-Host "        $d" -ForegroundColor DarkGray } }
        else { Write-Host ("        " + ($detail -join '; ')) -ForegroundColor DarkGray }
    }
}

# ============================================================
# 账 #305 第61刀 (blade-461): VB6 原生 CY (8 字节定点 i64) 跨 vtable 边界。
#   探针取证: ai/probes/currency_byref_abi (VB6Mini 真机: 本地/ByVal/ByRef/
#   接口 vtable 四种位置 Currency 全是 scaled i64 => 槽 ABI 是 i64*, 非 double*)。
#   (A) b461_vtbl_cur_byref: .cls 接口 Implements 类 -> ObjPtr(o As ICur) 交 v6t
#       组合表 shadow; 原生 host 按 (int, CY*) / (CY, CY*) 调槽 7/8, trampoline
#       须 vb6_CurrencyUnscale 进桩、vb6_CurrencyScale 出桩写回。
#   (B) b461_tv_cur_sink: typelib 纯 vtable sink (M3 [in] long + [in,out] CY*;
#       propget Amt CY retval; S4 [in] CY + [in,out] CY*)。Declare 交规范薄指针,
#       host 驱动桩槽, 断言桩侧 raw ABI = int64_t / int64_t* + 折进折出 + CY retval
#       经 vb6_CurrencyScale 交回。
#   修前两处槽都发 double/double* (§12#2/§13.10 残留): host 的整数值位形被按
#   IEEE-754 误读, 回写也把 caller 的 i64 写脏。b451/b458 两靶同函数族零改动
#   (WebView2 族无 CY 成员), 由 GA 全绿兜底。
# ============================================================
function Test-B461VtblCurByref {
    param(
        [string]$Vbp = "$Tests\b461_vtbl_cur_byref\B461V.vbp",
        [string]$Name = "b461_v6t_cur_byref",
        [string]$Arch = "x86")
    if (-not (Enter-VbpShard)) { return }
    $script:total++
    Write-Host -NoNewline "  [V6TCY] $Name ... "

    $hostSrc = Join-Path $Tests "tools\b461host.c"
    $hostDef = Join-Path $Tests "tools\b461host.def"
    $hostDll = Join-Path $OutDir "b461host.dll"

    $cl = Join-Path $msvc.BinX86 "cl.exe"
    $prevLoc = (Get-Location).Path; Set-Location $OutDir
    $savedInc = $env:INCLUDE; $savedLib = $env:LIB
    $env:INCLUDE = $msvc.Include; $env:LIB = $msvc.LibX86
    & $cl /nologo /W3 /O1 /utf-8 $hostSrc /Fe:$hostDll /link /DEF:$hostDef *> $null
    $env:INCLUDE = $savedInc; $env:LIB = $savedLib
    Set-Location $prevLoc
    if (-not (Test-Path $hostDll)) {
        $script:fail++; Write-Host "FAIL (no host dll)" -ForegroundColor Red; return
    }

    $bld = & $C3 $Vbp --arch $Arch --output-dir $OutDir 2>&1
    $exe = Join-Path $OutDir "B461V.exe"
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path $exe)) {
        $script:fail++; Write-Host "FAIL (compile)" -ForegroundColor Red
        if ($Verbose) { ($bld | Out-String) | Write-Host }
        return
    }

    $oF = Join-Path $OutDir "b461.out"; $eF = Join-Path $OutDir "b461.err"
    Remove-Item $oF, $eF -EA SilentlyContinue
    $p = Start-Process -FilePath $exe -WorkingDirectory $OutDir -PassThru `
            -RedirectStandardOutput $oF -RedirectStandardError $eF
    $p.WaitForExit(30000) | Out-Null
    if (-not $p.HasExited) { Stop-Process -Id $p.Id -Force -EA SilentlyContinue }
    $text = (((Get-Content $oF -EA SilentlyContinue) + (Get-Content $eF -EA SilentlyContinue)) -join "`n")
    $flat = $text -replace '\s+', ' '

    $needles = @("VBV=6", "PTR=OK", "REF_DELTA=1", "M3_OUT=180000", "M4_OUT=125000", "N=3")
    $detail = @()
    foreach ($n in $needles) { if (-not $flat.Contains($n)) { $detail += "missing: $n" } }
    if ($detail.Count -eq 0) {
        $script:pass++
        Write-Host "PASS (ByRef CY through v6t slot: unscale-in + scale write-back)" -ForegroundColor Green
    } else {
        $script:fail++; Write-Host "FAIL" -ForegroundColor Red
        if ($Verbose) { foreach ($d in $detail) { Write-Host "        $d" -ForegroundColor DarkGray } }
        else { Write-Host ("        " + ($detail -join '; ')) -ForegroundColor DarkGray }
    }
}

function Test-B461SinkCur {
    param(
        [string]$Vbp = "$Tests\b461_tv_cur_sink\B461S.vbp",
        [string]$Name = "b461_tv_cur_sink",
        [string]$Arch = "x86")
    if (-not (Enter-VbpShard)) { return }
    $script:total++
    Write-Host -NoNewline "  [TVCY] $Name ... "

    $fx      = Split-Path -Parent $Vbp
    $tlb     = Join-Path $fx "b461_sink.tlb"
    $hostSrc = Join-Path $Tests "tools\b461shost.c"
    $hostDef = Join-Path $Tests "tools\b461shost.def"
    $hostDll = Join-Path $OutDir "b461shost.dll"

    $cl = Join-Path $msvc.BinX86 "cl.exe"
    $prevLoc = (Get-Location).Path; Set-Location $OutDir
    $savedInc = $env:INCLUDE; $savedLib = $env:LIB
    $env:INCLUDE = $msvc.Include; $env:LIB = $msvc.LibX86
    & $cl /nologo /W3 /O1 /utf-8 $hostSrc /Fe:$hostDll /link /DEF:$hostDef oleaut32.lib ole32.lib *> $null
    $env:INCLUDE = $savedInc; $env:LIB = $savedLib
    Set-Location $prevLoc
    if (-not (Test-Path $hostDll)) {
        $script:fail++; Write-Host "FAIL (no host dll)" -ForegroundColor Red; return
    }

    $bld = & $C3 $Vbp --arch $Arch --typelib $tlb --output-dir $OutDir 2>&1
    $exe = Join-Path $OutDir "B461S.exe"
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path $exe)) {
        $script:fail++; Write-Host "FAIL (compile)" -ForegroundColor Red
        if ($Verbose) { ($bld | Out-String) | Write-Host }
        return
    }

    $oF = Join-Path $OutDir "b461s.out"; $eF = Join-Path $OutDir "b461s.err"
    Remove-Item $oF, $eF -EA SilentlyContinue
    $p = Start-Process -FilePath $exe -WorkingDirectory $OutDir -PassThru `
            -RedirectStandardOutput $oF -RedirectStandardError $eF
    $p.WaitForExit(30000) | Out-Null
    if (-not $p.HasExited) { Stop-Process -Id $p.Id -Force -EA SilentlyContinue }
    $text = (((Get-Content $oF -EA SilentlyContinue) + (Get-Content $eF -EA SilentlyContinue)) -join "`n")
    $flat = $text -replace '\s+', ' '

    $needles = @("THIN=OK", "QI_HR=0x00000000", "same=yes", "REF_DELTA=1",
                 "M3_OUT=180000", "AMT_OUT=72500", "S4_OUT=125000",
                 "VR_WRITE=1", "VB_HR=0x00000000", "PA_HR=0x00000000",
                 "SNAP=2.5|102", "SUNK=OK")
    $detail = @()
    foreach ($n in $needles) { if (-not $flat.Contains($n)) { $detail += "missing: $n" } }
    if ($detail.Count -eq 0) {
        $script:pass++
        Write-Host "PASS (typelib-sink CY slots: int64 raw ABI + unscale/scale folding + CY retval)" -ForegroundColor Green
    } else {
        $script:fail++; Write-Host "FAIL" -ForegroundColor Red
        if ($Verbose) { foreach ($d in $detail) { Write-Host "        $d" -ForegroundColor DarkGray } }
        else { Write-Host ("        " + ($detail -join '; ')) -ForegroundColor DarkGray }
    }
}

# 账 #305 第62刀 (blade-462a): v6t 组合表 ByVal Variant=&temp / ParamArray=&psa 的 VB6-native 边界。
function Test-B462VtblVarPA {
    param(
        [string]$Vbp = "$Tests\b462_v6t_var_pa\B462V.vbp",
        [string]$Name = "b462_v6t_var_pa",
        [string]$Arch = "x86")
    if (-not (Enter-VbpShard)) { return }
    $script:total++
    Write-Host -NoNewline "  [V6TVP] $Name ... "

    $hostSrc = Join-Path $Tests "tools\b462vhost.c"
    $hostDef = Join-Path $Tests "tools\b462vhost.def"
    $hostDll = Join-Path $OutDir "b462vhost.dll"

    $cl = Join-Path $msvc.BinX86 "cl.exe"
    $prevLoc = (Get-Location).Path; Set-Location $OutDir
    $savedInc = $env:INCLUDE; $savedLib = $env:LIB
    $env:INCLUDE = $msvc.Include; $env:LIB = $msvc.LibX86
    & $cl /nologo /W3 /O1 /utf-8 $hostSrc /Fe:$hostDll /link /DEF:$hostDef oleaut32.lib ole32.lib *> $null
    $env:INCLUDE = $savedInc; $env:LIB = $savedLib
    Set-Location $prevLoc
    if (-not (Test-Path $hostDll)) {
        $script:fail++; Write-Host "FAIL (no host dll)" -ForegroundColor Red; return
    }

    $bld = & $C3 $Vbp --arch $Arch --output-dir $OutDir 2>&1
    $exe = Join-Path $OutDir "B462V.exe"
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path $exe)) {
        $script:fail++; Write-Host "FAIL (compile)" -ForegroundColor Red
        if ($Verbose) { ($bld | Out-String) | Write-Host }
        return
    }
    $oF = Join-Path $OutDir "b462v.out"; $eF = Join-Path $OutDir "b462v.err"
    Remove-Item $oF, $eF -EA SilentlyContinue
    $p = Start-Process -FilePath $exe -WorkingDirectory $OutDir -PassThru `
            -RedirectStandardOutput $oF -RedirectStandardError $eF
    $p.WaitForExit(30000) | Out-Null
    if (-not $p.HasExited) { Stop-Process -Id $p.Id -Force -EA SilentlyContinue }
    $text = (((Get-Content $oF -EA SilentlyContinue) + (Get-Content $eF -EA SilentlyContinue)) -join "`n")
    $flat = $text -replace '\s+', ' '
    $needles = @("PTR=OK", "REF_DELTA=1", "VRAW=WROTE", "SNAP=V2.5|9")
    $detail = @()
    foreach ($n in $needles) { if (-not $flat.Contains($n)) { $detail += "missing: $n" } }
    if ($detail.Count -eq 0) {
        $script:pass++
        Write-Host "PASS (v6t: VARIANT* byval-wire + SAFEARRAY** ParamArray unwrap)" -ForegroundColor Green
    } else {
        $script:fail++; Write-Host "FAIL" -ForegroundColor Red
        if ($Verbose) { foreach ($d2 in $detail) { Write-Host "        $d2" -ForegroundColor DarkGray } }
        else { Write-Host ("        " + ($detail -join '; ')) -ForegroundColor DarkGray }
    }
}