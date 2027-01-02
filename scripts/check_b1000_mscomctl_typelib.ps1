# check_b1000_mscomctl_typelib.ps1 - b1000: MSComctlLib (MSCOMCTL.OCX 2.2) 内建类型库
#
# 判据:
#   R1 生成物 src\com\builtin_mscomctl_sigs.inc 在、带生成物标记、49 coclass / 41 接口 /
#      42 枚举齐；句柄成员 hWnd/hImageList/Draw(hDC) 都是 Vb6Type::LongPtr。
#   R2 夹具 tests\b1000_mscomctl_typelib\B1000.vbp（VBP 里带 Object={831FDD16-...} Mscomctl.ocx）
#      在「默认」与「C3_TEST_NO_MSCOMCTL_TLB=1 (强制内建表)」两腿下 --emit-c 逐字节相同；
#      发码含 LongPtr 句柄读/打包；无真库腿 x64 全量构建能出 exe。
#   R3 由内建表机械生成的全符号探针（49 个 MSComctlLib.<Coclass> 类型声明 + 42 个
#      MSComctlLib.<Enum>.<Member> 限定常量）能编译；本机有 MSCOMCTL.OCX 时真库/内建两腿
#      emit 逐字节相同，无 OCX 的机器上至少内建腿编译通过。
#
# Usage: powershell -File scripts\check_b1000_mscomctl_typelib.ps1   (PASS = exit 0)
param([string]$Root = "")

$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrEmpty($Root)) { $Root = Split-Path -Parent $PSScriptRoot }
$bad = New-Object System.Collections.ArrayList
function Fail([string]$msg) { [void]$bad.Add($msg); Write-Host ("  x " + $msg) }
function Check([string]$what, [bool]$ok, [string]$needle) {
    if ($ok) { Write-Host ("  ok   " + $what) }
    else { Fail ($what + "  <- " + $needle) }
}

# ---------------------------------------------------------------- R1 static table
$incRel = 'src\com\builtin_mscomctl_sigs.inc'
$inc = Join-Path $Root $incRel
if (-not (Test-Path -LiteralPath $inc)) {
    Write-Host ("FAIL missing " + $incRel)
    exit 1
}
$txt = [System.IO.File]::ReadAllText($inc)
Check "R1 header generated marker" ($txt.IndexOf('本文件是**生成物**') -ge 0) "生成物标记"
Check "R1 header dump source" ($txt.IndexOf('dump-com-sigs') -ge 0) "dump-com-sigs"
Check "R1 header self-test switch" ($txt.IndexOf('C3_TEST_NO_MSCOMCTL_TLB') -ge 0) "C3_TEST_NO_MSCOMCTL_TLB"

$ifaceBlock = [regex]::Match($txt, '(?s)static const BuiltinIface kMscomctlIfaces\[\] = \{(.*?)\n\};')
$classBlock = [regex]::Match($txt, '(?s)static const BuiltinClass kMscomctlClasses\[\] = \{(.*?)\n\};')
$enumBlock = [regex]::Match($txt, '(?s)static const BuiltinEnum kMscomctlEnums\[\] = \{(.*?)\n\};')
$ifaceCount = if ($ifaceBlock.Success) { ([regex]::Matches($ifaceBlock.Groups[1].Value, '(?m)^\s*\{')).Count } else { 0 }
$classCount = if ($classBlock.Success) { ([regex]::Matches($classBlock.Groups[1].Value, '(?m)^\s*\{')).Count } else { 0 }
$enumCount = if ($enumBlock.Success) { ([regex]::Matches($enumBlock.Groups[1].Value, '(?m)^\s*\{')).Count } else { 0 }
Check "R1 coclass count 49" ($classCount -eq 49) ("got " + $classCount)
Check "R1 interface count 41" ($ifaceCount -eq 41) ("got " + $ifaceCount)
Check "R1 enum count 42" ($enumCount -eq 42) ("got " + $enumCount)

$lpCount = ([regex]::Matches($txt, 'Vb6Type::LongPtr')).Count
Check "R1 18 LongPtr handle slots" ($lpCount -eq 18) ("got " + $lpCount)
Check "R1 hWnd getter LongPtr" ($txt.IndexOf('"hWnd", ComMemberKind::PropertyGet, Vb6Type::LongPtr') -ge 0) "hWnd LongPtr"
Check "R1 hImageList getter LongPtr" ($txt.IndexOf('"hImageList", ComMemberKind::PropertyGet, Vb6Type::LongPtr') -ge 0) "hImageList LongPtr"
Check "R1 Draw hDC param LongPtr" ($txt.IndexOf('{ "hDC", Vb6Type::LongPtr, ComParamDir::In') -ge 0) "hDC LongPtr"
Check "R1 ListViewConstants lvwReport=3" ($txt.IndexOf('{ "lvwReport", 3LL }') -ge 0) "lvwReport=3"

# ---------------------------------------------------------------- common C3 runner
$c3 = Join-Path $Root '.build\C3.exe'
$vbp = Join-Path $Root 'tests\b1000_mscomctl_typelib\B1000.vbp'
$hasC3 = Test-Path -LiteralPath $c3
if (-not $hasC3) {
    Write-Host "  (R2/R3 SKIP: no .build\C3.exe)"
} else {
    function Invoke-C3([string[]]$argList, [bool]$noLib) {
        if ($noLib) { $env:C3_TEST_NO_MSCOMCTL_TLB = '1' }
        else { Remove-Item Env:C3_TEST_NO_MSCOMCTL_TLB -ErrorAction SilentlyContinue }
        $errFile = [System.IO.Path]::GetTempFileName()
        $eap = $ErrorActionPreference
        try {
            # PS5.1: Stop 会把原生命令写到 stderr 的告警当终止错误，临时改 Continue 并重定向
            $ErrorActionPreference = 'Continue'
            $out = & $c3 @argList 2>$errFile | Out-String
            $rc = $LASTEXITCODE
        } finally {
            $ErrorActionPreference = $eap
            Remove-Item Env:C3_TEST_NO_MSCOMCTL_TLB -ErrorAction SilentlyContinue
        }
        $errText = ''
        if (Test-Path -LiteralPath $errFile) {
            $errText = [System.IO.File]::ReadAllText($errFile)
            Remove-Item -LiteralPath $errFile -ErrorAction SilentlyContinue
        }
        return @{ Out = $out; Rc = $rc; Err = $errText }
    }

    # ------------------------------------------------------------ R2 fixture parity + build
    if (-not (Test-Path -LiteralPath $vbp)) {
        Fail ("R2 missing fixture " + $vbp)
    } else {
        $d = Invoke-C3 @($vbp, '--arch', 'x64', '--emit-c') $false
        $b = Invoke-C3 @($vbp, '--arch', 'x64', '--emit-c') $true
        Check "R2 default emit exit 0" ($d.Rc -eq 0 -and $d.Out.Length -gt 0) ("rc=" + $d.Rc + " err=" + $d.Err)
        Check "R2 builtin emit exit 0" ($b.Rc -eq 0 -and $b.Out.Length -gt 0) ("rc=" + $b.Rc + " err=" + $b.Err)
        if ($d.Out.Length -gt 0 -and $b.Out.Length -gt 0) {
            if ($d.Out -ceq $b.Out) {
                Write-Host ("  ok   R2 default vs builtin emit byte-identical (" + (($b.Out -split "`n").Count) + " lines)")
            } else {
                $la = $d.Out -split "`r?`n"; $lb = $b.Out -split "`r?`n"
                $idx = 0
                for ($i = 0; $i -lt [Math]::Min($la.Count, $lb.Count); $i++) {
                    if ($la[$i] -ne $lb[$i]) { $idx = $i; break }
                }
                Fail ("R2 default/builtin emit differ at line " + ($idx + 1) + ": default=[" + $la[$idx].Trim() + "] builtin=[" + $lb[$idx].Trim() + "]")
            }
        }
        Check "R2 hWnd get uses VariantToLongPtr" ($b.Out.IndexOf('vb6_VariantToLongPtr(vb6_VariantFromComResult(vb6_ComGetProp(lv, L"hWnd")))') -ge 0) "hWnd VariantToLongPtr"
        Check "R2 hImageList get uses VariantToLongPtr" ($b.Out.IndexOf('vb6_VariantToLongPtr(vb6_VariantFromComResult(vb6_ComGetProp(ils, L"hImageList")))') -ge 0) "hImageList VariantToLongPtr"
        Check "R2 LongPtr local is intptr_t" ($b.Out.IndexOf('intptr_t h = 0;') -ge 0) "intptr_t h"
        Check "R2 Draw(h) packs LongPtr" ($b.Out.IndexOf('vb6_ComPackLongPtr(h)') -ge 0) "vb6_ComPackLongPtr(h)"
        Check "R2 lvwReport folds to 3" ($b.Out.IndexOf('vb6_ComPackInt(3)') -ge 0) "lvwReport=3"

        # 无真库腿实际构建 x64 exe（emit-c 只到 C，完整构建才验证头文件/链接）
        $outDir = Join-Path $Root 'output\b1000_mscomctl_typelib'
        if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
        if ($true) { $env:C3_TEST_NO_MSCOMCTL_TLB = '1' }
        $eapBuild = $ErrorActionPreference
        try {
            $ErrorActionPreference = 'Continue'
            $log = & $c3 $vbp --arch x64 --output-dir $outDir 2>&1 | Out-String
            $rcBuild = $LASTEXITCODE
        } finally {
            $ErrorActionPreference = $eapBuild
            Remove-Item Env:C3_TEST_NO_MSCOMCTL_TLB -ErrorAction SilentlyContinue
        }
        $exe = Join-Path $outDir 'B1000Mscomctl.exe'
        Check "R2 builtin x64 build exit 0" ($rcBuild -eq 0) ("rc=" + $rcBuild + " log=" + $log)
        Check "R2 builtin x64 exe exists" (Test-Path -LiteralPath $exe) $exe
    }

    # ------------------------------------------------------------ R3 all-symbols probe
    $tmpProbe = Join-Path ([System.IO.Path]::GetTempPath()) ("c3_mscomctl_all_" + [Guid]::NewGuid().ToString('N') + ".bas")
    try {
        $classes = @()
        if ($classBlock.Success) {
            $classes = @([regex]::Matches($classBlock.Groups[1].Value, '(?m)^\s*\{\s*"([^"]+)"') | ForEach-Object { $_.Groups[1].Value })
        }
        $probeLines = New-Object System.Collections.ArrayList
        [void]$probeLines.Add('Option Explicit')
        [void]$probeLines.Add('Sub Main()')
        for ($i = 0; $i -lt $classes.Count; $i++) {
            [void]$probeLines.Add("    Dim o$i As MSComctlLib.$($classes[$i])")
        }
        [void]$probeLines.Add('    Dim v As Long')
        if ($enumBlock.Success) {
            $enumRows = [regex]::Matches($enumBlock.Groups[1].Value, '(?m)^\s*\{\s*"([^"]+)",\s*\d+,\s*(kMSE_\d+)\s*\}')
            foreach ($er in $enumRows) {
                $en = $er.Groups[1].Value
                $arr = $er.Groups[2].Value
                $emBlock = [regex]::Match($txt, '(?s)static const BuiltinEnumMember ' + [regex]::Escape($arr) + '\[\] = \{(.*?)\n\};')
                if (-not $emBlock.Success) { continue }
                $mem = [regex]::Match($emBlock.Groups[1].Value, '(?m)^\s*\{\s*"([^"]+)"')
                if ($mem.Success) {
                    [void]$probeLines.Add("    v = MSComctlLib.$en.$($mem.Groups[1].Value)")
                }
            }
        }
        [void]$probeLines.Add('    Debug.Print v')
        [void]$probeLines.Add('End Sub')
        [System.IO.File]::WriteAllLines($tmpProbe, $probeLines, (New-Object System.Text.UTF8Encoding($false)))

        $ocx = Join-Path $env:SystemRoot 'System32\MSCOMCTL.OCX'
        if (Test-Path -LiteralPath $ocx) {
            $pr = Invoke-C3 @($tmpProbe, '--arch', 'x64', '--typelib', $ocx, '--emit-c') $false
            $pb = Invoke-C3 @($tmpProbe, '--arch', 'x64', '--typelib', $ocx, '--emit-c') $true
            Check "R3 real-lib all-symbols probe compiles" ($pr.Rc -eq 0 -and $pr.Out.Length -gt 0) ("rc=" + $pr.Rc + " err=" + $pr.Err)
            Check "R3 builtin all-symbols probe compiles" ($pb.Rc -eq 0 -and $pb.Out.Length -gt 0) ("rc=" + $pb.Rc + " err=" + $pb.Err)
            Check "R3 real/builtin all-symbols emit identical" ($pr.Out.Length -gt 0 -and $pr.Out -ceq $pb.Out) "emit mismatch"
        } else {
            $pb = Invoke-C3 @($tmpProbe, '--arch', 'x64', '--emit-c') $true
            Check "R3 builtin all-symbols probe compiles (no local OCX)" ($pb.Rc -eq 0 -and $pb.Out.Length -gt 0) ("rc=" + $pb.Rc + " err=" + $pb.Err)
            Write-Host "  (R3 real-lib leg SKIP: no System32\MSCOMCTL.OCX on this machine)"
        }
    } finally {
        if (Test-Path -LiteralPath $tmpProbe) { Remove-Item -LiteralPath $tmpProbe -ErrorAction SilentlyContinue }
    }
}

if ($bad.Count -gt 0) {
    Write-Host ("FAIL b1000 mscomctl typelib: " + $bad.Count + " assertion(s)")
    exit 1
}
Write-Host "PASS b1000 mscomctl typelib: 49 coclass / 41 iface / 42 enums, LongPtr handles, real/builtin emit identical"
exit 0
