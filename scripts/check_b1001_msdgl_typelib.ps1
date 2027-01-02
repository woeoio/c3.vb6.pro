# check_b1001_msdgl_typelib.ps1 - b1001: MSComDlg (COMDLG32.OCX 1.2) 内建类型库
#
# 判据:
#   R1 生成物 src\com\builtin_msdgl_sigs.inc 在、带生成物标记、2 coclass / 2 接口 /
#      7 枚举 / 102 枚举成员齐；CommonDialog 控件本体已在 vb6forms_ctrl.c 原生实现，
#      本库无 LongPtr 句柄槽；ShowOpen/Flags/Action 等成员在。
#   R2 夹具 tests\b1001_msdgl_typelib\B1001.vbp（VBP 里带 Object={F9043C85-...} COMDLG32.OCX）
#      在「默认」与「C3_TEST_NO_COMDLG_TLB=1 (强制内建表)」两腿下 --emit-c 逐字节相同；
#      发码含 ShowOpen 调用 / Flags 位或 / cdlCancel=32755 / 限定常量折叠；
#      无真库腿 x64 全量构建能出 exe。
#   R3 由内建表机械生成的全符号探针（2 个 MSComDlg.<Coclass> 类型声明 + 7 个
#      MSComDlg.<Enum>.<Member> 限定常量）能编译；本机有 COMDLG32.OCX 时真库/内建两腿
#      emit 逐字节相同，无 OCX 的机器上至少内建腿编译通过。
#
# Usage: powershell -File scripts\check_b1001_msdgl_typelib.ps1   (PASS = exit 0)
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
$incRel = 'src\com\builtin_msdgl_sigs.inc'
$inc = Join-Path $Root $incRel
if (-not (Test-Path -LiteralPath $inc)) {
    Write-Host ("FAIL missing " + $incRel)
    exit 1
}
$txt = [System.IO.File]::ReadAllText($inc)
Check "R1 header generated marker" ($txt.IndexOf('本文件是**生成物**') -ge 0) "生成物标记"
Check "R1 header dump source" ($txt.IndexOf('dump-com-sigs') -ge 0) "dump-com-sigs"
Check "R1 header self-test switch" ($txt.IndexOf('C3_TEST_NO_COMDLG_TLB') -ge 0) "C3_TEST_NO_COMDLG_TLB"

$ifaceBlock = [regex]::Match($txt, '(?s)static const BuiltinIface kMsdglIfaces\[\] = \{(.*?)\n\};')
$classBlock = [regex]::Match($txt, '(?s)static const BuiltinClass kMsdglClasses\[\] = \{(.*?)\n\};')
$enumBlock = [regex]::Match($txt, '(?s)static const BuiltinEnum kMsdglEnums\[\] = \{(.*?)\n\};')
$ifaceCount = if ($ifaceBlock.Success) { ([regex]::Matches($ifaceBlock.Groups[1].Value, '(?m)^\s*\{')).Count } else { 0 }
$classCount = if ($classBlock.Success) { ([regex]::Matches($classBlock.Groups[1].Value, '(?m)^\s*\{')).Count } else { 0 }
$enumCount = if ($enumBlock.Success) { ([regex]::Matches($enumBlock.Groups[1].Value, '(?m)^\s*\{')).Count } else { 0 }
$enumMemberCount = ([regex]::Matches($txt, '(?m)^\s*\{\s*"[^"]+",\s*-?\d+LL\s*\}')).Count
Check "R1 coclass count 2" ($classCount -eq 2) ("got " + $classCount)
Check "R1 interface count 2" ($ifaceCount -eq 2) ("got " + $ifaceCount)
Check "R1 enum count 7" ($enumCount -eq 7) ("got " + $enumCount)
Check "R1 enum member count 102" ($enumMemberCount -eq 102) ("got " + $enumMemberCount)

$lpCount = ([regex]::Matches($txt, 'Vb6Type::LongPtr')).Count
Check "R1 no LongPtr slots (TLB has no OLE_HANDLE)" ($lpCount -eq 0) ("got " + $lpCount)
Check "R1 CommonDialog ShowOpen method" ($txt.IndexOf('"ShowOpen", ComMemberKind::Method') -ge 0) "ShowOpen"
Check "R1 CommonDialog Action getter" ($txt.IndexOf('"Action", ComMemberKind::PropertyGet') -ge 0) "Action"
Check "R1 CommonDialog CancelError setter" ($txt.IndexOf('"CancelError", ComMemberKind::PropertyPut') -ge 0) "CancelError"
Check "R1 FileOpenConstants cdlOFNAllowMultiselect=512" ($txt.IndexOf('{ "cdlOFNAllowMultiselect", 512LL }') -ge 0) "512"
Check "R1 ErrorConstants cdlCancel=32755" ($txt.IndexOf('{ "cdlCancel", 32755LL }') -ge 0) "32755"

# ---------------------------------------------------------------- common C3 runner
$c3 = Join-Path $Root '.build\C3.exe'
$vbp = Join-Path $Root 'tests\b1001_msdgl_typelib\B1001.vbp'
$hasC3 = Test-Path -LiteralPath $c3
if (-not $hasC3) {
    Write-Host "  (R2/R3 SKIP: no .build\C3.exe)"
} else {
    function Invoke-C3([string[]]$argList, [bool]$noLib) {
        if ($noLib) { $env:C3_TEST_NO_COMDLG_TLB = '1' }
        else { Remove-Item Env:C3_TEST_NO_COMDLG_TLB -ErrorAction SilentlyContinue }
        $errFile = [System.IO.Path]::GetTempFileName()
        $eap = $ErrorActionPreference
        try {
            # PS5.1: Stop 会把原生命令写到 stderr 的告警当终止错误，临时改 Continue 并重定向
            $ErrorActionPreference = 'Continue'
            $out = & $c3 @argList 2>$errFile | Out-String
            $rc = $LASTEXITCODE
        } finally {
            $ErrorActionPreference = $eap
            Remove-Item Env:C3_TEST_NO_COMDLG_TLB -ErrorAction SilentlyContinue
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
        Check "R2 ShowOpen COM call emitted" ($b.Out.IndexOf('vb6_ComCall(d, L"ShowOpen", NULL, 0)') -ge 0) "ShowOpen"
        Check "R2 Flags setter packs 512|524288" ($b.Out.IndexOf('vb6_ComSetProp(d, L"Flags", vb6_ComPackInt(((int32_t)(512) | (int32_t)(524288))))') -ge 0) "Flags bits"
        Check "R2 cdlCancel folds to 32755" ($b.Out.IndexOf('v = 32755;') -ge 0) "32755"
        Check "R2 qualified cdlOFNLongNames folds to 2097152" ($b.Out.IndexOf('v = 2097152;') -ge 0) "2097152"
        Check "R2 qualified cdlInvalidFileName folds to 20477" ($b.Out.IndexOf('v = 20477;') -ge 0) "20477"

        # 无真库腿实际构建 x64 exe（emit-c 只到 C，完整构建才验证头文件/链接）
        $outDir = Join-Path $Root 'output\b1001_msdgl_typelib'
        if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
        if ($true) { $env:C3_TEST_NO_COMDLG_TLB = '1' }
        $eapBuild = $ErrorActionPreference
        try {
            $ErrorActionPreference = 'Continue'
            $log = & $c3 $vbp --arch x64 --output-dir $outDir 2>&1 | Out-String
            $rcBuild = $LASTEXITCODE
        } finally {
            $ErrorActionPreference = $eapBuild
            Remove-Item Env:C3_TEST_NO_COMDLG_TLB -ErrorAction SilentlyContinue
        }
        $exe = Join-Path $outDir 'B1001Msdgl.exe'
        Check "R2 builtin x64 build exit 0" ($rcBuild -eq 0) ("rc=" + $rcBuild + " log=" + $log)
        Check "R2 builtin x64 exe exists" (Test-Path -LiteralPath $exe) $exe
    }

    # ------------------------------------------------------------ R3 all-symbols probe
    $tmpProbe = Join-Path ([System.IO.Path]::GetTempPath()) ("c3_msdgl_all_" + [Guid]::NewGuid().ToString('N') + ".bas")
    try {
        $classes = @()
        if ($classBlock.Success) {
            $classes = @([regex]::Matches($classBlock.Groups[1].Value, '(?m)^\s*\{\s*"([^"]+)"') | ForEach-Object { $_.Groups[1].Value })
        }
        $probeLines = New-Object System.Collections.ArrayList
        [void]$probeLines.Add('Option Explicit')
        [void]$probeLines.Add('Sub Main()')
        for ($i = 0; $i -lt $classes.Count; $i++) {
            [void]$probeLines.Add("    Dim o$i As MSComDlg.$($classes[$i])")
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
                    [void]$probeLines.Add("    v = MSComDlg.$en.$($mem.Groups[1].Value)")
                }
            }
        }
        [void]$probeLines.Add('    Debug.Print v')
        [void]$probeLines.Add('End Sub')
        [System.IO.File]::WriteAllLines($tmpProbe, $probeLines, (New-Object System.Text.UTF8Encoding($false)))

        $ocx = ''
        $ocxCandidates = @(
            (Join-Path $env:SystemRoot 'System32\COMDLG32.OCX'),
            'C:\Program Files (x86)\VB6Mini\lib\microsoft\COMDLG32.OCX'
        )
        foreach ($cand in $ocxCandidates) {
            if (Test-Path -LiteralPath $cand) { $ocx = $cand; break }
        }
        if ($ocx -ne '') {
            $pr = Invoke-C3 @($tmpProbe, '--arch', 'x64', '--typelib', $ocx, '--emit-c') $false
            $pb = Invoke-C3 @($tmpProbe, '--arch', 'x64', '--typelib', $ocx, '--emit-c') $true
            Check "R3 real-lib all-symbols probe compiles" ($pr.Rc -eq 0 -and $pr.Out.Length -gt 0) ("rc=" + $pr.Rc + " err=" + $pr.Err)
            Check "R3 builtin all-symbols probe compiles" ($pb.Rc -eq 0 -and $pb.Out.Length -gt 0) ("rc=" + $pb.Rc + " err=" + $pb.Err)
            Check "R3 real/builtin all-symbols emit identical" ($pr.Out.Length -gt 0 -and $pr.Out -ceq $pb.Out) "emit mismatch"
        } else {
            $pb = Invoke-C3 @($tmpProbe, '--arch', 'x64', '--emit-c') $true
            Check "R3 builtin all-symbols probe compiles (no local OCX)" ($pb.Rc -eq 0 -and $pb.Out.Length -gt 0) ("rc=" + $pb.Rc + " err=" + $pb.Err)
            Write-Host "  (R3 real-lib leg SKIP: no COMDLG32.OCX on this machine)"
        }
    } finally {
        if (Test-Path -LiteralPath $tmpProbe) { Remove-Item -LiteralPath $tmpProbe -ErrorAction SilentlyContinue }
    }
}

if ($bad.Count -gt 0) {
    Write-Host ("FAIL b1001 msdgl typelib: " + $bad.Count + " assertion(s)")
    exit 1
}
Write-Host "PASS b1001 msdgl typelib: 2 coclass / 2 iface / 7 enums (102 members), real/builtin emit identical"
exit 0
