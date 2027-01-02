# check_b1003_mscomct2_typelib.ps1 - b1003: MSComCtl2 (MSCOMCT2.OCX 2.0) 内建类型库
#
# 判据:
#   R1 生成物 src\com\builtin_mscomct2_sigs.inc 在、带生成物标记、13 coclass / 12 接口 /
#      17 枚举 / 132 枚举成员齐；Animation / UpDown / MonthView / DTPicker / FlatScrollBar
#      及版本别名的 hWnd 为 OLE_HANDLE->LongPtr（get/param 共 8 槽）；关键成员/常量在。
#   R2 夹具 tests\b1003_mscomct2_typelib\B1003.vbp（VBP 里带 Object={86CF1D34-...} MSCOMCT2.OCX）
#      在「默认」与「C3_TEST_NO_MSCOMCT2_TLB=1 (强制内建表)」两腿下 --emit-c 逐字节相同；
#      发码含 hWnd LongPtr 读写 / OLEDrag 调用 / cc2CFRTF=-16639 与限定常量折叠；
#      无真库腿 x64 全量构建能出 exe。
#   R3 由内建表机械生成的全符号探针（13 个 MSComCtl2.<Coclass> 类型声明 + 17 个
#      MSComCtl2.<Enum>.<Member> 限定常量）能编译；本机有 MSCOMCT2.OCX 时真库/内建两腿
#      emit 逐字节相同，无 OCX 的机器上至少内建腿编译通过。
#
# Usage: powershell -File scripts\check_b1003_mscomct2_typelib.ps1   (PASS = exit 0)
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
$incRel = 'src\com\builtin_mscomct2_sigs.inc'
$inc = Join-Path $Root $incRel
if (-not (Test-Path -LiteralPath $inc)) {
    Write-Host ("FAIL missing " + $incRel)
    exit 1
}
$txt = [System.IO.File]::ReadAllText($inc)
Check "R1 header generated marker" ($txt.IndexOf('本文件是**生成物**') -ge 0) "生成物标记"
Check "R1 header dump source" ($txt.IndexOf('dump-com-sigs') -ge 0) "dump-com-sigs"
Check "R1 header self-test switch" ($txt.IndexOf('C3_TEST_NO_MSCOMCT2_TLB') -ge 0) "C3_TEST_NO_MSCOMCT2_TLB"

$ifaceBlock = [regex]::Match($txt, '(?s)static const BuiltinIface kMscomct2Ifaces\[\] = \{(.*?)\n\};')
$classBlock = [regex]::Match($txt, '(?s)static const BuiltinClass kMscomct2Classes\[\] = \{(.*?)\n\};')
$enumBlock = [regex]::Match($txt, '(?s)static const BuiltinEnum kMscomct2Enums\[\] = \{(.*?)\n\};')
$ifaceCount = if ($ifaceBlock.Success) { ([regex]::Matches($ifaceBlock.Groups[1].Value, '(?m)^\s*\{')).Count } else { 0 }
$classCount = if ($classBlock.Success) { ([regex]::Matches($classBlock.Groups[1].Value, '(?m)^\s*\{')).Count } else { 0 }
$enumCount = if ($enumBlock.Success) { ([regex]::Matches($enumBlock.Groups[1].Value, '(?m)^\s*\{')).Count } else { 0 }
$enumMemberCount = ([regex]::Matches($txt, '(?m)^\s*\{\s*"[^"]+",\s*-?\d+LL\s*\}')).Count
Check "R1 coclass count 13" ($classCount -eq 13) ("got " + $classCount)
Check "R1 interface count 12" ($ifaceCount -eq 12) ("got " + $ifaceCount)
Check "R1 enum count 17" ($enumCount -eq 17) ("got " + $enumCount)
Check "R1 enum member count 132" ($enumMemberCount -eq 132) ("got " + $enumMemberCount)

$lpCount = ([regex]::Matches($txt, 'Vb6Type::LongPtr')).Count
Check "R1 8 LongPtr hWnd slots" ($lpCount -eq 8) ("got " + $lpCount)
Check "R1 hWnd getters LongPtr" ($txt.IndexOf('"hWnd", ComMemberKind::PropertyGet, Vb6Type::LongPtr') -ge 0) "hWnd getter"
Check "R1 hWnd setter params LongPtr" ($txt.IndexOf('{ "p0", Vb6Type::LongPtr, ComParamDir::In') -ge 0) "hWnd setter param"
Check "R1 IAnimation Open method" ($txt.IndexOf('"Open", ComMemberKind::Method') -ge 0) "Open"
Check "R1 IVBDataObject Files getter" ($txt.IndexOf('"Files", ComMemberKind::PropertyGet') -ge 0) "Files"
Check "R1 IVBDataObject SetData method" ($txt.IndexOf('"SetData", ComMemberKind::Method') -ge 0) "SetData"
Check "R1 IVBDataObjectFiles Item getter" ($txt.IndexOf('"Item", ComMemberKind::PropertyGet') -ge 0) "Item"
Check "R1 IDTPicker CustomFormat setter" ($txt.IndexOf('"CustomFormat", ComMemberKind::PropertyPut') -ge 0) "CustomFormat"
Check "R1 FlatScrollBarAppearanceConstants fsb3D=0" ($txt.IndexOf('{ "fsb3D", 0LL }') -ge 0) "0"
Check "R1 MonthConstants mvwDecember=12" ($txt.IndexOf('{ "mvwDecember", 12LL }') -ge 0) "12"
Check "R1 ClipBoardConstants cc2CFRTF=-16639" ($txt.IndexOf('{ "cc2CFRTF", -16639LL }') -ge 0) "-16639"

# ---------------------------------------------------------------- common C3 runner
$c3 = Join-Path $Root '.build\C3.exe'
$vbp = Join-Path $Root 'tests\b1003_mscomct2_typelib\B1003.vbp'
$hasC3 = Test-Path -LiteralPath $c3
if (-not $hasC3) {
    Write-Host "  (R2/R3 SKIP: no .build\C3.exe)"
} else {
    function Invoke-C3([string[]]$argList, [bool]$noLib) {
        if ($noLib) { $env:C3_TEST_NO_MSCOMCT2_TLB = '1' }
        else { Remove-Item Env:C3_TEST_NO_MSCOMCT2_TLB -ErrorAction SilentlyContinue }
        $errFile = [System.IO.Path]::GetTempFileName()
        $eap = $ErrorActionPreference
        try {
            # PS5.1: Stop 会把原生命令写到 stderr 的告警当终止错误，临时改 Continue 并重定向
            $ErrorActionPreference = 'Continue'
            $out = & $c3 @argList 2>$errFile | Out-String
            $rc = $LASTEXITCODE
        } finally {
            $ErrorActionPreference = $eap
            Remove-Item Env:C3_TEST_NO_MSCOMCT2_TLB -ErrorAction SilentlyContinue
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
        Check "R2 Animation OLEDrag COM call emitted" ($b.Out.IndexOf('vb6_ComCall(a, L"OLEDrag", NULL, 0)') -ge 0) "OLEDrag"
        Check "R2 Animation Open packs BSTR" ($b.Out.IndexOf('vb6_ComCallInt(a, L"Open", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"C:\\tmp\\test.avi"))}, 1)') -ge 0) "Open"
        Check "R2 DTPicker CustomFormat setter packs BSTR" ($b.Out.IndexOf('vb6_ComSetProp(dt, L"CustomFormat", vb6_ComPackBSTR(vb6_BSTR_FromStr(L"yyyy-MM-dd")))') -ge 0) "CustomFormat"
        Check "R2 hWnd get uses VariantToLongPtr" ($b.Out.IndexOf('h = vb6_VariantToLongPtr(vb6_VariantFromComResult(vb6_ComGetProp(a, L"hWnd")))') -ge 0) "hWnd getter LongPtr"
        Check "R2 LongPtr local is intptr_t" ($b.Out.IndexOf('intptr_t h = 0;') -ge 0) "intptr_t h"
        Check "R2 MonthView hWnd set packs LongPtr" ($b.Out.IndexOf('vb6_ComSetProp(m, L"hWnd", vb6_ComPackLongPtr(h))') -ge 0) "MonthView hWnd setter LongPtr"
        Check "R2 DTPicker hWnd set packs LongPtr" ($b.Out.IndexOf('vb6_ComSetProp(dt, L"hWnd", vb6_ComPackLongPtr(h))') -ge 0) "DTPicker hWnd setter LongPtr"
        Check "R2 FlatScrollBar hWnd set packs LongPtr" ($b.Out.IndexOf('vb6_ComSetProp(f, L"hWnd", vb6_ComPackLongPtr(h))') -ge 0) "FlatScrollBar hWnd setter LongPtr"
        Check "R2 cc2CFRTF folds to -16639" ($b.Out.IndexOf('v = -16639;') -ge 0) "-16639"
        Check "R2 mvwDecember folds to 12" ($b.Out.IndexOf('v = 12;') -ge 0) "12"
        Check "R2 dtpTime folds to 2" ($b.Out.IndexOf('v = 2;') -ge 0) "2"

        # 无真库腿实际构建 x64 exe（emit-c 只到 C，完整构建才验证头文件/链接）
        $outDir = Join-Path $Root 'output\b1003_mscomct2_typelib'
        if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
        if ($true) { $env:C3_TEST_NO_MSCOMCT2_TLB = '1' }
        $eapBuild = $ErrorActionPreference
        try {
            $ErrorActionPreference = 'Continue'
            $log = & $c3 $vbp --arch x64 --output-dir $outDir 2>&1 | Out-String
            $rcBuild = $LASTEXITCODE
        } finally {
            $ErrorActionPreference = $eapBuild
            Remove-Item Env:C3_TEST_NO_MSCOMCT2_TLB -ErrorAction SilentlyContinue
        }
        $exe = Join-Path $outDir 'B1003Mscomct2.exe'
        Check "R2 builtin x64 build exit 0" ($rcBuild -eq 0) ("rc=" + $rcBuild + " log=" + $log)
        Check "R2 builtin x64 exe exists" (Test-Path -LiteralPath $exe) $exe
    }

    # ------------------------------------------------------------ R3 all-symbols probe
    $tmpProbe = Join-Path ([System.IO.Path]::GetTempPath()) ("c3_mscomct2_all_" + [Guid]::NewGuid().ToString('N') + ".bas")
    try {
        $classes = @()
        if ($classBlock.Success) {
            $classes = @([regex]::Matches($classBlock.Groups[1].Value, '(?m)^\s*\{\s*"([^"]+)"') | ForEach-Object { $_.Groups[1].Value })
        }
        $probeLines = New-Object System.Collections.ArrayList
        [void]$probeLines.Add('Option Explicit')
        [void]$probeLines.Add('Sub Main()')
        for ($i = 0; $i -lt $classes.Count; $i++) {
            [void]$probeLines.Add("    Dim o$i As MSComCtl2.$($classes[$i])")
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
                    [void]$probeLines.Add("    v = MSComCtl2.$en.$($mem.Groups[1].Value)")
                }
            }
        }
        [void]$probeLines.Add('    Debug.Print v')
        [void]$probeLines.Add('End Sub')
        [System.IO.File]::WriteAllLines($tmpProbe, $probeLines, (New-Object System.Text.UTF8Encoding($false)))

        $ocx = ''
        $ocxCandidates = @(
            (Join-Path $env:SystemRoot 'System32\MSCOMCT2.OCX'),
            'C:\Program Files (x86)\VB6Mini\lib\microsoft\MSCOMCT2.OCX'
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
            Write-Host "  (R3 real-lib leg SKIP: no MSCOMCT2.OCX on this machine)"
        }
    } finally {
        if (Test-Path -LiteralPath $tmpProbe) { Remove-Item -LiteralPath $tmpProbe -ErrorAction SilentlyContinue }
    }
}

if ($bad.Count -gt 0) {
    Write-Host ("FAIL b1003 mscomct2 typelib: " + $bad.Count + " assertion(s)")
    exit 1
}
Write-Host "PASS b1003 mscomct2 typelib: 13 coclass / 12 iface / 17 enums (132 members), hWnd LongPtr(8 slots), real/builtin emit identical"
exit 0
