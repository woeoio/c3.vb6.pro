# check_b1004_mscomct2_native.ps1 - b1004: MSComCtl2 Animation / FlatScrollBar native RTL
#
# Checks:
#   R1 static wiring: enum/parser/cgen_base/Win32 classes, RTL files + 4-place embed registration.
#   R2 fixture tests\ctrlmscomct2\Ms2App.vbp compiles and runs x64 + x86 with
#      C3_TEST_NO_MSCOMCT2_TLB=1 (no MSCOMCT2 typelib fallback) and prints expected probes.
#   R3 emit-c shape: SysAnimate32/SCROLLBAR creation, design-time Init args, methods/events;
#      default and C3_TEST_NO_MSCOMCT2_TLB=1 emit are byte-identical.
#
# Usage: powershell -File scripts\check_b1004_mscomct2_native.ps1   (PASS = exit 0)
param([string]$Root = "")

$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrEmpty($Root)) { $Root = Split-Path -Parent $PSScriptRoot }
$bad = New-Object System.Collections.ArrayList
function Fail([string]$msg) { [void]$bad.Add($msg); Write-Host ("  x " + $msg) }
function Check([string]$what, [bool]$ok, [string]$needle) {
    if ($ok) { Write-Host ("  ok   " + $what) }
    else { Fail ($what + "  <- " + $needle) }
}
function Read-Text([string]$rel) {
    $p = Join-Path $Root $rel
    if (-not (Test-Path -LiteralPath $p)) { return '' }
    return [System.IO.File]::ReadAllText($p)
}

# ---------------------------------------------------------------- R1 static wiring
$hpp = Read-Text 'src\project\frm_parser.hpp'
$util = Read-Text 'src\project\frm_parser_util.cpp'
$base = Read-Text 'src\backend\cgen_base.cpp'
$ctrl = Read-Text 'src\backend\cgen_util_ctrl.cpp'
$anim = Read-Text 'src\rtl\core\vb6forms\vb6forms_animation.c'
$flatsb = Read-Text 'src\rtl\core\vb6forms\vb6forms_flatsb.c'
$prop = Read-Text 'src\rtl\core\vb6forms\vb6forms_prop_ctrl.h'
$dlink = Read-Text 'src\driver\driver_link.cpp'
$rehpp = Read-Text 'src\driver\rtl_embedded.hpp'
$recpp = Read-Text 'src\driver\rtl_embedded.cpp'
$rc = Read-Text 'src\driver\c3rtl.rc'

Check 'R1 enum Animation' ($hpp.IndexOf('Animation,') -ge 0) 'frm_parser.hpp'
Check 'R1 enum FlatScrollBar' ($hpp.IndexOf('FlatScrollBar,') -ge 0) 'frm_parser.hpp'
Check 'R1 parse Animation' ($util.IndexOf('lower.find("animation")') -ge 0) 'parseControlType'
Check 'R1 parse FlatScrollBar' ($util.IndexOf('lower.find("flatscrollbar")') -ge 0) 'parseControlType'
Check 'R1 Win32 SysAnimate32' ($util.IndexOf('return "SysAnimate32"') -ge 0) 'Win32 class'
Check 'R1 Win32 SCROLLBAR' ($util.IndexOf('case FrmControlType::FlatScrollBar: return "SCROLLBAR"') -ge 0) 'Win32 class'
Check 'R1 cgen_base animation' ($base.IndexOf('{"animation", FrmControlType::Animation}') -ge 0) 'cgen_base'
Check 'R1 cgen_base flatscrollbar' ($base.IndexOf('{"flatscrollbar", FrmControlType::FlatScrollBar}') -ge 0) 'cgen_base'
Check 'R1 cgen Animation getter' ($ctrl.IndexOf('vb6_GetAnimAutoPlay') -ge 0) 'cgen_util_ctrl'
Check 'R1 cgen Anim Open' ($ctrl.IndexOf('vb6_Anim_Open') -ge 0) 'cgen_util_ctrl'
Check 'R1 cgen FlatSB getter' ($ctrl.IndexOf('vb6_GetFlatSBAppearance') -ge 0) 'cgen_util_ctrl'
Check 'R1 cgen FlatSB default Value' ($ctrl.IndexOf('FrmControlType::FlatScrollBar:return "Value"') -ge 0) 'default prop'
Check 'R1 RTL animation file' ($anim.IndexOf('vb6_Anim_Init') -ge 0 -and $anim.IndexOf('ACM_PLAY') -ge 0) 'vb6forms_animation.c'
Check 'R1 RTL flatsb file' ($flatsb.IndexOf('vb6_FlatSB_Init') -ge 0 -and $flatsb.IndexOf('VF_SBS_VERT') -ge 0) 'vb6forms_flatsb.c'
Check 'R1 proto Anim Open' ($prop.IndexOf('vb6_Anim_Open') -ge 0) 'prop_ctrl.h'
Check 'R1 proto FlatSB Init' ($prop.IndexOf('vb6_FlatSB_Init') -ge 0) 'prop_ctrl.h'
Check 'R1 link animation' ($dlink.IndexOf('vb6forms_animation.c') -ge 0) 'driver_link.cpp'
Check 'R1 link flatsb' ($dlink.IndexOf('vb6forms_flatsb.c') -ge 0) 'driver_link.cpp'
Check 'R1 embed id 275' ($rehpp.IndexOf('RTL_VB6FORMS_ANIMATION_C') -ge 0 -and $rehpp.IndexOf('= 275') -ge 0) 'rtl_embedded.hpp'
Check 'R1 embed id 276' ($rehpp.IndexOf('RTL_VB6FORMS_FLATSB_C') -ge 0 -and $rehpp.IndexOf('= 276') -ge 0) 'rtl_embedded.hpp'
Check 'R1 embed cpp animation' ($recpp.IndexOf('vb6forms_animation.c') -ge 0) 'rtl_embedded.cpp'
Check 'R1 embed cpp flatsb' ($recpp.IndexOf('vb6forms_flatsb.c') -ge 0) 'rtl_embedded.cpp'
Check 'R1 rc 275' ($rc.IndexOf('275 RCDATA "../rtl/core/vb6forms/vb6forms_animation.c"') -ge 0) 'c3rtl.rc'
Check 'R1 rc 276' ($rc.IndexOf('276 RCDATA "../rtl/core/vb6forms/vb6forms_flatsb.c"') -ge 0) 'c3rtl.rc'

# ---------------------------------------------------------------- R2/R3 dynamic
$c3 = Join-Path $Root '.build\C3.exe'
$vbp = Join-Path $Root 'tests\ctrlmscomct2\Ms2App.vbp'
$avi = Join-Path $Root 'tests\ctrlmscomct2\AnimationDemo.avi'
if (-not (Test-Path -LiteralPath $c3)) {
    Write-Host '  (R2/R3 SKIP: no .build\C3.exe)'
} else {
    function Invoke-C3NoLib([string[]]$argList) {
        $env:C3_TEST_NO_MSCOMCT2_TLB = '1'
        $errFile = [System.IO.Path]::GetTempFileName()
        $eap = $ErrorActionPreference
        try {
            $ErrorActionPreference = 'Continue'
            $out = & $c3 @argList 2>$errFile | Out-String
            $rc2 = $LASTEXITCODE
        } finally {
            $ErrorActionPreference = $eap
            Remove-Item Env:C3_TEST_NO_MSCOMCT2_TLB -ErrorAction SilentlyContinue
        }
        $errText = ''
        if (Test-Path -LiteralPath $errFile) {
            $errText = [System.IO.File]::ReadAllText($errFile)
            Remove-Item -LiteralPath $errFile -ErrorAction SilentlyContinue
        }
        return @{ Out = $out; Rc = $rc2; Err = $errText }
    }

    $needles = @(
        'AN1-init=True/1/True/1', 'AN2-init=False/0/False/0',
        'AN3-type=Boolean/Long', 'AN4-rt=True/1/True/False',
        'AN5-rt2=False/0/False', 'AN6-back=65280',
        'AN7-method-ok',
        'FS1-init=10/200/60/5/20', 'FS1-style=1/2/0',
        'FS2-init=0/100/25/2/10', 'FS2-style=0/0/1',
        'FS3-type=Integer/2/Long', 'FS4-hwnd=True',
        'FS5-rt=0/100/42/7/15', 'FS6-chg=1/42',
        'FS7-rtstyle=2/1/0', 'FS8-ori=0', 'FS9-ori=1', 'FS9b-refresh=ok',
        'FS10-chg=1/43', 'FS11-scroll=1/45',
        'AN8-click=1', 'AN9-frame=1/True/False',
        'FS12-frame=5/50/20/3/7/1/1', 'MS2-DONE')

    $out32 = ''
    $out64 = ''
    foreach ($arch in @('x64', 'x86')) {
        $outDir = Join-Path $Root ("output\b1004_mscomct2_native\" + $arch)
        if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
        $r = Invoke-C3NoLib @($vbp, '--arch', $arch, '--output-dir', $outDir)
        $exe = Join-Path $outDir 'Ms2App.exe'
        Check ("R2 " + $arch + " build exit 0") ($r.Rc -eq 0) ("rc=" + $r.Rc + " err=" + $r.Err)
        Check ("R2 " + $arch + " exe exists") (Test-Path -LiteralPath $exe) $exe
        if ((Test-Path -LiteralPath $exe) -and (Test-Path -LiteralPath $avi)) {
            Copy-Item -LiteralPath $avi -Destination (Join-Path $outDir 'AnimationDemo.avi') -Force
            $so = Join-Path $outDir 'stdout.txt'
            $se = Join-Path $outDir 'stderr.txt'
            Remove-Item -LiteralPath $so,$se -Force -ErrorAction SilentlyContinue
            $p = Start-Process -FilePath $exe -WorkingDirectory $outDir -PassThru -RedirectStandardOutput $so -RedirectStandardError $se
            $null = $p.Handle
            if (-not $p.WaitForExit(15000)) {
                try { $p.Kill() } catch {}
                Fail ("R2 " + $arch + " run timeout")
            } else {
                $p.Refresh()
                $exitCode = $p.ExitCode
                Check ("R2 " + $arch + " run exit 0") ($exitCode -eq 0) ("exit=" + $exitCode)
                $text = ''
                if (Test-Path -LiteralPath $so) { $text = [System.IO.File]::ReadAllText($so) }
                if ($arch -eq 'x64') { $out64 = $text } else { $out32 = $text }
                $miss = @()
                foreach ($n in $needles) { if ($text.IndexOf($n) -lt 0) { $miss += $n } }
                Check ("R2 " + $arch + " output needles (" + $needles.Count + ")") ($miss.Count -eq 0) ($miss -join ' | ')
            }
        }
    }

    $d = Invoke-C3NoLib @($vbp, '--arch', 'x64', '--emit-c')
    $envDefault = $env:C3_TEST_NO_MSCOMCT2_TLB
    Remove-Item Env:C3_TEST_NO_MSCOMCT2_TLB -ErrorAction SilentlyContinue
    $dErr = [System.IO.Path]::GetTempFileName()
    $eap2 = $ErrorActionPreference
    try {
        $ErrorActionPreference = 'Continue'
        $plain = & $c3 $vbp --arch x64 --emit-c 2>$dErr | Out-String
        $rcPlain = $LASTEXITCODE
    } finally {
        $ErrorActionPreference = $eap2
        if ($null -ne $envDefault) { $env:C3_TEST_NO_MSCOMCT2_TLB = $envDefault }
        Remove-Item -LiteralPath $dErr -ErrorAction SilentlyContinue
    }
    Check 'R3 emit default exit 0' ($rcPlain -eq 0) ("rc=" + $rcPlain)
    Check 'R3 emit no-tlb exit 0' ($d.Rc -eq 0) ("rc=" + $d.Rc + " err=" + $d.Err)
    Check 'R3 emit byte-identical' ($d.Out -ceq $plain) 'default vs C3_TEST_NO_MSCOMCT2_TLB=1'
    $shapes = @(
        '"SysAnimate32", "",',
        '"SCROLLBAR", "",',
        'vb6_Anim_Init((void*)vb6_hwnd_an1, -1L, 1L, -1L, -999, 1L);',
        'vb6_Anim_Init((void*)vb6_hwnd_an2, -999, -999, -999, -999, -999);',
        'vb6_FlatSB_Init((void*)vb6_hwnd_fs1, 10L, 200L, 60L, 5L, 20L, 0L, 1L, 2L, -999);',
        'vb6_FlatSB_Init((void*)vb6_hwnd_fs2, 0L, 100L, 25L, 2L, 10L, 1L, -999, -999, -999);',
        'vb6_Anim_Init((void*)vb6_hwnd_an3, -999, 1L, -1L, -999, -999);',
        'vb6_FlatSB_Init((void*)vb6_hwnd_fs3, 5L, 50L, 20L, 3L, 7L, 1L, -999, 1L, -999);',
        'vb6_InstallControlSubclass((void*)vb6_hwnd_an1, (void*)vb6_ctrl_subproc_an1);',
        'vb6_Anim_Open((void*)vb6_hwnd_an2, aviPath);',
        'vb6_Anim_Play((void*)vb6_hwnd_an2, (int32_t)(1), 0, -1);',
        'vb6_Anim_PlayDefaults((void*)vb6_hwnd_an2);',
        'vb6_Anim_Stop((void*)vb6_hwnd_an2);',
        'vb6_Anim_Close((void*)vb6_hwnd_an2);',
        'vb6_ControlRefresh((void*)vb6_hwnd_fs1);')
    foreach ($s in $shapes) {
        Check ("R3 shape " + $s) ($d.Out.IndexOf($s) -ge 0) 'missing emit shape'
    }
}

if ($bad.Count -gt 0) {
    Write-Host ("FAIL b1004 (" + $bad.Count + " failed)")
    exit 1
}
Write-Host 'PASS b1004'
exit 0
