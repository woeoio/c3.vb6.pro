# build_rtl_libs.ps1 - [PR1 probe] Precompile the embedded RTL .c into per-arch .libs.
# Standalone / additive: NOT wired into CMake, driver, or c3rtl.rc yet -> zero build impact.
# Purpose: validate "precompiled RTL obj == in-project compiled obj" and emit c3rtl_<arch>.lib.
#
# Flags MUST match msvc_driver_incremental.cpp compileFlagsFor(isRtl=true) byte-for-byte:
#   /I"<rtlDir>" /Od /std:c11 /DUNICODE /D_UNICODE /utf-8
#   /D_CRT_SECURE_NO_WARNINGS /D_CRT_NONSTDC_NO_WARNINGS /W3 /D_WIN32_IE=0x0600 /Gy
#   + arch x86: /MT (or /MTd /D_DEBUG when C3_DEBUG_CRT); x64: default (no /MT).
#
# Usage:
#   pwsh -File scripts/build_rtl_libs.ps1 -RtlDir <unpacked RTL dir> -Arch x64 [-Out <dir>]
#   (must run inside a "vcvarsall <arch>" shell so cl.exe/lib.exe are on PATH)
#
# NOTE: keep this file ASCII-only + UTF-8 BOM + CRLF so Windows PowerShell 5.1 and pwsh 7 parse
#   it identically (the ps51_joinpath gate parses every .ps1 under 5.1).
param(
    [Parameter(Mandatory=$true)][string]$RtlDir,
    [ValidateSet("x86","x64")][string]$Arch = "x64",
    [string]$Out = "",
    [switch]$DebugCrt
)
$ErrorActionPreference = "Stop"
if (-not $Out) { $Out = $RtlDir + "\_rtllib_" + $Arch + $(if ($DebugCrt) { "d" } else { "" }) }
New-Item -ItemType Directory -Force -Path $Out | Out-Null

# RTL .c list, matching addFormsSources / addRtlSources in driver_link.cpp.
# Keep the order stable: lib member order affects /OPT:REF results, so both sites must agree.
$rtlSrcs = @(
  'vb6forms.c','vb6forms_ctrl.c','vb6forms_list.c','vb6forms_style.c','vb6forms_scroll.c',
  'vb6forms_picture.c','vb6forms_picture_prop.c','vb6forms_ctrlarr.c','vb6forms_webview.c',
  'vb6forms_widget.c','vb6forms_widget_prop.c','vb6forms_menuproxy.c','vb6forms_shape.c',
  'vb6forms_progress.c','vb6forms_imagelist.c','vb6forms_statusbar.c','vb6forms_sstab.c',
  'vb6forms_tabstrip.c','vb6forms_oledd.c','vb6forms_listview.c','vb6forms_memberobj.c',
  'vb6forms_treeview.c','vb6forms_olecon.c','vb6forms_data.c','vb6forms_toolbar.c',
  'vb6forms_dtpicker.c','vb6forms_monthview.c','vb6forms_richtextbox.c','vb6forms_winsock.c',
  'vb6forms_slider.c','vb6forms_updown.c','vb6forms_maskededit.c','vb6forms_mscomm.c',
  'vb6forms_adodc.c','vb6forms_grid.c','vb6forms_mshflexgrid.c','vb6forms_teechart.c',
  'vb6forms_imagecombo.c','vb6forms_animation.c','vb6forms_flatsb.c','vb6forms_ado.c','vb6forms_winhttp.c','vb6forms_msxml.c',
  'vb6forms_draw.c','ax_site.c','ax_site_ext.c','ax_propbag.c','ax_load.c','ax_host.c',
  'uc_host.c','uc_host_window.c','uc_hostmodel.c','uc_controls.c','uc_collection.c',
  'uc_debug.c','uc_propbag.c','uc_combo_mirror388.c','vb6forms_axcontainer.c',
  'vb6rtl.c','vb6rtl_string.c','vb6rtl_format.c','vb6rtl_conv.c','vb6rtl_misc.c',
  'vb6rtl_system.c','vb6rtl_compat.c','vb6rtl_date.c','vb6rtl_array.c','vb6rtl_file.c',
  'vb6rtl_paramarray.c','vb6rtl_financial.c','vb6rtl_com.c','vb6rtl_registry.c',
  'vb6com.c','vb6com_manifest.c','vb6com_invoke.c','vb6com_pack.c','vb6com_wrap.c',
  'vb6com_sink.c','vb6com_foreach.c','vb6com_collection.c','vb6com_collection_enum.c',
  'vb6com_enum.c',
  'vb6com_regexp.c','vb6com_dict.c','vb6com_fso.c',
  'vb6_di_stubs.c','vb6_di_win32_stubs.c','vb6_di_user32_stubs.c','vb6_di_gdiplus_draw_stubs.c',
  'vb6_di_gdiplus_text_stubs.c','vb6_di_gdiplus_image_stubs.c','vb6_di_gdiplus_brush_stubs.c',
  'vb6_di_gdiplus_path_stubs.c','vb6_di_crypto_stubs.c','vb6_di_com_stubs.c','vb6_di_net_stubs.c',
  'vb6_di_shell_stubs.c','vb6_di_unknown_stubs.c','vb6_di_propsys_stubs.c',
  'vb6comserver.c','vb6comserver_obj.c','vb6comserver_factory.c','vb6comserver_cp.c','vb6comserver_pci.c'
)

# Public flags, identical to compileFlagsFor(isRtl=true).
# NOTE: in an @(...) list the comma binds tighter than '+', so every "/X" + $var + "/Y"
# concatenation MUST be pre-built into its own variable (or parenthesized), else it splits
# into 3 array elements and the .rsp line breaks (this silently produced 0 objs before).
$incFlag = '/I"' + $RtlDir + '"'
$flags = @(
  $incFlag, '/Od', '/std:c11', '/DUNICODE', '/D_UNICODE', '/utf-8',
  '/D_CRT_SECURE_NO_WARNINGS', '/D_CRT_NONSTDC_NO_WARNINGS', '/W3', '/D_WIN32_IE=0x0600', '/Gy'
)
if ($Arch -eq 'x86') {
  if ($DebugCrt) { $flags += '/MTd'; $flags += '/D_DEBUG' } else { $flags += '/MT' }
}

$cl  = (Get-Command cl.exe  -ErrorAction SilentlyContinue).Source
$lib = (Get-Command lib.exe -ErrorAction SilentlyContinue).Source
if (-not $cl)  { throw "cl.exe not found - run inside a vcvarsall $Arch shell" }
if (-not $lib) { throw "lib.exe not found - run inside a vcvarsall $Arch shell" }

# Pass args via a UTF-8-BOM response file: avoids PowerShell<->native arg-quoting issues
# (cl reported D9024 "cannot determine source file type" when a quoted path was splatted) and
# is safe for paths with spaces. cl.exe and lib.exe natively read @rsp.
function New-Rsp($path, $lines) {
  $enc = New-Object System.Text.UTF8Encoding($true)
  [System.IO.File]::WriteAllLines($path, $lines, $enc)
}

$objs = @()
foreach ($s in $rtlSrcs) {
  $src = $RtlDir + '\' + $s
  if (-not (Test-Path $src)) { Write-Warning ("missing " + $s + " (skip)"); continue }
  $stem = $s -replace '\.c$',''
  $obj = $Out + '\' + $stem + '.obj'
  $rsp = $Out + '\_cl_' + $stem + '.rsp'
  $foLine = '/Fo"' + $obj + '"'
  $srcLine = '"' + $src + '"'
  New-Rsp $rsp (@($flags) + @('/c', $foLine, $srcLine))
  & $cl /nologo ('@' + $rsp) | Out-Host
  if ($LASTEXITCODE -ne 0) { throw ("cl failed on " + $s + " (exit " + $LASTEXITCODE + ")") }
  $objs += $obj
}
if ($objs.Count -eq 0) { throw "no RTL objs produced - is RtlDir the real unpacked RTL layout (.c/.h/.inc)?" }
$outLib = $Out + '\c3rtl_' + $Arch + $(if ($DebugCrt) { 'd' } else { '' }) + '.lib'
$libLines = @('/OUT:"' + $outLib + '"')
foreach ($o in $objs) { $libLines += ('"' + $o + '"') }
$libRsp = $Out + '\_lib.rsp'
New-Rsp $libRsp $libLines
& $lib /nologo ('@' + $libRsp) | Out-Host
if ($LASTEXITCODE -ne 0) { throw ("lib failed (exit " + $LASTEXITCODE + ")") }
Write-Host ("[build_rtl_libs] OK -> " + $outLib + "  (" + $objs.Count + " objs)")