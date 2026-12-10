# build_rtl_libs.ps1 - [PR① 探针] 把内嵌 RTL .c 预编成 per-arch .lib（standalone, 未接进 CMake/driver）
#
# 目的：验证"预编 RTL obj 与现编逐字一致"的核心假设 + 产出 c3rtl_<arch>.lib 供后续嵌入。
# 这是 build-speed 蓝图的 PR① 第一步：纯新增脚本，不改 c3rtl.rc / driver / CMake，
# 因此对现有构建零影响（可安全合入，后续 PR② 再接进构建并让 driver 链接它）。
#
# flags 必须与 msvc_driver_incremental.cpp compileFlagsFor(isRtl=true) 逐字一致：
#   /I<rtlDir> /Od /std:c11 /DUNICODE /D_UNICODE /utf-8
#   /D_CRT_SECURE_NO_WARNINGS /D_CRT_NONSTDC_NO_WARNINGS /W3 /D_WIN32_IE=0x0600 /Gy
#   + arch x86: /MT（或 C3_DEBUG_CRT 时 /MTd /D_DEBUG）; x64: 默认(不加 /MT)
#
# 用法:
#   pwsh -File scripts/build_rtl_libs.ps1 -RtlDir <解包后的RTL目录> -Arch x64 [-Out <dir>]
#   pwsh -File scripts/build_rtl_libs.ps1 -RtlDir ... -Arch x86 -DebugCrt

param(
    [Parameter(Mandatory=$true)][string]$RtlDir,
    [ValidateSet("x86","x64")][string]$Arch = "x64",
    [string]$Out = "",
    [switch]$DebugCrt
)
$ErrorActionPreference = "Stop"
if (-not $Out) { $Out = Join-Path $RtlDir "_rtllib_$Arch$(if($DebugCrt){'d'}else{''})" }
New-Item -ItemType Directory -Force -Path $Out | Out-Null

# RTL .c 清单：与 addFormsSources / addRtlSources（driver_link.cpp）逐条对应。
# 保持顺序稳定（lib 成员序影响链接；两处须一致，否则 /OPT:REF 结果可能不同）。
$rtlSrcs = @(
  # forms + ax + uc + container
  'vb6forms.c','vb6forms_ctrl.c','vb6forms_list.c','vb6forms_style.c','vb6forms_scroll.c',
  'vb6forms_picture.c','vb6forms_picture_prop.c','vb6forms_ctrlarr.c','vb6forms_webview.c',
  'vb6forms_widget.c','vb6forms_widget_prop.c','vb6forms_menuproxy.c','vb6forms_shape.c',
  'vb6forms_progress.c','vb6forms_imagelist.c','vb6forms_statusbar.c','vb6forms_sstab.c',
  'vb6forms_tabstrip.c','vb6forms_oledd.c','vb6forms_listview.c','vb6forms_memberobj.c',
  'vb6forms_treeview.c','vb6forms_olecon.c','vb6forms_data.c','vb6forms_toolbar.c',
  'vb6forms_dtpicker.c','vb6forms_monthview.c','vb6forms_richtextbox.c','vb6forms_winsock.c',
  'vb6forms_slider.c','vb6forms_updown.c','vb6forms_maskededit.c','vb6forms_mscomm.c',
  'vb6forms_adodc.c','vb6forms_grid.c','vb6forms_mshflexgrid.c','vb6forms_teechart.c',
  'vb6forms_draw.c','ax_site.c','ax_site_ext.c','ax_propbag.c','ax_load.c','ax_host.c',
  'uc_host.c','uc_host_window.c','uc_hostmodel.c','uc_controls.c','uc_collection.c',
  'uc_debug.c','uc_propbag.c','vb6forms_axcontainer.c',
  # rtl core
  'vb6rtl.c','vb6rtl_string.c','vb6rtl_format.c','vb6rtl_conv.c','vb6rtl_misc.c',
  'vb6rtl_system.c','vb6rtl_compat.c','vb6rtl_date.c','vb6rtl_array.c','vb6rtl_file.c',
  'vb6rtl_paramarray.c','vb6rtl_financial.c','vb6rtl_com.c','vb6rtl_registry.c',
  # com
  'vb6com.c','vb6com_manifest.c','vb6com_invoke.c','vb6com_pack.c','vb6com_wrap.c',
  'vb6com_sink.c','vb6com_foreach.c','vb6com_collection.c','vb6com_collection_enum.c',
  'vb6com_regexp.c','vb6com_dict.c','vb6com_fso.c',
  # di stubs
  'vb6_di_stubs.c','vb6_di_win32_stubs.c','vb6_di_user32_stubs.c','vb6_di_gdiplus_draw_stubs.c',
  'vb6_di_gdiplus_text_stubs.c','vb6_di_gdiplus_image_stubs.c','vb6_di_gdiplus_brush_stubs.c',
  'vb6_di_gdiplus_path_stubs.c','vb6_di_crypto_stubs.c','vb6_di_com_stubs.c','vb6_di_net_stubs.c',
  'vb6_di_shell_stubs.c','vb6_di_unknown_stubs.c',
  # comserver
  'vb6comserver.c','vb6comserver_obj.c','vb6comserver_factory.c','vb6comserver_cp.c','vb6comserver_pci.c'
)

# 与 compileFlagsFor(isRtl=true) 逐字一致的公共 flags
$flags = @("/I`"$RtlDir`"","/Od","/std:c11","/DUNICODE","/D_UNICODE","/utf-8",
           "/D_CRT_SECURE_NO_WARNINGS","/D_CRT_NONSTDC_NO_WARNINGS","/W3","/D_WIN32_IE=0x0600","/Gy")
if ($Arch -eq 'x86') { if ($DebugCrt) { $flags += @('/MTd','/D_DEBUG') } else { $flags += '/MT' } }

$cl = (Get-Command cl.exe -EA SilentlyContinue).Source
$lib = (Get-Command lib.exe -EA SilentlyContinue).Source
if (-not $cl) { throw "cl.exe not found — run inside a 'vcvarsall $Arch' shell" }
if (-not $lib) { throw "lib.exe not found — run inside a 'vcvarsall $Arch' shell" }

# 用响应文件传参：绕开 PowerShell↔native 的引号歧义（D9024「无法识别文件类型」根因），
# 且路径含空格也安全。flags 与源路径都进 .rsp（cl/link 原生支持 @rsp）。
function New-Rsp($path, $lines) {
    $enc = New-Object System.Text.UTF8Encoding($true)  # UTF-8 BOM: cl @rsp 需要
    [System.IO.File]::WriteAllLines($path, $lines, $enc)
}
$objs = @()
foreach ($s in $rtlSrcs) {
    $src = Join-Path $RtlDir $s
    if (-not (Test-Path $src)) { Write-Warning "missing $s (skip)"; continue }
    $obj = Join-Path $Out (($s -replace '\.c$','') + ".obj")
    $rsp = Join-Path $Out ("_cl_" + ($s -replace '\.c$','') + ".rsp")
    New-Rsp $rsp (@($flags) + @("/c","/Fo`"$obj`"","`"$src`""))
    & $cl /nologo "@$rsp" | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "cl failed on $s (exit $LASTEXITCODE)" }
    $objs += $obj
}
$outLib = Join-Path $Out "c3rtl_$Arch$(if($DebugCrt){'d'}else{''}).lib"
$libRsp = Join-Path $Out "_lib.rsp"
New-Rsp $libRsp ((@("/OUT:`"$outLib`"") + ($objs | ForEach-Object { "`"$_`"" })))
& $lib /nologo "@$libRsp" | Out-Host
if ($LASTEXITCODE -ne 0) { throw "lib failed (exit $LASTEXITCODE)" }
Write-Host "[build_rtl_libs] OK -> $outLib  ($(($objs|Measure-Object).Count) objs)"
