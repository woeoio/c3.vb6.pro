# check_b953_imagecombo.ps1 — ImageCombo 原生内建 (MSComctlLib.ImageCombo) 结构哨兵
#
# 规则:
#   R1 parser/cgen 识别 ImageCombo：FrmControlType::ImageCombo / 类名 VB6_IMAGECOMBO / 非容器判定。
#   R2 cgen 发射: 类注册、设计期属性 (Style/Locked/Indentation/Text)、设计期 ImageList 绑定、
#      CBN_* 事件派发臂 (Click/Change/Dropdown) + 焦点臂 (code 3/4)、ComboItems/SelectedItem 成员对象。
#   R3 RTL 形态: vb6forms_imagecombo.c 存在；容器窗 + 内嵌 CBS_OWNERDRAWFIXED owner-draw combo；
#      WM_DRAWITEM/WM_MEASUREITEM 处理；控件样式写映射到 vb6_ImageCombo_Set*。
#   R4 集合对象: memberobj 的 VB6_MEMCK_COMBOITEMS / VB6_MEMK_COMBOITEM 与 ComboItems/SelectedItem 出口；
#      vb6com_invoke.c 的 VB6_IMAGECOMBO 兜底；Tab 导航不把容器当两站。
#   R5 构建登记: CMake / rtl_embedded.hpp(250) / rtl_embedded.cpp / driver_link / c3rtl.rc / build_rtl_libs。
#   R6 夹具 + 门禁登记: tests\b953_imagecombo\B953Form.frm 断言 + run_tests Test-Vbp (x64/x86) 登记。
#
# 用法: powershell -File scripts\check_b953_imagecombo.ps1 [-Root <目录>]   (PASS = exit 0)

param([string]$Root = "")
$ErrorActionPreference = 'Stop'
if ($Root -eq "") { $Root = Split-Path -Parent $PSScriptRoot }
$fail = @()

function Read-Root([string]$rel) {
    $p = Join-Path $Root $rel
    if (-not (Test-Path -LiteralPath $p)) { $script:fail += ("missing " + $rel); return "" }
    return [System.IO.File]::ReadAllText($p)
}
function Need-AtLeast([string]$what, [string]$t, [string]$lit, [int]$n) {
    if ($t.Length -eq 0) { $script:fail += ("$what source empty"); return }
    $c = ([regex]::Matches($t, [regex]::Escape($lit))).Count
    if ($c -lt $n) { $script:fail += ("$what expected >=$n occurrences of [$lit], got $c") }
}

$frmParserH = Read-Root 'src\project\frm_parser.hpp'
$frmParserCpp = Read-Root 'src\project\frm_parser.cpp'
$frmParserUtil = Read-Root 'src\project\frm_parser_util.cpp'
$ctrlCpp = Read-Root 'src\backend\cgen_util_ctrl.cpp'
$stateInc = Read-Root 'src\backend\detail\util\cgen_state.inc'
$createInc = Read-Root 'src\backend\detail\module\cgen_form_create_controls.inc'
$styleInc = Read-Root 'src\backend\detail\module\cgen_form_ctrl_style_apply.inc'
$frameInc = Read-Root 'src\backend\detail\module\cgen_form_frame_menu.inc'
$wndCreateInc = Read-Root 'src\backend\detail\module\cgen_form_wndproc_create.inc'
$wndDispatchInc = Read-Root 'src\backend\detail\module\cgen_form_wndproc_dispatch.inc'
$formCpp = Read-Root 'src\backend\module\cgen_form.cpp'
$imgComboC = Read-Root 'src\rtl\core\vb6forms\vb6forms_imagecombo.c'
$memberC = Read-Root 'src\rtl\core\vb6forms\vb6forms_memberobj.c'
$propCtrlH = Read-Root 'src\rtl\core\vb6forms\vb6forms_prop_ctrl.h'
$formsC = Read-Root 'src\rtl\core\vb6forms\vb6forms.c'
$comInvokeC = Read-Root 'src\rtl\core\vb6com\vb6com_invoke.c'
$hpp = Read-Root 'src\driver\rtl_embedded.hpp'
$embCpp = Read-Root 'src\driver\rtl_embedded.cpp'
$linkCpp = Read-Root 'src\driver\driver_link.cpp'
$rc = Read-Root 'src\driver\c3rtl.rc'
$cmake = Read-Root 'CMakeLists.txt'
$rtlPs1 = Read-Root 'scripts\build_rtl_libs.ps1'
$fixture = Read-Root 'tests\b953_imagecombo\B953Form.frm'
$harness = Read-Root 'tests\run_tests.ps1'

# R1 parser 识别
Need-AtLeast 'R1 enum' $frmParserH 'ImageCombo' 1
Need-AtLeast 'R1 non-container' $frmParserCpp 'case FrmControlType::ImageCombo:' 1
Need-AtLeast 'R1 parse type' $frmParserUtil 'return FrmControlType::ImageCombo;' 1
Need-AtLeast 'R1 win32 class' $frmParserUtil 'return "VB6_IMAGECOMBO";' 1
Need-AtLeast 'R1 vb6 name' $frmParserUtil 'return "ImageCombo";' 1

# R2 cgen 发射
Need-AtLeast 'R2 class register' $createInc 'vb6_RegisterImageComboClass((void*)hInstance);' 1
Need-AtLeast 'R2 design style' $ctrlCpp 'void CCodeGen::emitImageComboDesignProps' 1
Need-AtLeast 'R2 design Style' $ctrlCpp 'vb6_ImageCombo_SetStyle' 1
Need-AtLeast 'R2 design Locked' $ctrlCpp 'vb6_ImageCombo_SetLocked' 1
Need-AtLeast 'R2 design Indentation' $ctrlCpp 'vb6_ImageCombo_SetIndentation' 1
Need-AtLeast 'R2 design ImageList bind' $frameInc 'vb6_ImageCombo_SetImageList((void*)' 1
Need-AtLeast 'R2 design prop consumed' $styleInc 'c3UsedProps.insert("ImageList");' 1
Need-AtLeast 'R2 read Text' $ctrlCpp '"vb6_ImageCombo_GetText"' 1
Need-AtLeast 'R2 write ImageList' $ctrlCpp '"vb6_ImageCombo_SetImageList"' 1
Need-AtLeast 'R2 event Click/Change/Dropdown' $wndCreateInc 'FrmControlType::ImageCombo' 1
Need-AtLeast 'R2 event Dropdown arm' $wndCreateInc '"_Dropdown"' 1
Need-AtLeast 'R2 focus arm' $wndDispatchInc 'FrmControlType::ImageCombo' 1
Need-AtLeast 'R2 ComboItems object expr' $stateInc 'vb6_ImageCombo_ComboItems((void*)' 1
Need-AtLeast 'R2 SelectedItem object expr' $stateInc 'vb6_ImageCombo_SelectedItem((void*)' 1
Need-AtLeast 'R2 imageComboVars_ register' $formCpp 'imageComboVars_.insert(c.controlName);' 1
Need-AtLeast 'R2 SetFocus route' $ctrlCpp 'case FrmControlType::ImageCombo:' 1

# R3 RTL 形态
Need-AtLeast 'R3 rtl file register class' $imgComboC 'void vb6_RegisterImageComboClass(void* hInstance)' 1
Need-AtLeast 'R3 container class' $imgComboC 'L"VB6_IMAGECOMBO"' 1
Need-AtLeast 'R3 owner-draw style' $imgComboC 'CBS_OWNERDRAWFIXED' 1
Need-AtLeast 'R3 draw item' $imgComboC 'static LRESULT icDrawItem' 1
Need-AtLeast 'R3 measure item' $imgComboC 'case WM_MEASUREITEM:' 1
Need-AtLeast 'R3 forward CBN' $imgComboC 'MAKEWPARAM(GetDlgCtrlID(hwnd), code)' 1
Need-AtLeast 'R3 style recreate' $imgComboC 'icDestroyChild(st);' 1
Need-AtLeast 'R3 image list draw' $imgComboC 'vb6_ImageList_DrawAt' 1
Need-AtLeast 'R3 AddItem table' $imgComboC 'int32_t vb6_ImageCombo_AddItem' 1
Need-AtLeast 'R3 header prototypes' $propCtrlH 'void    vb6_ImageCombo_SetStyle(void* hwnd, int32_t style);' 1

# R4 集合对象 / Tab / 晚绑定兜底
Need-AtLeast 'R4 member coll kind' $memberC '#define VB6_MEMCK_COMBOITEMS' 1
Need-AtLeast 'R4 member item kind' $memberC '#define VB6_MEMK_COMBOITEM' 1
Need-AtLeast 'R4 member invoke' $memberC 'memInvokeComboItem' 1
Need-AtLeast 'R4 member export items' $memberC 'void* vb6_ImageCombo_ComboItems(void* hwnd)' 1
Need-AtLeast 'R4 member export selected' $memberC 'void* vb6_ImageCombo_SelectedItem(void* hwnd)' 1
Need-AtLeast 'R4 Add 6 args' $memberC 'case VB6_MEMCK_COMBOITEMS:' 2
Need-AtLeast 'R4 native coll fallback' $comInvokeC 'if (_wcsicmp(cls, L"VB6_IMAGECOMBO") == 0)' 1
Need-AtLeast 'R4 tab container excluded' $formsC 'wcscmp(cls, L"VB6_IMAGECOMBO") == 0' 1

# R5 构建登记
Need-AtLeast 'R5 cmake' $cmake 'vb6forms_imagecombo.c' 1
Need-AtLeast 'R5 rtl_embedded.hpp id' $hpp 'RTL_VB6FORMS_IMAGECOMBO_C              = 250,' 1
Need-AtLeast 'R5 rtl_embedded.cpp' $embCpp 'vb6forms_imagecombo.c' 1
Need-AtLeast 'R5 driver_link' $linkCpp 'vb6forms_imagecombo.c' 1
Need-AtLeast 'R5 rcdata' $rc '250 RCDATA "../rtl/core/vb6forms/vb6forms_imagecombo.c"' 1
Need-AtLeast 'R5 build_rtl_libs' $rtlPs1 'vb6forms_imagecombo.c' 1

# R6 夹具 + 门禁登记
Need-AtLeast 'R6 fixture ImageCombo' $fixture 'Begin MSComctlLib.ImageCombo ImageCombo1' 1
Need-AtLeast 'R6 fixture items add' $fixture 'ImageCombo1.ComboItems.Add' 3
Need-AtLeast 'R6 fixture selected item' $fixture 'ImageCombo1.SelectedItem.Text' 1
Need-AtLeast 'R6 fixture style switch' $fixture 'ImageCombo1.Style = 2' 1
Need-AtLeast 'R6 fixture events' $fixture 'Private Sub ImageCombo1_Dropdown()' 1
Need-AtLeast 'R6 fixture needles' $fixture 'B953-IMAGECOMBO-OK=' 1
Need-AtLeast 'R6 fixture done' $fixture 'B953-DONE=1' 1
Need-AtLeast 'R6 harness list' $harness '"b953_imagecombo"' 1
Need-AtLeast 'R6 harness needles' $harness "'B953-IMAGECOMBO-OK=1'" 1
Need-AtLeast 'R6 harness x86' $harness '"$Tests\b953_imagecombo\B953ImageCombo.vbp" $b953Needles -Arch ''x86''' 1

if ($fail.Count -gt 0) {
    $fail | ForEach-Object { Write-Host ("FAIL: " + $_) }
    Write-Host ("b953_imagecombo: FAIL (" + $fail.Count + ")")
    exit 1
}
Write-Host "b953_imagecombo: PASS"
exit 0