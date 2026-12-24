# check_b860_listview_selecteditem.ps1 - ListView.SelectedItem 对象链 (账 #b860)
#
# 病因 (KafraDesk frmPopup.ListView1_DblClick / OpenFolder):
#   旧发码把 `ListView1.SelectedItem.Text` 发成
#   `vb6_ComGetProp(vb6_ComGetObjectProp(vb6_hwnd_ListView1, L"SelectedItem"), L"Text")`
#   ⇒ 拿 HWND 当 IDispatch 问 SelectedItem, 运行期直接 438
#   ([C3_HOST_438 #1] site=GetProp name="SelectedItem")。
#   RTL 也没有 SelectedItem 对象出口; 且 GetSelectedIndex 只读内部快照, 用户真点击
#   选中行后原生 SysListView32 状态没回读到内部 items[].selected。
#
# 判据:
#   R1 cgen_state.inc 的 memberCollectionObjectExpr 认 selecteditem 并返回
#      vb6_ListView_SelectedItem; isObjectReturningCallText293 同步认该前缀。
#   R2 generic_access 两处链式接收者前缀清单都认 vb6_ListView_SelectedItem(。
#   R3 RTL 新增 vb6_ListView_SelectedItem (无选中回 NULL), 头文件有声明;
#      vb6_ListView_GetSelectedIndex 先问原生 LVM_GETNEXTITEM / LVNI_SELECTED。
#   R4 夹具 b860_lv_selecteditem 覆盖 Is Nothing / Text / Index + run_tests 静态门/
#      emit 针/双架构运行期登记在位。
#
# 用法: powershell -File scripts\check_b860_listview_selecteditem.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$state = Join-Path $root 'src\backend\detail\util\cgen_state.inc'
$generic = Join-Path $root 'src\backend\detail\expr\cgen_expr_member_generic_access.inc'
$lv = Join-Path $root 'src\rtl\core\vb6forms\vb6forms_listview.c'
$mo = Join-Path $root 'src\rtl\core\vb6forms\vb6forms_memberobj.c'
$hdr = Join-Path $root 'src\rtl\core\vb6forms\vb6forms_prop_ctrl.h'
$runner = Join-Path $root 'tests\run_tests.ps1'
$dir = Join-Path $root 'tests\b860_lv_selecteditem'
$vbp = Join-Path $dir 'B860.vbp'
$frm = Join-Path $dir 'Form1.frm'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$sc = Read-Text $state
Has "R1 memberCollectionObjectExpr 认 selecteditem" (
    $sc.Contains('if (mem == "selecteditem")') -and
    $sc.Contains('return "vb6_ListView_SelectedItem((void*)" + lvHwnd + ")";'))
Has "R1 isObjectReturningCallText293 认 SelectedItem 对象出口" (
    $sc.Contains('expr.rfind("vb6_ListView_SelectedItem(", 0) == 0'))

$gc = Read-Text $generic
$gcount = ([regex]::Matches($gc, 'find\("vb6_ListView_SelectedItem\("\)')).Count
Has "R2 generic_access 两处链式接收者都认 SelectedItem 前缀 (实际 $gcount)" ($gcount -ge 2)

$lc = Read-Text $lv
Has "R3 GetSelectedIndex 先问原生 LVM_GETNEXTITEM" (
    $lc.Contains('LVM_GETNEXTITEM') -and $lc.Contains('LVNI_SELECTED') -and
    $lc.Contains('SendMessageW(v->hwnd, LVM_GETNEXTITEM, (WPARAM)-1, LVNI_SELECTED)'))
$mc = Read-Text $mo
Has "R3 RTL 新增 vb6_ListView_SelectedItem 并委托 GetSelectedIndex/ListItemAt" (
    $mc.Contains('void* vb6_ListView_SelectedItem(void* hwnd)') -and
    $mc.Contains('vb6_ListView_GetSelectedIndex(hwnd)') -and
    $mc.Contains('return vb6_ListView_ListItemAt(hwnd, idx);'))
$hc = Read-Text $hdr
Has "R3 头文件声明 vb6_ListView_SelectedItem" ($hc.Contains('void*   vb6_ListView_SelectedItem(void* hwnd);'))

Has "R4 B860.vbp / Form1.frm 在位" ((Test-Path -LiteralPath $vbp) -and (Test-Path -LiteralPath $frm))
$fc = Read-Text $frm
Has "R4 夹具点名 Is Nothing / Text / Index" (
    $fc.Contains('ListView1.SelectedItem Is Nothing') -and
    $fc.Contains('ListView1.SelectedItem.Text') -and
    $fc.Contains('ListView1.SelectedItem.Index') -and
    $fc.Contains('ListView1.ListItems(2).Selected = True'))

$rt = Read-Text $runner
Has "R4 run_tests 登记静态门脚本" ($rt.Contains('check_b860_listview_selecteditem.ps1'))
Has "R4 run_tests 登记夹具 emit 正针" (
    $rt.Contains('b860_lv_selecteditem_shape') -and $rt.Contains('vb6_ListView_SelectedItem((void*)vb6_hwnd_ListView1)'))
Has "R4 run_tests 登记夹具 emit 反针" ($rt.Contains('b860_lv_selecteditem_no_hwnd_getprop'))
Has "R4 run_tests 登记双架构运行期" (
    $rt.Contains("Test-Vbp 'b860_lv_selecteditem'") -and $rt.Contains("Test-Vbp 'b860_lv_selecteditem_x86'"))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b860 ListView.SelectedItem 对象链 + 原生选中同步 + 夹具/登记在位" -ForegroundColor Green
exit 0