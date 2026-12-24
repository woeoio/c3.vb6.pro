# check_b854_imagelist_dispatch.ps1 - KafraDesk 运行期 ImageList 皮肤链 (账 #b854)
#
# 病因 (实测 .build\runtime_kafra\err13.txt 708 条 C3_LATEBIND_MISS: 354 ListImages + 354 Draw):
#   - 无 `As` 返回类型的 Property Get (RagButtonResource.ImageResource) 只赋值给
#     vb6_ret_ImageResource 却不 return ⇒ 调用方拿到空 Variant ⇒ myImageList = Nothing;
#   - UserControl .ctl 设计面的无窗口 MSComctlLib.ImageList 在 ucHostInit 里从未创建
#     (vb6_com_ImageList1 恒 NULL)，设计期图也不灌;
#   - ImageList 本体是裸 Vb6ImageList*，不是 IDispatch; ListImage 也没有 Draw 成员;
#   - 生成码把 `frmPopup.ImageList1.ListImages("k")` 发成宿主属性
#     vb6_ComGetObjectProp(hwnd_frm, "ImageList1") ⇒ NULL 接收者;
#   - RagButtonResource 的 2x20 mid/midup 小图进不了 8x20 comctl32 ImageList，
#     需要保留原图供 Draw 原尺寸绘制，并给设计期 .frx 图现造 IPicture 供 .Picture 换肤。
#
# 判据:
#   R1 cgen_decl_prop 对所有 PropertyGet (含隐式 Variant) 发 return;
#   R2 cgen 窗体自身 ImageList 接收者直接交回 vb6_com_<name> 对象槽;
#   R3 cgen .ctl 的 ImageList 设计子控件发 ImageList_Create + AddDesignTimeImage;
#   R4 RTL ImageList = 真 IDispatch (ListImages 无参集合 / 单参 ListImage) + ListImage.Draw;
#   R5 RTL 保留原图 (小图占位 + 原尺寸 Draw + 设计期 Picture);
#   R6 夹具 b854_imagelist_dispatch 与 run_tests 静态门/emit 正反针在位。
#
# 用法: powershell -File scripts\check_b854_imagelist_dispatch.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$declProp = Join-Path $root 'src\backend\decl\cgen_decl_prop.cpp'
$formBuiltin = Join-Path $root 'src\backend\detail\expr\cgen_expr_member_form_builtin.inc'
$formCpp = Join-Path $root 'src\backend\module\cgen_form.cpp'
$ilC = Join-Path $root 'src\rtl\core\vb6forms\vb6forms_imagelist.c'
$moC = Join-Path $root 'src\rtl\core\vb6forms\vb6forms_memberobj.c'
$ilH = Join-Path $root 'src\rtl\core\vb6forms\vb6forms_prop_ctrl.h'
$runner = Join-Path $root 'tests\run_tests.ps1'
$vbp = Join-Path $root 'tests\b854_imagelist_dispatch\B854.vbp'
$frm = Join-Path $root 'tests\b854_imagelist_dispatch\Frm854.frm'
$ctl = Join-Path $root 'tests\b854_imagelist_dispatch\RagRes854.ctl'
$bas = Join-Path $root 'tests\b854_imagelist_dispatch\Mod854.bas'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$dp = Read-Text $declProp
Has "R1 PropertyGet 不再用 && node.returnType 跳过 return" (-not $dp.Contains('ProcKind::PropertyGet && node.returnType'))
Has "R1 PropertyGet 统一发 return currentReturnVar_" ($dp.Contains('if (node.propKind == ProcKind::PropertyGet) {') -and $dp.Contains('return " + currentReturnVar_ + ";'))

$fb = Read-Text $formBuiltin
Has "R2 窗体自身 ImageList 接收者发对象槽标记" (
    $fb.Contains('&& itCtrlMe->second == FrmControlType::ImageList) {') -and
    $fb.Contains('frmPopup.ImageList1.ListImages') -and
    $fb.Contains('comMemberName_.clear();'))

$fc = Read-Text $formCpp
Has "R3 .ctl 设计面 ImageList 创建 (ucHostInit)" (
    $fc.Contains('b854 (KafraDesk RagButtonResource.ImageResource)') -and
    $fc.Contains('if (!" + ilSlot + ") {') -and
    $fc.Contains('vb6_ImageList_AddDesignTimeImage((void*)" + ilSlot') -and
    $fc.Contains('vb6_ImageList_Create((void**)&" + ilSlot'))

$il = Read-Text $ilC
Has "R4 ImageList 本体实现 IDispatch vtable" (
    $il.Contains('const IDispatchVtbl* lpVtbl;') -and
    $il.Contains('g_vb6ImageListVtbl = {') -and
    $il.Contains('il_GetIDsOfNames') -and
    $il.Contains('il_Invoke') -and
    $il.Contains('L"ListImages"'))
Has "R4 ListImages 无参给集合 / 单参给 ListImage" (
    $il.Contains('vb6_MemberObj_ImageList_Item((void*)il, (void*)a0)') -and
    $il.Contains('vb6_ImageList_ListImages((void*)il)'))
Has "R5 小图占位保下标 + 原图保留" (
    $il.Contains('CreateCompatibleBitmap(sdc, il->w, il->h)') -and
    $il.Contains('HBITMAP orig = (HBITMAP)CopyImage(hbmp, IMAGE_BITMAP, 0, 0, 0)') -and
    $il.Contains('ImageList_Add(il->himl, blank, NULL)'))
Has "R5 ListImage.Draw 走原尺寸 BitBlt" (
    $il.Contains('ImageList_Draw(il->himl, i, (HDC)hdc, x, y, ILD_NORMAL)') -and
    $il.Contains('BitBlt((HDC)hdc, x, y, e->bw, e->bh, mdc, 0, 0, SRCCOPY)'))
Has "R5 设计期 .frx 图的 ListImage.Picture 现造 IPicture" (
    $il.Contains('OleCreatePictureIndirect(&pd, &IID_IPicture, TRUE, &pic)') -and
    $il.Contains('pd.bmp.hbitmap = copy'))

$mo = Read-Text $moC
Has "R4 ListImage 成员表含 Draw" ($mo.Contains('kListImageNames[] = { L"Key", L"Index", L"Picture", L"Draw", NULL }'))
Has "R4 ListImage.Draw 分派到 vb6_ImageList_DrawAt" (
    $mo.Contains('VB6_MEMD_LISTIMAGE_DRAW') -and
    $mo.Contains('vb6_ImageList_DrawAt(p->owner, p->index, hdc, x, y, style)') -and
    $mo.Contains('memInvokeListImage(p, (int)dispid, out, dp)'))
Has "R4 单参 ListImages 辅助在位" ($mo.Contains('void* vb6_MemberObj_ImageList_Item(void* slot, void* variant)'))

$hdr = Read-Text $ilH
Has "R4/R5 prop_ctrl.h 声明 DrawAt / ItemFromVariant" (
    $hdr.Contains('vb6_MemberObj_ImageList_Item') -and
    $hdr.Contains('vb6_ImageList_DrawAt'))

Has "R6 B854.vbp 在位" (Test-Path -LiteralPath $vbp)
Has "R6 Frm854.frm 在位" (Test-Path -LiteralPath $frm)
Has "R6 RagRes854.ctl 在位" (Test-Path -LiteralPath $ctl)
Has "R6 Mod854.bas 在位" (Test-Path -LiteralPath $bas)
$rt = Read-Text $runner
Has "R6 run_tests 登记静态门" ($rt.Contains('check_b854_imagelist_dispatch.ps1'))
Has "R6 run_tests 登记夹具" ($rt.Contains('b854_imagelist_dispatch\B854.vbp'))
Has "R6 run_tests 正针 (UC 创建 / getter return / 集合直路)" (
    $rt.Contains('vb6_ImageList_Create((void**)&vb6_com_ImageList1, 8, 20);') -and
    $rt.Contains('return vb6_ret_ImageResource;') -and
    $rt.Contains('vb6_ComCallObject(vb6_ImageList_ListImages((void*)vb6_com_ImageList1), L"Item"'))
Has "R6 run_tests 反针 (旧窗体宿主属性兜底)" ($rt.Contains('vb6_ComGetObjectProp(vb6_hwnd_Frm854, L"ImageList1")'))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b854 ImageList IDispatch + untyped Property Get + 夹具/登记在位" -ForegroundColor Green
exit 0