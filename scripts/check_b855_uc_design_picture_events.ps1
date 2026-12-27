# check_b855_uc_design_picture_events.ps1 - .ctl 设计面 PictureBox 事件接线 + 类/UC Me 的 legacy COM 接口适配器 (账 #b855)
#
# 病因 (实测 KafraDesk frmPopup 的 SuperRagButton 点击无响应/随后 WM_MOUSELEAVE 崩):
#   - .ctl 里设计期 PictureBox (picButtonMain) 的 Click/MouseDown/MouseMove/MouseUp/DblClick
#     处理器虽然生成 C 函数, 但 ucHostInit 只 vb6_UC_CreateDesignPicture 创建 STATIC 子窗,
#     从未生成/挂接该子窗的 WndProc 子类 -> 事件全是死码;
#   - 接通事件后, RagButton2.ctl 的 UserControl_Initialize 调用 cSubclass.Subclass hWnd, Me;
#     cSubclass 壳代码按真 COM 对象布局 (`*self == vtbl`, 槽 7/8 = 0x1c/0x20) 回调,
#     但类/UC 模块把裸 vb6_cls_* 传给 vb6_ComIface_* 形参 -> 槽 8 读出 0 崩在 eip=0。
#
# 判据:
#   R1 cgen_form: 设计子控件事件循环纳 PictureBox, 生成 ucDesignPicProc_<child> 并在
#      PictureBox 分支 vb6_InstallControlSubclass 挂接;
#   R2 cgen_com: 类 legacy 接口生成持久 COM 适配器 (7 空槽 + adapter thunk, 类结构体
#      __legacy_com_<I> 槽, vb6_legacy_com_iface_<Cls>_<I> helper); 支持限定名短段回退;
#   R3 arg emit: 类/UC Me 传给 legacy COM 接口形参时改交持久适配视图指针;
#   R4 夹具 b855_uc_design_picture_events 与 run_tests 静态门/emit 正反针在位。
#
# 用法: powershell -File scripts\check_b855_uc_design_picture_events.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$formCpp = Join-Path $root 'src\backend\module\cgen_form.cpp'
$comCpp = Join-Path $root 'src\backend\module\cgen_com.cpp'
$cOpen = Join-Path $root 'src\backend\detail\base\cgen_base_generate_c_open.inc'
$argEmit = Join-Path $root 'src\backend\detail\expr\cgen_expr_call_arg_emit.inc'
$runner = Join-Path $root 'tests\run_tests.ps1'
$vbp = Join-Path $root 'tests\b855_uc_design_picture_events\B855.vbp'
$ctl = Join-Path $root 'tests\b855_uc_design_picture_events\PicCtl855.ctl'
$sink = Join-Path $root 'tests\b855_uc_design_picture_events\CSink855.cls'
$bas = Join-Path $root 'tests\b855_uc_design_picture_events\Mod855.bas'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$fc = Read-Text $formCpp
Has "R1 设计子控件事件循环纳 PictureBox" (
    $fc.Contains('const bool isPicB = child.controlType == FrmControlType::PictureBox;') -and
    $fc.Contains('(isPicB ? "_ucDesignPicProc_"') -and
    $fc.Contains('"_ucDesignEditProc_"'))
Has "R1 PictureBox 分支挂接子类 WndProc" (
    $fc.Contains('auto subIt = designEditSubMap.find(child.controlName);') -and
    # b907: 设计面子控件句柄统一走 kidHwndExpr (普通控件 vb6_hwnd_<name> / 控件数组
    # vb6_CtrlArr_GetAt(&vb6_arr_<name>, idx))，两者都必须挂同一枚子类 WndProc。
    $fc.Contains('vb6_InstallControlSubclass((void*)" + kidHwndExpr'))
Has "R1 PictureBox 不接 Key*/Change 语义" (
    $fc.Contains('if (!isPicB && !isImg && !isDg) ei.changeFn = eventHandlerFn(child.controlName, "_Change");'))

$cc = Read-Text $comCpp
Has "R2 类 legacy 接口生成 COM 适配 thunk 与 7 空槽表" (
    $cc.Contains('vb6_legacy_comimpl_') -and
    $cc.Contains('vb6_comvtbladapter_') -and
    $cc.Contains('NULL, NULL, NULL, NULL, NULL, NULL, NULL,'))
Has "R2 类 legacy 接口持久 helper 随实例" (
    $cc.Contains('vb6_legacy_com_iface_') -and
    $cc.Contains('me->__legacy_com_') -and
    $cc.Contains('.vtbl = (" + vtblName + "*)'))
Has "R2 限定名 legacy 接口按短段回退查形状" (
    $cc.Contains('ifaceShort = ifaceName.substr(shortDot + 1);') -and
    $cc.Contains('legacyIfaceSlots(ifaceShort)'))

$co = Read-Text $cOpen
Has "R2 类结构体追加 __legacy_com_<I> 持久槽" (
    $co.Contains('__legacy_com_" + ifaceId + ";') -and
    $co.Contains('vb6_iface_" + ifaceId'))

$ae = Read-Text $argEmit
Has "R3 类/UC Me 交 legacy COM 接口形参改交持久适配视图" (
    $ae.Contains('ASTNodeKind::MeExpr') -and
    $ae.Contains('vb6_legacy_com_iface_') -and
    $ae.Contains('(vb6_ComIface_') -and
    $ae.Contains('moduleImpl && hasSlots'))

Has "R4 B855.vbp 在位" (Test-Path -LiteralPath $vbp)
Has "R4 PicCtl855.ctl 在位" (Test-Path -LiteralPath $ctl)
Has "R4 CSink855.cls 在位" (Test-Path -LiteralPath $sink)
Has "R4 Mod855.bas 在位" (Test-Path -LiteralPath $bas)
Has "R4 夹具带 WinSubHook.tlb 引用" ((Read-Text $vbp).Contains('WinSubHook.tlb'))
Has "R4 夹具包含设计期 PictureBox + 五个鼠标处理器" (
    (Read-Text $ctl).Contains('Begin VB.PictureBox picMain') -and
    (Read-Text $ctl).Contains('Sub picMain_Click()') -and
    (Read-Text $ctl).Contains('Sub picMain_MouseDown(') -and
    (Read-Text $ctl).Contains('Sub picMain_MouseMove(') -and
    (Read-Text $ctl).Contains('Sub picMain_MouseUp(') -and
    (Read-Text $ctl).Contains('Sub picMain_DblClick()'))

$rt = Read-Text $runner
Has "R4 run_tests 登记静态门" ($rt.Contains('check_b855_uc_design_picture_events.ps1'))
Has "R4 run_tests 登记夹具" ($rt.Contains('b855_uc_design_picture_events\B855.vbp'))
Has "R4 run_tests 正针 (子类挂接 / 适配器 / 持久 helper)" (
    $rt.Contains('vb6_PicCtl855_ucDesignPicProc_picMain') -and
    $rt.Contains('vb6_InstallControlSubclass((void*)vb6_hwnd_picMain, (void*)vb6_PicCtl855_ucDesignPicProc_picMain);') -and
    $rt.Contains('vb6_legacy_com_iface_PicCtl855_iSubclass(me)'))
Has "R4 run_tests 反针 (旧裸 me 传参)" ($rt.Contains('vb6_CSink855_Bind(me->mSink, &me'))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b855 .ctl 设计 PictureBox 事件 + 类 legacy COM 适配器 + 夹具/登记在位" -ForegroundColor Green
exit 0