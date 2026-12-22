# check_b857_crossform_popupmenu.ps1 - 裸 PopupMenu <OtherForm>.<Menu> 跨窗体代理 (账 #b857)
#
# 病因 (KafraDesk frmMain.Form_MouseDown: `PopupMenu mnuForm.mnu1`):
#   - 主窗体 frmMain 自身没有 VB.Menu, 菜单 mnu1 挂在隐藏窗体 mnuForm 上;
#   - 旧裸 PopupMenu 分支只取菜单短名 mnu1, 再用当前模块 GetMenu(frmMain) 取子菜单 -> NULL,
#     运行期右键弹不出菜单。b851 的限定式 `mnuForm.PopupMenu ...` 已走跨窗体代理,
#     但裸 PopupMenu 的窗体限定实参未覆盖。
#
# 判据:
#   R1 cgen_call 裸 PopupMenu 分支: 首实参为 MemberAccessExpr(窗体名.菜单名) 且宿主是
#      另一已知窗体 -> 发 vb6_MenuTrackPopupProxy(vb6_form_ctrl_<Form>_<Menu>(), vb6_form_hwnd_<Form>());
#   R2 夹具 b857_crossform_popupmenu (F1 无菜单, F2 拥有 m1, 窗体与模块各一处裸 PopupMenu);
#   R3 run_tests 静态门 / 夹具 / emit 正反针登记在位。
#
# 用法: powershell -File scripts\check_b857_crossform_popupmenu.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$callC = Join-Path $root 'src\backend\stmt\cgen_call.cpp'
$runner = Join-Path $root 'tests\run_tests.ps1'
$dir = Join-Path $root 'tests\b857_crossform_popupmenu'
$vbp = Join-Path $dir 'B857.vbp'
$f1 = Join-Path $dir 'F1.frm'
$f2 = Join-Path $dir 'F2.frm'
$mod = Join-Path $dir 'Mod857.bas'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$cc = Read-Text $callC
Has "R1 cgen_call 标记 b857 且识别 MemberAccess 实参" (
    $cc.Contains('b857:') -and $cc.Contains('a0 && a0->kind == ASTNodeKind::MemberAccessExpr') -and
    $cc.Contains('maArg.memberName'))
Has "R1 跨窗体实参发 MenuTrackPopupProxy + 宿主窗体 hwnd" (
    $cc.Contains('vb6_MenuTrackPopupProxy(" + acc + "(), (void*)vb6_form_hwnd_') -and
    $cc.Contains('knownFormModuleNames_.count(ownerFormLower)'))
Has "R1 新分支位于旧菜单短名回落之前" (
    ($cc.IndexOf('b857:') -gt 0) -and ($cc.IndexOf('std::string menuName;') -gt $cc.IndexOf('b857:')))
Has "R1 既有 b851 限定式路径仍在" (
    $cc.Contains('ownerFormLowerX != Symbol::toLower(moduleName_)') -and
    $cc.Contains('vb6_MenuTrackPopupProxy(" + accX'))

Has "R2 B857.vbp 在位" (Test-Path -LiteralPath $vbp)
Has "R2 F1.frm / F2.frm / Mod857.bas 在位" (
    (Test-Path -LiteralPath $f1) -and (Test-Path -LiteralPath $f2) -and (Test-Path -LiteralPath $mod))
Has "R2 F1 无自有菜单且触发裸 PopupMenu F2.m1" (
    (-not (Read-Text $f1).Contains('Begin VB.Menu')) -and (Read-Text $f1).Contains('PopupMenu F2.m1'))
Has "R2 F2 拥有 m1 菜单" ((Read-Text $f2).Contains('Begin VB.Menu m1'))
Has "R2 模块也覆盖裸 PopupMenu F2.m1" ((Read-Text $mod).Contains('PopupMenu F2.m1'))

$rt = Read-Text $runner
Has "R3 run_tests 登记静态门" ($rt.Contains('check_b857_crossform_popupmenu.ps1'))
Has "R3 run_tests 登记夹具" ($rt.Contains('b857_crossform_popupmenu\B857.vbp'))
Has "R3 run_tests 正针 (跨窗体 Proxy 指向 F2)" (
    $rt.Contains('vb6_MenuTrackPopupProxy(vb6_form_ctrl_F2_m1(), (void*)vb6_form_hwnd_F2());'))
Has "R3 run_tests 反针 (不指向当前窗体 F1)" ($rt.Contains('vb6_form_ctrl_F1_m1'))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b857 裸 PopupMenu 跨窗体代理 + 夹具/登记在位" -ForegroundColor Green
exit 0