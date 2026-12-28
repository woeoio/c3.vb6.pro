# check_b955_uc_design_paint_datagrid_hover.ps1 - UC design paint + DataGrid hover gates
#
# Rules:
#   R1 cgen: UserControl design-time PictureBox dispatches _Paint on WM_PAINT /
#      WM_PRINTCLIENT with VB6_PaintDC set around below-proc self paint.
#   R2 cgen: UserControl design-time DataGrid installs the event subclass and routes
#      MouseMove/MouseDown/Click/Key events to the .ctl handlers.
#   R3 RTL: DataGrid paints SelBookmarks rows black with white text and invalidates
#      on Add/Remove/Clear.
#   R4 fixture + harness: tests\b955_uc_picture_paint_datagrid_hover + x64/x86 Test-Vbp.
#
# Usage: powershell -File scripts\check_b955_uc_design_paint_datagrid_hover.ps1 [-Root <dir>]  (PASS = exit 0)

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
    if ($c -lt $n) { $script:fail += ("$what expected >=$n occurrence(s) of [$lit], got $c") }
}

$cgenForm = Read-Root 'src\backend\module\cgen_form.cpp'
$gridC = Read-Root 'src\rtl\core\vb6forms\vb6forms_grid.c'
$ctrlC = Read-Root 'src\rtl\core\vb6forms\vb6forms_ctrl.c'
$styleInc = Read-Root 'src\backend\detail\module\cgen_form_ctrl_style_apply.inc'
$utilC = Read-Root 'src\backend\cgen_util_ctrl.cpp'
$fixtureUc = Read-Root 'tests\b955_uc_picture_paint_datagrid_hover\B955Uc.ctl'
$fixtureMod = Read-Root 'tests\b955_uc_picture_paint_datagrid_hover\Mod955.bas'
$harness = Read-Root 'tests\run_tests.ps1'

# R1 design PictureBox _Paint dispatch
Need-AtLeast 'R1 paintFn field' $cgenForm 'paintFn' 6
Need-AtLeast 'R1 _Paint handler fn' $cgenForm '"_Paint"' 1
Need-AtLeast 'R1 PaintDC set' $cgenForm 'VB6_PaintDC' 3
Need-AtLeast 'R1 below proc call' $cgenForm 'vb6_GetOriginalWndProc' 2
Need-AtLeast 'R1 UC owner lookup' $cgenForm 'vb6_UC_DesignCtrlOwner' 3
Need-AtLeast 'R1 PaintDC remove' $cgenForm 'RemovePropW' 2

# R2 design DataGrid event subclass (b956: never auto Set/ReleaseCapture; own capture)
Need-AtLeast 'R2 design grid proc' $cgenForm '"_ucDesignGridProc_"' 1
Need-AtLeast 'R2 no auto capture on DataGrid' $cgenForm 'if (!designIsGrid && (!ei.mouseMoveFn.empty() || !ei.mouseUpFn.empty()))' 1
Need-AtLeast 'R2 no auto release on DataGrid' $cgenForm 'if (!designIsGrid)' 1
Need-AtLeast 'R2 DataGrid in design sub loop' $cgenForm 'child.controlType == FrmControlType::DataGrid' 2
Need-AtLeast 'R2 install subclass' $cgenForm 'vb6_InstallControlSubclass' 3
Need-AtLeast 'R2 grid MouseMove event' $cgenForm '"_MouseMove"' 1

# R3 DataGrid hover black row
Need-AtLeast 'R3 bookmark helper' $gridC 'static int gridRowBookmarked(struct vb6_Grid* g, int r)' 1
Need-AtLeast 'R3 helper call' $gridC 'int rowBookmarked = gridRowBookmarked(g, r);' 1
Need-AtLeast 'R3 black fill' $gridC 'CreateSolidBrush(RGB(0, 0, 0))' 1
Need-AtLeast 'R3 white text?' $gridC 'RGB(255, 255, 255)' 1
Need-AtLeast 'R3 hover row invalidation helper' $gridC 'static void gridInvalidateRow(struct vb6_Grid* g, int r)' 1
Need-AtLeast 'R3 add invalidates row' $gridC 'if (!already) gridInvalidateRow(g, (int)bm - 1);' 1
Need-AtLeast 'R3 remove invalidates row' $gridC 'gridInvalidateRow(g, (int)removed - 1);' 1
Need-AtLeast 'R3 clear invalidates rows' $gridC 'gridInvalidateRow(g, (int)g->sel[k] - 1);' 1

# R3b b956: 窗口被原生 SetWindowPos 收成 0x0 后 VB 属性几何保持缓存（ComBoxGrid 再次打开）
Need-AtLeast 'R3b zero-px keeps cached geometry' $ctrlC 'if (actualPx == 0) return (double)v;' 1

# R3c b957: hover 移动时双缓冲整幅 BitBlt + 只失效书签行条带，消除下拉列表闪烁
Need-AtLeast 'R3c double buffer memDC' $gridC 'CreateCompatibleDC(dc)' 1
Need-AtLeast 'R3c double buffer bitmap' $gridC 'CreateCompatibleBitmap(dc, w, h)' 1
Need-AtLeast 'R3c double buffer blt' $gridC 'BitBlt(dc, 0, 0, w, h, mem, 0, 0, SRCCOPY);' 1
Need-AtLeast 'R3c paint uses mem buffer' $gridC 'gridPaint(g, mem, rc);' 1

# R3d b958: 网格几何与鼠标事件的缇↔像素折算统一走真实 DPI；RowContaining 加 topRow
Need-AtLeast 'R3d gridPx real dpi' $gridC 'int px = vb6_TwipToY(tw);' 1
Need-AtLeast 'R3d gridColPx real dpi' $gridC 'return vb6_TwipToX(tw);' 1
Need-AtLeast 'R3d rowcontaining pixel' $gridC 'yPx = vb6_TwipToY((int)yTw);' 1
Need-AtLeast 'R3d rowcontaining topRow' $gridC 'r = g->topRow + (yPx - headH) / rowH;' 1
Need-AtLeast 'R3d colcontaining pixel' $gridC 'xPx = vb6_TwipToX((int)xTw);' 1

# R3e b959: 标准竖向滚动条可拖动（创建样式 WS_VSCROLL + 拇指消息）
Need-AtLeast 'R3e ShowScrollBar visibility' $gridC 'ShowScrollBar(g->hwnd, SB_VERT, g->rows > visibleRows);' 1
Need-AtLeast 'R3e SB_THUMBPOSITION' $gridC 'case SB_THUMBPOSITION:' 1
Need-AtLeast 'R2b design DataGrid WS_VSCROLL' $cgenForm '0x50200000L' 1
Need-AtLeast 'R2b top-level DataGrid WS_VSCROLL' $styleInc 'b959: 自绘 DataGrid 用标准非客户区竖向滚动条' 1
Need-AtLeast 'R2b container DataGrid WS_VSCROLL' $utilC 'b959: 与顶层创建样式同口径' 1

# R4 fixture + harness
Need-AtLeast 'R4 fixture paint handler' $fixtureUc 'Private Sub picMark_Paint()' 1
Need-AtLeast 'R4 fixture grid MouseMove' $fixtureUc 'Private Sub dgGrid_MouseMove(' 1
Need-AtLeast 'R4 fixture RunTest' $fixtureUc 'Public Sub RunTest()' 1
Need-AtLeast 'R4 fixture SelBookmarks' $fixtureUc 'dgGrid.SelBookmarks.Add dgGrid.RowBookmark(r)' 1
Need-AtLeast 'R4 fixture no-arg call' $fixtureMod 'Call Form955.Uc1.RunTest' 1
Need-AtLeast 'R4 fixture capture preserved' $fixtureUc 'Call SetCapture(dgGrid.hWnd)' 1
Need-AtLeast 'R4 fixture capture assert' $fixtureUc 'B955-CAPTURE=' 1
Need-AtLeast 'R4 fixture geom keep' $fixtureUc 'Call SetWindowPos(dgGrid.hWnd, 0, 0, 0, 0, 0, &H80)' 1
Need-AtLeast 'R4 fixture geom assert' $fixtureUc 'B955-GEOM-KEEP=' 1
Need-AtLeast 'R4 fixture SetWindowPos declare' $fixtureMod 'Declare Function SetWindowPos' 1
Need-AtLeast 'R4 fixture hover update rect' $fixtureUc 'GetUpdateRect(dgGrid.hWnd, rcUpd, 0)' 1
Need-AtLeast 'R4 fixture hover rect assert' $fixtureUc 'B955-HOVER-INVALID=' 1
Need-AtLeast 'R4 fixture GetUpdateRect declare' $fixtureMod 'Declare Function GetUpdateRect' 1
Need-AtLeast 'R4 fixture row dpi assert' $fixtureUc 'B955-ROW-DPI=' 1
Need-AtLeast 'R4 fixture row px assert' $fixtureUc 'B955-ROW-PX=' 1
Need-AtLeast 'R4 fixture scroll hover assert' $fixtureUc 'B955-SCROLL-HOVER=' 1
Need-AtLeast 'R4 fixture vscroll send' $fixtureUc 'SendMessage dgGrid.hWnd, &H115, 1, 0' 3
Need-AtLeast 'R4 fixture scrollstyle assert' $fixtureUc 'B955-SCROLLSTYLE=' 1
Need-AtLeast 'R4 fixture thumbtrack assert' $fixtureUc 'B955-THUMBTRACK=' 1
Need-AtLeast 'R4 fixture thumbpos assert' $fixtureUc 'B955-THUMBPOS=' 1
Need-AtLeast 'R4 fixture GetWindowLong declare' $fixtureMod 'Declare Function GetWindowLong' 1
Need-AtLeast 'R4 harness scrollstyle needle' $harness "'B955-SCROLLSTYLE=1'" 1
Need-AtLeast 'R4 harness thumbtrack needle' $harness "'B955-THUMBTRACK=1'" 1
Need-AtLeast 'R4 harness thumbpos needle' $harness "'B955-THUMBPOS=1'" 1
Need-AtLeast 'R4 harness geom needle' $harness "'B955-GEOM-KEEP=4500x2400'" 1
Need-AtLeast 'R4 harness hover rect needle' $harness "'B955-HOVER-INVALID=1'" 1
Need-AtLeast 'R4 harness row dpi needle' $harness "'B955-ROW-DPI=1'" 1
Need-AtLeast 'R4 harness row px needle' $harness "'B955-ROW-PX=1'" 1
Need-AtLeast 'R4 harness scroll hover needle' $harness "'B955-SCROLL-HOVER=1'" 1
Need-AtLeast 'R4 harness x64' $harness "Test-Vbp 'b955_uc_design_paint_datagrid_hover'" 1
Need-AtLeast 'R4 harness x86' $harness "Test-Vbp 'b955_uc_design_paint_datagrid_hover_x86'" 1
Need-AtLeast 'R4 harness needles' $harness "'B955-PAINT=1'" 1
Need-AtLeast 'R4 harness static helper' $harness 'Test-UcDesignPaintDataGridHoverCompat' 2

if ($fail.Count -gt 0) {
    $fail | ForEach-Object { Write-Host ("FAIL: " + $_) }
    Write-Host ("b955_uc_design_paint_datagrid_hover: FAIL (" + $fail.Count + ")")
    exit 1
}
Write-Host "b955_uc_design_paint_datagrid_hover: PASS"
exit 0