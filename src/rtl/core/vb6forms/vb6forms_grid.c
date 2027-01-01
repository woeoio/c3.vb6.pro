/* vb6forms_grid.c —— DataGrid（Microsoft DataGrid Control 6.0，MSDATGRD.OCX）复刻。C30-5。
 *
 * 自绘表格，不加载 MSDATGRD.OCX。
 *   - 设计期绑定 Data/Adodc 引擎窗时走 vb6_Data_* 引擎读值（旧行为保留）；
 *   - 运行期 `Set DataGrid.DataSource = ADODB.Recordset` 时把记录集快照进本地缓存，
 *     并由伪 IDispatch 暴露 Columns / SelBookmarks / Bookmark / RowContaining 等
 *     网格成员（ComBoxGrid 示例 UserControl 包装 DataGrid 用到的面）。
 */

#include <windows.h>
#include <windowsx.h>   /* GET_X_LPARAM / GET_Y_LPARAM */
#include <stdio.h>
#include <string.h>
#include <wchar.h>
#include "vb6forms.h"
#include "vb6forms_internal.h"
#include "vb6forms_prop_ctrl.h"
#include "vb6com.h"
#include "vb6rtl_variant.h"
#include "vb6rtl_class_com.h"

#define VB6_GRID_CLASS L"VB6_DATAGRID"
#define VB6_GRID_MAX   32
#define VB6_GRID_MAXCOL 32
#define VB6_GRID_MAXROW 256
#define VB6_GRID_CELLW  64

struct vb6_Grid {
    HWND      hwnd;                 // NULL = 空槽
    HWND      src;                  // 引擎窗（Data 族 API 的入参）
    void*     dsObj;                // 运行期 COM Recordset（IDispatch*，AddRef 持有）
    wchar_t   dataSource[128];      // 设计期写的那一串（原样回读）
    int32_t   rows, cols;
    int32_t   snapRows, snapCols;   // 本地快照
    int32_t   rowSel, colSel;       // 0 基
    int32_t   topRow;               // 视口第一行（0 基）
    int32_t   scrollDrag, scrollDragOff; // b959: 捕获期间自管竖向滚动条拖动
    int32_t   headers;              // ColumnHeaders
    int32_t   allowAddNew, allowUpdate, allowDelete;
    int32_t   allowArrows, scrollBars, borderStyle, headLines, tabAction;
    int32_t   rowHeightTw;          // 存**缇**（VB6 口径），按真实 DPI 换像素
    int32_t   colWidthTw;           // 同上
    int32_t   colW[VB6_GRID_MAXCOL];
    int32_t   colVisible[VB6_GRID_MAXCOL];
    wchar_t   colName[VB6_GRID_MAXCOL][VB6_GRID_CELLW];
    wchar_t   colCaption[VB6_GRID_MAXCOL][VB6_GRID_CELLW];
    wchar_t   cells[VB6_GRID_MAXROW][VB6_GRID_MAXCOL][VB6_GRID_CELLW];
    double    sel[32];              // SelBookmarks（书签值：1 基行号 double）
    int32_t   selCount;
};

static struct vb6_Grid g_grid[VB6_GRID_MAX];

static struct vb6_Grid* gridOf(HWND hwnd) {
    int i;
    if (!hwnd) return NULL;
    for (i = 0; i < VB6_GRID_MAX; i++)
        if (g_grid[i].hwnd == hwnd) return &g_grid[i];
    return NULL;
}

static void gridResetData(struct vb6_Grid* g) {
    int c;
    if (!g) return;
    g->rows = 0;
    g->cols = 0;
    g->snapRows = 0;
    g->snapCols = 0;
    g->rowSel = 0;
    g->colSel = 0;
    g->topRow = 0;
    g->selCount = 0;
    for (c = 0; c < VB6_GRID_MAXCOL; c++) {
        g->colW[c] = g->colWidthTw > 0 ? g->colWidthTw : 1200;
        g->colVisible[c] = 1;
        g->colName[c][0] = 0;
        g->colCaption[c][0] = 0;
    }
}

static struct vb6_Grid* gridSlot(HWND hwnd) {
    struct vb6_Grid* g = gridOf(hwnd);
    int i;
    if (g || !hwnd) return g;
    for (i = 0; i < VB6_GRID_MAX; i++) {
        if (!g_grid[i].hwnd) {
            memset(&g_grid[i], 0, sizeof(g_grid[i]));
            g_grid[i].hwnd = hwnd;
            g_grid[i].headers = -1;        // VB6 缺省 True
            g_grid[i].allowAddNew = 0;
            g_grid[i].allowUpdate = -1;    // VB6 缺省 True
            g_grid[i].allowDelete = 0;
            g_grid[i].allowArrows = -1;
            g_grid[i].scrollBars = 0;
            g_grid[i].borderStyle = 1;
            g_grid[i].headLines = 1;
            g_grid[i].rowHeightTw = 300;   // 20 px @96dpi
            g_grid[i].colWidthTw = 1200;   // 80 px
            gridResetData(&g_grid[i]);
            return &g_grid[i];
        }
    }
    return NULL;
}

// 缇 → 像素（b958：按真实 DPI 折算；120 DPI 下 1 px = 12 缇，不能写死 /15，
// 否则 rowHeightTw=225 画成 15px 而鼠标事件 y 按 12 缇/px 换算，hover 行错位 1~2 行）
static int gridPx(int tw) {
    int px = vb6_TwipToY(tw);
    if (px < 8) px = 8;
    return px;
}

static int gridColPx(struct vb6_Grid* g, int c) {
    int tw;
    if (!g || c < 0 || c >= VB6_GRID_MAXCOL) return 0;
    if (!g->colVisible[c]) return 0;
    tw = g->colW[c];
    if (tw <= 0) tw = g->colWidthTw;
    return vb6_TwipToX(tw);
}

static void gridSyncCounts(struct vb6_Grid* g) {
    if (!g) return;
    if (g->dsObj) {
        g->rows = g->snapRows;
        g->cols = g->snapCols;
        if (g->cols > VB6_GRID_MAXCOL) g->cols = VB6_GRID_MAXCOL;
        return;
    }
    if (!g->src) {
        if (!g->dsObj && g->snapRows == 0 && g->snapCols == 0) { g->rows = 0; g->cols = 0; }
        return;
    }
    g->rows = vb6_Data_RecordCount(g->src);
    g->cols = vb6_Data_FieldCount(g->src);
    if (g->cols > VB6_GRID_MAXCOL) g->cols = VB6_GRID_MAXCOL;
}

static void gridClampSel(struct vb6_Grid* g) {
    if (g->rowSel < 0) g->rowSel = 0;
    if (g->rowSel > g->rows - 1) g->rowSel = g->rows > 0 ? g->rows - 1 : 0;
    if (g->colSel < 0) g->colSel = 0;
    if (g->colSel > g->cols - 1) g->colSel = g->cols > 0 ? g->cols - 1 : 0;
}

static void gridSeekSource(struct vb6_Grid* g) {
    int r;
    if (!g) return;
    if (g->dsObj) {
        if (g->rows > 0)
            vb6_ComSetProp(g->dsObj, L"Bookmark", vb6_ComPackDouble((double)(g->rowSel + 1)));
        return;
    }
    if (!g->src) return;
    r = 0;
    vb6_Data_MoveFirst(g->src);
    while (r < g->rowSel) {
        vb6_Data_MoveNext(g->src);
        r++;
    }
}

/* 把记录集逐格快照到本地缓存（小表够用；Recordset 当前行位置用 Bookmark 恢复） */
static void gridSnapshot(struct vb6_Grid* g) {
    void* fields;
    int nf, rc, r, c;
    void* saved;
    if (!g || !g->dsObj) return;
    gridResetData(g);
    fields = vb6_ComGetObjectProp(g->dsObj, L"Fields");
    nf = fields ? vb6_ComGetIntProp(fields, L"Count") : 0;
    if (nf < 0) nf = 0;
    if (nf > VB6_GRID_MAXCOL) nf = VB6_GRID_MAXCOL;
    rc = vb6_ComGetIntProp(g->dsObj, L"RecordCount");
    if (rc < 0 || rc == -1) rc = 0;
    if (rc > VB6_GRID_MAXROW) rc = VB6_GRID_MAXROW;
    g->snapCols = nf;
    g->snapRows = rc;
    if (fields) {
        for (c = 0; c < nf; c++) {
            void* fld = vb6_ComCallObject(fields, NULL, (void*[]){ vb6_ComPackInt(c) }, 1);
            int i;
            if (!fld) continue;
            {
                wchar_t* nm = vb6_ComGetStringProp(fld, L"Name");
                if (nm) {
                    wcsncpy(g->colName[c], nm, VB6_GRID_CELLW - 1);
                    wcsncpy(g->colCaption[c], nm, VB6_GRID_CELLW - 1);
                    SysFreeString((BSTR)nm);
                }
            }
            vb6_ReleaseObject((void**)&fld);
        }
    }
    if (rc > 0) {
        saved = vb6_ComGetProp(g->dsObj, L"Bookmark");
        vb6_ComVarFree((void*)vb6_ComCall(g->dsObj, L"MoveFirst", NULL, 0));
        for (r = 0; r < rc; r++) {
            for (c = 0; c < nf; c++) {
                if (fields) {
                    void* fld = vb6_ComCallObject(fields, NULL, (void*[]){ vb6_ComPackInt(c) }, 1);
                    if (fld) {
                        wchar_t* sv = vb6_ComGetStringProp(fld, L"Value");
                        if (sv) {
                            wcsncpy(g->cells[r][c], sv, VB6_GRID_CELLW - 1);
                            g->cells[r][c][VB6_GRID_CELLW - 1] = 0;
                            SysFreeString((BSTR)sv);
                        }
                        vb6_ReleaseObject((void**)&fld);
                    }
                }
            }
            if (r + 1 < rc)
                vb6_ComVarFree((void*)vb6_ComCall(g->dsObj, L"MoveNext", NULL, 0));
        }
        if (saved) vb6_ComSetProp(g->dsObj, L"Bookmark", saved);
    }
    if (fields) vb6_ReleaseObject((void**)&fields);
    g->cols = nf;
    g->rows = rc;
    g->rowSel = 0;
    g->colSel = 0;
    g->topRow = 0;
    gridClampSel(g);
}

static int gridRowBookmarked(struct vb6_Grid* g, int r) {
    int i;
    double bm;
    if (!g || r < 0) return 0;
    bm = (double)(r + 1);
    for (i = 0; i < g->selCount && i < 32; i++) {
        double v = g->sel[i];
        if (v > bm - 0.001 && v < bm + 0.001) return 1;
    }
    return 0;
}

/* b957: 只失效书签变化的那一行（整列宽），ComBoxGrid 的 DataGridCntl_MouseMove
 * 每次 Remove 0 + Add 同一书签时不再把整个网格刷白重画。 */
static void gridInvalidateRow(struct vb6_Grid* g, int r) {
    RECT rc;
    RECT rr;
    int rowH, headH, y;
    if (!g || !g->hwnd || r < 0) return;
    GetClientRect(g->hwnd, &rc);
    rowH = gridPx(g->rowHeightTw);
    headH = g->headers ? rowH : 0;
    y = rc.top + headH + (r - g->topRow) * rowH;
    if (y >= rc.bottom || y + rowH <= rc.top) return;
    rr.left = rc.left;
    rr.right = rc.right;
    rr.top = y < rc.top ? rc.top : y;
    rr.bottom = y + rowH > rc.bottom ? rc.bottom : y + rowH;
    InvalidateRect(g->hwnd, &rr, FALSE);
}

static void gridPaint(struct vb6_Grid* g, HDC dc, RECT rcClient) {
    int x, y, r, c, colX;
    int rowH, headH, w, h;
    int right, bottom;
    HFONT font;
    HBRUSH hb;
    wchar_t buf[VB6_GRID_CELLW];
    COLORREF oldText;
    int oldMode;
    if (!g || !dc) return;
    gridSyncCounts(g);
    gridClampSel(g);
    font = vb6_ControlFont(g->hwnd);
    if (font) {
        SelectObject(dc, font);
    }
    oldMode = SetBkMode(dc, TRANSPARENT);
    oldText = SetTextColor(dc, RGB(0, 0, 0));
    w = rcClient.right - rcClient.left;
    h = rcClient.bottom - rcClient.top;
    right = rcClient.right;
    bottom = rcClient.bottom;
    rowH = gridPx(g->rowHeightTw);
    headH = g->headers ? rowH : 0;

    FillRect(dc, &rcClient, (HBRUSH)GetStockObject(WHITE_BRUSH));
    /* 数据格 */
    y = rcClient.top + headH;
    for (r = g->topRow; r < g->rows && y < bottom; r++) {
        int rowBookmarked = gridRowBookmarked(g, r);
        if (rowBookmarked) {
            /* b955: SelBookmarks 选中的行按 VB6 DataGrid 悬停效果整行涂黑/白字 */
            RECT rowRc;
            rowRc.left = rcClient.left;
            rowRc.top = y;
            rowRc.right = right;
            rowRc.bottom = y + rowH;
            hb = CreateSolidBrush(RGB(0, 0, 0));
            FillRect(dc, &rowRc, hb);
            DeleteObject(hb);
        }
        colX = rcClient.left;
        for (c = 0; c < g->cols; c++) {
            int cw = gridColPx(g, c);
            if (cw <= 0) continue;
            if (colX >= right) break;
            {
                RECT cell;
                cell.left = colX;
                cell.top = y;
                cell.right = colX + cw;
                cell.bottom = y + rowH;
                if (rowBookmarked) {
                    SetTextColor(dc, RGB(255, 255, 255));
                } else if (r == g->rowSel && c == g->colSel) {
                    hb = CreateSolidBrush(RGB(0, 120, 215));
                    FillRect(dc, &cell, hb);
                    DeleteObject(hb);
                    SetTextColor(dc, RGB(255, 255, 255));
                } else {
                    SetTextColor(dc, RGB(0, 0, 0));
                }
                if (g->dsObj) {
                    wcsncpy(buf, g->cells[r][c], VB6_GRID_CELLW - 1);
                    buf[VB6_GRID_CELLW - 1] = 0;
                } else if (g->src) {
                    buf[0] = 0;
                    vb6_Data_FieldValueAt(g->src, r + 1, c + 1, buf, VB6_GRID_CELLW);
                    buf[VB6_GRID_CELLW - 1] = 0;
                } else buf[0] = 0;
                {
                    RECT tr = cell;
                    tr.left += 3;
                    tr.right -= 2;
                    DrawTextW(dc, buf, -1, &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);
                }
                {
                    HPEN pen = CreatePen(PS_SOLID, 1, RGB(200, 200, 200));
                    HPEN oldPen = (HPEN)SelectObject(dc, pen);
                    MoveToEx(dc, cell.right, cell.top, NULL);
                    LineTo(dc, cell.right, cell.bottom);
                    MoveToEx(dc, cell.left, cell.bottom, NULL);
                    LineTo(dc, cell.right, cell.bottom);
                    SelectObject(dc, oldPen);
                    DeleteObject(pen);
                }
            }
            colX += cw;
        }
        y += rowH;
    }
    /* 表头 */
    if (g->headers && headH > 0) {
        colX = rcClient.left;
        for (c = 0; c < g->cols; c++) {
            int cw = gridColPx(g, c);
            RECT hd;
            if (cw <= 0) continue;
            if (colX >= right) break;
            hd.left = colX;
            hd.top = rcClient.top;
            hd.right = colX + cw;
            hd.bottom = rcClient.top + headH;
            hb = CreateSolidBrush(RGB(240, 240, 240));
            FillRect(dc, &hd, hb);
            DeleteObject(hb);
            SetTextColor(dc, RGB(0, 0, 0));
            if (g->dsObj) {
                wcsncpy(buf, g->colCaption[c][0] ? g->colCaption[c] : g->colName[c], VB6_GRID_CELLW - 1);
                buf[VB6_GRID_CELLW - 1] = 0;
            } else if (g->src) {
                const wchar_t* fn = vb6_Data_FieldName(g->src, c + 1);
                if (fn) wcsncpy(buf, fn, VB6_GRID_CELLW - 1);
                else buf[0] = 0;
                buf[VB6_GRID_CELLW - 1] = 0;
            } else buf[0] = 0;
            {
                RECT tr = hd;
                tr.left += 3;
                tr.right -= 2;
                DrawTextW(dc, buf, -1, &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);
            }
            colX += cw;
        }
    }
    SetTextColor(dc, oldText);
    SetBkMode(dc, oldMode);
    (void)w; (void)h;
}

static int gridVisibleRows(struct vb6_Grid* g) {
    RECT rc;
    int rowH = gridPx(g->rowHeightTw), vis;
    if (rowH < 1) rowH = 1;
    GetClientRect(g->hwnd, &rc);
    vis = (rc.bottom - rc.top - (g->headers ? rowH : 0)) / rowH;
    return vis < 1 ? 1 : vis;
}

static void gridScrollMetrics(struct vb6_Grid* g, int* pTrackTop, int* pThumbTop, int* pThumbH, int* pMaxScroll) {
    RECT rc;
    int ch, sb, trackTop, trackH, rows, page, thumbH, maxScroll, thumbTop;
    GetClientRect(g->hwnd, &rc);
    ch = rc.bottom - rc.top;
    sb = GetSystemMetrics(SM_CXVSCROLL);
    if (sb < 1) sb = 17;
    trackTop = sb;
    trackH = ch - 2 * sb;
    if (trackH < 1) trackH = 1;
    rows = g->rows > 0 ? g->rows : 1;
    page = gridVisibleRows(g);
    if (page > rows) page = rows;
    thumbH = (int)((long long)trackH * page / rows);
    if (thumbH < sb) thumbH = sb;
    if (thumbH > trackH) thumbH = trackH;
    maxScroll = g->rows - gridVisibleRows(g);
    if (maxScroll < 0) maxScroll = 0;
    thumbTop = trackTop;
    if (maxScroll > 0 && trackH > thumbH)
        thumbTop = trackTop + (int)((long long)(trackH - thumbH) * g->topRow / maxScroll);
    if (pTrackTop) *pTrackTop = trackTop;
    if (pThumbTop) *pThumbTop = thumbTop;
    if (pThumbH) *pThumbH = thumbH;
    if (pMaxScroll) *pMaxScroll = maxScroll;
}

static void gridUpdateScroll(struct vb6_Grid* g) {
    SCROLLINFO si;
    RECT rc;
    int visibleRows;
    if (!g || !g->hwnd) return;
    GetClientRect(g->hwnd, &rc);
    visibleRows = (rc.bottom - rc.top - (g->headers ? gridPx(g->rowHeightTw) : 0)) / gridPx(g->rowHeightTw);
    if (visibleRows < 1) visibleRows = 1;
    memset(&si, 0, sizeof(si));
    si.cbSize = sizeof(si);
    si.fMask = SIF_RANGE | SIF_PAGE | SIF_POS;
    si.nMin = 0;
    si.nMax = g->rows > 0 ? g->rows - 1 : 0;
    si.nPage = (UINT)visibleRows;
    if (g->topRow > g->rows - visibleRows) g->topRow = g->rows - visibleRows;
    if (g->topRow < 0) g->topRow = 0;
    si.nPos = g->topRow;
    SetScrollInfo(g->hwnd, SB_VERT, &si, TRUE);
    /* b959: 真正挂上标准竖向滚动条（创建样式含 WS_VSCROLL）；行数不足时隐藏。 */
    ShowScrollBar(g->hwnd, SB_VERT, g->rows > visibleRows);
}

static LRESULT CALLBACK vb6_GridWndProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    struct vb6_Grid* g = gridSlot(hwnd);
    switch (msg) {
    case WM_CREATE:
        if (g) gridUpdateScroll(g);
        return 0;
    case WM_SIZE:
        if (g) { gridUpdateScroll(g); InvalidateRect(hwnd, NULL, TRUE); }
        return 0;
    case WM_PAINT:
        {
            PAINTSTRUCT ps;
            HDC dc = BeginPaint(hwnd, &ps);
            RECT rc;
            GetClientRect(hwnd, &rc);
            if (g) {
                /* b957: 双缓冲整幅绘制后一次 BitBlt，消除鼠标在下拉表内移动时
                 * 直接往窗口 DC 逐格 FillRect/DrawText 造成的闪烁。 */
                int w = rc.right - rc.left;
                int h = rc.bottom - rc.top;
                HDC mem = CreateCompatibleDC(dc);
                HBITMAP bmp = NULL;
                if (mem && w > 0 && h > 0)
                    bmp = CreateCompatibleBitmap(dc, w, h);
                if (mem && bmp) {
                    HBITMAP old = (HBITMAP)SelectObject(mem, bmp);
                    gridPaint(g, mem, rc);
                    BitBlt(dc, 0, 0, w, h, mem, 0, 0, SRCCOPY);
                    SelectObject(mem, old);
                } else {
                    gridPaint(g, dc, rc);
                }
                if (bmp) DeleteObject(bmp);
                if (mem) DeleteDC(mem);
            }
            EndPaint(hwnd, &ps);
        }
        return 0;
    case WM_ERASEBKGND:
        return 1;
    case WM_LBUTTONUP:
        if (g && g->scrollDrag) { g->scrollDrag = 0; return 0; }
        break;
    case WM_MOUSEMOVE:
        if (g && g->scrollDrag) {
            int y = GET_Y_LPARAM(lp);
            if (!(wp & MK_LBUTTON)) { g->scrollDrag = 0; break; }
            {
                RECT rc;
                int ch, sb, tt, ty, th, maxS, trackH, denom, rel, newTop = 0;
                GetClientRect(hwnd, &rc);
                ch = rc.bottom - rc.top;
                sb = GetSystemMetrics(SM_CXVSCROLL);
                if (sb < 1) sb = 17;
                gridScrollMetrics(g, &tt, &ty, &th, &maxS);
                trackH = ch - 2 * sb;
                if (trackH < 1) trackH = 1;
                denom = trackH - th;
                rel = (y - g->scrollDragOff) - tt;
                if (rel < 0) rel = 0;
                if (rel > denom) rel = denom;
                if (maxS > 0 && denom > 0)
                    newTop = (int)(((long long)rel * maxS + denom / 2) / denom);
                if (newTop != g->topRow) {
                    g->topRow = newTop;
                    gridUpdateScroll(g);
                    InvalidateRect(hwnd, NULL, FALSE);
                }
            }
            return 0;
        }
        break;
    case WM_LBUTTONDOWN:
        if (g) {
            int x = GET_X_LPARAM(lp), y = GET_Y_LPARAM(lp);
            int rowH = gridPx(g->rowHeightTw), headH = g->headers ? rowH : 0;
            int c, cx;
            RECT rc;
            gridSyncCounts(g);
            /* b959: ComBoxGrid 下拉期间鼠标捕获在网格上，点击非客户区竖向滚动条
             * 会被系统当作客户端 WM_LBUTTONDOWN 送来(坐标 x >= 客户区宽度)；
             * 这里按标准滚动条几何自行处理箭头/翻页/滑块拖动，且不改选中行。 */
            GetClientRect(hwnd, &rc);
            if (x >= rc.right && g->rows > gridVisibleRows(g)) {
                int sb = GetSystemMetrics(SM_CXVSCROLL);
                int tt, ty, th, maxS, ch = rc.bottom - rc.top;
                if (sb < 1) sb = 17;
                gridScrollMetrics(g, &tt, &ty, &th, &maxS);
                if (y < sb) g->topRow--;
                else if (y >= ch - sb) g->topRow++;
                else if (y >= ty && y < ty + th) { g->scrollDrag = 1; g->scrollDragOff = y - ty; }
                else if (y < ty) g->topRow -= gridVisibleRows(g);
                else g->topRow += gridVisibleRows(g);
                if (g->scrollDrag) return 0;
                if (g->topRow < 0) g->topRow = 0;
                if (g->topRow > maxS) g->topRow = maxS;
                gridUpdateScroll(g);
                InvalidateRect(hwnd, NULL, FALSE);
                return 0;
            }
            if (y >= headH) {
                int r = g->topRow + (y - headH) / rowH;
                if (r >= 0 && r < g->rows) g->rowSel = r;
            }
            cx = 0;
            for (c = 0; c < g->cols; c++) {
                int cw = gridColPx(g, c);
                if (cw <= 0) continue;
                if (x >= cx && x < cx + cw) { g->colSel = c; break; }
                cx += cw;
            }
            gridClampSel(g);
            gridSeekSource(g);
            InvalidateRect(hwnd, NULL, FALSE);
        }
        return 0;
    case WM_VSCROLL:
        if (g) {
            RECT rc;
            int visibleRows, old;
            GetClientRect(hwnd, &rc);
            visibleRows = (rc.bottom - rc.top - (g->headers ? gridPx(g->rowHeightTw) : 0)) / gridPx(g->rowHeightTw);
            if (visibleRows < 1) visibleRows = 1;
            old = g->topRow;
            switch (LOWORD(wp)) {
            case SB_LINEUP: g->topRow--; break;
            case SB_LINEDOWN: g->topRow++; break;
            case SB_PAGEUP: g->topRow -= visibleRows; break;
            case SB_PAGEDOWN: g->topRow += visibleRows; break;
            case SB_THUMBTRACK:
            case SB_THUMBPOSITION:
                g->topRow = HIWORD(wp);
                break;
            case SB_TOP: g->topRow = 0; break;
            case SB_BOTTOM: g->topRow = g->rows - visibleRows; break;
            }
            gridUpdateScroll(g);
            if (old != g->topRow) InvalidateRect(hwnd, NULL, FALSE);
        }
        return 0;
    case WM_MOUSEWHEEL:
        if (g) {
            int delta = GET_WHEEL_DELTA_WPARAM(wp);
            if (delta > 0) g->topRow -= 3; else g->topRow += 3;
            gridUpdateScroll(g);
            InvalidateRect(hwnd, NULL, FALSE);
        }
        return 0;
    case WM_DESTROY:
        if (g) {
            if (g->dsObj) vb6_ReleaseObject(&g->dsObj);
            memset(g, 0, sizeof(*g));
        }
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

void vb6_RegisterDataGridClass(void* hInstance) {
    WNDCLASSEXW wc;
    if (GetClassInfoW((HINSTANCE)hInstance, VB6_GRID_CLASS, NULL)) return;
    memset(&wc, 0, sizeof(wc));
    wc.cbSize = sizeof(wc);
    wc.style = CS_GLOBALCLASS | CS_DBLCLKS;
    wc.lpfnWndProc = vb6_GridWndProc;
    wc.hInstance = (HINSTANCE)hInstance;
    wc.hCursor = LoadCursorW(NULL, IDC_ARROW);
    wc.hbrBackground = (HBRUSH)GetStockObject(WHITE_BRUSH);
    wc.lpszClassName = VB6_GRID_CLASS;
    RegisterClassExW(&wc);
}

void vb6_DataGrid_Bind(void* hwnd, void* src) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    if (!g || !src) return;
    if (g->dsObj) vb6_ReleaseObject(&g->dsObj);
    g->src = (HWND)src;
    if (g->src) vb6_Data_MoveFirst(g->src);
    g->topRow = 0;
    g->rowSel = 0;
    g->colSel = 0;
    gridSyncCounts(g);
    gridClampSel(g);
    InvalidateRect((HWND)hwnd, NULL, TRUE);
}

void vb6_DataGrid_SetDataSourceName(void* hwnd, const wchar_t* name) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    if (!g) return;
    if (name) wcsncpy(g->dataSource, name, 127);
    else g->dataSource[0] = 0;
    InvalidateRect((HWND)hwnd, NULL, TRUE);
}

void* vb6_DataGrid_GetDataSourceObj(void* hwnd) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    return g ? g->dsObj : NULL;
}

void vb6_DataGrid_SetDataSourceObj(void* hwnd, void* obj) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    if (!g) return;
    g->src = NULL;
    if (g->dsObj) vb6_ReleaseObject(&g->dsObj);
    gridResetData(g);
    g->dsObj = obj;
    if (g->dsObj) {
        vb6_ComAddRefDispatch(g->dsObj);
        if (g->dsObj) gridSnapshot(g);
    }
    gridSyncCounts(g);
    gridUpdateScroll(g);
    InvalidateRect((HWND)hwnd, NULL, TRUE);
}

const void* vb6_DataGrid_GetDataSourceName(void* hwnd) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    if (!g) return NULL;
    return SysAllocString(g->dataSource);
}

int32_t vb6_DataGrid_GetRowCount(void* hwnd) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    if (!g) return 0;
    gridSyncCounts(g);
    return g->rows;
}

int32_t vb6_DataGrid_GetColCount(void* hwnd) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    if (!g) return 0;
    gridSyncCounts(g);
    return g->cols;
}

int32_t vb6_DataGrid_GetRow(void* hwnd) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    return g ? g->rowSel : 0;
}

void vb6_DataGrid_SetRow(void* hwnd, int32_t v) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    if (!g) return;
    g->rowSel = v;
    gridSyncCounts(g);
    gridClampSel(g);
    InvalidateRect((HWND)hwnd, NULL, FALSE);
}

int32_t vb6_DataGrid_GetCol(void* hwnd) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    return g ? g->colSel : 0;
}

void vb6_DataGrid_SetCol(void* hwnd, int32_t v) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    if (!g) return;
    g->colSel = v;
    gridSyncCounts(g);
    gridClampSel(g);
    InvalidateRect((HWND)hwnd, NULL, FALSE);
}

const void* vb6_DataGrid_GetText(void* hwnd) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    wchar_t buf[VB6_GRID_CELLW];
    if (!g) return SysAllocString(L"");
    gridSyncCounts(g);
    gridClampSel(g);
    buf[0] = 0;
    if (g->dsObj) {
        if (g->rowSel < VB6_GRID_MAXROW && g->colSel < VB6_GRID_MAXCOL)
            wcsncpy(buf, g->cells[g->rowSel][g->colSel], VB6_GRID_CELLW - 1);
    } else if (g->src) {
        vb6_Data_FieldValueAt(g->src, g->rowSel + 1, g->colSel + 1, buf, VB6_GRID_CELLW);
    }
    buf[VB6_GRID_CELLW - 1] = 0;
    return SysAllocString(buf);
}

int32_t vb6_DataGrid_GetColumnHeaders(void* hwnd) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    return g ? g->headers : 0;
}

void vb6_DataGrid_SetColumnHeaders(void* hwnd, int32_t v) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    if (!g) return;
    g->headers = v ? -1 : 0;
    InvalidateRect((HWND)hwnd, NULL, TRUE);
}

int32_t vb6_DataGrid_GetAllowAddNew(void* hwnd) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    return g ? g->allowAddNew : 0;
}

void vb6_DataGrid_SetAllowAddNew(void* hwnd, int32_t v) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    if (g) g->allowAddNew = v;
}

int32_t vb6_DataGrid_GetAllowUpdate(void* hwnd) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    return g ? g->allowUpdate : 0;
}

void vb6_DataGrid_SetAllowUpdate(void* hwnd, int32_t v) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    if (g) g->allowUpdate = v;
}

int32_t vb6_DataGrid_GetAllowDelete(void* hwnd) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    return g ? g->allowDelete : 0;
}

void vb6_DataGrid_SetAllowDelete(void* hwnd, int32_t v) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    if (g) g->allowDelete = v;
}

int32_t vb6_DataGrid_GetRowHeight(void* hwnd) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    return g ? g->rowHeightTw : 300;
}

void vb6_DataGrid_SetRowHeight(void* hwnd, int32_t v) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    if (!g) return;
    if (v > 0 && v <= 60) g->rowHeightTw = v * 15;
    else if (v > 0) g->rowHeightTw = v;
    InvalidateRect((HWND)hwnd, NULL, TRUE);
}

int32_t vb6_DataGrid_GetDefColWidth(void* hwnd) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    return g ? g->colWidthTw : 1200;
}

void vb6_DataGrid_SetDefColWidth(void* hwnd, int32_t v) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    int c;
    if (!g) return;
    if (v > 0) {
        g->colWidthTw = (v <= 60) ? v * 15 : v;
        for (c = 0; c < VB6_GRID_MAXCOL; c++)
            if (g->colW[c] == 0) g->colW[c] = g->colWidthTw;
    }
    InvalidateRect((HWND)hwnd, NULL, TRUE);
}

void vb6_DataGrid_SetDesignProps(void* hwnd, int32_t rowHeight, int32_t columnCount,
                                 int32_t allowAddNew, int32_t allowUpdate, int32_t allowDelete,
                                 int32_t allowArrows, int32_t columnHeaders, int32_t scrollBars,
                                 int32_t borderStyle, int32_t headLines, int32_t tabAction) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    if (!g) return;
    if (rowHeight > 0) g->rowHeightTw = (rowHeight <= 60) ? rowHeight * 15 : rowHeight;
    if (columnCount > 0 && columnCount <= VB6_GRID_MAXCOL) g->cols = columnCount;
    g->allowAddNew = allowAddNew;
    g->allowUpdate = allowUpdate;
    g->allowDelete = allowDelete;
    g->allowArrows = allowArrows;
    g->headers = columnHeaders ? -1 : 0;
    g->scrollBars = scrollBars;
    g->borderStyle = borderStyle;
    g->headLines = headLines;
    g->tabAction = tabAction;
    gridSyncCounts(g);
    gridUpdateScroll(g);
    InvalidateRect((HWND)hwnd, NULL, TRUE);
}

void vb6_DataGrid_Refresh(void* hwnd) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    if (!g) return;
    if (g->dsObj) gridSnapshot(g);
    else gridSyncCounts(g);
    gridClampSel(g);
    InvalidateRect((HWND)hwnd, NULL, TRUE);
}

void vb6_DataGrid_ReBind(void* hwnd) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    if (!g) return;
    if (g->src) vb6_Data_MoveFirst(g->src);
    vb6_DataGrid_Refresh(hwnd);
}

void vb6_DataGrid_ClearSelRows(void* hwnd) {
    struct vb6_Grid* g = gridSlot((HWND)hwnd);
    if (!g) return;
    g->selCount = 0;
    InvalidateRect((HWND)hwnd, NULL, FALSE);
}

/* ===== 伪 IDispatch：Columns 集合 / Column / SelBookmarks ===== */

#define DG_KIND_COLUMNS     1
#define DG_KIND_COLUMN      2
#define DG_KIND_SELBOOKMARK 3

typedef struct DgObj {
    const IDispatchVtbl* lpVtbl;
    LONG ref;
    struct vb6_Grid* g;
    int kind;
    int index;
} DgObj;

static DgObj g_dgObjs[VB6_GRID_MAX * 44];
static DgObj* dgGetObjFor(struct vb6_Grid* g, int kind, int index);

static DgObj* dgObjFor(struct vb6_Grid* g, int kind, int index) {
    int base, i;
    if (!g) return NULL;
    base = (int)(g - g_grid) * 44;
    for (i = 0; i < 44; i++) {
        DgObj* o = &g_dgObjs[base + i];
        if (o->g == g && o->kind == kind && o->index == index) return o;
    }
    for (i = 0; i < 44; i++) {
        DgObj* o = &g_dgObjs[base + i];
        if (!o->g) {
            memset(o, 0, sizeof(*o));
            o->lpVtbl = NULL;
            o->ref = 1;
            o->g = g;
            o->kind = kind;
            o->index = index;
            return o;
        }
    }
    return NULL;
}

static HRESULT STDMETHODCALLTYPE dgQI(IDispatch* self, REFIID riid, void** out) {
    if (!out) return E_POINTER;
    if (IsEqualIID(riid, &IID_IUnknown) || IsEqualIID(riid, &IID_IDispatch)) {
        *out = self;
        self->lpVtbl->AddRef(self);
        return S_OK;
    }
    *out = NULL;
    return E_NOINTERFACE;
}
static ULONG STDMETHODCALLTYPE dgAddRef(IDispatch* self) {
    DgObj* o = (DgObj*)self;
    if (!o) return 0;
    return (ULONG)InterlockedIncrement(&o->ref);
}
static ULONG STDMETHODCALLTYPE dgRelease(IDispatch* self) {
    DgObj* o = (DgObj*)self;
    if (!o) return 0;
    return (ULONG)InterlockedDecrement(&o->ref);
}
static HRESULT STDMETHODCALLTYPE dgGtiCount(IDispatch* self, UINT* n) {
    (void)self;
    if (n) *n = 0;
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE dgGti(IDispatch* self, UINT i, LCID lcid, ITypeInfo** ti) {
    (void)self; (void)i; (void)lcid;
    if (ti) *ti = NULL;
    return E_NOTIMPL;
}
static HRESULT STDMETHODCALLTYPE dgGetIDs(IDispatch* self, REFIID riid, LPOLESTR* names, UINT n, LCID lcid, DISPID* ids) {
    DgObj* o = (DgObj*)self;
    (void)riid;
    static const wchar_t* kColl[] = { L"Item", L"Count", NULL };
    static const wchar_t* kCol[]  = { L"Width", L"Value", L"Text", L"Caption", L"DataField",
                                      L"Visible", L"Locked", L"Alignment", L"NumberFormat",
                                      L"AllowSizing", NULL };
    static const wchar_t* kSel[]  = { L"Item", L"Count", L"Add", L"Remove", L"Clear", NULL };
    const wchar_t** tab = NULL;
    UINT i;
    (void)lcid;
    if (!o || !names || !ids) return E_INVALIDARG;
    if (o->kind == DG_KIND_COLUMNS) tab = kColl;
    else if (o->kind == DG_KIND_COLUMN) tab = kCol;
    else if (o->kind == DG_KIND_SELBOOKMARK) tab = kSel;
    for (i = 0; i < n; i++) {
        int j, found = 0;
        for (j = 0; tab && tab[j]; j++) {
            if (_wcsicmp(names[i], tab[j]) == 0) { ids[i] = (DISPID)(j + 1); found = 1; break; }
        }
        if (!found) ids[i] = DISPID_UNKNOWN;
    }
    return S_OK;
}

static int32_t dgArgLong(VARIANT* v) {
    VARIANT t;
    int32_t r = 0;
    if (!v) return 0;
    if (v->vt == VT_I4) return v->lVal;
    if (v->vt == VT_I2) return v->iVal;
    if (v->vt == VT_R8) return (int32_t)v->dblVal;
    if (v->vt == VT_BOOL) return v->boolVal ? -1 : 0;
    VariantInit(&t);
    if (SUCCEEDED(VariantChangeType(&t, v, 0, VT_I4))) r = t.lVal;
    VariantClear(&t);
    return r;
}

static double dgArgDouble(VARIANT* v) {
    VARIANT t;
    double r = 0;
    if (!v) return 0;
    if (v->vt == VT_R8) return v->dblVal;
    if (v->vt == VT_I4) return (double)v->lVal;
    VariantInit(&t);
    if (SUCCEEDED(VariantChangeType(&t, v, 0, VT_R8))) r = t.dblVal;
    VariantClear(&t);
    return r;
}

static void dgSetLong(VARIANT* res, int32_t v) {
    if (!res) return;
    VariantInit(res);
    res->vt = VT_I4;
    res->lVal = v;
}
/* b990: 句柄 (hWnd) 指针宽返回: x64 走 VT_I8, x86 维持 VT_I4。 */
static void dgSetLongPtr(VARIANT* res, void* p) {
    if (!res) return;
    VariantInit(res);
#if defined(_WIN64) || defined(__x86_64__)
    res->vt = VT_I8;
    res->llVal = (LONGLONG)(intptr_t)p;
#else
    res->vt = VT_I4;
    res->lVal = (LONG)(intptr_t)p;
#endif
}
static void dgSetDouble(VARIANT* res, double v) {
    if (!res) return;
    VariantInit(res);
    res->vt = VT_R8;
    res->dblVal = v;
}
static void dgSetStr(VARIANT* res, const wchar_t* s) {
    if (!res) return;
    VariantInit(res);
    res->vt = VT_BSTR;
    res->bstrVal = SysAllocString(s ? s : L"");
}
static void dgSetObj(VARIANT* res, DgObj* p) {
    if (!res) return;
    VariantInit(res);
    if (!p) return;
    p->ref++;
    res->vt = VT_DISPATCH;
    res->pdispVal = (IDispatch*)p;
}

static void dgColumnText(struct vb6_Grid* g, int c, wchar_t* out, int cap) {
    out[0] = 0;
    if (!g || c < 0 || c >= VB6_GRID_MAXCOL || cap <= 0) return;
    gridSyncCounts(g);
    if (g->dsObj) {
        if (g->rowSel >= 0 && g->rowSel < VB6_GRID_MAXROW) {
            wcsncpy(out, g->cells[g->rowSel][c], (size_t)cap - 1);
            out[cap - 1] = 0;
        }
    } else if (g->src) {
        vb6_Data_FieldValueAt(g->src, g->rowSel + 1, c + 1, out, cap);
        out[cap - 1] = 0;
    }
}

static HRESULT dgColInvoke(DgObj* o, DISPID id, WORD flags, VARIANT* a0, VARIANT* res) {
    struct vb6_Grid* g = o->g;
    int c = o->index;
    if (!g) return S_OK;
    if (id == DISPID_VALUE) {
        if (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) {
            if (c >= 0 && c < VB6_GRID_MAXCOL && a0) {
                dgColumnText(g, c, g->cells[g->rowSel < VB6_GRID_MAXROW ? g->rowSel : 0][c], VB6_GRID_CELLW);
            }
            return S_OK;
        }
        {
            wchar_t buf[VB6_GRID_CELLW];
            dgColumnText(g, c, buf, VB6_GRID_CELLW);
            dgSetStr(res, buf);
        }
        return S_OK;
    }
    switch (id) {
    case 1: /* Width */
        if (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) {
            int32_t v = dgArgLong(a0);
            if (c >= 0 && c < VB6_GRID_MAXCOL) {
                g->colW[c] = v;
                InvalidateRect(g->hwnd, NULL, TRUE);
            }
            return S_OK;
        }
        dgSetLong(res, (c >= 0 && c < VB6_GRID_MAXCOL) ? g->colW[c] : g->colWidthTw);
        return S_OK;
    case 2: /* Value */
        if (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) {
            if (c >= 0 && c < VB6_GRID_MAXCOL && a0) {
                wchar_t* sv = NULL;
                if (a0->vt == VT_BSTR) sv = a0->bstrVal;
                else { BSTR b = vb6_ComUnpackBSTR(a0); if (b) { wcsncpy(g->cells[g->rowSel < VB6_GRID_MAXROW ? g->rowSel : 0][c], b, VB6_GRID_CELLW - 1); SysFreeString(b); } }
                if (sv) {
                    wcsncpy(g->cells[g->rowSel < VB6_GRID_MAXROW ? g->rowSel : 0][c], sv, VB6_GRID_CELLW - 1);
                    g->cells[g->rowSel < VB6_GRID_MAXROW ? g->rowSel : 0][c][VB6_GRID_CELLW - 1] = 0;
                }
                InvalidateRect(g->hwnd, NULL, TRUE);
            }
            return S_OK;
        }
        {
            wchar_t buf[VB6_GRID_CELLW];
            dgColumnText(g, c, buf, VB6_GRID_CELLW);
            dgSetStr(res, buf);
        }
        return S_OK;
    case 3: /* Text */
        {
            wchar_t buf[VB6_GRID_CELLW];
            dgColumnText(g, c, buf, VB6_GRID_CELLW);
            dgSetStr(res, buf);
        }
        return S_OK;
    case 4: /* Caption */
        if (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) {
            if (c >= 0 && c < VB6_GRID_MAXCOL && a0) {
                BSTR b = a0->vt == VT_BSTR ? a0->bstrVal : vb6_ComUnpackBSTR(a0);
                if (b) {
                    wcsncpy(g->colCaption[c], b, VB6_GRID_CELLW - 1);
                    if (a0->vt != VT_BSTR) SysFreeString(b);
                }
                InvalidateRect(g->hwnd, NULL, TRUE);
            }
            return S_OK;
        }
        dgSetStr(res, (c >= 0 && c < VB6_GRID_MAXCOL) ? g->colCaption[c] : L"");
        return S_OK;
    case 5: /* DataField */
        dgSetStr(res, (c >= 0 && c < VB6_GRID_MAXCOL) ? g->colName[c] : L"");
        return S_OK;
    case 6: /* Visible */
        if (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) {
            if (c >= 0 && c < VB6_GRID_MAXCOL) {
                g->colVisible[c] = dgArgLong(a0) ? 1 : 0;
                InvalidateRect(g->hwnd, NULL, TRUE);
            }
            return S_OK;
        }
        dgSetLong(res, (c >= 0 && c < VB6_GRID_MAXCOL) ? (g->colVisible[c] ? -1 : 0) : 0);
        return S_OK;
    case 7: /* Locked */
    case 8: /* Alignment */
    case 9: /* NumberFormat */
    case 10: /* AllowSizing */
        if (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) return S_OK;
        if (id == 9) dgSetStr(res, L"");
        else dgSetLong(res, id == 7 ? 0 : (id == 10 ? -1 : 0));
        return S_OK;
    }
    return DISP_E_MEMBERNOTFOUND;
}

static HRESULT STDMETHODCALLTYPE dgInvoke(IDispatch* self, DISPID id, REFIID riid, LCID lcid,
                                          WORD flags, DISPPARAMS* dp, VARIANT* res,
                                          EXCEPINFO* ei, UINT* argErr) {
    DgObj* o;
    o = (DgObj*)self;
    VARIANT* a0 = NULL;
    int argc = dp ? (int)dp->cArgs : 0;
    (void)riid; (void)lcid; (void)ei; (void)argErr;
    if (!o || !o->g) return S_OK;
    if (dp && argc > 0) a0 = &dp->rgvarg[argc - 1];
    if (res) VariantInit(res);
    if (o->kind == DG_KIND_COLUMNS) {
        struct vb6_Grid* g = o->g;
        gridSyncCounts(g);
        if (id == 2) { dgSetLong(res, g->cols); return S_OK; }
        if (id == DISPID_VALUE || id == 1) {
            int idx = dgArgLong(a0);
            if (idx < 0) idx = 0;
            if (g->cols > 0 && idx >= g->cols) idx = g->cols - 1;
            dgSetObj(res, dgGetObjFor(g, DG_KIND_COLUMN, idx));
            return S_OK;
        }
        return DISP_E_MEMBERNOTFOUND;
    }
    if (o->kind == DG_KIND_COLUMN) {
        return dgColInvoke(o, id, flags, a0, res);
    }
    if (o->kind == DG_KIND_SELBOOKMARK) {
        struct vb6_Grid* g = o->g;
        if (id == 2) { dgSetLong(res, g->selCount); return S_OK; }
        if (id == DISPID_VALUE || id == 1) {
            int idx = dgArgLong(a0);
            if (idx >= 0 && idx < g->selCount) dgSetDouble(res, g->sel[idx]);
            else dgSetDouble(res, 0.0);
            return S_OK;
        }
        if (id == 3) { /* Add */
            double bm = dgArgDouble(a0);
            int already = gridRowBookmarked(g, (int)bm - 1);
            if (g->selCount < 32) g->sel[g->selCount++] = bm;
            if (!already) gridInvalidateRow(g, (int)bm - 1);
            return S_OK;
        }
        if (id == 4) { /* Remove */
            int idx = dgArgLong(a0);
            double removed = 0.0;
            int had = 0;
            if (idx >= 0 && idx < g->selCount) {
                int k;
                removed = g->sel[idx];
                had = 1;
                for (k = idx; k + 1 < g->selCount; k++) g->sel[k] = g->sel[k + 1];
                g->selCount--;
            }
            if (had && !gridRowBookmarked(g, (int)removed - 1))
                gridInvalidateRow(g, (int)removed - 1);
            return S_OK;
        }
        if (id == 5) {
            int k;
            for (k = 0; k < g->selCount; k++)
                gridInvalidateRow(g, (int)g->sel[k] - 1);
            g->selCount = 0;
            return S_OK;
        }
        return DISP_E_MEMBERNOTFOUND;
    }
    return DISP_E_MEMBERNOTFOUND;
}

static const IDispatchVtbl g_dgObjVtbl = {
    dgQI, dgAddRef, dgRelease, dgGtiCount, dgGti, dgGetIDs, dgInvoke
};

static DgObj* dgGetObjFor(struct vb6_Grid* g, int kind, int index) {
    DgObj* o = dgObjFor(g, kind, index);
    if (o) o->lpVtbl = &g_dgObjVtbl;
    return o;
}

static struct vb6_Grid* dgOfClass(HWND hwnd) {
    struct vb6_Grid* g;
    wchar_t cls[64];
    if (!hwnd || !IsWindow(hwnd)) return NULL;
    if (!GetClassNameW(hwnd, cls, 64)) return NULL;
    if (_wcsicmp(cls, VB6_GRID_CLASS) != 0) return NULL;
    g = gridOf(hwnd);
    return g;
}

int32_t vb6_DataGrid_HostGetProp(void* obj, const wchar_t* name, void* outV) {
    struct vb6_Grid* g;
    VARIANT* res = (VARIANT*)outV;
    g = dgOfClass((HWND)obj);
    if (!g || !name || !res) return 0;
    VariantInit(res);
    if (_wcsicmp(name, L"hWnd") == 0) {
        dgSetLongPtr(res, (void*)g->hwnd);
        return 1;
    }
    if (_wcsicmp(name, L"Columns") == 0) {
        dgSetObj(res, dgGetObjFor(g, DG_KIND_COLUMNS, 0));
        return 1;
    }
    if (_wcsicmp(name, L"SelBookmarks") == 0) {
        dgSetObj(res, dgGetObjFor(g, DG_KIND_SELBOOKMARK, 0));
        return 1;
    }
    if (_wcsicmp(name, L"DataSource") == 0) {
        if (g->dsObj) {
            vb6_ComAddRefDispatch(g->dsObj);
            res->vt = VT_DISPATCH;
            res->pdispVal = (IDispatch*)g->dsObj;
        } else if (g->src) {
            void* rso = vb6_Data_RecordsetObj(g->src);
            if (rso) {
                vb6_ComAddRefDispatch(rso);
                res->vt = VT_DISPATCH;
                res->pdispVal = (IDispatch*)rso;
            }
        }
        return 1;
    }
    if (_wcsicmp(name, L"Bookmark") == 0) {
        dgSetDouble(res, (double)(g->rowSel + 1));
        return 1;
    }
    gridSyncCounts(g);
    if (_wcsicmp(name, L"VisibleRows") == 0) {
        RECT rc;
        int headH, rowH, vr;
        GetClientRect(g->hwnd, &rc);
        rowH = gridPx(g->rowHeightTw);
        headH = g->headers ? rowH : 0;
        vr = (rc.bottom - rc.top - headH) / (rowH > 0 ? rowH : 1);
        if (vr < 1) vr = 1;
        dgSetLong(res, vr);
        return 1;
    }
    if (_wcsicmp(name, L"RowHeight") == 0) { dgSetLong(res, g->rowHeightTw); return 1; }
    if (_wcsicmp(name, L"DefColWidth") == 0) { dgSetLong(res, g->colWidthTw); return 1; }
    if (_wcsicmp(name, L"ColumnHeaders") == 0) { dgSetLong(res, g->headers); return 1; }
    if (_wcsicmp(name, L"ColumnCount") == 0) { dgSetLong(res, g->cols); return 1; }
    if (_wcsicmp(name, L"AllowAddNew") == 0) { dgSetLong(res, g->allowAddNew); return 1; }
    if (_wcsicmp(name, L"AllowUpdate") == 0) { dgSetLong(res, g->allowUpdate); return 1; }
    if (_wcsicmp(name, L"AllowDelete") == 0) { dgSetLong(res, g->allowDelete); return 1; }
    if (_wcsicmp(name, L"AllowArrows") == 0) { dgSetLong(res, g->allowArrows); return 1; }
    if (_wcsicmp(name, L"ScrollBars") == 0) { dgSetLong(res, g->scrollBars); return 1; }
    if (_wcsicmp(name, L"HeadLines") == 0) { dgSetLong(res, g->headLines); return 1; }
    if (_wcsicmp(name, L"BorderStyle") == 0) { dgSetLong(res, g->borderStyle); return 1; }
    return 0;
}

int32_t vb6_DataGrid_HostSetProp(void* obj, const wchar_t* name, const void* inV) {
    struct vb6_Grid* g;
    const VARIANT* v = (const VARIANT*)inV;
    g = dgOfClass((HWND)obj);
    if (!g || !name) return 0;
    if (_wcsicmp(name, L"DataSource") == 0) {
        void* o = NULL;
        if (v) {
            if (v->vt == VT_DISPATCH) o = v->pdispVal;
            else if (v->vt == VT_UNKNOWN) o = v->punkVal;
            else if (v->vt == VT_BSTR) {
                wcsncpy(g->dataSource, v->bstrVal ? v->bstrVal : L"", 127);
                return 1;
            }
        }
        vb6_DataGrid_SetDataSourceObj(obj, o);
        return 1;
    }
    if (_wcsicmp(name, L"Bookmark") == 0) {
        double d = dgArgDouble((VARIANT*)v);
        gridSyncCounts(g);
        g->rowSel = (int)d - 1;
        gridClampSel(g);
        if (g->dsObj && d > 0)
            vb6_ComSetProp(g->dsObj, L"Bookmark", vb6_ComPackDouble(d));
        InvalidateRect(g->hwnd, NULL, FALSE);
        return 1;
    }
    if (_wcsicmp(name, L"ScrollBars") == 0) { g->scrollBars = dgArgLong((VARIANT*)v); return 1; }
    if (_wcsicmp(name, L"RowHeight") == 0) { vb6_DataGrid_SetRowHeight(obj, dgArgLong((VARIANT*)v)); return 1; }
    if (_wcsicmp(name, L"DefColWidth") == 0) { vb6_DataGrid_SetDefColWidth(obj, dgArgLong((VARIANT*)v)); return 1; }
    if (_wcsicmp(name, L"ColumnHeaders") == 0) { vb6_DataGrid_SetColumnHeaders(obj, dgArgLong((VARIANT*)v)); return 1; }
    if (_wcsicmp(name, L"ColumnCount") == 0) { g->cols = dgArgLong((VARIANT*)v); gridSyncCounts(g); return 1; }
    if (_wcsicmp(name, L"AllowAddNew") == 0) { g->allowAddNew = dgArgLong((VARIANT*)v); return 1; }
    if (_wcsicmp(name, L"AllowUpdate") == 0) { g->allowUpdate = dgArgLong((VARIANT*)v); return 1; }
    if (_wcsicmp(name, L"AllowDelete") == 0) { g->allowDelete = dgArgLong((VARIANT*)v); return 1; }
    if (_wcsicmp(name, L"AllowArrows") == 0) { g->allowArrows = dgArgLong((VARIANT*)v); return 1; }
    if (_wcsicmp(name, L"HeadLines") == 0) { g->headLines = dgArgLong((VARIANT*)v); return 1; }
    if (_wcsicmp(name, L"BorderStyle") == 0) { g->borderStyle = dgArgLong((VARIANT*)v); return 1; }
    return 0;
}

static int32_t dgRowContaining(struct vb6_Grid* g, double yTw) {
    int headH, rowH, yPx, r;
    gridSyncCounts(g);
    rowH = gridPx(g->rowHeightTw > 0 ? g->rowHeightTw : 300);
    headH = g->headers ? rowH : 0;
    yPx = vb6_TwipToY((int)yTw);
    if (yPx < headH) return -1;
    r = g->topRow + (yPx - headH) / rowH;
    if (r < 0 || r >= g->rows) return -1;
    return r;
}

static int32_t dgColContaining(struct vb6_Grid* g, double xTw) {
    int c, acc = 0, xPx;
    gridSyncCounts(g);
    xPx = vb6_TwipToX((int)xTw);
    for (c = 0; c < g->cols; c++) {
        int w = gridColPx(g, c);
        if (w <= 0) continue;
        if (xPx >= acc && xPx < acc + w) return c;
        acc += w;
    }
    return -1;
}

int32_t vb6_DataGrid_HostCall(void* obj, const wchar_t* name, int32_t argc, void** argv, void* outV) {
    struct vb6_Grid* g;
    VARIANT* res = (VARIANT*)outV;
    VARIANT* a0 = (argc > 0 && argv && argv[0]) ? (VARIANT*)argv[0] : NULL;
    g = dgOfClass((HWND)obj);
    if (!g || !name) return 0;
    if (res) VariantInit(res);
    if (_wcsicmp(name, L"ClearFields") == 0) {
        if (g->dsObj) vb6_ReleaseObject(&g->dsObj);
        g->src = NULL;
        gridResetData(g);
        InvalidateRect(g->hwnd, NULL, TRUE);
        return 1;
    }
    if (_wcsicmp(name, L"ClearSelCols") == 0) {
        g->selCount = 0;
        g->colSel = 0;
        InvalidateRect(g->hwnd, NULL, FALSE);
        return 1;
    }
    if (_wcsicmp(name, L"ClearSelRows") == 0) {
        g->selCount = 0;
        InvalidateRect(g->hwnd, NULL, FALSE);
        return 1;
    }
    if (_wcsicmp(name, L"Refresh") == 0 || _wcsicmp(name, L"ReBind") == 0) {
        vb6_DataGrid_Refresh(obj);
        return 1;
    }
    if (_wcsicmp(name, L"Columns") == 0) {
        if (argc > 0) {
            int idx = dgArgLong(a0);
            gridSyncCounts(g);
            if (idx < 0) idx = 0;
            if (g->cols > 0 && idx >= g->cols) idx = g->cols - 1;
            dgSetObj(res, dgGetObjFor(g, DG_KIND_COLUMN, idx));
        } else {
            dgSetObj(res, dgGetObjFor(g, DG_KIND_COLUMNS, 0));
        }
        return 1;
    }
    if (_wcsicmp(name, L"RowContaining") == 0) {
        dgSetLong(res, dgRowContaining(g, dgArgDouble(a0)));
        return 1;
    }
    if (_wcsicmp(name, L"ColContaining") == 0) {
        dgSetLong(res, dgColContaining(g, dgArgDouble(a0)));
        return 1;
    }
    if (_wcsicmp(name, L"RowBookmark") == 0) {
        int r = dgArgLong(a0);
        gridSyncCounts(g);
        if (r >= 0 && r < g->rows) dgSetDouble(res, (double)(r + 1));
        else dgSetDouble(res, 0.0);
        return 1;
    }
    if (_wcsicmp(name, L"Scroll") == 0) {
        int dy = (argc >= 2 && argv && argv[1]) ? (int)dgArgLong((VARIANT*)argv[1]) : 0;
        RECT rc;
        int visibleRows;
        GetClientRect(g->hwnd, &rc);
        visibleRows = (rc.bottom - rc.top - (g->headers ? gridPx(g->rowHeightTw) : 0)) / gridPx(g->rowHeightTw);
        if (visibleRows < 1) visibleRows = 1;
        g->topRow += dy;
        if (g->topRow > g->rows - visibleRows) g->topRow = g->rows - visibleRows;
        if (g->topRow < 0) g->topRow = 0;
        gridUpdateScroll(g);
        InvalidateRect(g->hwnd, NULL, FALSE);
        return 1;
    }
    if (_wcsicmp(name, L"Refresh") == 0) return 1;
    return 0;
}