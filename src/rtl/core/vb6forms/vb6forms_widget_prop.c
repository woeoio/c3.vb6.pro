// vb6forms_widget_prop.c - vb6forms 模块拆分: Button/Menu/Shape/PictureBox 属性读写
// 由 vb6forms_widget.c 拆出 (2026-09-17, 纯搬移, 零行为改动)

#ifdef _WIN32
#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>
#include <shellapi.h>
#include <commctrl.h>
#endif

#include "vb6forms.h"
#include "vb6forms_internal.h"
#include <stdio.h>
#include <stdarg.h>

#include <stdlib.h>   /* malloc, free */
#include <oleauto.h>  /* SysAllocString, BSTR */
#include <olectl.h>   /* IPicture, OleLoadPicture, OLE_HANDLE */


// ============================================================
// P20-38: Button Style属性 (0=Standard, 1=Graphical)
// ============================================================

int32_t vb6_GetButtonStyle(void* hwnd) {
    if (!hwnd) return 0;
    HANDLE hProp = GetPropW((HWND)hwnd, L"VB6_ButtonStyle");
    if (hProp) return (int32_t)(INT_PTR)hProp;
    return 0;  // Default: Standard
}

void vb6_SetButtonStyle(void* hwnd, int32_t val) {
    if (!hwnd) return;
    SetPropW((HWND)hwnd, L"VB6_ButtonStyle", (HANDLE)(INT_PTR)val);
    if (val == 1) {
        // Graphical style: make button flat/owner-draw visual
        LONG style = GetWindowLongW((HWND)hwnd, GWL_STYLE);
        style |= BS_BITMAP;
        SetWindowLongW((HWND)hwnd, GWL_STYLE, style);
        InvalidateRect((HWND)hwnd, NULL, TRUE);
    } else {
        // Standard style: remove bitmap style
        LONG style = GetWindowLongW((HWND)hwnd, GWL_STYLE);
        style &= ~BS_BITMAP;
        SetWindowLongW((HWND)hwnd, GWL_STYLE, style);
        InvalidateRect((HWND)hwnd, NULL, TRUE);
    }
}

// ============================================================
// P20-36: Menu属性 (Caption/Checked/Enabled/Visible)
// ============================================================

void* vb6_GetMenuCaption(void* menuHandle, int menuId) {
    if (!menuHandle) return SysAllocString(L"");
    if (menuId >= 0) menuId = vb6_MenuResolveCommandId(menuHandle, menuId);
    MENUITEMINFOW mii;
    memset(&mii, 0, sizeof(mii));
    mii.cbSize = sizeof(mii);
    mii.fMask = MIIM_STRING;
    mii.dwTypeData = NULL;
    if (!GetMenuItemInfoW((HMENU)menuHandle, (UINT)menuId, FALSE, &mii)) {
        return SysAllocString(L"");
    }
    if (mii.cch == 0) return SysAllocString(L"");
    WCHAR* buf = (WCHAR*)malloc((mii.cch + 1) * sizeof(WCHAR));
    if (!buf) return SysAllocString(L"");
    mii.dwTypeData = buf;
    mii.cch++;
    GetMenuItemInfoW((HMENU)menuHandle, (UINT)menuId, FALSE, &mii);
    BSTR result = SysAllocString(buf);
    free(buf);
    return result;
}

void vb6_SetMenuCaption(void* menuHandle, int menuId, void* bstrCaption) {
    if (!menuHandle) return;
    if (menuId >= 0) menuId = vb6_MenuResolveCommandId(menuHandle, menuId);
    /* 账 #305 第68刀: VB6 `Caption = vbNullString` 传入 NULL BSTR，语义是清空标题；
       以前直接 return 会留下上一轮文件名（CompositionNodes 菜单重开时越积越旧）。 */
    LPCWSTR cap = bstrCaption ? (LPCWSTR)bstrCaption : L"";
    MENUITEMINFOW mii;
    memset(&mii, 0, sizeof(mii));
    mii.cbSize = sizeof(mii);
    mii.fMask = MIIM_STRING;
    mii.dwTypeData = (LPWSTR)cap;
    // 账 §11.291: menuId < 0 ⇒ 顶层弹出菜单，按**位置**改；必须带 MF_POPUP + 子菜单句柄，
    // 否则 SetMenuItemInfoW 会把原来的子菜单一起改没（同 vb6forms_menuproxy.c 的口径）。
    if (menuId < 0) {
        UINT pos = (UINT)(-1 - menuId);
        HMENU sub = GetSubMenu((HMENU)menuHandle, (int)pos);
        if (sub) {
            ModifyMenuW((HMENU)menuHandle, pos,
                        MF_BYPOSITION | MF_POPUP | MF_STRING,
                        (UINT_PTR)sub, cap);
        }
        return;
    }
    SetMenuItemInfoW((HMENU)menuHandle, (UINT)menuId, FALSE, &mii);
}

int32_t vb6_GetMenuChecked(void* menuHandle, int menuId) {
    if (!menuHandle) return 0;
    if (menuId >= 0) menuId = vb6_MenuResolveCommandId(menuHandle, menuId);
    MENUITEMINFOW mii;
    memset(&mii, 0, sizeof(mii));
    mii.cbSize = sizeof(mii);
    mii.fMask = MIIM_STATE;
    if (menuId < 0) {
        if (!GetMenuItemInfoW((HMENU)menuHandle, (UINT)(-1 - menuId), TRUE, &mii)) return 0;
    } else if (!GetMenuItemInfoW((HMENU)menuHandle, (UINT)menuId, FALSE, &mii)) return 0;
    return (mii.fState & MFS_CHECKED) ? -1 : 0;
}

void vb6_SetMenuChecked(void* menuHandle, int menuId, int32_t val) {
    if (!menuHandle) return;
    if (menuId >= 0) menuId = vb6_MenuResolveCommandId(menuHandle, menuId);
    if (menuId < 0) {
        CheckMenuItem((HMENU)menuHandle, (UINT)(-1 - menuId),
                      MF_BYPOSITION | (val ? MF_CHECKED : MF_UNCHECKED));
        return;
    }
    CheckMenuItem((HMENU)menuHandle, (UINT)menuId, val ? MF_CHECKED : MF_UNCHECKED);
}

int32_t vb6_GetMenuEnabled(void* menuHandle, int menuId) {
    if (!menuHandle) return -1;
    if (menuId >= 0) menuId = vb6_MenuResolveCommandId(menuHandle, menuId);
    MENUITEMINFOW mii;
    memset(&mii, 0, sizeof(mii));
    mii.cbSize = sizeof(mii);
    mii.fMask = MIIM_STATE;
    if (menuId < 0) {
        if (!GetMenuItemInfoW((HMENU)menuHandle, (UINT)(-1 - menuId), TRUE, &mii)) return -1;
    } else if (!GetMenuItemInfoW((HMENU)menuHandle, (UINT)menuId, FALSE, &mii)) return -1;
    return (mii.fState & MFS_DISABLED) ? 0 : -1;
}

void vb6_SetMenuEnabled(void* menuHandle, int menuId, int32_t val) {
    if (!menuHandle) return;
    if (menuId >= 0) menuId = vb6_MenuResolveCommandId(menuHandle, menuId);
    if (menuId < 0) {
        EnableMenuItem((HMENU)menuHandle, (UINT)(-1 - menuId),
                       MF_BYPOSITION | (val ? MF_ENABLED : (MF_DISABLED | MF_GRAYED)));
        return;
    }
    EnableMenuItem((HMENU)menuHandle, (UINT)menuId, val ? MF_ENABLED : (MF_DISABLED | MF_GRAYED));
}

int32_t vb6_GetMenuVisible(void* menuHandle, int menuId) {
    if (!menuHandle) return -1;
    if (menuId >= 0) menuId = vb6_MenuResolveCommandId(menuHandle, menuId);
    MENUITEMINFOW mii;
    memset(&mii, 0, sizeof(mii));
    mii.cbSize = sizeof(mii);
    mii.fMask = MIIM_STATE;
    if (menuId < 0) {
        if (!GetMenuItemInfoW((HMENU)menuHandle, (UINT)(-1 - menuId), TRUE, &mii)) return -1;
    } else if (!GetMenuItemInfoW((HMENU)menuHandle, (UINT)menuId, FALSE, &mii)) return -1;
    return (mii.fState & MFS_DEFAULT) ? 0 : -1;  // Use MS_HIDEMENU concept
}

void vb6_SetMenuVisible(void* menuHandle, int menuId, int32_t val) {
    if (!menuHandle) return;
    // 账 §11.291: 顶层弹出菜单（menuId < 0）的 Visible 在 Win32 里没有可靠 API
    // （必须重建菜单栏）。与 vb6forms_menuproxy.c 同一口径：不接，默默忽略。
    if (menuId < 0) return;
    menuId = vb6_MenuResolveCommandId(menuHandle, menuId);
    // Win32 doesn't have a native "hide menu item" - we remove/insert
    // For simplicity, use MF_BYCOMMAND with DeleteMenu/InsertMenu
    // But that's too destructive. Store visibility as property.
    // Use RemoveMenu/DeleteMenu only in offline scenario
    // For now: just toggle the state flag
    if (!val) {
        DeleteMenu((HMENU)menuHandle, (UINT)menuId, MF_BYCOMMAND);
    }
    // Note: making a menu item reappear after deletion is not possible
    // without recreating it. This is a known limitation.
}

// ============================================================
// P20-34: Shape属性 (Shape/BorderWidth/BorderStyle/FillStyle)
// ============================================================

int32_t vb6_GetShapeType(void* hwnd) {
    if (!hwnd) return 0;
    HANDLE hProp = GetPropW((HWND)hwnd, L"VB6_ShapeType");
    if (hProp) return (int32_t)(INT_PTR)hProp;
    return 0;  // Default: Rectangle
}

void vb6_SetShapeType(void* hwnd, int32_t val) {
    if (!hwnd) return;
    SetPropW((HWND)hwnd, L"VB6_ShapeType", (HANDLE)(INT_PTR)val);
    InvalidateRect((HWND)hwnd, NULL, TRUE);
}

int32_t vb6_GetShapeBorderWidth(void* hwnd) {
    if (!hwnd) return 1;
    HANDLE hProp = GetPropW((HWND)hwnd, L"VB6_ShapeBorderWidth");
    if (hProp) return (int32_t)(INT_PTR)hProp;
    return 1;  // Default: 1
}

void vb6_SetShapeBorderWidth(void* hwnd, int32_t val) {
    if (!hwnd) return;
    if (val < 1) val = 1;
    if (val > 8192) val = 8192;
    SetPropW((HWND)hwnd, L"VB6_ShapeBorderWidth", (HANDLE)(INT_PTR)val);
    /* C29-1a: 手册那条 VB6 规则 —— BorderWidth 不是 1 而 BorderStyle 又不是 0(透明) 或
     * 6(内实线) 时, BorderStyle 被强制回 1(实线): GDI 的 PS_DASH/PS_DOT 在笔宽大于 1 时
     * 本来就画成实线, 属性读数跟着走, 不出现"读回虚线、画出实线"。 */
    if (val != 1) {
        int32_t bsC29 = vb6_GetShapeBorderStyle(hwnd);
        if (bsC29 != 0 && bsC29 != 6) vb6_SetShapeBorderStyle(hwnd, 1);
    }
    InvalidateRect((HWND)hwnd, NULL, TRUE);
}

int32_t vb6_GetShapeBorderStyle(void* hwnd) {
    if (!hwnd) return 1;
    HANDLE hProp = GetPropW((HWND)hwnd, L"VB6_ShapeBorderStyle");
    // C29-1a: 存的是 val+1 —— SetPropW 把 (HANDLE)0 存进去后 GetPropW 回 NULL, 与"从没设过"
    // 完全不可分辨, 于是 VB6 里合法的 0 (=Transparent) 会被读成默认值 1。
    if (hProp) return (int32_t)(INT_PTR)hProp - 1;
    return 1;  // Default: Solid
}

void vb6_SetShapeBorderStyle(void* hwnd, int32_t val) {
    if (!hwnd) return;
    SetPropW((HWND)hwnd, L"VB6_ShapeBorderStyle", (HANDLE)(INT_PTR)(val + 1));
    InvalidateRect((HWND)hwnd, NULL, TRUE);
}

int32_t vb6_GetShapeFillStyle(void* hwnd) {
    if (!hwnd) return 1;
    HANDLE hProp = GetPropW((HWND)hwnd, L"VB6_ShapeFillStyle");
    // C29-1a: 存的是 val+1 —— SetPropW 把 (HANDLE)0 存进去后 GetPropW 回 NULL, 与"从没设过"
    // 完全不可分辨, 于是 VB6 里合法的 0 (=Transparent) 会被读成默认值 1。
    if (hProp) return (int32_t)(INT_PTR)hProp - 1;
    return 1;  // Default: Transparent
}

void vb6_SetShapeFillStyle(void* hwnd, int32_t val) {
    if (!hwnd) return;
    SetPropW((HWND)hwnd, L"VB6_ShapeFillStyle", (HANDLE)(INT_PTR)(val + 1));
    InvalidateRect((HWND)hwnd, NULL, TRUE);
}

// ============================================================
// P20-42: PictureBox图形属性 (AutoRedraw/ScaleMode/CurrentX/Y)
// ============================================================

int32_t vb6_GetAutoRedraw(void* hwnd) {
    if (!hwnd) return 0;
    HANDLE hProp = GetPropW((HWND)hwnd, L"VB6_AutoRedraw");
    return hProp ? -1 : 0;
}

void vb6_SetAutoRedraw(void* hwnd, int32_t val) {
    if (!hwnd) return;
    if (val) {
        SetPropW((HWND)hwnd, L"VB6_AutoRedraw", (HANDLE)1);
        // AutoRedraw: 在内存中创建持久位图
        // 获取客户区大小
        RECT rc;
        GetClientRect((HWND)hwnd, &rc);
        HDC hdc = GetDC((HWND)hwnd);
        HDC memDC = CreateCompatibleDC(hdc);
        HBITMAP memBmp = CreateCompatibleBitmap(hdc, rc.right, rc.bottom);
        HBITMAP oldBmp = (HBITMAP)SelectObject(memDC, memBmp);
        // 用背景色填充 (VB6 语义: 持久位图初始 = BackColor; 此前硬编码
        // COLOR_BTNFACE, 窗体设了 BackColor 时首帧闪一帧错的底色)
        HBRUSH bgBrush = CreateSolidBrush(vb6_ColorToColorRef(vb6_GetControlBackColor(hwnd)));
        if (bgBrush) { FillRect(memDC, &rc, bgBrush); DeleteObject(bgBrush); }
        // 存储
        SetPropW((HWND)hwnd, L"VB6_AutoRedrawDC", (HANDLE)memDC);
        SetPropW((HWND)hwnd, L"VB6_AutoRedrawBmp", (HANDLE)memBmp);
        ReleaseDC((HWND)hwnd, hdc);
        { extern void vb6_AutoRedrawMirrorExisting(void* h); vb6_AutoRedrawMirrorExisting(hwnd); }
    } else {
        RemovePropW((HWND)hwnd, L"VB6_AutoRedraw");
        // 清理内存位图
        HANDLE hMemDC = GetPropW((HWND)hwnd, L"VB6_AutoRedrawDC");
        HANDLE hMemBmp = GetPropW((HWND)hwnd, L"VB6_AutoRedrawBmp");
        if (hMemDC) { DeleteDC((HDC)hMemDC); RemovePropW((HWND)hwnd, L"VB6_AutoRedrawDC"); }
        if (hMemBmp) { DeleteObject((HBITMAP)hMemBmp); RemovePropW((HWND)hwnd, L"VB6_AutoRedrawBmp"); }
    }
}

/* Fix <c3-menu3d>: AutoSize 把控件从设计期 25x25 放大到图片本征尺寸 (127x127) 之后,
 * ARDC 仍是 WM_CREATE 时按旧客户区建的小位图 —— 镜像 127x127 图标照样被 25x25 裁掉,
 * 格子只剩 BackColor。按新客户区重建记忆位图 (与 SetAutoRedraw 同口径)。 */
void vb6_AutoRedrawRefit(void* hwnd) {
    if (!hwnd) return;
    HANDLE hOldDC = GetPropW((HWND)hwnd, L"VB6_AutoRedrawDC");
    if (!hOldDC) return;
    RECT rc;
    GetClientRect((HWND)hwnd, &rc);
    HANDLE hOldBmp = GetPropW((HWND)hwnd, L"VB6_AutoRedrawBmp");
    BITMAP bmOld;
    memset(&bmOld, 0, sizeof(bmOld));
    if (hOldBmp) GetObjectW((HBITMAP)hOldBmp, sizeof(bmOld), &bmOld);
    /* 尺寸没变就不重建 —— vkBar.Refresh 收尾会把 .Width/.Height 再赋一遍同值,
     * 旧实现每次都 Delete+Create ARDC 并把刚画好的进度条清成 BackColor。 */
    if (bmOld.bmWidth == rc.right && bmOld.bmHeight == rc.bottom) return;
    /* VB6 语义: AutoRedraw 记忆位图在控件缩放后保留原内容(左上对齐), 新增区域填
     * BackColor; 不能整张重建后清空。 */
    HDC hdc = GetDC((HWND)hwnd);
    HDC memDC = CreateCompatibleDC(hdc);
    HBITMAP memBmp = CreateCompatibleBitmap(hdc, rc.right, rc.bottom);
    HBITMAP oldBmp = (HBITMAP)SelectObject(memDC, memBmp);
    HBRUSH bgBrush = CreateSolidBrush(vb6_ColorToColorRef(vb6_GetControlBackColor(hwnd)));
    if (bgBrush) { FillRect(memDC, &rc, bgBrush); DeleteObject(bgBrush); }
    if (bmOld.bmWidth > 0 && bmOld.bmHeight > 0) {
        int cw = bmOld.bmWidth < rc.right ? bmOld.bmWidth : rc.right;
        int ch = bmOld.bmHeight < rc.bottom ? bmOld.bmHeight : rc.bottom;
        if (cw > 0 && ch > 0) BitBlt(memDC, 0, 0, cw, ch, (HDC)hOldDC, 0, 0, SRCCOPY);
    }
    ReleaseDC((HWND)hwnd, hdc);
    SetPropW((HWND)hwnd, L"VB6_AutoRedrawDC", (HANDLE)memDC);
    SetPropW((HWND)hwnd, L"VB6_AutoRedrawBmp", (HANDLE)memBmp);
    SelectObject((HDC)hOldDC, (HGDIOBJ)GetStockObject(WHITE_BRUSH));
    DeleteDC((HDC)hOldDC);
    if (hOldBmp) DeleteObject((HBITMAP)hOldBmp);
    /* 新位图换上去后立即重画到屏幕 */
    InvalidateRect((HWND)hwnd, NULL, FALSE);
}

int32_t vb6_GetScaleMode(void* hwnd) {
    if (!hwnd) return 1;  // Default: Twips
    HANDLE hProp = GetPropW((HWND)hwnd, L"VB6_ScaleMode");
    // 存的是 val+1 —— SetPropW 把 (HANDLE)0 存进去后 GetPropW 回 NULL, 与"从没设过"
    // 完全不可分辨。而 vbUser 恰好就是 0: 存裸值的话 `ScaleMode = vbUser` 与 Scale()
    // 切 vbUser 那一档都会被读成默认的缇 (账 #305 —— 自定义坐标系因此整个静默失效)。
    // 与 VB6_ShapeBorderStyle 那一户同一味 (见本文件上面那一户的注释)。
    if (hProp) return (int32_t)(INT_PTR)hProp - 1;
    return 1;  // Twips
}

void vb6_SetScaleMode(void* hwnd, int32_t val) {
    if (!hwnd) return;
    SetPropW((HWND)hwnd, L"VB6_ScaleMode", (HANDLE)(INT_PTR)(val + 1));
    // VB6 里改 ScaleMode 就是**换坐标系**: 自定义那一套 (vbUser 存的原点与跨度) 随之作废,
    // ScaleWidth/Height 按新单位从客户区重算。不清这枚旗标的话, `Scale (0,0)-(100,100)`
    // 之后再 `ScaleMode = 3`, 落笔仍按旧跨度仿射 —— 读数与画出去的两头各说一套。
    if (val != 0) RemovePropW((HWND)hwnd, L"VB6_UserScaleSet");
}

// ============================================================
// 自定义坐标系 (VB6 的 vbUser) 的那一份存储
// ============================================================
// `Scale (x1,y1)-(x2,y2)` 之后, 客户区的左上角/右下角分别对应 (x1,y1) / (x2,y2):
//   ScaleLeft = x1  ScaleTop = y1  ScaleWidth = x2-x1  ScaleHeight = y2-y1
// 落笔要把用户单位先减原点、再按「客户区像素 / 跨度」缩放 —— 原点与跨度都是**这枚窗口
// 自己**的属性, 所以存储按 HWND 挂, 仿射那一步在绘图码头 (vb6_DrawUserToPx) 里做。
//
// VB6 的这四个属性是 **Single** (4 字节), 而窗口属性 (HANDLE) 在 32 位产物上只有 4 字节
// —— 存 double 直接放不下, 所以与 VB6_CurrentX 那一户同口径: 把 float 的位图案 memcpy
// 进 HANDLE。而 float 的 0.0 位图案是全 0, 存进去后 GetPropW 回 NULL, 与"从没设过"不可
// 分辨 (正是 VB6_BackColor 黑色那颗哨兵的同一味) —— 所以**存在性**另挂一枚旗标
// VB6_UserScaleSet, 四个数值本身不去编码 +1。
static void vb6_UserScaleStore(void* hwnd, const wchar_t* name, float v) {
    HANDLE h;
    memcpy(&h, &v, sizeof(float));
    SetPropW((HWND)hwnd, name, h);
}

static float vb6_UserScaleLoad(void* hwnd, const wchar_t* name) {
    HANDLE h = GetPropW((HWND)hwnd, name);
    float v = 0.0f;
    if (h) memcpy(&v, &h, sizeof(float));
    return v;
}

void vb6_SetUserScale(void* hwnd, double left, double top, double width, double height) {
    if (!hwnd) return;
    vb6_UserScaleStore(hwnd, L"VB6_UserScaleLeft",   (float)left);
    vb6_UserScaleStore(hwnd, L"VB6_UserScaleTop",    (float)top);
    vb6_UserScaleStore(hwnd, L"VB6_UserScaleWidth",  (float)width);
    vb6_UserScaleStore(hwnd, L"VB6_UserScaleHeight", (float)height);
    SetPropW((HWND)hwnd, L"VB6_UserScaleSet", (HANDLE)1);
}

int32_t vb6_UserScaleOf(void* hwnd, double* left, double* top, double* width, double* height) {
    if (!hwnd) return 0;
    if (!GetPropW((HWND)hwnd, L"VB6_UserScaleSet")) return 0;
    if (left)   *left   = (double)vb6_UserScaleLoad(hwnd, L"VB6_UserScaleLeft");
    if (top)    *top    = (double)vb6_UserScaleLoad(hwnd, L"VB6_UserScaleTop");
    if (width)  *width  = (double)vb6_UserScaleLoad(hwnd, L"VB6_UserScaleWidth");
    if (height) *height = (double)vb6_UserScaleLoad(hwnd, L"VB6_UserScaleHeight");
    return 1;
}

void vb6_ClearUserScale(void* hwnd) {
    if (!hwnd) return;
    RemovePropW((HWND)hwnd, L"VB6_UserScaleSet");
}

/* 账 (b741 第四十刀): Scale 四枚属性的写侧。见 vb6forms_prop_form.h 的注。
 * 语义 = 读当前有效四元(与读侧同一权威 vb6_GetScale*, 未挂坐标系时按派生值/0),
 * 改其中一格, vb6_SetUserScale 存回(自动置 VB6_UserScaleSet, 之后四枚都走存储值)。
 * 这样「只改一个数」不影响另外三枚 —— 与真 VB6 一手读数(b740 / §十一)一致。 */
void vb6_SetScaleLeft(void* hwnd, float v) {
    if (!hwnd) return;
    vb6_SetUserScale(hwnd, (double)v,
                     (double)vb6_GetScaleTop(hwnd),
                     (double)vb6_GetScaleWidth(hwnd),
                     (double)vb6_GetScaleHeight(hwnd));
}
void vb6_SetScaleTop(void* hwnd, float v) {
    if (!hwnd) return;
    vb6_SetUserScale(hwnd, (double)vb6_GetScaleLeft(hwnd),
                     (double)v,
                     (double)vb6_GetScaleWidth(hwnd),
                     (double)vb6_GetScaleHeight(hwnd));
}
void vb6_SetScaleWidth(void* hwnd, float v) {
    if (!hwnd) return;
    vb6_SetUserScale(hwnd, (double)vb6_GetScaleLeft(hwnd),
                     (double)vb6_GetScaleTop(hwnd),
                     (double)v,
                     (double)vb6_GetScaleHeight(hwnd));
}
void vb6_SetScaleHeight(void* hwnd, float v) {
    if (!hwnd) return;
    vb6_SetUserScale(hwnd, (double)vb6_GetScaleLeft(hwnd),
                     (double)vb6_GetScaleTop(hwnd),
                     (double)vb6_GetScaleWidth(hwnd),
                     (double)v);
}

float vb6_GetCurrentX(void* hwnd) {
    if (!hwnd) return 0.0f;
    HANDLE hProp = GetPropW((HWND)hwnd, L"VB6_CurrentX");
    if (hProp) {
        float val;
        memcpy(&val, &hProp, sizeof(float));
        return val;
    }
    return 0.0f;
}

void vb6_SetCurrentX(void* hwnd, float val) {
    if (!hwnd) return;
    HANDLE hProp;
    memcpy(&hProp, &val, sizeof(float));
    SetPropW((HWND)hwnd, L"VB6_CurrentX", hProp);
}

float vb6_GetCurrentY(void* hwnd) {
    if (!hwnd) return 0.0f;
    HANDLE hProp = GetPropW((HWND)hwnd, L"VB6_CurrentY");
    if (hProp) {
        float val;
        memcpy(&val, &hProp, sizeof(float));
        return val;
    }
    return 0.0f;
}

void vb6_SetCurrentY(void* hwnd, float val) {
    if (!hwnd) return;
    HANDLE hProp;
    memcpy(&hProp, &val, sizeof(float));
    SetPropW((HWND)hwnd, L"VB6_CurrentY", hProp);
}
