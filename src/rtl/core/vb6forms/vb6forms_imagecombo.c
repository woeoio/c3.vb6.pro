// vb6forms_imagecombo.c — MSComctlLib.ImageCombo 的原生复刻 (不加载 MSCOMCTL.OCX)
//
// 架构: 自注册的**容器窗** VB6_IMAGECOMBO (WS_CLIPCHILDREN | WS_EX_CONTROLPARENT),
// 客户区内嵌一枚标准 COMBOBOX (CBS_OWNERDRAWFIXED | CBS_HASSTRINGS); 容器负责:
//   - 维护 ComboItems 真表 (text/key/tag/image/selImage/indentation/selected);
//   - Owner-draw: WM_MEASUREITEM / WM_DRAWITEM 画图标 + 缩进 + 文本;
//   - 颜色: WM_CTLCOLOR* 返回按 BackColor/ForeColor 生成的实心刷;
//   - 事件: 子 combo 的 WM_COMMAND (CBN_*) 改写成容器控件 ID 发给 VB6 顶层窗体,
//     焦点/点击由生成窗体的 WM_COMMAND 派发臂处理; 键盘消息由子类转发给容器;
//   - Tab 导航: 容器不进站 (vb6forms.c::vb6_tabCanTakeFocus 特判), 仅子 combo 进站。
//
// 关键口径:
//   - 表是唯一真相; combo 列表只做显示同步 (CB_RESETCONTENT 后重建)。
//   - 程序化设选中 (CB_SETCURSEL) 不发 Click/Change (Win32 本来就不发 CBN_*).
//   - Image / SelImage 存规格 (kind: 0=无, 1=下标, 2=Key), 绘制时再按当前
//     ImageList 解析 (VB6 允许先设 Image 再换 ImageList / 按 Key 引用).

#ifdef _WIN32
#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>
#include <commctrl.h>
#endif

#include "vb6forms.h"
#include "vb6forms_internal.h"
#include "vb6forms_prop_ctrl.h"
#include "vb6rtl_bstr.h"
#include <oleauto.h>
#include <stdlib.h>
#include <string.h>
#include <wchar.h>

#ifdef _WIN32

typedef struct IcImgSpec {
    int kind;        // 0 = 无, 1 = 下标, 2 = Key
    int index;
    wchar_t* key;
} IcImgSpec;

typedef struct IcItem {
    wchar_t* text;
    wchar_t* key;
    VARIANT tag;     // ComboItem.Tag (Variant)
    IcImgSpec image;
    IcImgSpec selImage;
    int indentation;
    int selected;
} IcItem;

typedef struct IcState {
    HWND container;
    HWND combo;
    WNDPROC childProc;
    int style;       // 0 = Dropdown Combo, 1 = Simple Combo, 2 = Dropdown List
    int locked;
    int indentation; // 每级缩进像素 (默认 10)
    int enabled;
    int tabStop;
    void* imageListSlot;  // vb6_com_<ImageList> 实例指针 (不是 HIMAGELIST)
    int backColor;        // VB6 Long 原值
    int foreColor;
    HBRUSH brush;
    HFONT font;
    IcItem* items;
    int count;
    int cap;
    int selected;    // 1 基; 0 = 无
} IcState;

// ---------------------------------------------------------------------------
// 小工具
// ---------------------------------------------------------------------------
static wchar_t* icWcsDup(const wchar_t* s) {
    if (!s) return NULL;
    size_t n = wcslen(s);
    wchar_t* p = (wchar_t*)malloc((n + 1) * sizeof(wchar_t));
    if (!p) return NULL;
    memcpy(p, s, (n + 1) * sizeof(wchar_t));
    return p;
}

static void icImgClear(IcImgSpec* sp) {
    if (!sp) return;
    if (sp->key) free(sp->key);
    sp->key = NULL;
    sp->kind = 0;
    sp->index = 0;
}
static void icImgCopy(IcImgSpec* dst, const IcImgSpec* src) {
    icImgClear(dst);
    if (!src) return;
    dst->kind = src->kind;
    dst->index = src->index;
    dst->key = src->key ? icWcsDup(src->key) : NULL;
}

static void icItemClear(IcItem* it) {
    if (!it) return;
    if (it->text) free(it->text);
    if (it->key) free(it->key);
    icImgClear(&it->image);
    icImgClear(&it->selImage);
    VariantClear(&it->tag);
    memset(it, 0, sizeof(*it));
}

static IcState* icStateOf(HWND hwnd) {
    if (!hwnd || !IsWindow(hwnd)) return NULL;
    return (IcState*)GetPropW(hwnd, L"VB6_ImageComboState");
}

static COLORREF icBackRef(IcState* st) {
    return vb6_ColorToColorRef(st ? st->backColor : (int)0x80000005);
}
static COLORREF icForeRef(IcState* st) {
    return vb6_ColorToColorRef(st ? st->foreColor : (int)0x80000008);
}

static HBRUSH icGetBrush(IcState* st) {
    if (!st) return NULL;
    COLORREF c = icBackRef(st);
    if (!st->brush) st->brush = CreateSolidBrush(c);
    return st->brush;
}

static void icInvalidate(IcState* st) {
    if (!st) return;
    if (st->combo) {
        InvalidateRect(st->combo, NULL, TRUE);
        RedrawWindow(st->combo, NULL, NULL, RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN);
    }
    if (st->container) InvalidateRect(st->container, NULL, TRUE);
}

// VB6 顶层窗体: 沿父链上行, 到 MDIClient 的下一层 (MDI 子窗) 或顶层窗口即停。
static HWND icFindForm(HWND hwnd) {
    HWND target = GetParent(hwnd);
    while (target) {
        HWND p = GetParent(target);
        if (!p) break;
        wchar_t pcls[32] = {0};
        GetClassNameW(p, pcls, 31);
        if (wcscmp(pcls, L"MDIClient") == 0) break;
        target = p;
    }
    return target;
}

// ---------------------------------------------------------------------------
// Image 规格解析 (Variant -> 存储规格 / 规格 -> 1 基下标)
// ---------------------------------------------------------------------------
static int icVarToInt(const VARIANT* v, int def) {
    if (!v) return def;
    if (v->vt & VT_BYREF) {
        if ((v->vt & VT_TYPEMASK) == VT_VARIANT && v->pvarVal) return icVarToInt(v->pvarVal, def);
        return def;
    }
    switch (v->vt) {
        case VT_I1: return (int)v->cVal;
        case VT_UI1: return (int)v->bVal;
        case VT_I2: return (int)v->iVal;
        case VT_UI2: return (int)v->uiVal;
        case VT_I4: return (int)v->lVal;
        case VT_UI4: return (int)v->ulVal;
        case VT_INT: return (int)v->intVal;
        case VT_UINT: return (int)v->uintVal;
        case VT_R4: return (int)v->fltVal;
        case VT_R8: return (int)v->dblVal;
        case VT_BOOL: return v->boolVal ? 1 : 0;
        case VT_BSTR: {
            if (!v->bstrVal) return def;
            wchar_t* end = NULL;
            long x = wcstol(v->bstrVal, &end, 10);
            if (end && end != v->bstrVal && *end == 0) return (int)x;
            return def;
        }
        default: return def;
    }
}

static const wchar_t* icVarToWide(const VARIANT* v) {
    if (!v || (v->vt & VT_BYREF)) return NULL;
    if (v->vt == VT_BSTR && v->bstrVal) return v->bstrVal;
    return NULL;
}

static int icVarIsNull(const VARIANT* v) {
    return !v || v->vt == VT_EMPTY || v->vt == VT_NULL;
}

static void icImgFromVariant(IcImgSpec* sp, const VARIANT* v) {
    icImgClear(sp);
    if (icVarIsNull(v)) return;
    if (v->vt == VT_BSTR) {
        const wchar_t* s = v->bstrVal;
        if (!s || !s[0]) return;
        sp->kind = 2;
        sp->key = icWcsDup(s);
        return;
    }
    {
        int idx = icVarToInt(v, 0);
        if (idx > 0) { sp->kind = 1; sp->index = idx; }
    }
}

static int icResolveImage(IcState* st, const IcImgSpec* sp) {
    if (!st || !st->imageListSlot || !sp || sp->kind == 0) return 0;
    {
        int idx = 0;
        if (sp->kind == 1) idx = sp->index;
        else if (sp->kind == 2 && sp->key) {
            idx = vb6_ImageListIndexByKey(st->imageListSlot, sp->key);
            if (idx <= 0) {
                // 兼容把数字当字符串传的写法 (Image:="2")
                wchar_t* end = NULL;
                long x = wcstol(sp->key, &end, 10);
                if (end && end != sp->key && *end == 0) idx = (int)x;
            }
        }
        if (idx <= 0) return 0;
        if (idx > vb6_GetImageListCount(st->imageListSlot)) return 0;
        return idx;
    }
}

// ---------------------------------------------------------------------------
// 子 combo 同步 / 高度 / 字体
// ---------------------------------------------------------------------------
static int icCalcItemHeight(IcState* st) {
    int h = 16;
    if (st) {
        HDC dc = GetDC(st->container);
        if (dc) {
            HFONT useFont = st->font;
            if (!useFont && st->combo) useFont = (HFONT)SendMessageW(st->combo, WM_GETFONT, 0, 0);
            if (!useFont) useFont = (HFONT)GetStockObject(DEFAULT_GUI_FONT);
            if (useFont) {
                HGDIOBJ old = SelectObject(dc, useFont);
                TEXTMETRICW tm;
                if (GetTextMetricsW(dc, &tm)) h = (int)tm.tmHeight + 4;
                SelectObject(dc, old);
            }
            ReleaseDC(st->container, dc);
        }
        if (st->imageListSlot) {
            int ih = vb6_GetImageListImageHeight(st->imageListSlot);
            if (ih > 0 && ih + 2 > h) h = ih + 2;
        }
    }
    if (h < 12) h = 12;
    if (h > 64) h = 64;
    return h;
}

static void icUpdateMetrics(IcState* st) {
    if (!st || !st->combo) return;
    int h = icCalcItemHeight(st);
    SendMessageW(st->combo, CB_SETITEMHEIGHT, (WPARAM)0, (LPARAM)h);
}

static void icApplyLocked(IcState* st) {
    if (!st || !st->combo) return;
    if (st->style == 2) return;   // DropdownList 无编辑区
    // 遍历 combo 的子窗找 Edit (不同 comctl32 版本层级略有差异)
    HWND stack[16];
    int sp = 0;
    HWND ch = GetWindow(st->combo, GW_CHILD);
    while (ch) {
        if (sp < 16) stack[sp++] = ch;
        ch = GetWindow(ch, GW_HWNDNEXT);
    }
    while (sp > 0) {
        HWND h = stack[--sp];
        wchar_t cls[32] = {0};
        GetClassNameW(h, cls, 31);
        if (_wcsicmp(cls, L"Edit") == 0) {
            SendMessageW(h, EM_SETREADONLY, st->locked ? TRUE : FALSE, 0);
            InvalidateRect(h, NULL, TRUE);
        }
        // 下一层
        HWND c2 = GetWindow(h, GW_CHILD);
        while (c2) {
            if (sp < 16) stack[sp++] = c2;
            c2 = GetWindow(c2, GW_HWNDNEXT);
        }
    }
}

static LRESULT CALLBACK icChildProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    HWND owner = (HWND)GetPropW(hwnd, L"VB6_ImageComboOwner");
    IcState* st = owner ? icStateOf(owner) : NULL;
    WNDPROC oldp = (st && st->childProc) ? st->childProc : NULL;

    if ((msg == WM_KEYDOWN || msg == WM_KEYUP || msg == WM_CHAR) && st && IsWindow(st->container)) {
        // 键盘事件借生成窗体装在**容器**上的控件子类派发 KeyDown/KeyUp/KeyPress。
        SendMessageW(st->container, msg, wp, lp);
    }
    if (msg == WM_NCDESTROY) {
        SetPropW(hwnd, L"VB6_ImageComboOwner", NULL);
    }
    if (oldp) return CallWindowProcW(oldp, hwnd, msg, wp, lp);
    return DefWindowProcW(hwnd, msg, wp, lp);
}

// 把真表灌进 combo (只做显示同步); 保留当前 selected 与可编辑样式下的文本。
static void icSyncComboList(IcState* st) {
    if (!st || !st->combo) return;
    wchar_t* keepText = NULL;
    if (st->style != 2) {
        int n = GetWindowTextLengthW(st->combo);
        keepText = (wchar_t*)calloc((size_t)n + 2, sizeof(wchar_t));
        if (keepText && n > 0) GetWindowTextW(st->combo, keepText, n + 1);
    }
    SendMessageW(st->combo, CB_RESETCONTENT, 0, 0);
    for (int i = 0; i < st->count; i++) {
        const wchar_t* t = st->items[i].text ? st->items[i].text : L"";
        SendMessageW(st->combo, CB_ADDSTRING, 0, (LPARAM)t);
    }
    if (st->selected >= 1 && st->selected <= st->count) {
        SendMessageW(st->combo, CB_SETCURSEL, (WPARAM)(st->selected - 1), 0);
    } else {
        SendMessageW(st->combo, CB_SETCURSEL, (WPARAM)-1, 0);
        if (st->style != 2 && keepText && keepText[0]) {
            SetWindowTextW(st->combo, keepText);
        }
    }
    if (keepText) free(keepText);
    icUpdateMetrics(st);
    icApplyLocked(st);
}

static void icCreateChild(IcState* st) {
    if (!st || !st->container) return;
    DWORD dw = WS_CHILD | WS_VISIBLE | CBS_OWNERDRAWFIXED | CBS_HASSTRINGS | WS_VSCROLL;
    if (st->tabStop) dw |= WS_TABSTOP;
    switch (st->style) {
        case 1: dw |= CBS_SIMPLE; break;
        case 2: dw |= CBS_DROPDOWNLIST; break;
        default: dw |= CBS_DROPDOWN; break;
    }
    RECT rc;
    GetClientRect(st->container, &rc);
    int w = rc.right - rc.left;
    int h = rc.bottom - rc.top;
    if (w <= 0) w = 100;
    if (h <= 0) h = 20;
    HWND combo = CreateWindowExW(
        0, L"COMBOBOX", L"", dw,
        0, 0, w, h,
        st->container,
        (HMENU)(INT_PTR)GetDlgCtrlID(st->container),
        GetModuleHandleW(NULL),
        NULL);
    if (!combo) return;
    st->combo = combo;
    SetPropW(combo, L"VB6_ImageComboOwner", (HANDLE)st->container);
    {
        LONG_PTR old = SetWindowLongPtrW(combo, GWLP_WNDPROC, (LONG_PTR)icChildProc);
        st->childProc = (WNDPROC)old;
    }
    if (st->font) SendMessageW(combo, WM_SETFONT, (WPARAM)st->font, TRUE);
    icSyncComboList(st);
}

static void icDestroyChild(IcState* st) {
    if (!st) return;
    HWND c = st->combo;
    st->combo = NULL;
    st->childProc = NULL;
    if (c) DestroyWindow(c);
}

// 根据 combo 当前选中项回写真表 selected 标记。
static void icSyncSelectedFromCombo(IcState* st) {
    if (!st || !st->combo) return;
    int cur = (int)SendMessageW(st->combo, CB_GETCURSEL, 0, 0);  // 0 基, -1 无
    st->selected = cur >= 0 ? cur + 1 : 0;
    for (int i = 0; i < st->count; i++) st->items[i].selected = (i + 1 == st->selected) ? 1 : 0;
}

// ---------------------------------------------------------------------------
// 容器 WndProc
// ---------------------------------------------------------------------------
static LRESULT icDrawItem(IcState* st, DRAWITEMSTRUCT* dis) {
    if (!st || !dis) return FALSE;
    HDC hdc = dis->hDC;
    RECT rc = dis->rcItem;
    if (rc.right <= rc.left || rc.bottom <= rc.top) return TRUE;

    int idx = -1;
    if (dis->itemID != (UINT)-1 && (int)dis->itemID >= 0 && (int)dis->itemID < st->count)
        idx = (int)dis->itemID;
    IcItem* it = idx >= 0 ? &st->items[idx] : NULL;

    int selected = (dis->itemState & ODS_SELECTED) != 0;
    int disabled = (dis->itemState & ODS_DISABLED) != 0 || !IsWindowEnabled(st->container);
    COLORREF bg = selected ? GetSysColor(COLOR_HIGHLIGHT) : icBackRef(st);
    COLORREF fg = disabled ? GetSysColor(COLOR_GRAYTEXT)
                           : (selected ? GetSysColor(COLOR_HIGHLIGHTTEXT) : icForeRef(st));
    HBRUSH br = CreateSolidBrush(bg);
    FillRect(hdc, &rc, br);
    DeleteObject(br);

    int x = rc.left + 2;
    // 缩进
    if (it && it->indentation > 0) {
        int unit = st->indentation > 0 ? st->indentation : 10;
        x += it->indentation * unit;
    }
    // 图标: 选中项优先 SelImage (未设则回落 Image)
    if (it && st->imageListSlot) {
        const IcImgSpec* use = NULL;
        if ((selected || it->selected) && it->selImage.kind != 0) use = &it->selImage;
        else if (it->image.kind != 0) use = &it->image;
        else if (it->selImage.kind != 0) use = &it->selImage;
        int img = icResolveImage(st, use);
        if (img > 0) {
            int iw = vb6_GetImageListImageWidth(st->imageListSlot);
            int ih = vb6_GetImageListImageHeight(st->imageListSlot);
            if (iw <= 0) iw = 16;
            if (ih <= 0) ih = 16;
            int iy = rc.top + ((rc.bottom - rc.top) - ih) / 2;
            if (iy < rc.top) iy = rc.top;
            int dpiX = GetDeviceCaps(hdc, LOGPIXELSX);
            int dpiY = GetDeviceCaps(hdc, LOGPIXELSY);
            if (dpiX <= 0) dpiX = 96;
            if (dpiY <= 0) dpiY = 96;
            vb6_ImageList_DrawAt(st->imageListSlot, img, hdc,
                                 MulDiv(x, 1440, dpiX), MulDiv(iy, 1440, dpiY), 0);
            x += iw + 2;
        }
    }

    // 文本: 可编辑样式的编辑区画**当前编辑文本**; 下拉列表行画条目文本。
    wchar_t live[1024];
    const wchar_t* text = NULL;
    if ((dis->itemState & ODS_COMBOBOXEDIT) && st->style != 2) {
        live[0] = 0;
        if (st->combo) GetWindowTextW(st->combo, live, 1023);
        if (live[0]) text = live;
        else if (it && it->text) text = it->text;
    } else if (it && it->text) {
        text = it->text;
    } else if (it && it->key) {
        text = it->key;
    } else if (dis->itemID == (UINT)-1 && st->combo && st->style != 2) {
        live[0] = 0;
        GetWindowTextW(st->combo, live, 1023);
        text = live;
    }
    if (text && text[0]) {
        RECT trc = rc;
        trc.left = x + 2;
        trc.right -= 2;
        SetBkMode(hdc, TRANSPARENT);
        SetTextColor(hdc, fg);
        HFONT useFont = st->font;
        if (!useFont && st->combo) useFont = (HFONT)SendMessageW(st->combo, WM_GETFONT, 0, 0);
        HGDIOBJ oldf = useFont ? SelectObject(hdc, useFont) : NULL;
        DrawTextW(hdc, text, -1, &trc,
                  DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_NOPREFIX | DT_END_ELLIPSIS);
        if (oldf) SelectObject(hdc, oldf);
    }
    return TRUE;
}

static LRESULT CALLBACK icContainerProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    IcState* st = icStateOf(hwnd);

    switch (msg) {
        case WM_CREATE: {
            IcState* ns = (IcState*)calloc(1, sizeof(IcState));
            if (!ns) return -1;
            ns->container = hwnd;
            ns->style = 0;
            ns->locked = 0;
            ns->indentation = 10;
            ns->enabled = 1;
            ns->tabStop = (GetWindowLongW(hwnd, GWL_STYLE) & WS_TABSTOP) ? 1 : 0;
            ns->backColor = (int)0x80000005;   // COLOR_WINDOW
            ns->foreColor = (int)0x80000008;   // COLOR_WINDOWTEXT
            SetPropW(hwnd, L"VB6_ImageComboState", (HANDLE)ns);
            icCreateChild(ns);
            return 0;
        }
        case WM_NCDESTROY: {
            if (st) {
                if (st->brush) DeleteObject(st->brush);
                st->brush = NULL;
                for (int i = 0; i < st->count; i++) icItemClear(&st->items[i]);
                if (st->items) free(st->items);
                st->items = NULL;
                st->count = 0;
                SetPropW(hwnd, L"VB6_ImageComboState", NULL);
                free(st);
            }
            break;
        }
        case WM_SIZE:
            if (st && st->combo) {
                RECT rc;
                GetClientRect(hwnd, &rc);
                MoveWindow(st->combo, 0, 0, rc.right - rc.left, rc.bottom - rc.top, TRUE);
            }
            return 0;
        case WM_ERASEBKGND:
            return 1;
        case WM_SETFOCUS:
            if (st && st->combo) {
                SetFocus(st->combo);
                return 0;
            }
            break;
        case WM_SETFONT:
            if (st) {
                st->font = (HFONT)wp;
                if (st->combo) {
                    SendMessageW(st->combo, WM_SETFONT, wp, TRUE);
                    icUpdateMetrics(st);
                    icSyncComboList(st);
                }
                return 0;
            }
            break;
        case WM_GETFONT:
            if (st) {
                if (st->font) return (LRESULT)st->font;
                if (st->combo) return SendMessageW(st->combo, WM_GETFONT, 0, 0);
            }
            break;
        case WM_COMMAND: {
            if (st && st->combo && (HWND)lp == st->combo) {
                int code = HIWORD(wp);
                if (code == CBN_SELCHANGE) icSyncSelectedFromCombo(st);
                // 改写成容器控件 ID 转发给顶层窗体 → 生成窗体按 ImageCombo 控件 ID 派发事件
                HWND form = icFindForm(hwnd);
                if (form && form != hwnd) {
                    SendMessageW(form, WM_COMMAND,
                                 MAKEWPARAM(GetDlgCtrlID(hwnd), code), (LPARAM)hwnd);
                }
                return 0;
            }
            break;
        }
        case WM_MEASUREITEM: {
            MEASUREITEMSTRUCT* mis = (MEASUREITEMSTRUCT*)lp;
            if (st && mis && mis->CtlType == ODT_COMBOBOX) {
                mis->itemHeight = (UINT)icCalcItemHeight(st);
                return TRUE;
            }
            break;
        }
        case WM_DRAWITEM: {
            DRAWITEMSTRUCT* dis = (DRAWITEMSTRUCT*)lp;
            if (st && dis &&
                (dis->CtlType == ODT_COMBOBOX || dis->CtlType == ODT_LISTBOX)) {
                return icDrawItem(st, dis);
            }
            break;
        }
        case WM_CTLCOLOREDIT:
        case WM_CTLCOLORLISTBOX:
        case WM_CTLCOLORSTATIC:
        case WM_CTLCOLORBTN:
            if (st) {
                HDC hdc = (HDC)wp;
                SetTextColor(hdc, IsWindowEnabled(hwnd) ? icForeRef(st) : GetSysColor(COLOR_GRAYTEXT));
                SetBkColor(hdc, icBackRef(st));
                return (LRESULT)icGetBrush(st);
            }
            break;
        case WM_LBUTTONDOWN:
            if (st && st->combo) SetFocus(st->combo);
            break;
        default:
            break;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

void vb6_RegisterImageComboClass(void* hInstance) {
    WNDCLASSEXW wc;
    memset(&wc, 0, sizeof(wc));
    if (GetClassInfoExW((HINSTANCE)hInstance, L"VB6_IMAGECOMBO", &wc)) return;
    memset(&wc, 0, sizeof(wc));
    wc.cbSize = sizeof(wc);
    wc.style = CS_DBLCLKS;
    wc.lpfnWndProc = icContainerProc;
    wc.hInstance = (HINSTANCE)hInstance;
    wc.hCursor = LoadCursorW(NULL, IDC_ARROW);
    wc.hbrBackground = (HBRUSH)(COLOR_WINDOW + 1);
    wc.lpszClassName = L"VB6_IMAGECOMBO";
    RegisterClassExW(&wc);
}

// ---------------------------------------------------------------------------
// 属性 setter/getter
// ---------------------------------------------------------------------------
void vb6_ImageCombo_SetStyle(void* hwndv, int32_t style) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st) return;
    if (style < 0) style = 0;
    if (style > 2) style = 2;
    if (st->style == (int)style) return;
    wchar_t* keep = NULL;
    if (st->combo) {
        int n = GetWindowTextLengthW(st->combo);
        keep = (wchar_t*)calloc((size_t)n + 2, sizeof(wchar_t));
        if (keep && n > 0) GetWindowTextW(st->combo, keep, n + 1);
    }
    st->style = (int)style;
    icDestroyChild(st);
    icCreateChild(st);
    if (keep && keep[0] && st->combo) {
        if (st->selected >= 1 && st->selected <= st->count && st->items[st->selected - 1].text &&
            wcscmp(keep, st->items[st->selected - 1].text) != 0 && st->style != 2) {
            SetWindowTextW(st->combo, keep);
        } else if (st->selected == 0 && st->style != 2) {
            SetWindowTextW(st->combo, keep);
        }
    }
    if (keep) free(keep);
    icInvalidate(st);
}

int32_t vb6_ImageCombo_GetStyle(void* hwndv) {
    IcState* st = icStateOf((HWND)hwndv);
    return st ? st->style : 0;
}

void vb6_ImageCombo_SetText(void* hwndv, const wchar_t* text) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || !st->combo) return;
    const wchar_t* t = text ? text : L"";
    // 按文本精确匹配条目 → 选中之 (不发事件)
    int found = -1;
    for (int i = 0; i < st->count; i++) {
        if (st->items[i].text && wcscmp(st->items[i].text, t) == 0) { found = i; break; }
    }
    if (found < 0) {
        for (int i = 0; i < st->count; i++) {
            if (st->items[i].text && _wcsicmp(st->items[i].text, t) == 0) { found = i; break; }
        }
    }
    if (found >= 0) {
        st->selected = found + 1;
        for (int i = 0; i < st->count; i++) st->items[i].selected = (i == found) ? 1 : 0;
        SendMessageW(st->combo, CB_SETCURSEL, (WPARAM)found, 0);
        InvalidateRect(st->combo, NULL, TRUE);
        return;
    }
    if (st->style == 2) {
        // DropdownList 无匹配: 清空选中; 文本不可自由输入
        st->selected = 0;
        for (int i = 0; i < st->count; i++) st->items[i].selected = 0;
        SendMessageW(st->combo, CB_SETCURSEL, (WPARAM)-1, 0);
        InvalidateRect(st->combo, NULL, TRUE);
        return;
    }
    st->selected = 0;
    for (int i = 0; i < st->count; i++) st->items[i].selected = 0;
    SendMessageW(st->combo, CB_SETCURSEL, (WPARAM)-1, 0);
    SetWindowTextW(st->combo, t);
    InvalidateRect(st->combo, NULL, TRUE);
}

void* vb6_ImageCombo_GetText(void* hwndv) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || !st->combo) return (void*)vb6_BSTR_FromStr(L"");
    int n = GetWindowTextLengthW(st->combo);
    if (n < 0) n = 0;
    wchar_t* buf = (wchar_t*)calloc((size_t)n + 2, sizeof(wchar_t));
    if (!buf) return (void*)vb6_BSTR_FromStr(L"");
    GetWindowTextW(st->combo, buf, n + 1);
    void* b = (void*)vb6_BSTR_FromStr(buf);
    free(buf);
    return b;
}

void vb6_ImageCombo_SetLocked(void* hwndv, int32_t v) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st) return;
    st->locked = v ? 1 : 0;
    icApplyLocked(st);
}
int32_t vb6_ImageCombo_GetLocked(void* hwndv) {
    IcState* st = icStateOf((HWND)hwndv);
    return st && st->locked ? -1 : 0;
}

void vb6_ImageCombo_SetIndentation(void* hwndv, int32_t v) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st) return;
    if (v < 0) v = 0;
    st->indentation = (int)v;
    icInvalidate(st);
}
int32_t vb6_ImageCombo_GetIndentation(void* hwndv) {
    IcState* st = icStateOf((HWND)hwndv);
    return st ? st->indentation : 0;
}

void vb6_ImageCombo_SetImageList(void* hwndv, void* imageListSlot) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st) return;
    st->imageListSlot = imageListSlot;
    icUpdateMetrics(st);
    icInvalidate(st);
}
void* vb6_ImageCombo_GetImageList(void* hwndv) {
    IcState* st = icStateOf((HWND)hwndv);
    return st ? st->imageListSlot : NULL;
}

void vb6_ImageCombo_SetEnabled(void* hwndv, int32_t v) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st) return;
    st->enabled = v ? 1 : 0;
    if (st->container) EnableWindow(st->container, v ? TRUE : FALSE);
    if (st->combo) EnableWindow(st->combo, v ? TRUE : FALSE);
    icInvalidate(st);
}

void vb6_ImageCombo_SetTabStop(void* hwndv, int32_t v) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st) return;
    st->tabStop = v ? 1 : 0;
    if (st->combo) {
        LONG_PTR s = GetWindowLongPtrW(st->combo, GWL_STYLE);
        if (v) s |= WS_TABSTOP; else s &= ~WS_TABSTOP;
        SetWindowLongPtrW(st->combo, GWL_STYLE, s);
    }
}

void vb6_ImageCombo_SetBackColor(void* hwndv, int32_t c) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st) return;
    if (st->backColor == (int)c) return;
    st->backColor = (int)c;
    if (st->brush) { DeleteObject(st->brush); st->brush = NULL; }
    icInvalidate(st);
}
int32_t vb6_ImageCombo_GetBackColor(void* hwndv) {
    IcState* st = icStateOf((HWND)hwndv);
    return st ? st->backColor : (int32_t)0x80000005;
}

void vb6_ImageCombo_SetForeColor(void* hwndv, int32_t c) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st) return;
    if (st->foreColor == (int)c) return;
    st->foreColor = (int)c;
    icInvalidate(st);
}
int32_t vb6_ImageCombo_GetForeColor(void* hwndv) {
    IcState* st = icStateOf((HWND)hwndv);
    return st ? st->foreColor : (int32_t)0x80000008;
}

void vb6_ImageCombo_SetSelStart(void* hwndv, int32_t v) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || !st->combo) return;
    if (v < 0) v = 0;
    DWORD a = 0, b = 0;
    SendMessageW(st->combo, CB_GETEDITSEL, (WPARAM)&a, (LPARAM)&b);
    int len = (int)b - (int)a;
    if (len < 0) len = 0;
    SendMessageW(st->combo, CB_SETEDITSEL, 0, MAKELPARAM(v, v + len));
}
int32_t vb6_ImageCombo_GetSelStart(void* hwndv) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || !st->combo) return 0;
    DWORD a = 0, b = 0;
    SendMessageW(st->combo, CB_GETEDITSEL, (WPARAM)&a, (LPARAM)&b);
    return (int32_t)a;
}

void vb6_ImageCombo_SetSelLength(void* hwndv, int32_t v) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || !st->combo) return;
    if (v < 0) v = 0;
    DWORD a = 0, b = 0;
    SendMessageW(st->combo, CB_GETEDITSEL, (WPARAM)&a, (LPARAM)&b);
    SendMessageW(st->combo, CB_SETEDITSEL, 0, MAKELPARAM(a, (DWORD)a + (DWORD)v));
}
int32_t vb6_ImageCombo_GetSelLength(void* hwndv) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || !st->combo) return 0;
    DWORD a = 0, b = 0;
    SendMessageW(st->combo, CB_GETEDITSEL, (WPARAM)&a, (LPARAM)&b);
    return (int32_t)((int)b - (int)a);
}

void vb6_ImageCombo_SetSelText(void* hwndv, const wchar_t* s) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || !st->combo || st->style == 2) return;
    DWORD a = 0, b = 0;
    SendMessageW(st->combo, CB_GETEDITSEL, (WPARAM)&a, (LPARAM)&b);
    int n = GetWindowTextLengthW(st->combo);
    if (n < 0) n = 0;
    wchar_t* cur = (wchar_t*)calloc((size_t)n + 2, sizeof(wchar_t));
    if (!cur) return;
    GetWindowTextW(st->combo, cur, n + 1);
    if ((int)a > n) a = (DWORD)n;
    if ((int)b > n) b = (DWORD)n;
    if (b < a) b = a;
    const wchar_t* ins = s ? s : L"";
    size_t lenCur = wcslen(cur), lenIns = wcslen(ins);
    size_t newLen = lenCur - ((size_t)b - (size_t)a) + lenIns;
    wchar_t* nw = (wchar_t*)calloc(newLen + 2, sizeof(wchar_t));
    if (!nw) { free(cur); return; }
    memcpy(nw, cur, (size_t)a * sizeof(wchar_t));
    memcpy(nw + a, ins, lenIns * sizeof(wchar_t));
    memcpy(nw + a + lenIns, cur + b, (lenCur - (size_t)b + 1) * sizeof(wchar_t));
    SetWindowTextW(st->combo, nw);
    SendMessageW(st->combo, CB_SETEDITSEL, 0, MAKELPARAM(a, (DWORD)(a + lenIns)));
    free(nw);
    free(cur);
}

void* vb6_ImageCombo_GetSelText(void* hwndv) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || !st->combo) return (void*)vb6_BSTR_FromStr(L"");
    DWORD a = 0, b = 0;
    SendMessageW(st->combo, CB_GETEDITSEL, (WPARAM)&a, (LPARAM)&b);
    int n = GetWindowTextLengthW(st->combo);
    if (n < 0) n = 0;
    wchar_t* cur = (wchar_t*)calloc((size_t)n + 2, sizeof(wchar_t));
    if (!cur) return (void*)vb6_BSTR_FromStr(L"");
    GetWindowTextW(st->combo, cur, n + 1);
    if ((int)a > n) a = (DWORD)n;
    if ((int)b > n) b = (DWORD)n;
    if (b < a) b = a;
    size_t len = (size_t)b - (size_t)a;
    wchar_t* sub = (wchar_t*)calloc(len + 2, sizeof(wchar_t));
    if (sub) memcpy(sub, cur + a, len * sizeof(wchar_t));
    void* r = (void*)vb6_BSTR_FromStr(sub ? sub : L"");
    if (sub) free(sub);
    free(cur);
    return r;
}

// ---------------------------------------------------------------------------
// 条目表操作 (memberobj 调用)
// ---------------------------------------------------------------------------
static IcItem* icEnsureCap(IcState* st, int need) {
    if (st->cap >= need) return st->items;
    int nc = st->cap ? st->cap * 2 : 8;
    while (nc < need) nc *= 2;
    IcItem* p = (IcItem*)realloc(st->items, (size_t)nc * sizeof(IcItem));
    if (!p) return NULL;
    memset(p + st->cap, 0, (size_t)(nc - st->cap) * sizeof(IcItem));
    st->items = p;
    st->cap = nc;
    return p;
}

static int icFindKey(IcState* st, const wchar_t* key) {
    if (!st || !key || !key[0]) return -1;
    for (int i = 0; i < st->count; i++) {
        if (st->items[i].key && wcscmp(st->items[i].key, key) == 0) return i;
    }
    return -1;
}

int32_t vb6_ImageCombo_GetItemCount(void* hwndv) {
    IcState* st = icStateOf((HWND)hwndv);
    return st ? st->count : 0;
}

int32_t vb6_ImageCombo_ItemIndexByKey(void* hwndv, const wchar_t* key) {
    IcState* st = icStateOf((HWND)hwndv);
    int i = icFindKey(st, key);
    return i < 0 ? 0 : i + 1;
}

int32_t vb6_ImageCombo_AddItem(void* hwndv, int32_t index, const wchar_t* key, const wchar_t* text,
                               void* imageVariant, void* selImageVariant, int32_t indentation) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st) return 0;
    int pos;
    if (index <= 0 || index > st->count) pos = st->count;  // 省略/0/越界 → 追加
    else pos = index - 1;                                   // 1 基插入位
    if (!icEnsureCap(st, st->count + 1)) return 0;
    if (pos < st->count) {
        memmove(&st->items[pos + 1], &st->items[pos], (size_t)(st->count - pos) * sizeof(IcItem));
    }
    IcItem* it = &st->items[pos];
    memset(it, 0, sizeof(*it));
    VariantInit(&it->tag);
    it->text = icWcsDup(text ? text : L"");
    it->key = (key && key[0]) ? icWcsDup(key) : NULL;
    it->indentation = indentation < 0 ? 0 : indentation;
    icImgFromVariant(&it->image, (const VARIANT*)imageVariant);
    icImgFromVariant(&it->selImage, (const VARIANT*)selImageVariant);
    st->count++;
    if (st->selected >= 1 && st->selected - 1 >= pos) st->selected++;
    for (int i = 0; i < st->count; i++) st->items[i].selected = (i + 1 == st->selected) ? 1 : 0;
    icSyncComboList(st);
    icInvalidate(st);
    return pos + 1;
}

void vb6_ImageCombo_RemoveItem(void* hwndv, int32_t index) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || index < 1 || index > st->count) return;
    int pos = index - 1;
    icItemClear(&st->items[pos]);
    if (pos + 1 < st->count) {
        memmove(&st->items[pos], &st->items[pos + 1], (size_t)(st->count - pos - 1) * sizeof(IcItem));
    }
    st->count--;
    memset(&st->items[st->count], 0, sizeof(IcItem));
    if (st->selected == index) st->selected = 0;
    else if (st->selected > index) st->selected--;
    for (int i = 0; i < st->count; i++) st->items[i].selected = (i + 1 == st->selected) ? 1 : 0;
    icSyncComboList(st);
    icInvalidate(st);
}

void vb6_ImageCombo_ClearItems(void* hwndv) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st) return;
    for (int i = 0; i < st->count; i++) icItemClear(&st->items[i]);
    st->count = 0;
    st->selected = 0;
    icSyncComboList(st);
    icInvalidate(st);
}

const wchar_t* vb6_ImageCombo_GetItemText(void* hwndv, int32_t index) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || index < 1 || index > st->count) return L"";
    return st->items[index - 1].text ? st->items[index - 1].text : L"";
}

void vb6_ImageCombo_SetItemText(void* hwndv, int32_t index, const wchar_t* text) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || index < 1 || index > st->count) return;
    IcItem* it = &st->items[index - 1];
    if (it->text) free(it->text);
    it->text = icWcsDup(text ? text : L"");
    icSyncComboList(st);
    icInvalidate(st);
}

int32_t vb6_ImageCombo_GetItemIndex(void* hwndv, int32_t index) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || index < 1 || index > st->count) return 0;
    return index;
}

const wchar_t* vb6_ImageCombo_GetItemKey(void* hwndv, int32_t index) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || index < 1 || index > st->count) return L"";
    return st->items[index - 1].key ? st->items[index - 1].key : L"";
}

void vb6_ImageCombo_SetItemKey(void* hwndv, int32_t index, const wchar_t* key) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || index < 1 || index > st->count) return;
    IcItem* it = &st->items[index - 1];
    if (it->key) free(it->key);
    it->key = (key && key[0]) ? icWcsDup(key) : NULL;
}

int32_t vb6_ImageCombo_GetItemSelected(void* hwndv, int32_t index) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || index < 1 || index > st->count) return 0;
    return st->items[index - 1].selected ? -1 : 0;  // VB6 Boolean -1/0
}

void vb6_ImageCombo_SetItemSelected(void* hwndv, int32_t index, int32_t v) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || index < 1 || index > st->count) return;
    if (v) {
        st->selected = index;
        for (int i = 0; i < st->count; i++) st->items[i].selected = (i + 1 == index) ? 1 : 0;
        if (st->combo) SendMessageW(st->combo, CB_SETCURSEL, (WPARAM)(index - 1), 0);
    } else if (st->selected == index) {
        st->selected = 0;
        st->items[index - 1].selected = 0;
        if (st->combo) SendMessageW(st->combo, CB_SETCURSEL, (WPARAM)-1, 0);
    }
    icInvalidate(st);
}

int32_t vb6_ImageCombo_GetItemIndentation(void* hwndv, int32_t index) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || index < 1 || index > st->count) return 0;
    return st->items[index - 1].indentation;
}

void vb6_ImageCombo_SetItemIndentation(void* hwndv, int32_t index, int32_t v) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || index < 1 || index > st->count) return;
    st->items[index - 1].indentation = v < 0 ? 0 : v;
    icInvalidate(st);
}

void vb6_ImageCombo_GetItemImageVariant(void* hwndv, int32_t index, int32_t sel, void* outVariant) {
    VARIANT* out = (VARIANT*)outVariant;
    IcState* st = icStateOf((HWND)hwndv);
    if (!out) return;
    VariantInit(out);
    if (!st || index < 1 || index > st->count) return;
    IcImgSpec* sp = sel ? &st->items[index - 1].selImage : &st->items[index - 1].image;
    if (sp->kind == 1) {
        out->vt = VT_I4;
        out->lVal = sp->index;
    } else if (sp->kind == 2 && sp->key) {
        out->vt = VT_BSTR;
        out->bstrVal = SysAllocString(sp->key);
    }
}

void vb6_ImageCombo_SetItemImageVariant(void* hwndv, int32_t index, int32_t sel, const void* variant) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || index < 1 || index > st->count) return;
    IcImgSpec* sp = sel ? &st->items[index - 1].selImage : &st->items[index - 1].image;
    icImgFromVariant(sp, (const VARIANT*)variant);
    icInvalidate(st);
}

int32_t vb6_ImageCombo_GetItemTag(void* hwndv, int32_t index, void* outVariant) {
    VARIANT* out = (VARIANT*)outVariant;
    IcState* st = icStateOf((HWND)hwndv);
    if (!out) return 0;
    VariantInit(out);
    if (!st || index < 1 || index > st->count) return 0;
    VariantCopy(out, &st->items[index - 1].tag);
    return 1;
}

int32_t vb6_ImageCombo_SetItemTag(void* hwndv, int32_t index, const void* variant) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st || index < 1 || index > st->count) return 0;
    VariantClear(&st->items[index - 1].tag);
    if (variant) VariantCopy(&st->items[index - 1].tag, (VARIANT*)variant);
    return 1;
}

int32_t vb6_ImageCombo_ItemIndexOfPtr(void* hwndv, void* itemObj) {
    (void)itemObj;
    (void)hwndv;
    return 0;
}

int32_t vb6_ImageCombo_GetSelectedIndex(void* hwndv) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st) return 0;
    if (st->combo) {
        int cur = (int)SendMessageW(st->combo, CB_GETCURSEL, 0, 0);
        if (cur >= 0) return cur + 1;
    }
    return st->selected;
}

void vb6_ImageCombo_SetSelectedIndex(void* hwndv, int32_t index) {
    IcState* st = icStateOf((HWND)hwndv);
    if (!st) return;
    if (index < 1 || index > st->count) {
        st->selected = 0;
        for (int i = 0; i < st->count; i++) st->items[i].selected = 0;
        if (st->combo) SendMessageW(st->combo, CB_SETCURSEL, (WPARAM)-1, 0);
    } else {
        st->selected = index;
        for (int i = 0; i < st->count; i++) st->items[i].selected = (i + 1 == index) ? 1 : 0;
        if (st->combo) SendMessageW(st->combo, CB_SETCURSEL, (WPARAM)(index - 1), 0);
    }
    icInvalidate(st);
}

#endif  /* _WIN32 */