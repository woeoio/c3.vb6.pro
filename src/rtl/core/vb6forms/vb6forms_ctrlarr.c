// vb6forms_ctrlarr.c - vb6forms 模块拆分: 控件数组 + MDI 窗体
// 由 vb6forms.c 按控件/窗体功能家族拆分而来 (纯搬移, 零行为改动)

#ifdef _WIN32
#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>
#include <shellapi.h>
#include <commctrl.h>
#endif

#include "vb6forms.h"
#include "vb6forms_internal.h"
#include "vb6rtl.h"   /* 控件数组 → Variant 数组 (vb6_VARIANT / vb6_SafeArrayCreate1D) */
#include <stdio.h>
#include <stdarg.h>

#include <stdlib.h>   /* malloc, free */
#include <oleauto.h>  /* SysAllocString, BSTR */
#include <olectl.h>   /* IPicture, OleLoadPicture, OLE_HANDLE */

extern int32_t vb6_MenuProxyDecode(void* p, void** hMenu, int32_t* id);
extern int32_t vb6_MenuProxyDynamicAdd(void* templateToken, int32_t templateIndex,
                                       int32_t newIndex, void** outToken);
extern void vb6_MenuProxyDynamicRemove(void* token);

// // 控件数组 (P7.6)
// ============================================================

void vb6_CtrlArr_Init(vb6_CtrlArr* arr) {
    int i;
    for (i = 0; i < VB6_CTRLARR_MAX; i++) {
        arr->hwnds[i] = NULL;
    }
    arr->count = 0;
    arr->lowerBound = 0;
    arr->upperBound = -1;
}

void vb6_CtrlArr_SetAt(vb6_CtrlArr* arr, int index, void* hwnd) {
    if (index < 0 || index >= VB6_CTRLARR_MAX) return;
    if (arr->hwnds[index] == NULL && hwnd != NULL) {
        arr->count++;
    } else if (arr->hwnds[index] != NULL && hwnd == NULL) {
        arr->count--;
    }
    arr->hwnds[index] = hwnd;
    /* 更新界 */
    if (hwnd != NULL) {
        if (arr->upperBound < 0 || index > arr->upperBound) arr->upperBound = index;
        if (index < arr->lowerBound) arr->lowerBound = index;
    }
}

void* vb6_CtrlArr_GetAt(const vb6_CtrlArr* arr, int index) {
    if (index < 0 || index >= VB6_CTRLARR_MAX) return NULL;
    return arr->hwnds[index];
}

int vb6_CtrlArr_GetCount(const vb6_CtrlArr* arr) {
    return arr->count;
}

int vb6_CtrlArr_LBound(const vb6_CtrlArr* arr) {
    return arr->lowerBound;
}

int vb6_CtrlArr_UBound(const vb6_CtrlArr* arr) {
    return arr->upperBound;
}

/* 跨族借用: 控件实例 → IDispatch 包装 (定义在 vb6comserver_obj.c)。
 * vb6forms 系列不 include vb6comserver.h (VARIANT/COM 头互相打架), 按本仓既有
 * 做法就地声明 —— 与 vb6forms_controls.h 里那几处 extern 同一口径。 */
typedef struct vb6_CoClassDesc vb6_CoClassDesc;
extern const vb6_CoClassDesc* vb6_FindCoClassDesc(const char* classVariable);
extern void* vb6_ComObject_FromBorrowedInstance(const vb6_CoClassDesc* desc, void* instance);

/* C2065 族① (cmdFlyoutLock): 整枚控件数组交给 `ByRef v As Variant` 形参。
 *
 * VB6 语义: `ThemeFlyoutControls(ByRef cmdFlyoutLock As Variant)` 里收到的是**一枚
 * Variant 数组**, 元素是各控件对象 —— 调用方随后写 `cmdFlyoutLock(i).Value = …`、
 * 读 `cmdFlyoutLock.UBound`。发码侧原先按「单枚控件」的口径包装, 把数组描述符当实例:
 * `vb6_ComObject_FromInstance(…, (void*)(cmdFlyoutLock))` —— C 里根本没有
 * `cmdFlyoutLock` 这个名字 (控件数组只有 `vb6_arr_cmdFlyoutLock`), 于是 C2065
 * (整编 13 个 Toolpanel 各一处)。
 *
 * 引用口径与 vb6_ComPackVB6InstanceBorrowed 一致: 控件池/宿主仍握有实例, 这里只借
 * 一枚包装器引用; `vb6_VariantObject` 再 AddRef 的那一枚由调用方语句末 VariantClear
 * 收回。desc 查不中 (未登记的类) 时该槽落 Empty —— 与「传 Nothing」同档, 不冒充对象。
 */
void vb6_CtrlArrToVariantArray(void* outVariant, const vb6_CtrlArr* arr, const char* classVariable) {
    vb6_VARIANT* out = (vb6_VARIANT*)outVariant;
    vb6_SafeArray1D* sa;
    const vb6_CoClassDesc* desc;
    int lb, ub, n, i;

    if (!out) return;
    memset(out, 0, sizeof(*out));
    out->vt = vb6_vtEmpty;
    if (!arr) return;
    lb = arr->lowerBound;
    ub = arr->upperBound;
    if (ub < lb) return;
    sa = vb6_SafeArrayCreate1D(vb6_sa_variant, lb, ub);
    if (!sa) return;
    desc = classVariable ? vb6_FindCoClassDesc(classVariable) : NULL;
    n = ub - lb + 1;
    for (i = 0; i < n; i++) {
        vb6_VARIANT* slot = ((vb6_VARIANT*)sa->data) + i;
        void* inst = vb6_CtrlArr_GetAt(arr, lb + i);
        if (!inst || !desc) {
            memset(slot, 0, sizeof(*slot));
            slot->vt = vb6_vtEmpty;
            continue;
        }
        *slot = vb6_VariantObject(vb6_ComObject_FromBorrowedInstance(desc, inst));
    }
    *out = vb6_VariantArray(sa);
}

void* vb6_CtrlArr_Load(vb6_CtrlArr* arr, int index, void* hParent, void* hInstance) {
    HWND hNew, hTemplate;
    WCHAR className[256] = {0};
    WCHAR text[1024] = {0};
    RECT rc;
    DWORD style, exStyle;
    int ctrlId;

    if (index < 0 || index >= VB6_CTRLARR_MAX) return NULL;
    if (arr->hwnds[index] != NULL) return arr->hwnds[index];  /* 已存在 */

    /* 账 #305 第68刀: 菜单控件数组的槽位存的是 vb6_MenuProxy 令牌（不是 HWND）。
       动态 Load 不建窗口，而是找模板命令 ID 所在弹出菜单，按 基址+index 追加项。 */
    {
        int ti;
        for (ti = 0; ti < VB6_CTRLARR_MAX; ti++) {
            if (!arr->hwnds[ti]) continue;
            void* hMenuTok = NULL;
            int32_t menuId = 0;
            if (vb6_MenuProxyDecode(arr->hwnds[ti], &hMenuTok, &menuId)) {
                void* newTok = NULL;
                if (vb6_MenuProxyDynamicAdd(arr->hwnds[ti], ti, index, &newTok)) {
                    vb6_CtrlArr_SetAt(arr, index, newTok);
                    return newTok;
                }
                return NULL;
            }
            break;
        }
    }

    /* 找模板: 优先index=0, 否则第一个非空 */
    hTemplate = (HWND)vb6_CtrlArr_GetAt(arr, 0);
    if (!hTemplate) {
        int i;
        for (i = 0; i < VB6_CTRLARR_MAX; i++) {
            if (arr->hwnds[i]) { hTemplate = (HWND)arr->hwnds[i]; break; }
        }
    }
    if (!hTemplate) return NULL;

    /* 从模板复制窗口属性 */
    GetClassNameW(hTemplate, className, 256);
    GetWindowTextW(hTemplate, text, 1024);
    GetWindowRect(hTemplate, &rc);
    style = (DWORD)GetWindowLongPtrA(hTemplate, GWL_STYLE);
    exStyle = (DWORD)GetWindowLongPtrA(hTemplate, GWL_EXSTYLE);

    /* Load 出来的元素与模板在同一个容器里 (Panel 里的控件数组子控件也要留在
     * Panel 里, 否则坐标/裁剪/Z 序全错); GetWindowRect 是屏幕坐标, 必须转换成
     * 父窗口客户区坐标, 否则会落到父窗口外看不见。 */
    HWND hParentReal = GetParent(hTemplate);
    if (!hParentReal) hParentReal = (HWND)hParent;
    POINT ptNew = { rc.left, rc.top };
    if (hParentReal) ScreenToClient(hParentReal, &ptNew);

    ctrlId = vb6_NextControlId();

    hNew = CreateWindowExW(
        exStyle, className, text, style,
        ptNew.x, ptNew.y, rc.right - rc.left, rc.bottom - rc.top,
        hParentReal, (HMENU)(intptr_t)ctrlId, (HINSTANCE)hInstance, NULL
    );

    if (hNew) {
        // 动态 Load 的 Winsock 控件数组元素：建实例槽，继承模板的事件处理器/协议/地址，
        // 并把数组下标带进去（事件回调的 Index 形参）。
        if (_wcsicmp(className, L"VB6_WINSOCK") == 0)
            vb6_Ws_CloneFromTemplate((void*)hNew, (void*)hTemplate, index);
        /* 模板的“设计期窗口属性” (AutoSize 等) 也要继承, 否则 Load 出来的
         * lblTitle 宽度仍是模板的 6px, 标题被裁没。 */
        if (GetPropW(hTemplate, L"VB6_AutoSize"))
            SetPropW(hNew, L"VB6_AutoSize", (HANDLE)1);
        if (GetPropW(hTemplate, L"VB6_BackStyle0"))
            SetPropW(hNew, L"VB6_BackStyle0", (HANDLE)1);
        if (GetPropW(hTemplate, L"VB6_ForeColorSet"))
            SetPropW(hNew, L"VB6_ForeColorSet", (HANDLE)1);
        if (GetPropW(hTemplate, L"VB6_ForeColor"))
            SetPropW(hNew, L"VB6_ForeColor", GetPropW(hTemplate, L"VB6_ForeColor"));
        if (GetPropW(hTemplate, L"VB6_BackColorSet")) {
            SetPropW(hNew, L"VB6_BackColor", GetPropW(hTemplate, L"VB6_BackColor"));
            SetPropW(hNew, L"VB6_BackColorSet", (HANDLE)1);
        }
        /* Image 控件数组 (InterfaceImage1..5) 的 Picture 在模板上, Load 出的
         * 新元素继承同一张图 (否则除索引 0 外全是空白)。 */
        HANDLE pic = GetPropW(hTemplate, L"VB6_Picture");
        if (pic) {
            int ptype = (int)(INT_PTR)GetPropW(hTemplate, L"VB6_PictureType");
            SetPropW(hNew, L"VB6_Picture", pic);
            SetPropW(hNew, L"VB6_PictureType", (HANDLE)(INT_PTR)ptype);
            WPARAM ik = IMAGE_BITMAP;
            if (ptype == 3) ik = IMAGE_ICON;
            else if (ptype == 4) ik = IMAGE_ENHMETAFILE;
            SendMessageW(hNew, STM_SETIMAGE, ik, (LPARAM)pic);
        }
        /* 非客户区/控件背景基础色由样式决定, Edit 默认白底已经够用; 其它
         * 设计期外观属性 (Label 对齐/透明、Picture Stretch 等) 在模板上已设。 */
        /* 新元素与模板 authored 在同一层容器 (Panel) —— 几何单位/坐标必须
         * 继承模板的 authored owner, 不能用调用方传进来的 UC 外层容器,
         * 否则 cm/像素/缇 口径错位会让 UserControl_Resize 把宽度算成 0。 */
        void* ownerNew299 = vb6_UC_ContainerWindowOf(hTemplate);
        if (!ownerNew299) ownerNew299 = vb6_GeomAuthoredOwner(hParent);
        vb6_GeomOwnerStamp(hNew, ownerNew299);

        // 账 #204: 模板的字体也从那一处出口问 —— 裸 `WM_GETFONT` 对 STATIC 那一类模板恒回 NULL，
        // 外面那句 `if (hFont) SendMessage(...)` 就会整步跳过，新窗口连一次 WM_SETFONT 都没收到。
        // 发给新窗口之后同样要存进槽位（新窗口自己也是 STATIC 那一类的话，下一读又是 NULL）。
        // ⚠ 这一条**运行路今天不可达**：`vb6_CtrlArr_Load` 全仓零调用者（发码侧还没接 `Load <数组>(n)`
        // 那一形，2026-10-05 grep 证），所以这里是**口径统一**、不是产品修复，也别拿它写判据。
        HFONT hFont = vb6_ControlFont(hTemplate);
        if (hFont) {
            SendMessage(hNew, WM_SETFONT, (WPARAM)hFont, MAKELPARAM(FALSE, 0));
            vb6_ControlFontStore(hNew, hFont);
        }
        vb6_CtrlArr_SetAt(arr, index, (void*)hNew);
    }
    return (void*)hNew;
}

void vb6_CtrlArr_Unload(vb6_CtrlArr* arr, int index) {
    if (index < 0 || index >= VB6_CTRLARR_MAX) return;
    if (arr->hwnds[index] == NULL) return;
    /* 菜单数组槽位是 proxy 令牌：删父弹出菜单里的对应命令 ID，绝不当 HWND 销毁。 */
    {
        void* hMenuTok = NULL;
        int32_t menuId = 0;
        if (vb6_MenuProxyDecode(arr->hwnds[index], &hMenuTok, &menuId)) {
            vb6_MenuProxyDynamicRemove(arr->hwnds[index]);
            vb6_CtrlArr_SetAt(arr, index, NULL);
            /* 账 #305 第68刀: 仅菜单代理槽位在 Unload 后回落 UBound（普通控件数组保持
               VB6 既有语义，b834 期望 Unload cmdList(2) 后 UBound 仍为 2）。
               否则 CompositionNodes 下次 menuFile_Click 用旧 UBound 清理并播种会错位。 */
            while (arr->upperBound >= 0 && arr->hwnds[arr->upperBound] == NULL) {
                arr->upperBound--;
            }
            return;
        }
    }
    /* 不能卸载设计时创建的元素(index=0或其他初始元素) — VB6也是如此 */
    DestroyWindow((HWND)arr->hwnds[index]);
    vb6_CtrlArr_SetAt(arr, index, NULL);
}

// ============================================================
// MDI窗体 (P7.7)
// ============================================================

// MDI父窗体的客户窗口句柄, 存入GWLP_USERDATA
// 用Prop也可以, 但USERDATA更快

// 自动查找MDIClient窗口的回调
static BOOL CALLBACK FindMDIClientEnumProc(HWND hwnd, LPARAM lParam) {
    HWND hMDIClient = (HWND)GetPropW(hwnd, L"VB6_MDIClient");
    if (hMDIClient) {
        *(HWND*)lParam = hMDIClient;
        return FALSE;  /* 找到, 停止枚举 */
    }
    return TRUE;  /* 继续枚举 */
}

static HWND vb6_AutoFindMDIClient(void) {
    HWND hMDIClient = NULL;
    EnumWindows(FindMDIClientEnumProc, (LPARAM)&hMDIClient);
    return hMDIClient;
}
int vb6_RegisterMDIFormClass(const char* className, void* wndProc, void* hInstance, int iconResId) {
    // Fix 190: 与主窗体一致 —— 必须用 W 版注册, 否则 MDI 窗体是 ANSI 窗口,
    // 标题/子窗体标题里的非 ASCII 会被按 ACP 转换 (中韩俄文乱码)。
    wchar_t wcls[128];
    vb6_u8ToWideBuf(className, wcls, 128);
    WNDCLASSEXW wc = {0};
    wc.cbSize = sizeof(wc);
    wc.style = CS_HREDRAW | CS_VREDRAW;
    wc.lpfnWndProc = (WNDPROC)wndProc;
    wc.hInstance = (HINSTANCE)hInstance;
    wc.hCursor = LoadCursorW(NULL, IDC_ARROW);
    wc.hbrBackground = (HBRUSH)(COLOR_APPWORKSPACE + 1);
    wc.lpszClassName = wcls;
    if (iconResId > 0) {
        wc.hIcon = LoadIconW((HINSTANCE)hInstance, MAKEINTRESOURCEW(iconResId));
    } else {
        wc.hIcon = LoadIconW(NULL, IDI_APPLICATION);
    }
    ATOM atom = RegisterClassExW(&wc);
    return (atom != 0) ? 0 : -1;
}

/* 账 (TabWorkspace 刀): MDICLIENT 必须先于**控件**建出来。
 *
 * MDI 父窗的 WM_CREATE 里按 .frm 控件表逐个建控件 (cgen_form_wndproc_create.inc),
 * Codejock CommandBars/DockingPaneManager 就在那一趟实例化, 并当场问
 * IOleInPlaceSite::GetWindowContext。旧顺序是 CreateWindowExW 返回之后才建 MDICLIENT,
 * 于是控件看到的是 fMDIApp=FALSE、hwndMDIClient=NULL, 把这个"非 MDI 框架"记进它自己的
 * 缓存; 之后 `ShowTabWorkspace(True)` 恒回空指针 (C3_OCX_TRACE 实测:
 *   IPSW.GetWindowContext ... mdiclient=00000000 fMDIApp=0
 *   -> [C3_MDI] CreateMDIFormWindow ... client=00E704AA
 *   -> Call 'ShowTabWorkspace' pdisp=00000000)。
 * 现在由发码侧在 WM_CREATE 开头先调 vb6_MDI_CreateClientEarly, 包装层
 * vb6_CreateMDIFormWindow 只认这一枚, 不再建第二枚。 */
// 画父窗体背景（BackColor + Picture）—— 实现在 vb6forms_picture_prop.c
extern int vb6_FormEraseBackground(void* hwnd, void* hdc);

static LRESULT CALLBACK vb6_mdi_client_proc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    WNDPROC orig = (WNDPROC)(void*)GetPropW(hwnd, L"VB6_MDIClientOldProc");
    if (msg == WM_ERASEBKGND) {
        HWND parent = GetParent(hwnd);
        if (parent && wp) {
            POINT pt = {0, 0};
            ClientToScreen(hwnd, &pt);
            ScreenToClient(parent, &pt);
            HDC hdc = (HDC)wp;
            POINT oldOrg;
            SetViewportOrgEx(hdc, -pt.x, -pt.y, &oldOrg);
            vb6_FormEraseBackground((void*)parent, (void*)hdc);
            SetViewportOrgEx(hdc, oldOrg.x, oldOrg.y, NULL);
            return 1;
        }
    }
    if (msg == WM_NCDESTROY) {
        if (orig) SetWindowLongPtrW(hwnd, GWLP_WNDPROC, (LONG_PTR)orig);
        RemovePropW(hwnd, L"VB6_MDIClientOldProc");
        return orig ? CallWindowProcW(orig, hwnd, msg, wp, lp) : DefWindowProcW(hwnd, msg, wp, lp);
    }
    if (orig) return CallWindowProcW(orig, hwnd, msg, wp, lp);
    return DefWindowProcW(hwnd, msg, wp, lp);
}

static HWND vb6_MDICreateClientImpl(HWND hwnd, HINSTANCE hInst) {
    CLIENTCREATESTRUCT ccs = {0};
    ccs.hWindowMenu = NULL;   /* P7.8菜单系统实现后填充 */
    ccs.idFirstChild = 1000;  /* MDI子窗体ID起始值 */
    /* 账 (GUISample 黑线/滚动条刀): 样式/扩展样式逐位对齐**真 VB6 运行期实测值**
     * (vs2015 与 vc6 两档一致, GetWindowLong 读回): style=0x56000001 =
     * WS_CHILD|WS_CLIPSIBLINGS|WS_CLIPCHILDREN|MDIS_ALLCHILDSTYLES,
     * ex=0x00000200 = WS_EX_CLIENTEDGE。此前用 WS_VSCROLL|WS_HSCROLL 且无
     * WS_EX_CLIENTEDGE, 实测该窗的**客户区相对窗口外扩**: win 1403x843@259,125
     * 而 client 1407x847@256,123 (client 原点跑到窗口左上方)。Codejock 的
     * TabWorkspace 按这个客户区摆 MDI 子窗 ⇒ 文档窗落在 256,151 1403x814,
     * 右侧/底部各留 3px 缝露出 MDIClient 底色 —— 就是用户报的"黑色框线"。 */
    HWND hMDIClient = CreateWindowExW(
        WS_EX_CLIENTEDGE, L"MDICLIENT", NULL,
        WS_CHILD | WS_CLIPSIBLINGS | WS_CLIPCHILDREN | MDIS_ALLCHILDSTYLES,
        0, 0, 0, 0,
        hwnd, (HMENU)0xCAC,   /* MDI客户窗口控件ID */
        hInst, &ccs);
    if (!hMDIClient) return NULL;
    ShowWindow(hMDIClient, SW_SHOW);
    SetPropW(hwnd, L"VB6_MDIClient", hMDIClient);
    // MDI 背景图/背景色：MDICLIENT 默认用系统 AppWorkspace 灰色刷底，会把
    // MDIForm.Picture（运行期 Me.Picture = LoadPicture(bg\bg.jpg)）整片盖住。
    // 子类化 MDICLIENT 的 WM_ERASEBKGND，用父窗体的背景（BackColor + Picture）
    // 按父坐标偏移绘制，得到 VB6 的 MDI 背景观感。
    {
        WNDPROC oldProc = (WNDPROC)SetWindowLongPtrW(hMDIClient, GWLP_WNDPROC,
                                                     (LONG_PTR)vb6_mdi_client_proc);
        if (oldProc) SetPropW(hMDIClient, L"VB6_MDIClientOldProc", (HANDLE)oldProc);
    }
    return hMDIClient;
}

void* vb6_MDI_CreateClientEarly(void* hForm, void* hInstance) {
    HWND hwnd = (HWND)hForm;
    if (!hwnd || !IsWindow(hwnd)) return NULL;
    HWND had = (HWND)GetPropW(hwnd, L"VB6_MDIClient");
    if (had) return (void*)had;
    return (void*)vb6_MDICreateClientImpl(hwnd, (HINSTANCE)hInstance);
}

void* vb6_CreateMDIFormWindow(const char* className, const char* formName,
    int x, int y, int width, int height, void* hInstance) {
    int pw = vb6_TwipToX(width);
    int ph = vb6_TwipToY(height);
    DWORD mdiStyle = WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN;
    // Adjust for non-client area to get actual window size
    RECT rcM = {0, 0, pw, ph};
    AdjustWindowRectEx(&rcM, mdiStyle, FALSE, 0);
    int winW = rcM.right - rcM.left;
    int winH = rcM.bottom - rcM.top;
    int px, py;
    if (x == -1 && y == -1) {
        // M22-Issue2: CenterScreen
        px = (GetSystemMetrics(SM_CXSCREEN) - winW) / 2;
        py = (GetSystemMetrics(SM_CYSCREEN) - winH) / 2;
    } else {
        px = x;
        py = y;
    }
    // Fix 190: MDI 框架全程 W 版 (类名/标题是 RTL 内部 UTF-8, 此处转宽)
    wchar_t wclsM[128];
    vb6_u8ToWideBuf(className, wclsM, 128);
    wchar_t* wtitleM = vb6_u8ToWideDup(formName);

    HWND hwnd = CreateWindowExW(
        0, wclsM, wtitleM ? wtitleM : L"",
        mdiStyle,
        px, py,
        winW, winH,
        NULL, NULL, (HINSTANCE)hInstance, NULL);
    free(wtitleM);
    if (!hwnd) return NULL;

    /* 创建MDI客户窗口 —— 若 WM_CREATE 里已先建 (vb6_MDI_CreateClientEarly), 复用那一枚 */
    HWND hMDIClient = (HWND)GetPropW(hwnd, L"VB6_MDIClient");
    if (!hMDIClient) hMDIClient = vb6_MDICreateClientImpl(hwnd, (HINSTANCE)hInstance);
    if (!hMDIClient) {
        DestroyWindow(hwnd);
        return NULL;
    }
    if (GetEnvironmentVariableW(L"C3_OCX_TRACE", NULL, 0) > 0) {
        fprintf(stderr, "[C3_MDI] CreateMDIFormWindow class='%s' name='%s' form=%p client=%p readback=%p\n",
                className, formName, (void*)hwnd, (void*)hMDIClient,
                (void*)GetPropW(hwnd, L"VB6_MDIClient"));
        fflush(stderr);
    }

    return (void*)hwnd;
}

void* vb6_CreateMDIChildWindow(const char* className, const char* formName,
    int x, int y, int width, int height, void* hMDIClient, void* hInstance) {
    /* P7.7: 自动查找MDIClient (当hMDIClient=NULL时枚举窗口查找) */
    if (!hMDIClient) hMDIClient = vb6_AutoFindMDIClient();
    if (!hMDIClient) return NULL;  /* 没有MDI父窗体 */
    int pw = vb6_TwipToX(width);
    int ph = vb6_TwipToY(height);
    DWORD childStyle = WS_CHILD | WS_CLIPCHILDREN | WS_SYSMENU | WS_CAPTION | WS_THICKFRAME;
    RECT rcC = {0, 0, pw, ph};
    AdjustWindowRectEx(&rcC, childStyle, FALSE, 0);
    int winW = rcC.right - rcC.left;
    int winH = rcC.bottom - rcC.top;
    int px, py;
    if (x == -1 && y == -1) {
        // M22-Issue2: CenterScreen
        px = (GetSystemMetrics(SM_CXSCREEN) - winW) / 2;
        py = (GetSystemMetrics(SM_CYSCREEN) - winH) / 2;
    } else {
        px = (x == CW_USEDEFAULT) ? CW_USEDEFAULT : vb6_TwipToX(x);
        py = (y == CW_USEDEFAULT) ? CW_USEDEFAULT : vb6_TwipToY(y);
    }
    // Fix 190: MDICREATESTRUCTW —— 类名/标题必须宽字符, 否则子窗体标题乱码
    wchar_t* wclsC = vb6_u8ToWideDup(className);
    wchar_t* wtitleC = vb6_u8ToWideDup(formName);
    MDICREATESTRUCTW mcs = {0};
    mcs.szClass = wclsC;
    mcs.szTitle = wtitleC;
    mcs.x = px;
    mcs.y = py;
    mcs.cx = winW;
    mcs.cy = winH;
    /* 账 (MDI 布局刀): 子窗样式必须把**正常 MDI 子窗那一套**递进去, 不能留 0。
     * MDICLIENT 建的时候带了 MDIS_ALLCHILDSTYLES, 于是 mcs.style=0 被原样采纳 ——
     * 实测子窗样式只有 0x54000000 (CHILD|VISIBLE|CLIPSIBLINGS), 没有 CAPTION/边框/
     * MAXIMIZEBOX。后果两条: (a) AdjustWindowRectEx 按带框样式加出来的非客户区与
     * 真实窗口不符, 设计值 583x417 变成 603x465; (b) WM_MDIMAXIMIZE 对无框子窗
     * **完全不做事** (夹具 mdimax 实测: 发了消息仍 604x465, WS_MAXIMIZE 位不置)。
     * 补齐样式后 WM_MDIMAXIMIZE 才铺满 MDIClient, 且父窗后续 WM_SIZE 会自动跟。 */
    mcs.style = WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | WS_CLIPCHILDREN
             | WS_SYSMENU | WS_CAPTION | WS_THICKFRAME | WS_MINIMIZEBOX | WS_MAXIMIZEBOX;
    mcs.lParam = 0;

    HWND hChild = (HWND)SendMessageW((HWND)hMDIClient, WM_MDICREATE, 0, (LPARAM)&mcs);
    free(wclsC);
    free(wtitleC);
    return (void*)hChild;
}

/* 账 #305 第三百四十六刀: MDI 客体带重排 (Codejock 停靠条共存)。
 * CommandBars 控件排好了自己的菜单/工具栏带 (XTPDockBar 顶带) 和状态栏
 * (XTPStatusBar 底带), 但 **MDIClient 没被挪进空余带** —— 它从窗体顶铺到底,
 * 活动子窗体盖住菜单 (GUISample 实测: frmDocument @y=94 压住顶带)。这里在
 * 窗体 WM_SIZE 时把 MDIClient 收进 [顶带底, 底带顶] 的空余区, 并压到 z 序底
 * (停靠条必须留在它上面)。只接管有 XTPDockBar 的窗体, 原生 MDI 工程零影响。 */
typedef struct VB6_MdiBandCtx { HWND form; int top, bottom; BOOL xtp; } VB6_MdiBandCtx;

static BOOL CALLBACK vb6_mdi_band_cb(HWND h, LPARAM lp) {
    VB6_MdiBandCtx* c = (VB6_MdiBandCtx*)lp;
    wchar_t cls[64] = {0};
    GetClassNameW(h, cls, 63);
    if (GetParent(h) != c->form) return TRUE;
    if (wcsncmp(cls, L"XTPDockBar", 10) != 0 && wcsncmp(cls, L"XTPStatusBar", 12) != 0)
        return TRUE;
    c->xtp = TRUE;
    RECT rc; GetWindowRect(h, &rc);
    MapWindowPoints(NULL, c->form, (POINT*)&rc, 2);
    RECT rf; GetClientRect(c->form, &rf);
    int bw = rc.right - rc.left, bh = rc.bottom - rc.top;
    /* 账 (VC6 主题 MDIClient 不内缩): 只有**横跨半个客户区以上、厚度非零**的条才算
     * 顶/底带。VC6 主题下左右两枚空 XTPDockBar 是 **0 宽、从客户区顶铺到底**
     * (实测 rect 0x881@4,27 / 0x881@1532,27); 旧判据只问 rc.top<=4, 于是它们被
     * 当成顶带、把 top 取成客户区全高 881 ⇒ 下面按 h<=0 提前 return, 内缩与 z 序
     * 下压整段被跳过 (C3_MDI_TRACE: "top=881 seen=16 left=210 right=210 bottom=141")。
     * VS2015 主题下这两枚空条落在 y=104 才侥幸躲过。 */
    if (bw <= 4 || bh <= 0) return TRUE;
    if (rc.top <= 4 && bw >= rf.right / 2) {          /* 顶带: 取最深的底 */
        if (rc.bottom > c->top) c->top = rc.bottom;
    } else if (rc.bottom >= rf.bottom - 4 && bw >= rf.right / 2) {  /* 底带: 取最高 */
        if (bh > c->bottom) c->bottom = bh;
    }
    return TRUE;
}

struct Ctx352 { HWND paneMgr; };
struct Ctx367 { HWND form, client; };

static BOOL CALLBACK vb6_mdi_zorder_cb367(HWND h, LPARAM lp) {
    struct Ctx367* c = (struct Ctx367*)lp;
    wchar_t cls[64] = {0};
    GetClassNameW(h, cls, 63);
    if ((wcsncmp(cls, L"XTPDockBar", 10) == 0 || wcsncmp(cls, L"XTPStatusBar", 12) == 0
        || wcsncmp(cls, L"XTPToolBar", 10) == 0) && GetParent(h) == c->form) {
        SetWindowPos(h, HWND_TOP, 0, 0, 0, 0,
                     SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
    }
    return TRUE;
}

static BOOL CALLBACK vb6_mdi_panemgr_cb352(HWND h, LPARAM lp) {
    wchar_t cls[64] = {0};
    GetClassNameW(h, cls, 63);
    if (wcsncmp(cls, L"XTPDockingPaneManager", 22) == 0) {
        ((struct Ctx352*)lp)->paneMgr = h;
        return FALSE;
    }
    return TRUE;
}

/* 账 (MDI 停靠内缩刀): 左右/底部停靠窗格的实际内缩。
 * 第三百四十六刀只处理**窗体直接子窗**的顶部/底部带 (XTPDockBar / XTPStatusBar),
 * 于是左右停靠的 XTPDockingPaneTabbedContainer (ToolBox / Class View / Output)
 * 仍压在 MDIClient 上面, 文档窗被裁掉 210px。正规通路
 * `CommandBars.ShowTabWorkspace(True)` 由 OCX 自己回 S_OK + **空指针**
 * (实测 pdisp=0 ⇒ Workspace 链三处 disp=0), `Options.ClientMargin` 只管
 * 窗格与客户区边框之间 —— 两条都不内缩 MDIClient, 所以这里按窗格**实测 rect**
 * 算内缩。这是**布局兜底**, 不是完整修复: 正规通路缺的是 OCX 把
 * MDIClient 交给 DockingPaneManager 的那一步 (需要它认识非 MFC 的 frame)。 */
struct VB6_MdiDockCtx { HWND form; int left, right, bottom; };

static BOOL CALLBACK vb6_mdi_dockpane_cb(HWND h, LPARAM lp) {
    struct VB6_MdiDockCtx* c = (struct VB6_MdiDockCtx*)lp;
    wchar_t cls[64] = {0};
    GetClassNameW(h, cls, 63);
    if (GetParent(h) != c->form) return TRUE;
    /* 只认停靠容器; 浮动窗格是弹出窗 (无 WS_CHILD 且不是窗体子窗), 不参与内缩 */
    if (wcsncmp(cls, L"XTPDockingPaneTabbedContainer", 29) != 0) return TRUE;
    if (!IsWindowVisible(h)) return TRUE;
    RECT rc; GetWindowRect(h, &rc);
    MapWindowPoints(NULL, c->form, (POINT*)&rc, 2);
    RECT rcl; GetClientRect(c->form, &rcl);
    if (rc.right - rc.left <= 0 || rc.bottom - rc.top <= 0) return TRUE;
    int cw = rc.right - rc.left;
    int leftDock = (rc.left <= 4 && rc.right < rcl.right / 2);
    int rightDock = (rc.right >= rcl.right - 4 && rc.left > rcl.right / 2);
    if (leftDock && rc.right > c->left) c->left = rc.right;
    if (rightDock) {
        int inset = rcl.right - rc.left;
        if (inset > c->right) c->right = inset;
    }
    /* 底停靠: 必须**不是**左右停靠, 且横跨过半 (否则右侧窄栏的下半格会被
     * 误当成底带 —— 实测 PropertyGrid 容器 210x393@1329,501 就这么把
     * MDIClient 从 670 高压成 397)。 */
    if (!leftDock && !rightDock && cw >= rcl.right / 2 && rc.top > rcl.bottom / 2) {
        int inset = rcl.bottom - rc.top;
        if (inset > c->bottom) c->bottom = inset;
    }
    return TRUE;
}

/* 账 (4px splitter 刀): 停靠容器与 MDIClient 之间还夹着一条
 * XTPDockingPaneSplitter (左/右竖条与底横条各 4~5px)。只按容器边缘算内缩时
 * MDIClient 会把 splitter 整条吃进去: 实测 C3 1108x659@214,108 vs VB6
 * 1100x655@218,108 (+8 宽 / +4 高 / x-4)。
 *
 * 判据 = **贴边**: 竖条的左缘贴着 dctx.left (左停靠) 或右缘贴着
 * rcl.right-dctx.right (右停靠); 横条的底缘贴着 rcl.bottom-dctx.bottom 且跨过半宽。
 * 三个条件各自还要求"该侧确有停靠容器" (left/right/bottom > 0), 于是右侧栏内部的
 * 上下分隔条 (实测 263x5) 既不贴底也不跨半宽, 不会被当成外边距。 */
static BOOL CALLBACK vb6_mdi_splitter_cb(HWND h, LPARAM lp) {
    struct VB6_MdiDockCtx* c = (struct VB6_MdiDockCtx*)lp;
    wchar_t cls[64] = {0};
    GetClassNameW(h, cls, 63);
    if (GetParent(h) != c->form) return TRUE;
    if (wcsncmp(cls, L"XTPDockingPaneSplitter", 22) != 0) return TRUE;
    if (!IsWindowVisible(h)) return TRUE;
    RECT rc; GetWindowRect(h, &rc);
    MapWindowPoints(NULL, c->form, (POINT*)&rc, 2);
    RECT rcl; GetClientRect(c->form, &rcl);
    int sw = rc.right - rc.left, sh = rc.bottom - rc.top;
    if (sw <= 0 || sh <= 0) return TRUE;
    if (sw <= sh) {
        /* 竖条: 左停靠的外边距 */
        if (c->left > 0 && rc.left >= c->left - 2 && rc.left <= c->left + 2
            && rc.right > c->left)
            c->left = rc.right;
        /* 竖条: 右停靠的外边距 */
        if (c->right > 0) {
            int edge = rcl.right - c->right;
            if (rc.right >= edge - 2 && rc.right <= edge + 2 && rc.left < edge)
                c->right = rcl.right - rc.left;
        }
    } else {
        /* 底停靠的外边距; 跨半宽一条把内侧分隔条排除在外 */
        if (c->bottom > 0) {
            int edge = rcl.bottom - c->bottom;
            if (rc.bottom >= edge - 2 && rc.bottom <= edge + 2 && rc.top < edge
                && sw >= rcl.right / 2)
                c->bottom = rcl.bottom - rc.top;
        }
    }
    return TRUE;
}

extern int32_t vb6_Toolbar_GetAlign(void* hwnd);
extern int32_t vb6_StatusBar_GetAlign(void* hwnd);

// MDIForm 里的原生命中工具栏 / 状态栏（ToolbarWindow32 / msctls_statusbar32）停靠。
// 原生 MDI 工程里它们虽是窗体直接子窗，但没有 XTPDockBar 的自我布局；MDIClient
// 从窗体顶铺到底，把两条都盖住（企业人事管理系统主窗体：工具栏/状态栏完全不可见）。
// 这里按 Align 把它们摆到顶/底，并把占用的高度记进 BandCtx，后续 MDIClient 内缩沿用。
static BOOL CALLBACK vb6_mdi_native_bar_cb(HWND h, LPARAM lp) {
    VB6_MdiBandCtx* c = (VB6_MdiBandCtx*)lp;
    if (!c || GetParent(h) != c->form) return TRUE;
    wchar_t cls[64] = {0};
    GetClassNameW(h, cls, 63);
    int align = 0;
    if (wcscmp(cls, L"ToolbarWindow32") == 0)
        align = vb6_Toolbar_GetAlign((void*)h);
    else if (wcscmp(cls, L"msctls_statusbar32") == 0 || wcscmp(cls, L"msctls_status32") == 0)
        align = vb6_StatusBar_GetAlign((void*)h);
    else
        return TRUE;
    if (align == 0 || !IsWindowVisible(h)) return TRUE;
    RECT rcl; GetClientRect(c->form, &rcl);
    RECT rc; GetWindowRect(h, &rc);
    int bw = rc.right - rc.left, bh = rc.bottom - rc.top;
    if (bh <= 0) bh = 24;
    if (align == 1) {                    // 靠上
        int y = c->top;
        c->top += bh;
        SetWindowPos(h, NULL, 0, y, rcl.right, bh, SWP_NOZORDER | SWP_NOACTIVATE);
        c->xtp = TRUE;
    } else if (align == 2) {             // 靠下
        c->bottom += bh;
        int y = rcl.bottom - c->bottom;
        SetWindowPos(h, NULL, 0, y, rcl.right, bh, SWP_NOZORDER | SWP_NOACTIVATE);
        c->xtp = TRUE;
    } else if (align == 3) {             // 靠左
        if (bw <= 0) bw = 24;
        SetWindowPos(h, NULL, 0, c->top, bw, rcl.bottom - c->top - c->bottom,
                     SWP_NOZORDER | SWP_NOACTIVATE);
        c->xtp = TRUE;
    } else if (align == 4) {             // 靠右
        if (bw <= 0) bw = 24;
        SetWindowPos(h, NULL, rcl.right - bw, c->top, bw, rcl.bottom - c->top - c->bottom,
                     SWP_NOZORDER | SWP_NOACTIVATE);
        c->xtp = TRUE;
    }
    return TRUE;
}

void vb6_MDI_RelayoutClient(void* hMDIForm) {
    HWND hForm = (HWND)hMDIForm;
    if (!hForm || !IsWindow(hForm)) return;
    HWND hClient = (HWND)GetPropW(hForm, L"VB6_MDIClient");
    if (!hClient || !IsWindow(hClient)) return;
    VB6_MdiBandCtx ctx;
    ctx.form = hForm; ctx.top = 0; ctx.bottom = 0; ctx.xtp = FALSE;
    EnumChildWindows(hForm, vb6_mdi_native_bar_cb, (LPARAM)&ctx);
    EnumChildWindows(hForm, vb6_mdi_band_cb, (LPARAM)&ctx);
    if (!ctx.xtp) return;
    RECT rc; GetClientRect(hForm, &rc);
    /* 账 (MDI 停靠内缩刀): 再按左右/底部**停靠窗格实测 rect** 内缩。停靠容器
     * (XTPDockingPaneTabbedContainer) 实测是**窗体直接子窗** (父 = MDIForm, 不在
     * pane manager 之下), 所以上面那张带表只按类名前缀过滤、看不到它们。
     * 无 pane manager / 无停靠窗格时三个内缩全 0, 与旧行为一致 (原生 MDI 工程零影响)。 */
    struct VB6_MdiDockCtx dctx = { hForm, 0, 0, 0 };
    EnumChildWindows(hForm, vb6_mdi_dockpane_cb, (LPARAM)&dctx);
    /* 容器那一遍之后再把贴边的 XTPDockingPaneSplitter 收进内缩 (必须后做:
     * splitter 的贴边判据要拿容器的 left/right/bottom 当基准)。 */
    EnumChildWindows(hForm, vb6_mdi_splitter_cb, (LPARAM)&dctx);
    struct Ctx352 pmc = { NULL };
    EnumChildWindows(hForm, vb6_mdi_panemgr_cb352, (LPARAM)&pmc);
    if (dctx.bottom > ctx.bottom) ctx.bottom = dctx.bottom;   /* 底带取高者 */
    int leftInset = dctx.left, rightInset = dctx.right;
    int w = rc.right - leftInset - rightInset;
    int h = rc.bottom - ctx.top - ctx.bottom;
    if (w < 40) {                       /* 兜底: 绝不让内缩把客户区压没 */
        leftInset = 0; rightInset = 0; w = rc.right;
    }
    /* 带表自相矛盾 (top+bottom >= 客户区高) 时按全高摆, 但**不要 return** ——
     * 后面的 z 序下压必须照做, 否则 MDIClient 会压在整个 CommandBars 带上
     * (VC6 主题实测: 菜单/工具栏/状态栏全被它盖住)。 */
    if (h <= 0) {
        ctx.top = 0; ctx.bottom = 0; h = rc.bottom;
        if (h <= 0) return;
    }
    /* 账 (MDI 布局刀): 带内摆位与"尺寸变化"解耦。
     * 第三百四十六刀只把 MoveWindow 放在 sizeChanged353 里, 而 Codejock 的停靠条是
     * 窗体 **Show 之后**才由 OCX 建出来的 —— 那时第一次 (也是唯一一次) WM_SIZE 早已过去,
     * 于是 ctx.xtp 已真、sizeChanged353 恒假, MDIClient 永远停在 (0,0) 全客户区,
     * 压住菜单/工具栏 (实测 GUISample: Menu Bar rect y=23..50, MDIClient 同 y=23..915)。
     * 这里改成每次调用都对表: 位置不对就摆一次 (单发 MoveWindow, 很便宜); 重的
     * Codejock 回流 (FormResized / pane manager WM_SIZE / RecalcLayout) 仍只在尺寸
     * 真变时做一次 —— 逐消息做那套才会与 Codejock 打乒乓 (第三百五十三刀的实测)。 */
    {
        RECT rcC; GetWindowRect(hClient, &rcC);
        MapWindowPoints(NULL, hForm, (POINT*)&rcC, 2);
        if (rcC.left != leftInset || rcC.top != ctx.top
            || (rcC.right - rcC.left) != w || (rcC.bottom - rcC.top) != h) {
            MoveWindow(hClient, leftInset, ctx.top, w, h, TRUE);
        }
    }
    /* 第三十四至三百五十三刀: Codejock 的排布/回流只在**窗体尺寸真的变化**时做
     * 一套 (FormResized 的 SetObjectRects + DockingPaneManager 的 WM_SIZE +
     * CommandBars.RecalcLayout)。按消息逐发会打乱它的布局状态 (实测: 窗口被
     * 隐藏回小尺寸)。静态表记每个 MDI 窗体上一次的尺寸。 */
    {
        static struct { HWND h; int w, h_; } s_lastSize[8] = {0};
        static int s_nLast = 0;
        int i353 = -1;
        for (int k = 0; k < s_nLast; k++)
            if (s_lastSize[k].h == hForm) { i353 = k; break; }
        if (i353 < 0 && s_nLast < 8) {
            i353 = s_nLast++;
            s_lastSize[i353].h = hForm;
            s_lastSize[i353].w = -1; s_lastSize[i353].h_ = -1;
        }
        int sizeChanged353 = (i353 < 0)
            ? 1
            : (s_lastSize[i353].w != rc.right || s_lastSize[i353].h_ != rc.bottom);
        if (i353 >= 0) {
            s_lastSize[i353].w = rc.right;
            s_lastSize[i353].h_ = rc.bottom;
        }
        if (sizeChanged353) {
            /* MDIClient 收进带内 —— 只在尺寸真变时做一次。逐消息做会与
             * Codejock 自己的 MDIClient 重排打乒乓 (实测应用假死)。 */
            MoveWindow(hClient, leftInset, ctx.top, w, h, TRUE);
            vb6_OcxHost_FormResized(hForm, rc.right, rc.bottom);
            if (pmc.paneMgr) {
                /* 物理把控件窗口改成客户区大小再发 WM_SIZE —— Codejock 的
                 * 窗格回流由自己的 WM_SIZE 驱动, 而 0x0 隐窗没人给它改尺寸。 */
                SetWindowPos(pmc.paneMgr, NULL, 0, 0, rc.right, rc.bottom,
                             SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE);
                SendMessageW(pmc.paneMgr, WM_SIZE, SIZE_RESTORED,
                             MAKELPARAM(rc.right, rc.bottom));
            }
            vb6_OcxHost_InvokeAll(hForm, L"RecalcLayout");
            /* 第三百六十七刀: z 序 —— 停靠带/工具栏/状态栏 (窗体子窗) 提到
             * MDIClient 之上。此前写反 hInsertAfter 语义 (插其后 = 压其下)。
             * 停靠带窗口其实已是全宽正确位置, 只是整个被 MDIClient 压住
             * (实测: 枚举 1542x81 @0,23 全宽正确, 屏上却只见文档)。 */
            {
                struct Ctx367 { HWND form, client; } c367 = { hForm, hClient };
                EnumChildWindows(hForm, vb6_mdi_zorder_cb367, (LPARAM)&c367);
            }
        /* 第三百五十五刀: 真正的回流驱动 —— 无窗口 OCX (Codejock 一族) 的窗口
         * 消息靠容器**转发** (IOleInPlaceObjectWindowless::OnWindowMessage),
         * 而转发站 (vb6_OcxHost_ForwardMessage) 此前没有任何调用者 ⇒ 它们永远
         * 收不到 WM_SIZE, 停靠带/窗格全冻结在激活那一刻的尺寸。这里补发。 */
        /* 第三百六十八刀: ForwardMessage(WM_SIZE) 撤下 —— 它让 Codejock 重排
         * 时把 MDIClient 拉回 (0,0) 全客户区, 与带内摆位打乒乓 (实测: 摆到
         * y=81 又被拉回 y=0, 菜单带永远被盖)。 */
            /* nudge 链是同步的 —— Codejock 重排完可能把 MDIClient 挪回顶部
             * 盖住菜单带 (实测)。链尾重申一次带内位置与 z 序。 */
            RECT rcNow; GetWindowRect(hClient, &rcNow);
            MapWindowPoints(NULL, hForm, (POINT*)&rcNow, 2);
            if (rcNow.left != leftInset || rcNow.top != ctx.top
                || (rcNow.right - rcNow.left) != w || (rcNow.bottom - rcNow.top) != h)
                MoveWindow(hClient, leftInset, ctx.top, w, h, TRUE);
            SetWindowPos(hClient, HWND_BOTTOM, 0, 0, 0, 0,
                         SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
        }
    }
    HWND hAbove = GetWindow(hClient, GW_HWNDPREV);
    wchar_t clsAbove[32] = {0};
    if (hAbove) {
        GetClassNameW(hAbove, clsAbove, 31);
        if (wcsncmp(clsAbove, L"XTPDockBar", 10) != 0
            && wcsncmp(clsAbove, L"XTPStatusBar", 12) != 0)
            SetWindowPos(hClient, HWND_BOTTOM, 0, 0, 0, 0,
                         SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
    }
}

void* vb6_GetMDIClient(void* hMDIForm) {
    if (!hMDIForm) return NULL;
    return (void*)GetPropW((HWND)hMDIForm, L"VB6_MDIClient");
}

/* 账 (MDI 布局刀): 子窗在父窗体上屏之前设的 WindowState 记在
 * VB6_PendingWindowState (值 = 状态+1, 0 表示无) 上, 父窗体 Show 之后在这里落地。 */
static BOOL CALLBACK vb6_mdi_pendingws_cb(HWND h, LPARAM lp) {
    (void)lp;
    HANDLE v = GetPropW(h, L"VB6_PendingWindowState");
    if (!v) return TRUE;
    RemovePropW(h, L"VB6_PendingWindowState");
    HWND cl = GetParent(h);
    wchar_t cls[32] = {0};
    if (cl) GetClassNameW(cl, cls, 31);
    if (!cl || _wcsicmp(cls, L"MDICLIENT") != 0) return TRUE;
    switch ((int)(intptr_t)v - 1) {
        case 2: SendMessageW(cl, WM_MDIMAXIMIZE, (WPARAM)h, 0); break;
        case 1: ShowWindow(h, SW_MINIMIZE); break;
        default: SendMessageW(cl, WM_MDIRESTORE, (WPARAM)h, 0); break;
    }
    return TRUE;
}

void vb6_MDIApplyPendingChildStates(void* hMDIClient) {
    if (!hMDIClient || !IsWindow((HWND)hMDIClient)) return;
    EnumChildWindows((HWND)hMDIClient, vb6_mdi_pendingws_cb, 0);
}

/* 账 (frmDocument 最大化): 见 vb6forms_mdi.h 的说明。标记只由 vb6com 的
 * ShowTabWorkspace 出口打, 原生 (无 TabWorkspace) 的 MDI 工程不会碰它。 */
static int s_tabWorkspaceMissing = 0;
void vb6_MDI_NoteTabWorkspaceMissing(void) { s_tabWorkspaceMissing = 1; }
int  vb6_MDI_TabWorkspaceMissing(void) { return s_tabWorkspaceMissing; }

int vb6_MDIMessageLoop(void* hAccelTable) {
    MSG msg;
    HACCEL hAccel = (HACCEL)hAccelTable;
    while (GetMessageW(&msg, NULL, 0, 0)) {
        /* MDI加速键处理 */
        if (hAccel && TranslateAcceleratorW(msg.hwnd, hAccel, &msg)) {
            continue;
        }
        if (!TranslateMDISysAccel(vb6_GetMDIClient(GetParent(msg.hwnd)), &msg)) {
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
    }
    return (int)msg.wParam;
}

void vb6_MDITile(void* hMDIClient, int style) {
    SendMessageW((HWND)hMDIClient, WM_MDITILE, (WPARAM)(style ? MDITILE_VERTICAL : 0), 0);
}

void vb6_MDICascade(void* hMDIClient) {
    SendMessageW((HWND)hMDIClient, WM_MDICASCADE, 0, 0);
}

void vb6_MDIArrangeIcons(void* hMDIClient) {
    SendMessageW((HWND)hMDIClient, WM_MDIICONARRANGE, 0, 0);
}

void* vb6_MDIGetActive(void* hMDIClient) {
    return (void*)SendMessageW((HWND)hMDIClient, WM_MDIGETACTIVE, 0, 0);
}

void vb6_MDIActivate(void* hMDIClient, void* hChild) {
    SendMessageW((HWND)hMDIClient, WM_MDIACTIVATE, (WPARAM)(HWND)hChild, 0);
}
