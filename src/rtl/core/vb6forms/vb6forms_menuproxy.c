/* vb6forms_menuproxy.c - 跨模块菜单项代理 (C30-8)
 *
 * 为什么需要这东西 (江西省医保药品查询系统 实测, frmlogin.frm:169 附近):
 *     Main.Menu_Edit.Enabled = False
 *     Main.Menu_ManageAdd.Enabled = False
 * 另一窗体 (main.frm) 的菜单项被引用。VB6 的菜单项不是窗口 (FrmControlType::Menu
 * 不建 HWND)，它只是父 HMENU 里的一个**命令 ID**；而 cgen 对跨模块控件一律发
 * `vb6_form_ctrl_<Form>_<Ctrl>()` 拿句柄，菜单没有这种句柄 ⇒ 访问器原本被
 * cgen_form_ctrl_registry.inc:159 明确跳过 ⇒ LNK2019:
 *     frmlogin.obj : error LNK2019: 无法解析的外部符号 _vb6_form_ctrl_Main_Menu_Edit
 *
 * 做法: 给菜单项发一枚**代理令牌**（不是句柄）。访问器侧:
 *     void* vb6_form_ctrl_Main_Menu_Edit(void) {
 *         return vb6_MenuProxyMake((void*)GetMenu((HWND)vb6_form_hwnd_Main()), 1003);
 *     }
 * 令牌里记 (HMENU, 命令ID) 两样，正是 vb6_SetMenu* / vb6_GetMenu* 家族要的入参。
 * 再由 vb6_ComSetProp / vb6_ComGetProp 在入口认令牌，把属性名换算成那套 API。
 * 语义等价于 VB6 的 `Form.MenuItem.Prop`（运行期按名字找到菜单项再改状态）。
 *
 * 边界:
 *   - 只认 Enabled / Checked / Visible / Caption 四个属性 (与 cgen_util_ctrl.cpp
 *     的 Menu 写表同一份口径，见 controlPropWriteFn 的 FrmControlType::Menu 分支)。
 *   - 其它属性名 → 返回"没接住"(0)，由调用方继续原有 COM 路径。
 *   - 菜单栏还没建好时 GetMenu 给 NULL ⇒ 令牌照发（去重键是 (NULL,id)），
 *     所有 setter 自身都有 `if (!menuHandle) return;` 兜底，不会崩。
 *   - 表容量 256：一个工程的菜单项远少于这个数；溢出返回 NULL (=空对象)。
 */
#include <windows.h>
#include <oleauto.h>
#include <stdint.h>
#include <wchar.h>
#include <string.h>
#include <stdlib.h>

/* 同源声明: 实现在 vb6forms_widget_prop.c。这里不 include 头文件 ——
 * vb6com 侧也要用本文件的三个出口, 为了不让 COM 层反向依赖窗体层头, 统一走 extern。 */
extern void vb6_SetMenuEnabled(void* menuHandle, int menuId, int32_t val);
extern void vb6_SetMenuChecked(void* menuHandle, int menuId, int32_t val);
extern void vb6_SetMenuVisible(void* menuHandle, int menuId, int32_t val);
extern void vb6_SetMenuCaption(void* menuHandle, int menuId, void* bstrCaption);
extern int32_t vb6_GetMenuEnabled(void* menuHandle, int menuId);
extern int32_t vb6_GetMenuChecked(void* menuHandle, int menuId);
extern int32_t vb6_GetMenuVisible(void* menuHandle, int menuId);

typedef struct {
    void*   hMenu;   /* 父菜单栏 (GetMenu(窗体HWND)) */
    int32_t id;      /* 菜单命令 ID (建菜单时的 1000+ 自增) */
} Vb6MenuProxySlot;

static Vb6MenuProxySlot g_menuProxy[256];
static int32_t g_menuProxyCount = 0;

typedef struct {
    void*   owner;   /* 宿主窗体 HWND */
    int32_t pos;     /* 顶层菜单槽位 (设计器顺序, 与 knownMenuPopupPos_ 同源) */
    void*   hPopup;  /* 顶层弹出菜单 HMENU */
} Vb6HiddenPopupSlot;
static Vb6HiddenPopupSlot g_hiddenPopups[256];
static int32_t g_hiddenPopupCount = 0;

void vb6_MenuRegisterPopup(void* ownerHwnd, int32_t pos, void* hPopup) {
    int32_t i;
    if (!ownerHwnd || !hPopup) return;
    for (i = 0; i < g_hiddenPopupCount; i++) {
        if (g_hiddenPopups[i].owner == ownerHwnd && g_hiddenPopups[i].pos == pos) {
            g_hiddenPopups[i].hPopup = hPopup;
            return;
        }
    }
    if (g_hiddenPopupCount >= (int32_t)(sizeof(g_hiddenPopups) / sizeof(g_hiddenPopups[0]))) return;
    g_hiddenPopups[g_hiddenPopupCount].owner = ownerHwnd;
    g_hiddenPopups[g_hiddenPopupCount].pos = pos;
    g_hiddenPopups[g_hiddenPopupCount].hPopup = hPopup;
    g_hiddenPopupCount++;
}

void* vb6_MenuLookupPopup(void* menuBar, void* ownerHwnd, int32_t pos) {
    int32_t i;
    for (i = g_hiddenPopupCount - 1; i >= 0; i--) {
        if (g_hiddenPopups[i].owner == ownerHwnd && g_hiddenPopups[i].pos == pos)
            return g_hiddenPopups[i].hPopup;
    }
    if (menuBar && pos >= 0) return (void*)GetSubMenu((HMENU)menuBar, (int)pos);
    return NULL;
}

/* 取\建令牌。同一个 (hMenu,id) 只发一枚 —— 令牌地址被生成码长期持有,
 * 每调一次就新开一格会把表撑爆。 */
void* vb6_MenuProxyMake(void* hMenu, int32_t id) {
    int32_t i;
    /* id == 0 不是有效项: 叶子项拿的是 1000+ 的命令 ID, 顶层弹出菜单拿的是
     * 负数 (-1-位置)。0 这两个都不是 ⇒ 当成没找到。 */
    if (id == 0) return NULL;
    for (i = 0; i < g_menuProxyCount; i++) {
        if (g_menuProxy[i].hMenu == hMenu && g_menuProxy[i].id == id) {
            return (void*)&g_menuProxy[i];
        }
    }
    if (g_menuProxyCount >= (int32_t)(sizeof(g_menuProxy) / sizeof(g_menuProxy[0]))) {
        return NULL;
    }
    g_menuProxy[g_menuProxyCount].hMenu = hMenu;
    g_menuProxy[g_menuProxyCount].id = id;
    return (void*)&g_menuProxy[g_menuProxyCount++];
}

/* 认令牌。返回 1 表示这是菜单代理 (而不是 IDispatch/HWND)。 */
int32_t vb6_MenuProxyDecode(void* p, void** hMenu, int32_t* id) {
    int32_t i;
    if (!p) return 0;
    for (i = 0; i < g_menuProxyCount; i++) {
        if ((void*)&g_menuProxy[i] == p) {
            if (hMenu) *hMenu = g_menuProxy[i].hMenu;
            if (id) *id = g_menuProxy[i].id;
            return 1;
        }
    }
    return 0;
}

/* 账 §11.291: VB 的 `PopupMenu X` 语句。
 *
 * 语义（VB6 手册）：在鼠标位置（或 x/y）弹出一个**弹出菜单**，等用户选一项，
 * 返回该命令 ID；用户按 Esc / 点外面 ⇒ 返回 0（VB6 不触发任何 Click）。
 *
 * 为什么必须 SetForegroundWindow：TrackPopupMenu 的已知 Win32 行为 —— 不先把
 * 宿主提到前台，菜单会在用户点别处时消失不掉（
 * https://learn.microsoft.com/windows/win32/api/winuser/nf-winuser-trackpopupmenu
 * 的 Remarks 第一条）。VB6 内部也是这么做的。
 *
 * x < 0 或 y < 0 ⇒ 用当前鼠标位置（与 VB6 缺省一致；Codegen 发 -1,-1）。
 */
int32_t vb6_MenuTrackPopup(void* hMenu, void* ownerHwnd, int32_t x, int32_t y) {
    POINT pt;
    UINT cmd;
    if (!hMenu || !ownerHwnd) return 0;
    if (x < 0 || y < 0) {
        if (!GetCursorPos(&pt)) return 0;
    } else {
        pt.x = (LONG)x;
        pt.y = (LONG)y;
    }
    SetForegroundWindow((HWND)ownerHwnd);
    cmd = TrackPopupMenu((HMENU)hMenu,
                         TPM_RETURNCMD | TPM_LEFTALIGN | TPM_TOPALIGN | TPM_RIGHTBUTTON,
                         pt.x, pt.y, 0, (HWND)ownerHwnd, NULL);
    /* TrackPopupMenu 的已知怪癖：不发 WM_NULL 时菜单有时会残留（同上 Remarks）。 */
    PostMessageW((HWND)ownerHwnd, WM_NULL, 0, 0);
    return (int32_t)cmd;
}

/* 账 #b851 (KafraDesk modWndProc: `mnuForm.PopupMenu mnuForm.mnu1` 的 LNK2019 _PopupMenu):
 * 跨窗体菜单弹出。proxyToken 来自另一窗体的菜单访问器
 * `vb6_form_ctrl_<Form>_<Menu>()` (vb6_MenuProxyMake(hMenuBar, id), id<0 = 顶层弹出菜单,
 * 位置 = -1-id)。宿主窗口交该窗体的 HWND; **不带 TPM_RETURNCMD**: 选中后 Windows 把
 * WM_COMMAND 发回该窗体 WndProc, 由其既有菜单命令派发调 Click 处理器 (跨模块的菜单
 * Click 处理器是 private/static, 本模块直接调不到)。用户取消/点外面 ⇒ 不发 WM_COMMAND,
 * 与 VB6 一致。坐标同 vb6_MenuTrackPopup 缺省: 当前鼠标位置。 */
void vb6_MenuTrackPopupProxy(void* proxyToken, void* ownerHwnd) {
    void* hMenu = NULL;
    int32_t id = 0;
    POINT pt;
    HMENU popup;
    if (!proxyToken || !ownerHwnd) return;
    if (!vb6_MenuProxyDecode(proxyToken, &hMenu, &id)) return;
    if (id < 0) {
        popup = (HMENU)vb6_MenuLookupPopup(hMenu, ownerHwnd, (int32_t)(-1 - id));
    } else {
        popup = (HMENU)hMenu;
    }
    if (!popup) return;
    if (!GetCursorPos(&pt)) return;
    SetForegroundWindow((HWND)ownerHwnd);
    TrackPopupMenu(popup, TPM_LEFTALIGN | TPM_TOPALIGN | TPM_RIGHTBUTTON,
                   pt.x, pt.y, 0, (HWND)ownerHwnd, NULL);
    PostMessageW((HWND)ownerHwnd, WM_NULL, 0, 0);
}

/* 写属性。value_void 是 vb6_ComPack* 出来的 VARIANT*。返回 1 = 已处理。
 * id > 0 → 命令 ID (叶子菜单项), 走 vb6_SetMenu* 家族;
 * id < 0 → 顶层弹出菜单, 位置 = -1-id, 只能按 MF_BYPOSITION 操作
 *          (MF_POPUP 项没有命令 ID)。 */
int32_t vb6_MenuProxySetProp(void* hMenu, int32_t id, const wchar_t* propName, void* value_void) {
    VARIANT* pv = (VARIANT*)value_void;
    int32_t on = 0;
    if (!propName) return 0;
    if (pv) {
        on = (pv->vt == VT_BOOL) ? (pv->boolVal != VARIANT_FALSE) : (pv->lVal != 0);
    }
    if (id < 0) {
        UINT pos = (UINT)(-1 - id);
        if (!hMenu) return 1;   /* 菜单栏还没建: 忽略赋值, 与 VB6 未加载窗体同效 */
        if (_wcsicmp(propName, L"Enabled") == 0) {
            EnableMenuItem((HMENU)hMenu, pos, MF_BYPOSITION | (on ? MF_ENABLED : (MF_DISABLED | MF_GRAYED)));
            return 1;
        }
        if (_wcsicmp(propName, L"Checked") == 0) {
            CheckMenuItem((HMENU)hMenu, pos, MF_BYPOSITION | (on ? MF_CHECKED : MF_UNCHECKED));
            return 1;
        }
        if (_wcsicmp(propName, L"Caption") == 0) {
            /* 弹层标题只能用 ModifyMenuW 按位置改, 且必须带 MF_POPUP + 子菜单句柄,
             * 否则原来的子菜单会被改没。 */
            HMENU sub = GetSubMenu((HMENU)hMenu, (int)pos);
            const wchar_t* txt = (pv && pv->vt == VT_BSTR) ? pv->bstrVal : L"";
            if (sub) {
                ModifyMenuW((HMENU)hMenu, pos, MF_BYPOSITION | MF_POPUP | MF_STRING,
                            (UINT_PTR)sub, txt);
            }
            return 1;
        }
        return 0;   /* Visible: 弹出菜单按位置隐藏没有可靠 API, 不接 */
    }
    if (_wcsicmp(propName, L"Enabled") == 0) {
        vb6_SetMenuEnabled(hMenu, id, on);
        return 1;
    }
    if (_wcsicmp(propName, L"Checked") == 0) {
        vb6_SetMenuChecked(hMenu, id, on);
        return 1;
    }
    if (_wcsicmp(propName, L"Visible") == 0) {
        vb6_SetMenuVisible(hMenu, id, on);
        return 1;
    }
    if (_wcsicmp(propName, L"Caption") == 0) {
        /* vb6_SetMenuCaption 第三参是 BSTR (wchar_t*), 不是 VARIANT —— 拆一层。 */
        void* txt = NULL;
        if (pv && pv->vt == VT_BSTR) txt = (void*)pv->bstrVal;
        vb6_SetMenuCaption(hMenu, id, txt);
        return 1;
    }
    return 0;
}

/* 读属性。认得的四个回一枚 VT_I4/VT_BSTR 的 VARIANT (calloc 出来的, 与
 * vb6_ComPack* 同形 —— 调用方 vb6_ComGetIntProp 里会 vb6_ComVarClear 掉);
 * 其它属性回 NULL, 调用方那一侧 `if (!pv) return 0;` 已经兜住。 */
void* vb6_MenuProxyGetProp(void* hMenu, int32_t id, const wchar_t* propName) {
    VARIANT* pv;
    int32_t lv = 0;
    if (!propName) return NULL;
    if (_wcsicmp(propName, L"Enabled") != 0 && _wcsicmp(propName, L"Checked") != 0
        && _wcsicmp(propName, L"Visible") != 0) {
        return NULL;   /* Caption 读取暂不接 (需要另一路取串, 见文件头"边界") */
    }
    if (id < 0) {
        /* 顶层弹出菜单: 按位置读状态。 */
        MENUITEMINFOW mii;
        UINT pos = (UINT)(-1 - id);
        if (!hMenu) return NULL;
        memset(&mii, 0, sizeof(mii));
        mii.cbSize = sizeof(mii);
        mii.fMask = MIIM_STATE;
        if (!GetMenuItemInfoW((HMENU)hMenu, pos, TRUE, &mii)) return NULL;
        if (_wcsicmp(propName, L"Enabled") == 0)      lv = (mii.fState & MFS_DISABLED) ? 0 : -1;
        else if (_wcsicmp(propName, L"Checked") == 0) lv = (mii.fState & MFS_CHECKED) ? -1 : 0;
        else                                          lv = (mii.fState & MFS_DISABLED) ? 0 : -1;
    } else {
        if (_wcsicmp(propName, L"Enabled") == 0)      lv = vb6_GetMenuEnabled(hMenu, id);
        else if (_wcsicmp(propName, L"Checked") == 0) lv = vb6_GetMenuChecked(hMenu, id);
        else                                          lv = vb6_GetMenuVisible(hMenu, id);
    }
    pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    if (!pv) return NULL;
    VariantInit(pv);
    pv->vt = VT_I4;
    pv->lVal = lv;
    return (void*)pv;
}

/* 动态菜单项的真实 Win32 命令 ID 映射。
   为什么不能直接用 logical = base+index: cgen 给静态菜单分配的 1000+ 自增号是连续的，
   菜单数组后面的"另存为"往往正好拿走 base+1/2；动态 Load 出来的项如果也占 base+index
   就会撞号（点 exampleFrost.node 触发的是另存为）。这里给每个动态项发 0x8000+ 的
   空闲真实 ID，生成码仍按逻辑 base+index 读写标题/属性，由本表换算；WM_COMMAND 再按
   vb6_MenuDynamicIndex 反查数组下标。 */
typedef struct {
    void*   hMenu;     /* 根菜单栏句柄 */
    int32_t logicalId; /* 数组逻辑 ID (0x40000000 + arrayOrdinal*256 + index) */
    UINT    actualId;  /* 实际 AppendMenu 的命令 ID (设计期=静态 1001..., 动态=0x8000+) */
    int32_t isDynamic; /* 1=运行期 Load 出来的动态项 (WM_COMMAND 反查数组下标只认这些) */
} Vb6MenuDynIdSlot;
static Vb6MenuDynIdSlot g_menuDynIds[1024];
static int32_t g_menuDynIdCount = 0;

void vb6_MenuRegisterAlias(void* hMenu, int32_t logicalId, int32_t actualId) {
    int32_t i;
    if (!hMenu || logicalId <= 0 || actualId <= 0) return;
    for (i = 0; i < g_menuDynIdCount; i++) {
        if (g_menuDynIds[i].hMenu == hMenu && g_menuDynIds[i].logicalId == logicalId) {
            g_menuDynIds[i].actualId = (UINT)actualId;
            g_menuDynIds[i].isDynamic = 0;
            return;
        }
    }
    if (g_menuDynIdCount < (int32_t)(sizeof(g_menuDynIds) / sizeof(g_menuDynIds[0]))) {
        g_menuDynIds[g_menuDynIdCount].hMenu = hMenu;
        g_menuDynIds[g_menuDynIdCount].logicalId = logicalId;
        g_menuDynIds[g_menuDynIdCount].actualId = (UINT)actualId;
        g_menuDynIds[g_menuDynIdCount].isDynamic = 0;
        g_menuDynIdCount++;
    }
}

int32_t vb6_MenuResolveCommandId(void* hMenu, int32_t id) {
    int32_t i;
    if (!hMenu || id <= 0) return id;
    for (i = 0; i < g_menuDynIdCount; i++) {
        if (g_menuDynIds[i].hMenu == hMenu && g_menuDynIds[i].logicalId == id)
            return (int32_t)g_menuDynIds[i].actualId;
    }
    return id;
}

int32_t vb6_MenuDynamicIndex(void* hMenu, int32_t baseId, int32_t actualId) {
    int32_t i;
    if (!hMenu || actualId <= 0) return -1;
    for (i = 0; i < g_menuDynIdCount; i++) {
        if (g_menuDynIds[i].isDynamic && g_menuDynIds[i].hMenu == hMenu
                && (int32_t)g_menuDynIds[i].actualId == actualId) {
            int32_t idx = (int32_t)g_menuDynIds[i].logicalId - baseId;
            if (idx >= 0) return idx;
        }
    }
    return -1;
}

static int32_t vb6_MenuIdUsedInTree(HMENU menu, UINT id) {
    int i, n;
    if (!menu || !id) return 0;
    n = GetMenuItemCount(menu);
    for (i = 0; i < n; i++) {
        UINT mid = GetMenuItemID(menu, i);
        if (mid == id) return 0; /* used */
        HMENU sub = GetSubMenu(menu, i);
        if (sub && !vb6_MenuIdUsedInTree(sub, id)) return 0;
    }
    return 1;
}

static UINT vb6_MenuAllocDynamicActual(void* hMenu, int32_t logicalId) {
    int32_t i;
    UINT actual = 0x8000;
    for (i = 0; i < g_menuDynIdCount; i++) {
        if (g_menuDynIds[i].hMenu == hMenu && g_menuDynIds[i].logicalId == logicalId)
            return g_menuDynIds[i].actualId;
    }
    while (actual < 0xFFFE && !vb6_MenuIdUsedInTree((HMENU)hMenu, actual)) actual++;
    if (g_menuDynIdCount < (int32_t)(sizeof(g_menuDynIds) / sizeof(g_menuDynIds[0]))) {
        g_menuDynIds[g_menuDynIdCount].hMenu = hMenu;
        g_menuDynIds[g_menuDynIdCount].logicalId = logicalId;
        g_menuDynIds[g_menuDynIdCount].actualId = actual;
        g_menuDynIds[g_menuDynIdCount].isDynamic = 1;
        g_menuDynIdCount++;
    }
    return actual;
}

/* 账 #305 第68刀 (b873/b874, CompositionNodes 文件菜单):
   - 菜单控件数组的动态 Load/Unload: 通过模板 proxy token (hMenuBar + baseId)
     递归找到其父弹出 HMENU，按 baseId + newIndex 追加/删除同一父菜单里的菜单项。
   - 顶层弹出菜单 Click: Windows 在展开弹出菜单前发 WM_INITMENUPOPUP，按 (owner, popup)
     找到 VB6 侧 menuFile_Click 这类回调并调用（VB6 用它动态重建"打开"列表）。 */
static HMENU vb6_MenuFindParentById(HMENU menu, int32_t id, int32_t* outPos) {
    if (!menu || id <= 0) return NULL;
    int n = GetMenuItemCount(menu);
    for (int i = 0; i < n; i++) {
        UINT mid = GetMenuItemID(menu, i);
        if (mid != (UINT)-1 && (int32_t)mid == id) {
            if (outPos) *outPos = i;
            return menu;
        }
        HMENU sub = GetSubMenu(menu, i);
        if (sub) {
            HMENU hit = vb6_MenuFindParentById(sub, id, outPos);
            if (hit) return hit;
        }
    }
    return NULL;
}

int32_t vb6_MenuProxyDynamicAdd(void* templateToken, int32_t templateIndex,
                                int32_t newIndex, void** outToken) {
    void* hMenu = NULL;
    int32_t templateId = 0;
    if (!vb6_MenuProxyDecode(templateToken, &hMenu, &templateId)) return 0;
    int32_t baseId = templateId - templateIndex;
    int32_t logicalId = baseId + newIndex;
    int32_t templateActualId = vb6_MenuResolveCommandId(hMenu, templateId);
    UINT newId = vb6_MenuAllocDynamicActual(hMenu, logicalId);
    HMENU parent = vb6_MenuFindParentById((HMENU)hMenu, templateActualId, NULL);
    if (!parent) return 0;
    if (GetMenuState(parent, newId, MF_BYCOMMAND) == (UINT)-1) {
        wchar_t cap[512];
        cap[0] = L'\0';
        GetMenuStringW(parent, (UINT)templateActualId, cap, 512, MF_BYCOMMAND);
        if (!AppendMenuW(parent, MF_STRING, newId, cap)) return 0;
    }
    if (outToken) *outToken = vb6_MenuProxyMake(hMenu, logicalId);
    return 1;
}

void vb6_MenuProxyDynamicRemove(void* token) {
    void* hMenu = NULL;
    int32_t id = 0;
    if (!vb6_MenuProxyDecode(token, &hMenu, &id)) return;
    int32_t actualId = vb6_MenuResolveCommandId(hMenu, id);
    HMENU parent = vb6_MenuFindParentById((HMENU)hMenu, actualId, NULL);
    if (parent) DeleteMenu(parent, (UINT)actualId, MF_BYCOMMAND);
}

typedef struct {
    void* owner;
    void* popup;
    void* fn;
} Vb6MenuInitCallback;
static Vb6MenuInitCallback g_vb6MenuInitCallbacks[128];
static int32_t g_vb6MenuInitCallbackCount = 0;

void vb6_MenuRegisterInitCallback(void* ownerHwnd, void* hPopup, void* fn) {
    if (!ownerHwnd || !hPopup || !fn) return;
    for (int32_t i = 0; i < g_vb6MenuInitCallbackCount; i++) {
        if (g_vb6MenuInitCallbacks[i].owner == ownerHwnd &&
            g_vb6MenuInitCallbacks[i].popup == hPopup) {
            g_vb6MenuInitCallbacks[i].fn = fn;
            return;
        }
    }
    if (g_vb6MenuInitCallbackCount < 128) {
        Vb6MenuInitCallback* e = &g_vb6MenuInitCallbacks[g_vb6MenuInitCallbackCount++];
        e->owner = ownerHwnd;
        e->popup = hPopup;
        e->fn = fn;
    }
}

void vb6_MenuDispatchInit(void* ownerHwnd, void* hPopup) {
    if (!ownerHwnd || !hPopup) return;
    for (int32_t i = 0; i < g_vb6MenuInitCallbackCount; i++) {
        if (g_vb6MenuInitCallbacks[i].owner == ownerHwnd &&
            g_vb6MenuInitCallbacks[i].popup == hPopup) {
            void (*fn)(void) = (void (*)(void))g_vb6MenuInitCallbacks[i].fn;
            fn();
        }
    }
}
