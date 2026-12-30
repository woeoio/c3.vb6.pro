// VB6 Win32窓体运行时实现 (P7)
// 提供Win32窗口注册、创建、消息循环、控件管理等基础功能

#ifdef _WIN32
#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>
#include <setjmp.h>   /* b732: 宿主落点要在泵自己的帧里 setjmp */
#include <stdint.h>   /* b732: int32_t */
#include <psapi.h>    /* K32GetModuleInformation (崩溃栈扫描) */
#include <shellapi.h>
// C29-T: timeSetEvent / TIME_PERIODIC 的声明处。这里踩过一次坑：常量手抄成 0x02（真值是 1）
// 会让 timeSetEvent 直接失败并静默退回 SetTimer 那一档 15.6 ms 地板 => 用 SDK 头，不自己定义。
#include <mmsystem.h>

#include <commctrl.h>
#endif

#include "vb6forms.h"
#include "vb6forms_internal.h"
#include "vb6rtl_crash.h"     /* 账 #181: 崩溃轨迹每进程只记一次 */
#include <stdio.h>
#include <stdarg.h>

#include <stdlib.h>   /* malloc, free */
#include <oleauto.h>  /* SysAllocString, BSTR */
#include <olectl.h>   /* IPicture, OleLoadPicture, OLE_HANDLE */

// ============================================================
// Fix 190: 源码字符串 = UTF-8, 窗口层 = UTF-16
// 转码助手 (vb6_u8ToWideDup / vb6_u8ToWideBuf / vb6_wideToU8Buf) 定义在
// vb6forms_internal.h —— 它们要跨 vb6forms 的多个拆分编译单元共用。
// ============================================================

/* 账 #163/#168 的自研跳格：实现写在 `vb6_Form_SetInitialFocus` 之前那一段，而两条泵在文件里
   更靠前 ⇒ 先给个前向声明（C 的用法，不另开 .h —— 这条只给泵用，不进代码生成的接口面）。 */
static int vb6_TabNavKey(const MSG *msg);
/* App.TaskVisible = False 时窗体创建阶段也不进任务栏 (定义在 vb6rtl_system.c) */
extern int32_t vb6_App_TaskVisible(void);


// 全局变量
HINSTANCE vb6_hInstance = NULL;
static int g_nextControlId = 100;  // 控件ID从100开始 (1-99保留给菜单)
// 账 #156: 计时器 id **不能**跟着控件 id 走。控件 id 每建一枚窗体就复位一次
// (cgen_form_create_controls.inc 发 vb6_ResetControlId())，而 g_timerTable 是进程内
// 一张表、派发只按 id 找 (`vb6_SlotById`)。两者共用一个计数器 ⇒ 第二枚窗体的 Timer
// 一定拿到与第一枚相同的 id，于是：
//   1) 第一枚 Timer 若已被 Enabled=False 停掉，winmm 回调查到的那一格 running=0 ⇒ 一次都不投;
//   2) 若还活着，WM_TIMER 会投到**前一枚窗体**、跑前一枚窗体的事件过程。
// ⇒ 计时器要自己一枚永不复位的计数器。id 只在 WM_TIMER 这一路用，与控件/菜单 id 不同命名空间。
static int g_nextTimerId = 1000;

// 模态窗体状态
static HWND g_modalOwner = NULL;   // 被禁用的父窗口 (模态时)
static int g_modalResult = 0;      // 模态返回值

// Form_Unload回调类型:
// 返回0=允许关闭, 返回1=取消关闭 (对应VB6 vbCancel)
typedef int (*vb6_FormUnloadCallback)(void);

// ============================================================
// comctl32 通用控件引导
// ------------------------------------------------------------
// VB6 的 ListView/TreeView/Toolbar/StatusBar/ProgressBar/ImageList 在 VB6 侧
// 是 mscomctl.ocx 里的包装, 而它的渲染内核就是 comctl32.dll 的通用控件。
// C3 不用 OCX (本机未注册 + 32 位 inproc 进不了 x64 进程), 直接用 Win32
// 等价类复刻 —— 但通用控件类**必须**先经 InitCommonControlsEx 注册, 否则
// CreateWindowExW("msctls_progress32", ...) 返回 NULL 且不报错。
// 幂等; 唯一的副作用是加载 comctl32.dll。
// ============================================================
static int g_comCtlInited = 0;

void vb6_ComCtl_Init(void) {
#ifdef _WIN32
    if (g_comCtlInited) return;
    g_comCtlInited = 1;
    INITCOMMONCONTROLSEX ice;
    memset(&ice, 0, sizeof(ice));
    ice.dwSize = sizeof(ice);
    ice.dwICC = ICC_PROGRESS_CLASS | ICC_TAB_CLASSES | ICC_LISTVIEW_CLASSES
              | ICC_TREEVIEW_CLASSES | ICC_BAR_CLASSES | ICC_COOL_CLASSES
              | ICC_ANIMATE_CLASS | ICC_UPDOWN_CLASS | ICC_HOTKEY_CLASS
              | ICC_DATE_CLASSES | ICC_WIN95_CLASSES;
    InitCommonControlsEx(&ice);
    // C29-RT: RichTextBox 的类**不在 comctl32 里** —— RICHEDIT50W 由 Msftedit.dll 在
    // DllMain 里注册（实测：LoadLibrary 之后 GetClassInfoExW 才问得到）。这与上面那批
    // ICC_* 是两条路子：InitCommonControlsEx 管不到它。
    // 原来这里还挂了一句 "LoadLibrary(riched20.dll) 兜底" —— 本机 x64+x86 各测一遍
    // （读数：.build\richcls_out.txt）：riched20.dll 只注册 RichEdit20W，问 RICHEDIT50W
    // 回 err=1411（类不存在），而发码里的类名是写死的字面量 ⇒ 那句是个**假出口**：加载
    // 成功也照样建不出窗口，只是把"依赖缺失"伪装成"已经处理过了"。现在不兜底，改成当场
    // 喊出来（真缺 Msftedit 的场景 = Server Core / 精简镜像；带 GUI 的机器上它一直在，
    // SysWOW64 里也有 32 位那份）。VB6 自己的 RichTextBox 6.0 同样硬依赖 Msftedit。
    {
        HMODULE richMod = LoadLibraryW(L"Msftedit.dll");
        WNDCLASSEXW richCls;
        memset(&richCls, 0, sizeof(richCls));
        richCls.cbSize = sizeof(richCls);
        if (!richMod) {
            fprintf(stderr, "[C3_FORMS] Msftedit.dll not loadable (err=%lu): no RICHEDIT50W class"
                            " => every RichTextBox will have no window\n",
                    (unsigned long)GetLastError());
        } else if (!GetClassInfoExW(richMod, L"RICHEDIT50W", &richCls)) {
            fprintf(stderr, "[C3_FORMS] Msftedit.dll loaded but RICHEDIT50W is not registered"
                            " (err=%lu)\n", (unsigned long)GetLastError());
        }
    }
    // comctl32 只注册它自己那批类; msctls_status32 / msctls_toolbar32 这两个
    // v5.82 与 v6 都不注册 (实测连 dwICC=0xFFFFFFFF 全开也没用), 由各控件的
    // RTL 自己补注册 (vb6_StatusBar_RegisterClass 等)。
    vb6_StatusBar_RegisterClass();
#else
    (void)g_comCtlInited;
#endif
}

// 当前窗体的Unload回调 (每个窗体单独设置)
static vb6_FormUnloadCallback g_formUnloadCb = NULL;

// Timer回调类型
typedef void (*vb6_TimerCallback)(void);

// Timer回调表 (控件ID → 回调函数)
#define VB6_MAX_TIMERS 32
// C29-T: 每一格多带三样东西 —— key(Timer 控件自己的不可见句柄, 运行期靠它找回这一格)、
// period(当前周期) 与 winmm 那一档的句柄/标志。
struct vb6_TimerSlot {
    int   timerId;
    HWND  hwnd;       // 派发窗 = 所属窗体 (case WM_TIMER 在它上面)
    HWND  key;        // 身份窗 = Timer 控件自己的句柄
    vb6_TimerCallback callback;
    UINT  period;     // ms
    int   running;
    int   inCallback; // 1 = 这一格的 Timer 事件过程正在执行 (VB6: 不可重入, 见 vb6_DispatchTimer)
    int   useMm;      // 1 = winmm timeSetEvent (兜底), 0 = SetTimer (正常路径)
    // 兜底路径 (winmm + PostMessageW) 专用："已经有一条 WM_TIMER 在队列里等着"标志。
    // 正常路径走 Win32 SetTimer，由系统维护"同一计时器至多一条待处理"，此标志恒为 0。
    // 见 vb6_MmThunk / vb6_TimerStart。
    volatile LONG posted;
    UINT  mmId;
};
static struct vb6_TimerSlot g_timerTable[VB6_MAX_TIMERS];
static int g_timerCount = 0;

// Fix 181: VB6 控件的默认字体是 **MS Sans Serif 8.25pt**，而现代 Windows 的
// DEFAULT_GUI_FONT 是 Segoe UI 9pt —— 明显更宽，于是 .frm 里按 VB6 字体排好的
// 固定宽度控件被截字 (demo: "ToolTipText"→"oolTipTex"、"Sort Desc."→"ort Des.")。
// 几何与 DPI 换算本身没错 (1215 缇 = 81px 正好放得下 VB6 字体的 11 个字符)，
// 错的是字体选择，所以只换字体、不动尺寸。
// ⚠ **必须每控件一份，不能进程内缓存共享**：`vb6forms_ctrl.c` 的
// vb6_SetControlFontFromLogFont 换字体后无条件 `DeleteObject(hOldFont)` (它只把
// stock 对象算作安全的 no-op)。共享自建字体一旦被某个改 Font 属性的控件删掉，
// 其余仍在用它的控件就拿着已销毁的 GDI 句柄 (句柄还会被复用 → 别的控件拿到同一
// 数值)，表现为跨控件随机换字形，极难归因。失败时退回 stock 对象同样安全。
static HFONT vb6_Vb6DefaultGuiFont(void) {
    LOGFONTW lf = {0};
    HDC hdc = GetDC(NULL);
    int dpiY = hdc ? GetDeviceCaps(hdc, LOGPIXELSY) : 96;
    HFONT hFont;
    if (hdc) ReleaseDC(NULL, hdc);
    lf.lfHeight = vb6_UC_FontHeightPx(8.25, dpiY);   /* 8.25pt -> 像素, 截断口径在主人那一处 (账 #305 二百七十七刀) */
    lf.lfWeight = FW_NORMAL;
    // Fix 190: 保持 DEFAULT_CHARSET —— 它让 GDI 按**字符串实际字符**做字体链接,
    // 于是同一控件既能画 CJK 也能画韩文/西里尔/希腊文; 写死某个具体代码页字符集
    // (如 GB2312_CHARSET) 会让系统在字体里找不到韩文/俄文字形, 显示成方框。
    lf.lfCharSet = DEFAULT_CHARSET;
    lf.lfOutPrecision = OUT_DEFAULT_PRECIS;
    lf.lfClipPrecision = CLIP_DEFAULT_PRECIS;
    // VB6 的 MS Sans Serif 是点阵字体, 从不抗锯齿; 开了 ClearType 会比参考图更宽更糊
    // 账 #305 第四百廿六刀 (blade-429): lfFaceName 换 "Tahoma", lfQuality 同步改
    // ANTIALIASED_QUALITY —— VB6 项目在 Win11 主题下 GDI 把 "MS Sans Serif" 别名
    // 到 Tahoma (TTF), 参考图 mclistbox_ref_vb.png 里 A8/D8/E9 那套 grayscale
    // AA 中间灰阶就是 Tahoma+ANTIALIASED 的组合。以前 NONANTIALIASED_QUALITY +
    // 位图名让 native 控件 (SSTab / Static / Button) 全渲染硬黑 (无中间灰阶);
    // 探针实测 blade-429 form q=4 (从 UC 路径), SSTab 从 vb6_Vb6DefaultGuiFont
    // 兜底路径 q=3, 现改 q=ANTIALIASED (=4) 与 form 同族。
    lf.lfQuality = ANTIALIASED_QUALITY;
    lf.lfPitchAndFamily = DEFAULT_PITCH | FF_DONTCARE;
    wcscpy(lf.lfFaceName, L"Tahoma");
    hFont = CreateFontIndirectW(&lf);
    if (!hFont) hFont = (HFONT)GetStockObject(DEFAULT_GUI_FONT);
    return hFont;
}

// ============================================================
// 缇(Twip)转换
// ============================================================

int vb6_TwipToX(int twips) {
    // 1缇 = 1/15像素 (96 DPI标准)
    // Screen.TwipsPerPixelX 通常=15
    return MulDiv(twips, vb6_DpiX(), 1440);
}

int vb6_TwipToY(int twips) {
    return MulDiv(twips, vb6_DpiY(), 1440);
}

// Fix 184: 缇/像素换算必须走**真实 DPI**。此前 TwipToX 写死 /15 (96DPI)，
// 而 vb6_GetScaleWidth / vb6_Screen_TwipsPerPixelX 用 GetDeviceCaps(LOGPIXELSX)，
// 于是在 dpiAware=true 的工程里两套口径混用：Form_Resize 拿到
// ScaleWidth = 客户区像素*12 (120DPI)，再交给 TwipToX 按 /15 落成像素，
// 控件被缩小 20% (VBFlexGridDemo: 网格 906x385 -> 729x291，可见行 23 -> 13)。
// 现在所有换算共用下面这一对 DPI 源。
int vb6_DpiX(void) {
    static int s_dpi = 0;
    if (!s_dpi) {
        HDC hdc = GetDC(NULL);
        s_dpi = hdc ? GetDeviceCaps(hdc, LOGPIXELSX) : 96;
        if (hdc) ReleaseDC(NULL, hdc);
        if (s_dpi <= 0) s_dpi = 96;
    }
    return s_dpi;
}

int vb6_DpiY(void) {
    static int s_dpi = 0;
    if (!s_dpi) {
        HDC hdc = GetDC(NULL);
        s_dpi = hdc ? GetDeviceCaps(hdc, LOGPIXELSY) : 96;
        if (hdc) ReleaseDC(NULL, hdc);
        if (s_dpi <= 0) s_dpi = 96;
    }
    return s_dpi;
}

int vb6_XToTwipX(int px) { return MulDiv(px, 1440, vb6_DpiX()); }

// 账 #206 + 账 #298 (§B129): himetric(0.01mm) 是 **VB6 容器/OCX 存几何用的那一档**(设计块里
// `Object.Width` 就是它)。这一族的折算以前在 RTL 里各写各的（§B129 那份名单：olecon 两处方向、
// picture_prop 按 DC 的 DPI、ax_site_ext 把 DPI 写死成 96、ax_load 自己乘一遍），第二十四刀起
// **公式只住这一枚**：DPI 从外面递进来，屏 DPI / 某枚 DC 的 DPI 各是调用方的一层选择。
int vb6_HimetricToPxOnDc(int hm, int dpi) { return MulDiv(hm, dpi, 2540); }
int vb6_HimetricToPxX(int hm) { return vb6_HimetricToPxOnDc(hm, vb6_DpiX()); }
int vb6_HimetricToPxY(int hm) { return vb6_HimetricToPxOnDc(hm, vb6_DpiY()); }

// float 那一档是给 **OLE 容器坐标** 用的（IOleControlSite::TransformCoords 交的是 POINTF）：
// 表示必须留在浮点里，替容器把亚像素量化成整数 px 就是把决定改了。DPI 同样问权威 ——
// 这一对在并表之前住在 axsite/ax_site_ext.c 里，那里的 DPI 写死成 96（换 DPI 的机器上容器坐标
// 跟着缩 —— 与 #184 那条 VBFlexGrid 同一族；本机就是 96，这条只有形状能证，见 §B133）。
float vb6_HimetricToPxF(float hm, float dpi) { return hm * dpi / 2540.0f; }
float vb6_PxToHimetricF(float px, float dpi) { return px * 2540.0f / dpi; }

// 账 #206 (§B41) 第二格 + 账 #298 (§B129): himetric <-> 缇 是**与 DPI 无关**的那条比例 ——
// 两个都是绝对长度 (1 缇 = 1/1440 英寸, 1 himetric = 1/100 mm ⇒ 1 hm = 1440/2540 缇)。
// VB6 往 .frm 里写的那一档是 himetric, VB 代码读写的那一档是缇: 所以设计块的值进来先折成
// 缇存着, 缇->像素只许在排版那一步做 (走上面那枚按真实 DPI 的权威)。
// §B129 数出来的另外几份写法 (ax_load.c 的 twipsToHimetric、olecon 的 *1440L/2540L 与
// *15L*2540L/1440L) 从这里转调; 整数**截断**语义照旧保留, 免得并表顺手改了值。
long vb6_TwipsToHimetric(long tw) { return (long)(((__int64)tw) * 2540 / 1440); }
long vb6_HimetricToTwips(long hm) { return (long)(((__int64)hm) * 1440 / 2540); }
int vb6_YToTwipY(int px) { return MulDiv(px, 1440, vb6_DpiY()); }

// ============================================================
// 账 #175: 控件坐标的**单位**只有一个来源 —— 容器声明的 ScaleMode
// (VB6: 控件的 Left/Top/Width/Height、Move、鼠标 X/Y、ScaleWidth、TextWidth/TextHeight
//  都按所在容器 (窗体或 UserControl) 的 ScaleMode 交/收单位)。此前这些点位一律按缇,
//  而 .ctl 全部声明 3=Pixel ⇒ 像素型 UC 里 ScaleWidth(缇) 比绘图 DC(像素)
//  大 15 倍, Charts 2020 的饼/柱/面积/矩形整幅画在画布外 (空白)。
// 缇那一路必须与今天逐字节等价, 所以 mode==1 直接复用上面那对 MulDiv。
// 枚举值以 src/semantics/builtin/builtin_consts_ext.inc 的 vbMillimeters=6 /
// vbCentimeters=7 为准 (别按"6 比 7 大 ⇒ 6 是厘米"猜)。
// ============================================================

double vb6_ScaleUnitsPerPx(int32_t mode, int vert) {
    double dpi = (double)(vert ? vb6_DpiY() : vb6_DpiX());
    switch (mode) {
        case 1:  return 1440.0 / dpi;               // Twip
        case 2:  return   72.0 / dpi;               // Point
        case 5:  return    1.0 / dpi;               // Inch
        case 6:  return   25.4 / dpi;               // Millimeter
        case 7:  return    2.54 / dpi;              // Centimeter
        case 8:  return vb6_PxToHimetricF(1.0f, (float)dpi);  // HiMetric: 每像素的 0.01mm 数 = 2540/dpi, 复用权威 vb6_PxToHimetricF (第四百二十刀: ScaleX 省略 fromScale 默认即此档; 公式只住权威一处)
        default: return    1.0;                     // 3=Pixel; 0=User/4=Character 暂按像素
    }
}

// 设备像素 → 容器单位
double vb6_ScalePxToUser(double px, int32_t mode, int vert) {
    if (mode == 1) return (double)(vert ? vb6_YToTwipY((int)px) : vb6_XToTwipX((int)px));
    return px * vb6_ScaleUnitsPerPx(mode, vert);
}

// 容器单位 → 设备像素 (四舍五入, 与 MulDiv 同口径)
int vb6_ScaleUserToPx(double user, int32_t mode, int vert) {
    if (mode == 1) {
        int t = (int)(user + (user >= 0 ? 0.5 : -0.5));
        return vert ? vb6_TwipToY(t) : vb6_TwipToX(t);
    }
    double px = user / vb6_ScaleUnitsPerPx(mode, vert);
    return (int)(px + (px >= 0 ? 0.5 : -0.5));
}

// ============================================================
// 窗体框架
// ============================================================

static void vb6_formClassBg_set(const char* className, int bg);

/* 账 #305 第303刀: VB6 给"没有 Icon 属性的窗体"画的是**默认窗体图标** —— 参考那台把它
 * 交给窗口 (WM_GETICON(ICON_BIG) 非 0) 而类图标仍为 0, 所以这里也走 WM_SETICON, 不改类。
 * 资源由链接期注入 (RT_GROUP_ICON 1, 见 src/driver/default_form_icon.hpp); 没有这枚资源
 * (旧产物 / DLL 宿主) 就什么都不做。类图标已指定时(Icon 属性那一路)不覆盖。 */
#define VB6_DEFAULT_FORM_ICON_ID 1
static void vb6_formApplyDefaultIcon(HWND hwnd, void* hInstance) {
    if (GetClassLongPtrW(hwnd, GCLP_HICON) != 0) return;
    /* BAS 的 Sub Main 入口不调 vb6_SetAppInstance ⇒ 这里拿到的是 NULL;
     * LoadIconW(NULL, id) 会去系统图标里找 id=1 而失败。资源始终住在 exe 里。 */
    HINSTANCE hi = (HINSTANCE)hInstance;
    if (!hi) hi = GetModuleHandleW(NULL);
    HICON hIcon = LoadIconW(hi, MAKEINTRESOURCEW(VB6_DEFAULT_FORM_ICON_ID));
    if (hIcon) SendMessageW(hwnd, WM_SETICON, ICON_BIG, (LPARAM)hIcon);
}

int vb6_RegisterFormClassBg(const char* className, void* wndProc, void* hInstance,
                            int iconResId, int backColor) {
    // Fix 190: 用 W 版注册窗口类。RegisterClassExA 注册出来的类即使之后用
    // CreateWindowExW 创建, 窗口本身仍然是 ANSI 窗口 —— 控件/标题文本会被系统
    // 按 ACP 来回转换, 多语言必然乱码。类名在 RTL 内部以 UTF-8 传递, 此处转宽。
    wchar_t wcls[128];
    vb6_u8ToWideBuf(className, wcls, 128);

    WNDCLASSEXW wc = {0};
    wc.cbSize = sizeof(WNDCLASSEXW);
    wc.style = CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS;  // 支持双击
    wc.lpfnWndProc = (WNDPROC)wndProc;
    wc.hInstance = (HINSTANCE)hInstance;
    wc.hCursor = LoadCursorW(NULL, IDC_ARROW);
    // czUI fix: .frm 的窗体级 BackColor — 用 .frm 颜色做类背景刷, 否则窗体永远
    // 是 BTNFACE 灰 (czForm Demo 深蓝底变灰底).
    // Fix <c3-form-backcolor>: 哨兵是 -1 (后端 prelude 初值, 且 &H80000000 也绝非
    // 合法表单色). 系统色 (&H800000xx, 高位置位 → 32 位有符号为负, 如 -2147483643)
    // 是**合法值**, 必须放行到下面的 GetSysColor 翻译, 不能因 <0 被当未指定.
    if (backColor != -1) {
        COLORREF cref = vb6_ColorToColorRef(backColor);
        wc.hbrBackground = CreateSolidBrush(cref);
        vb6_formClassBg_set(className, (int)cref);
    } else {
        wc.hbrBackground = (HBRUSH)(COLOR_BTNFACE + 1);  // VB6默认灰色背景
    }
    wc.lpszClassName = wcls;

    // czUI fix: 未指定图标时不再回退到 IDI_APPLICATION — VB6 窗体没有 Icon 属性时
    // 标题栏就是没有图标 (UserControl.Parent.Icon = Nothing, czUI 自绘标题栏因此
    // 不画图标); 类图标留空, 系统在任务栏等处自动用默认图标, 行为一致。
    if (iconResId > 0) {
        wc.hIcon = LoadIconW((HINSTANCE)hInstance, MAKEINTRESOURCEW(iconResId));
        wc.hIconSm = wc.hIcon;
    }

    if (!RegisterClassExW(&wc)) {
        if (GetEnvironmentVariableA("C3_FORMS_TRACE", NULL, 0) > 0)
            fprintf(stderr, "[C3_FORMS] RegisterClassExW cls='%ls' FAILED err=%lu\n",
                    wcls, (unsigned long)GetLastError());
        return -1;
    }
    if (GetEnvironmentVariableA("C3_FORMS_TRACE", NULL, 0) > 0)
        fprintf(stderr, "[C3_FORMS] RegisterClassExW cls='%ls' ok\n", wcls);
    return 0;
}

int vb6_RegisterFormClass(const char* className, void* wndProc, void* hInstance, int iconResId) {
    return vb6_RegisterFormClassBg(className, wndProc, hInstance, iconResId, -1);
}

// ---- 窗体类前景/背景色登记 (供 UserControl Ambient.ForeColor/BackColor 查询) ----
#define VB6_FORMBG_MAX 64
static struct { char className[128]; int bg; int fg; } g_formBg[VB6_FORMBG_MAX];
static int g_formBgCount = 0;

static int vb6_formClassBg_find(const char* className) {
    for (int i = 0; i < g_formBgCount; i++) {
        if (strcmp(g_formBg[i].className, className) == 0) return i;
    }
    return -1;
}

static int vb6_formClassBg_slot(const char* className) {
    int i = vb6_formClassBg_find(className);
    if (i >= 0) return i;
    if (g_formBgCount >= VB6_FORMBG_MAX) return -1;
    i = g_formBgCount++;
    snprintf(g_formBg[i].className, sizeof(g_formBg[0].className), "%s", className);
    g_formBg[i].bg = -1;
    g_formBg[i].fg = -1;
    return i;
}

static void vb6_formClassBg_set(const char* className, int bg) {
    int i = vb6_formClassBg_slot(className);
    if (i >= 0) g_formBg[i].bg = bg;
}

int vb6_Forms_QueryClassBg(const char* className) {
    int i = vb6_formClassBg_find(className);
    return i >= 0 ? g_formBg[i].bg : -1;
}

/* 窗体级 ForeColor 登记: Ambient.ForeColor 的唯一来源 (VB6 的 UC 环境属性 = 容器前景色).
   .frm 的 ForeColor 是设计期属性, 运行期以前只进类背景刷(BackColor), 前景色整条丢失 ——
   深色主题窗体 (ForeColor=白) 上的 UC 因此把 `ReadProperty("TextColor", Ambient.ForeColor)`
   读成黑色, 节点文字全画成黑字。 */
int vb6_RegisterFormClassFore(const char* className, int foreColor) {
    int i = vb6_formClassBg_slot(className);
    if (i < 0) return -1;
    g_formBg[i].fg = foreColor;
    return 0;
}

int vb6_Forms_QueryClassFore(const char* className) {
    int i = vb6_formClassBg_find(className);
    return i >= 0 ? g_formBg[i].fg : -1;
}

void* vb6_CreateFormWindowEx(const char* className, const char* formName,
    int x, int y, int width, int height, void* hInstance, void* userData,
    int borderStyle, int showInTaskbar, int controlBox);

void* vb6_CreateFormWindowB(const char* className, const char* formName,
    int x, int y, int width, int height, void* hInstance, void* userData,
    int borderStyle, int controlBox) {
    return vb6_CreateFormWindowEx(className, formName, x, y, width, height,
                                  hInstance, userData, borderStyle, 1, controlBox);
}

// §56.73: VB6 编译产物的隐藏 ThunderMain 窗 (class "ThunderRT6Main", 标题 = App.Title,
// 0x0 且不可见) 是所有顶层窗体的 owner —— 参考 VB6 exe 的 EnumWindows 里永远有这一条。
// C3 之前不建它, 于是 `GetWindow(Forms(0).hWnd, GW_OWNER)` 一律回 0:
//   · PhotoDemon `OS.ThunderMainHWnd()` 就靠这一问 (拿不到再 FindWindowW 兜底也拿不到);
//   · 它拿到 0 之后 `SetTimer(0, ObjPtr(Me), interval, proc)` 变成**线程计时器**,
//     Windows 把 nIDEvent 换成自己配的小 ID, 计时器回调把那个小整数当 pdTimer* 解引用
//     ⇒ 冒烟实测 0xC0000005 read 0x7FE8 (pdTimer_TimerEventArrived+7 读 [this+8])。
//   · PD 还会去 Subclass 这个 hWnd (pdThunderMain 监听 WM_QUERYENDSESSION) —— 真窗口才有意义。
// ⚠ 只回答 **API 口径**, 不真的把 ThunderMain 设成 owner: 真 owner 会让
//   .NET `Process.MainWindowHandle` (以及任何"找无主顶层窗"的探测) 找不到主窗口,
//   GUI 套件会全体超时 —— 实测 2026-12-07。真正的 GetWindow 已回 0 时才补这一answer。
static HWND g_vb6ThunderMain = NULL;

const wchar_t* vb6_AppTitleBorrow(void);   // vb6rtl_system.c: App.Title 只读借用
static int vb6_tabIsFormWindow(HWND hwnd); // 定义在 Tab 导航段: 类名 VB6_Form_<X>

static LRESULT CALLBACK vb6_ThunderMainProc(HWND hWnd, UINT msg, WPARAM wParam, LPARAM lParam) {
    return DefWindowProcW(hWnd, msg, wParam, lParam);
}

static HWND vb6_EnsureThunderMain(void) {
    if (g_vb6ThunderMain && IsWindow(g_vb6ThunderMain)) return g_vb6ThunderMain;
    HINSTANCE hi = (HINSTANCE)GetModuleHandleW(NULL);
    WNDCLASSEXW wc;
    memset(&wc, 0, sizeof(wc));
    wc.cbSize = sizeof(wc);
    wc.lpfnWndProc = vb6_ThunderMainProc;
    wc.hInstance = hi;
    wc.lpszClassName = L"ThunderRT6Main";
    RegisterClassExW(&wc);   // 已注册时失败无妨
    const wchar_t* title = vb6_AppTitleBorrow();
    g_vb6ThunderMain = CreateWindowExW(0, L"ThunderRT6Main", title ? title : L"",
                                       WS_POPUP, 0, 0, 0, 0,
                                       NULL, NULL, hi, NULL);
    return g_vb6ThunderMain;
}

// vb6_di_GetWindow 在真正的 GetWindow 回 0 时问这一句 (GW_OWNER 专用):
// 顶层窗体 → 隐藏 ThunderMain; 其余窗口/控件 → NULL (交回原值 0)。
void* vb6_Forms_GetOwnerOverride(void* hwndV) {
    HWND hwnd = (HWND)hwndV;
    if (!hwnd) return NULL;
    if (!vb6_tabIsFormWindow(hwnd)) return NULL;
    return (void*)vb6_EnsureThunderMain();
}

void* vb6_CreateFormWindow(const char* className, const char* formName,
    int x, int y, int width, int height, void* hInstance, void* userData) {
    return vb6_CreateFormWindowB(className, formName, x, y, width, height,
                                 hInstance, userData, 2 /* Sizable */, 1 /* ControlBox */);
}

void* vb6_CreateFormWindowEx(const char* className, const char* formName,
    int x, int y, int width, int height, void* hInstance, void* userData,
    int borderStyle, int showInTaskbar, int controlBox) {
    // VB6坐标是缇, 转为像素
    int pw = vb6_TwipToX(width);
    int ph = vb6_TwipToY(height);

    // 创建窗口。
    // czUI fix: 尊重 .frm 的 BorderStyle — BorderStyle=0 (None) 是无系统标题栏
    // 的无边框窗口 (czUI 自绘标题栏此前叠在系统标题栏下面, 顶部多出一截)。
    // Fix 081k: Do NOT add WS_VISIBLE here; ShowWindow is called by vb6_ShowForm after Form_Load.
    // Fix 124: WS_CLIPCHILDREN —— 窗体自身重绘(背景填充)时必须把子控件区域裁剪掉,
    // 否则窗体重绘会把已经画好的子控件整片覆盖 (表现为"控件时有时无/干脆看不见",
    // 而离屏 dump 一切正常)。
    DWORD style;
    DWORD exStyle = 0;
    BOOL stripDlgFrame = FALSE;
    switch (borderStyle) {
        case 0:  /* None */
            style = WS_POPUP | WS_CLIPCHILDREN;
            exStyle = WS_EX_APPWINDOW;   /* 仍在任务栏显示 */
            break;
        case 1:  /* Fixed Single */
            style = WS_CAPTION | WS_SYSMENU | WS_MINIMIZEBOX | WS_CLIPCHILDREN;
            break;
        case 3:  /* Fixed Dialog */
            if (!controlBox) {
                /* VB6 BorderStyle=3 + ControlBox=False：无标题栏的固定对话框。
                   参考 frmSplash style=0x16800080（WS_BORDER，无 WS_CAPTION），
                   ex=0x101（WS_EX_WINDOWEDGE），外框 = 客户区 + 6px。 */
                style = WS_BORDER | WS_CLIPSIBLINGS | WS_CLIPCHILDREN;
                exStyle = WS_EX_DLGMODALFRAME | WS_EX_WINDOWEDGE;
                stripDlgFrame = TRUE;
            } else {
                style = WS_CAPTION | WS_SYSMENU | WS_MINIMIZEBOX | WS_CLIPCHILDREN;
            }
            break;
        case 4: case 5:  /* ToolWindow */
            style = WS_CAPTION | WS_SYSMENU | WS_CLIPCHILDREN;
            break;
        default:         /* 2 = Sizable (VB6 标准) */
            style = WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN;
            break;
    }
    // b863: Form.ShowInTaskbar=False。不能只摘 WS_EX_APPWINDOW —— 无主顶层窗
    // 仍会被任务栏收进去；用 WS_EX_TOOLWINDOW 让任务栏/Alt+Tab 都不列（与 VB6
    // 参考 exe 里这几扇窗无 APPWINDOW + owner=隐藏 ThunderMain 的任务栏结果同形）。
    // 不把真 owner 设成 ThunderMain：那会让 .NET Process.MainWindowHandle 认不出
    // 主窗口（见上面 §56.73 的 2026-12-07 实测），宿主 GUI 套件会集体超时。
    if (!vb6_App_TaskVisible()) showInTaskbar = 0;
    if (!showInTaskbar) {
        exStyle &= ~WS_EX_APPWINDOW;
        exStyle |= WS_EX_TOOLWINDOW;
    }

    // 调整窗口大小使客户区匹配指定大小
    RECT rc = {0, 0, pw, ph};
    AdjustWindowRectEx(&rc, style, FALSE, exStyle);
    int winW = rc.right - rc.left;
    int winH = rc.bottom - rc.top;

    int px, py;
    if ((x == -1 && y == -1) || (x == -2 && y == -2)) {
        // M22-Issue2: CenterScreen (-1,-1) / StartUpPosition=1 CenterOwner (-2,-2).
        // Owner = userData (生成码传 vb6_Forms_GetActive())；owner 不可用时回落
        // CenterScreen。frmSplash 在隐藏的 frmMain.Form_Load 里创建，此时看不到
        // owner 但它的窗口矩形已是最终位置，VB6 参考 splash 正是按它居中。
        BOOL centered = FALSE;
        if (x == -2 && y == -2 && userData && IsWindow((HWND)userData)) {
            RECT ownerRc;
            if (GetWindowRect((HWND)userData, &ownerRc) &&
                ownerRc.right > ownerRc.left && ownerRc.bottom > ownerRc.top) {
                px = ownerRc.left + (ownerRc.right - ownerRc.left - winW) / 2;
                py = ownerRc.top + (ownerRc.bottom - ownerRc.top - winH) / 2;
                centered = TRUE;
            }
        }
        if (!centered) {
            px = (GetSystemMetrics(SM_CXSCREEN) - winW) / 2;
            py = (GetSystemMetrics(SM_CYSCREEN) - winH) / 2;
        }
    } else {
        px = (x == CW_USEDEFAULT) ? CW_USEDEFAULT : vb6_TwipToX(x);
        py = (y == CW_USEDEFAULT) ? CW_USEDEFAULT : vb6_TwipToY(y);
    }

    // Fix 190: 类名/标题在 RTL 内是 UTF-8, 窗口层要 UTF-16
    wchar_t wcls[128];
    vb6_u8ToWideBuf(className, wcls, 128);
    wchar_t* wtitle = vb6_u8ToWideDup(formName);

    HWND hwnd = CreateWindowExW(
        exStyle,
        wcls,
        wtitle ? wtitle : L"",
        style,
        px, py,
        winW, winH,
        NULL,   // 无父窗口 (owner 由 GetWindow(GW_OWNER) 的 VB6 口径回答, 见 §56.73)
        NULL,   // 无菜单
        (HINSTANCE)hInstance,
        userData  // 传递给WM_CREATE
    );

    if (hwnd && stripDlgFrame) {
        /* CreateWindowEx 会把裸 WS_BORDER 自动补成 WS_CAPTION（加 WS_DLGFRAME），
           VB6 的无标题 Fixed Dialog 是事后去掉 WS_DLGFRAME —— 照做，边框尺寸由
           WS_EX_DLGMODALFRAME|WS_EX_WINDOWEDGE 的 3px 提供，外框=客户区+6。 */
        LONG_PTR st = GetWindowLongPtrW(hwnd, GWL_STYLE);
        SetWindowLongPtrW(hwnd, GWL_STYLE, st & ~WS_DLGFRAME);
        SetWindowPos(hwnd, NULL, 0, 0, 0, 0,
                     SWP_FRAMECHANGED | SWP_NOMOVE | SWP_NOSIZE |
                     SWP_NOZORDER | SWP_NOACTIVATE);
    }

    /* 账 #305 第84刀 / b906: StartUpPosition=2/1 的居中要在 Form_Load 改完尺寸之后、
       首次显示之前按**最终窗口尺寸**重算一次 (VB6 的实测行为: 参考 exe 客户区 1000x750
       时外框仍居中于屏幕, 而不是按设计期 5055x2985 的小尺寸居中后再从左上角长大)。
       记下建窗时的位置: 若 Form_Load 里显式改过 Left/Top 就不再覆盖。 */
    if (hwnd && ((x == -1 && y == -1) || (x == -2 && y == -2))) {
        SetPropW(hwnd, L"VB6_StartupCenterMode", (HANDLE)(INT_PTR)(x == -2 ? 2 : 1));
        if (x == -2 && userData && IsWindow((HWND)userData))
            SetPropW(hwnd, L"VB6_StartupCenterOwner", (HANDLE)userData);
        RECT initWr;
        if (GetWindowRect(hwnd, &initWr)) {
            SetPropW(hwnd, L"VB6_StartupPosX", (HANDLE)(INT_PTR)(initWr.left + 1));
            SetPropW(hwnd, L"VB6_StartupPosY", (HANDLE)(INT_PTR)(initWr.top + 1));
        }
    }
    if (GetEnvironmentVariableA("C3_FORMS_TRACE", NULL, 0) > 0) {
        wchar_t pb[64] = {0};
        GetWindowTextW(hwnd, pb, 64);
        fprintf(stderr, "[C3_FORMS] CreateFormWindowB cls='%s' title='%s' -> hwnd=%p len=%d titleW='%ls' isUni=%d\n",
                className, formName ? formName : "", (void*)hwnd,
                GetWindowTextLengthW(hwnd), pb, IsWindowUnicode(hwnd));
        fflush(stderr);
    }

    free(wtitle);
    /* 账 #305 第二百七十八刀: 参考的顶层窗体自己答字体 (-13/MS Sans Serif), C3 的 VB6_Form_* 顶层
     * 从没被发过 => 窗体上 Print/TextWidth 那一族按 DC 默认字体量。交 NULL = VB6 默认档;
     * 窗体若带设计期字体, 后面那条 setter 会再来发一张 (那一站自带作废)。
     * 残差 #8 补一刀: 那条 setter 是在 WM_CREATE 里 (CreateControls 开头) 发的, 而
     * CreateWindowExW **同步**跑完 WM_CREATE 才回到这里 —— 无条件发 NULL 会把设计期字体
     * 当场覆盖回 8.25pt (实测: 子控件已按 ambient 继承到 Arial Narrow -16, 窗体自己却
     * 退回 MS Sans Serif -13)。所以只给"还没人发过字体"的窗体补默认档。 */
    if (!vb6_ControlFontStored((HWND)hwnd))
        vb6_UC_ApplyFontToWindow(hwnd, NULL);
    vb6_formApplyDefaultIcon(hwnd, hInstance);
    return (void*)hwnd;
}

// Fix 162d-extlist: 经典 groupbox（Fix 162c 关主题后）只画蚀刻框、不填内部；
// 而窗体带 WS_CLIPCHILDREN（Fix 124）时窗体重绘不往子控件矩形下涂底色，
// Frame 内部就成了"从未画过"的白色（实测 (255,255,255)，VB6 参考图是 240 灰）。
// VB6 观感 = Frame 内部透出窗体 BackColor → 子类化 WM_ERASEBKGND，
// 用父窗体底色填（vb6_GetControlBackColor 未显式设置时回落 BTNFACE，
// 与 VB6 默认 &H8000000F 等效）。
// 账 #305 第三百五刀: Fix 163-extlist 那枚"给 BUTTON 族 SetWindowTheme(hwnd,L"",L"")"
// 已撤 —— 那句的前提("VB6 运行时本来就禁用该控件的主题")是错的。
// 依据(实测): ComCtlsDemo 参考 exe 与本方产物带**同一份** manifest(comctl32 v6,
// 逐字节相同), 参考那台命令按钮/复选框的面色 253(主题外观)而本方 240(经典);
// 一轮客户端像素差 33584 里 11537 来自这一族。VB6 SP6 的固有控件跟随**进程激活上下文**:
// 有 v6 清单就主题化, C3 给每个 exe 都注入 v6 清单(driver_link.cpp embedManifestViaMt),
// 所以"关样式"在清单工程里恒为偏差。extlist 当时看到经典外观, 是它那份参考 exe
// 没有清单(= 进程内无 v6 上下文), 属清单策略问题, 不该由控件层替它承担。
// 账 (Outlook2013 FrameBorder): VB6 的 Frame 是 **BorderStyle = 0/1 两档**的外观
// (0 = None 只留一块底色, 1 = Fixed Single 才画蚀刻框 + 标题), 而本方把它建成了
// BUTTON/BS_GROUPBOX —— 后者恒画框和标题, 与 None 档差一整圈 1px 线
// (实测 frmInbox 的 FrameBorder 声明 BorderStyle = 0 'None, 参考 exe 该处纯白,
//  本方画了 #dcdcdc 的左右两列)。vb6_SetBorderStyle 已经把档位记进 VB6_BorderStyle
// (值 = 档位 + 1, 0 档存 1、1 档存 2; 属性缺席 = 默认 1), 这里按它决定画什么。
static int vb6_GBoxBorderStyle(HWND hwnd) {
    INT_PTR v = (INT_PTR)GetPropW(hwnd, L"VB6_BorderStyle");
    return v ? (int)(v - 1) : 1;
}

// Fix 162f-extlist: 取 groupbox 的标题底色。
// 账 #305 第393刀: VB6 的 Frame 是**不透明**控件, 客户区/标题带都用**自身** BackColor 填
// (未显式设色回落 BTNFACE, 与 VB6 默认 &H8000000F 等效)。此前取**父窗**底色 —— 父窗是默认
// BTNFACE 时逐格相同 (旧参考 LVStyles/Inbox 都是默认窗体, 故一直没露馅), 但父窗非默认色时
// 就把 Frame 内部填成了父窗色: 本 demo 的 Form=&H00FFFFFF 白, Frame1 无设色 → 填白, 而 VB6
// 参考是 240 灰。改取自身色后, 默认容器下逐格与改前相同, 仅父窗非默认色时才修正为 VB6 观感。
static COLORREF vb6_GBoxTitleBg(HWND hwnd) {
    return vb6_ColorToColorRef(vb6_GetControlBackColor((void*)hwnd));
}

static LRESULT CALLBACK vb6_GroupBoxSubclassProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    WNDPROC orig = (WNDPROC)GetPropW(hwnd, L"VB6_GBox_OrigProc");
    if (msg == WM_ERASEBKGND) {
        COLORREF bg = vb6_GBoxTitleBg(hwnd);
        RECT rc;
        GetClientRect(hwnd, &rc);
        HBRUSH br = CreateSolidBrush(bg);
        if (br) { FillRect((HDC)wp, &rc, br); DeleteObject(br); }
        return 1;
    }
    // Fix 162f-extlist: 经典 groupbox (关主题后) 画标题时, 标题底用的是**系统默认
    // 白刷** (不是 WM_CTLCOLORBTN, 它只发给命令按钮; 实测 Frame 根本不发这条) ——
    // 于是标题后面留一条**纯白填充带** (用户实测 (255,255,255), 周围是 240 灰)。
    // VB6 里 Frame 标题坐在父窗 BackColor 上 ⇒ 这里自己接管绘制:
    //   ① 先把整个客户区填成父窗底色 (灰);
    //   ② 让原过程画蚀刻边框 + 标题文字 (此时标题底已是灰);
    //   ③ 再单独把**标题文字下面那条带**重新填灰 (对付它在白底上画的文字残影)。
    // 判据: 只对有非空 Caption 的 groupbox 这么干 (空标题 Frame2 无此带)。
    if (msg == WM_PAINT) {
        // None 档: 整块只留底色 (VB6 Frame BorderStyle=0 不画框也不显示 Caption)。
        if (vb6_GBoxBorderStyle(hwnd) == 0) {
            PAINTSTRUCT ps;
            HDC hdc = BeginPaint(hwnd, &ps);
            if (hdc) {
                RECT rc; GetClientRect(hwnd, &rc);
                HBRUSH br = CreateSolidBrush(vb6_GBoxTitleBg(hwnd));
                if (br) {
                    FillRect(hdc, &rc, br);
                    DeleteObject(br);
                }
                EndPaint(hwnd, &ps);
            }
            return 0;
        }
        wchar_t cap[256] = {0};
        GetWindowTextW(hwnd, cap, 256);
        LRESULT r = orig ? CallWindowProcW(orig, hwnd, msg, wp, lp)
                         : DefWindowProcW(hwnd, msg, wp, lp);
        if (cap[0]) {
            HDC hdc = GetDC(hwnd);
            if (hdc) {
                RECT rc; GetClientRect(hwnd, &rc);
                // 标题带高度: 用当前字体算 (经典 groupbox 标题约一行高)。
                // 账 #202: 这一问以前是裸 `SendMessageW(hwnd, WM_GETFONT, ...)`，而探针实测
                // 裸 BUTTON(BS_GROUPBOX) 收到 WM_SETFONT 之后**也不答** WM_GETFONT（与 STATIC 同）
                // ⇒ 拿到 NULL、SelectObject 整步跳过，带高与带宽都按 DC 的默认字体算，而组框画标题
                // 用的是我们发过去的那张。字体今天没改过的工程里两边算出同一个数，所以它一直静默。
                HFONT hf = vb6_ControlFont(hwnd);
                HFONT old = hf ? (HFONT)SelectObject(hdc, hf) : NULL;
                TEXTMETRICW tm; ZeroMemory(&tm, sizeof(tm));
                GetTextMetricsW(hdc, &tm);
                int th = tm.tmHeight + 2;
                // 标题起点: 经典 groupbox 标题缩进 ~8px (含 3px 蚀刻间距)。
                //
                // 账 (LVStyles Frame1 "Extended ListView Styles" 末尾看起来多一个冒号):
                // 那不是字面冒号 —— 把 Caption 换成 "IIIII" 只剩五根竖杠, 换回原串又"冒出"
                // 两点。真相是**两遍绘制没对齐**: BUTTON 自己画在 x=8, 本覆盖层画在 x=7,
                // 于是原绘文字的最右 1px 落在擦除带 (`tx+sz.cx+1`) 之外; 末字形是 's' 时
                // 那 1px 竖切正好只余上下两段弧 ⇒ 看着就是个冒号。
                // 所以 tx 必须取**系统组框的同一格** (8), 两遍绘制才逐像素重合;
                // 擦除右界再 +3 吃掉末端抗锯齿与标题白底的尾巴。
                int tx = 8;
                SIZE sz = {0, 0};
                GetTextExtentPoint32W(hdc, cap, lstrlenW(cap), &sz);
                COLORREF bg = vb6_GBoxTitleBg(hwnd);
                RECT trc = { tx - 2, 0, tx + sz.cx + 3, th };
                // 先擦掉白色底 + 白底上画的文字, 再以灰底重画文字。
                HBRUSH br = CreateSolidBrush(bg);
                if (br) { FillRect(hdc, &trc, br); DeleteObject(br); }
                SetBkMode(hdc, TRANSPARENT);
                SetTextColor(hdc, GetSysColor(COLOR_BTNTEXT));
                RECT trc2 = { tx, 0, tx + sz.cx + 2, th };
                DrawTextW(hdc, cap, -1, &trc2, DT_LEFT | DT_SINGLELINE | DT_VCENTER);
                if (old) SelectObject(hdc, old);
                ReleaseDC(hwnd, hdc);
            }
        }
        return r;
    }
    if (msg == WM_CTLCOLORSTATIC) {
        // 账 #305 第393刀: 住在 Frame 里的 Label/STATIC (lblInfo 等) 向**直接父窗**要前景/底色,
        // 即发给本 groupbox —— 此前 groupbox 子类**从不**处理这条 (Form/PictureBox/SSTab 都有),
        // 一路落 BUTTON 的 DefWindowProc ⇒ 设计期 ForeColor 丢失 (本 demo lblInfo 黑字, 症状②)。
        // 与那三处共用同一个出口 vb6_ApplyCtlColorStatic; 未接管 (返 0) 时保持原生 fallthrough。
        LRESULT br393 = vb6_ApplyCtlColorStatic((HDC)wp, (HWND)lp);
        if (br393) return br393;
    }
    if (msg == WM_CTLCOLORBTN) {
        // Fix 162e-extlist: Frame 内的 CheckBox/OptionButton 向本 Frame 要背景刷 ——
        // 与窗体侧同口径 (见 vb6_CtlColorBtnBrush): 复选框/单选钮走空刷 (透明),
        // 嵌套 groupbox 走本 Frame 底色的实心刷。
        return vb6_CtlColorBtnBrush((HWND)lp, hwnd);
    }
    if (msg == WM_DESTROY) {
        if (orig) {
            RemovePropW(hwnd, L"VB6_GBox_OrigProc");
            SetWindowLongPtrW(hwnd, GWLP_WNDPROC, (LONG_PTR)orig);
        }
        return 0;
    }
    // 注: 这里**不要**把子控件的 WM_COMMAND 上转窗体。曾试过转一道来救
    // LVStyles 的 Check1_Click, 实测会与既有的窗体派发路径重叠 → 事件发两次
    // (btnfocus: BF-in=2/2、BF-both=N)。真因是 ListView 槽参数取 hWnd 未解引用
    // (见 cgen_expr_member_form_builtin.inc), 与本处无关。
    return orig ? CallWindowProcW(orig, hwnd, msg, wp, lp)
                : DefWindowProcW(hwnd, msg, wp, lp);
}

// ============================================================
// 控件创建
// ============================================================

/* b934: VB6 设计期 z-order —— .frm / .ctl 中先声明的控件在最上层.
   Win32 CreateWindowExW 恒把新子窗放在同父窗 Z-order 顶部, 直接按声明顺序创建会
   得到相反的叠放顺序 (Project1 的五块 RMenu PictureBox 全叠在同一位置, 于是后声明
   的面板盖在前面并发虚). 在 CreateControls / UserControl 设计子控件创建期间打开
   本开关, 每建一枚子窗就插到同父窗上一枚已建子窗之下 (直接调用 CreateWindowExW 的
   UC 宿主同样经 vb6_DeclZOrderNote 记一笔), 使先声明者恒居上.
   运行期 Controls.Add 不在该模式下, 仍保持「后加者在新/顶部」的既有语义. */
static int g_vb6_declZOrderDepth = 0;
void vb6_DeclZOrderBegin(void) { g_vb6_declZOrderDepth++; }
void vb6_DeclZOrderEnd(void) {
    if (g_vb6_declZOrderDepth > 0) g_vb6_declZOrderDepth--;
}
void vb6_DeclZOrderNote(void* hwndv) {
    if (g_vb6_declZOrderDepth <= 0) return;
    HWND hwnd = (HWND)hwndv;
    if (!hwnd || !IsWindow(hwnd)) return;
    HWND parent = GetParent(hwnd);
    if (!parent) return;
    /* 上一枚子窗记在父窗属性上, 父窗销毁时自然清掉; 若已失效则当首枚子窗处理. */
    HWND prev = (HWND)GetPropW(parent, L"VB6_DeclZOrderLastChild");
    if (prev && IsWindow(prev) && GetParent(prev) == parent) {
        SetWindowPos(hwnd, prev, 0, 0, 0, 0,
                     SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_NOOWNERZORDER);
    }
    SetPropW(parent, L"VB6_DeclZOrderLastChild", (HANDLE)hwnd);
}

void* vb6_CreateControl(const char* win32Class, const char* controlName,
    long style, long exStyle,
    int x, int y, int width, int height,
    int id, void* hParent, void* hInstance) {
    int px = vb6_TwipToX(x);
    int py = vb6_TwipToY(y);
    int pw = vb6_TwipToX(width);
    int ph = vb6_TwipToY(height);

    // Fix 190: 标准控件类名 (Button/Edit/Static/ListBox/ComboBox/ScrollBar) 在
    // CreateWindowExW 下会创建出**Unicode 版本**的控件 —— 这才是能正确显示
    // 中文/韩文/俄文的前提 (ANSI 版 ListBox 收到 SendMessageW(LB_ADDSTRING, 宽串)
    // 会把 UTF-16 当字节串读, 直接乱码/截断)。
    // 注意: 窗口类注册 (RegisterClassExW) 与窗口创建 (CreateWindowExW) 必须同为 W,
    // 混用会被系统当成 ANSI 窗口 (见 Fix 081l 的反面教训)。
    wchar_t wcls[128];
    vb6_u8ToWideBuf(win32Class, wcls, 128);
    wchar_t* wname = vb6_u8ToWideDup(controlName);

    /* 残差 #6(b): VB6 给每一枚子控件都立 WS_CLIPSIBLINGS（实测 TextBox
       style=0x540108C1、VScrollBar style=0x54010001 都含 0x04000000）。缺这一位时
       **下层**控件可以越过 z-order 画到上层兄弟的窗口区上：ucTreeView 的 Text1 与
       VScroll1 设计期就重叠 33px（TextBox 91 宽、VScrollBar 贴在它右侧），Text1 的
       白底于是把 z-order 更高的 VScrollBar 整块抹白（隐藏 Edit 后同一像素区立刻恢复
       成 VB6 的 960×240 + 63×255）。 */
    style |= WS_CLIPSIBLINGS;

    /* 残差 #7: VB6 的 ThunderRT6CommandButton 实测 style=0x54012000 —— 含
       **BS_MULTILINE(0x2000)**; C3 原生 BUTTON 此前是 0x54014000 (只有 BS_NOTIFY),
       缺这一位时系统把 caption 强制单行绘制 (ucTreeView 底部三枚长标题因此单行,
       bottomBar 区 diff 19.70%)。实测把 0x2000 现场补到已有按钮上并重绘, 系统
       立刻按**空格 word-wrap**、竖直居中 —— 断行结果与 VB6 逐枚一致
       (Tree Explorer / Corporate Hierarchy / Drag and Drop 两行, Menu / Tools /
       Contact  List 单行), 所以**不需要自绘 caption**。
       只补 push 型 (BS_TYPEMASK 0x0F = BS_PUSHBUTTON 0 / BS_DEFPUSHBUTTON 1):
       check/radio/group 的 0x2000 是另一层语义 (文字/图标换行), 不在这里动。 */
    if (_stricmp(win32Class, "BUTTON") == 0) {
        DWORD btnType = (DWORD)style & 0x0000000FL;
        if (btnType == BS_PUSHBUTTON || btnType == BS_DEFPUSHBUTTON)
            style |= 0x00002000L;   /* BS_MULTILINE (winuser.h) */
    }

    HWND hwnd = CreateWindowExW(
        (DWORD)exStyle,
        wcls,
        wname ? wname : L"",
        (DWORD)style,
        px, py, pw, ph,
        (HWND)hParent,
        (HMENU)(intptr_t)id,
        (HINSTANCE)hInstance,
        NULL
    );
    free(wname);
    if (hwnd) vb6_DeclZOrderNote(hwnd);

    /* 账 #163/#168：把**创建时**的 WS_TABSTOP 决定记在窗口属性上。运行期不能只看样式位 —— 
       BS_AUTORADIOBUTTON 那一族的 WS_TABSTOP 会被系统自己挪到「勾选那枚」身上（裸码探针
       `.build/cp2`：创建时两枚都不带，勾选那枚后来带着走），而 VB6 的 TabStop 是设计期属性、
       运行期不改 ⇒ 「谁是站」必须以创建时那一份为准。值写 1/2 而不是 1/0：
       SetPropW(…, 0) 等于删属性（账 #107 那一课）。 */
    if (hwnd) SetPropW(hwnd, L"VB6_TabStop", (HANDLE)(DWORD_PTR)((style & WS_TABSTOP) ? 1 : 2));

    /* VB6 Label 的默认底色 = 按钮面 (COLOR_BTNFACE, 240), 不是 STATIC 窗口类的
       类背景刷 COLOR_WINDOW (纯白)。VB6 里 Label 是轻量控件 (无 HWND, 由窗体直接
       绘制), 默认 BackColor = &H8000000F&; C3 落成真 STATIC 窗口后必须把这个默认值
       显式落到窗口属性上, 否则未写 BackColor 的 Label 只能听 DefWindowProcW 的类刷
       摆布 (父窗/容器 WndProc 的 CTLCOLOR 臂一旦不接管就是 255 白)。ucTreeView 里
       Label 恰好被容器臂兜住看似正常, 但那是巧合, 不是契约。
       PictureBox/Image 同为 STATIC 但带 SS_BITMAP(0x0E), 由 vb6_ImageSubclassProc
       自绘, 这里排除。显式写了 BackColor 的控件随后由设计期发射覆盖本值。 */
    if (hwnd && _stricmp(win32Class, "STATIC") == 0 && ((DWORD)style & 0x1FL) != 0x0EL) {
        vb6_SetControlBackColor(hwnd, (int)GetSysColor(COLOR_BTNFACE));
    }

    /* 账 #305 第299刀: hParent = 这枚控件 authored 的那一层容器 (窗体 / 窗体上的容器控件 /
       .ctl 的宿主窗口)。VB6 的几何单位跟的就是**这一层**, 运行期谁把 HWND 搬走都不改它,
       所以在这里留住 (窗体自己那发 hParent 为空 => 不戳)。嵌进 OCX 实例 Begin 块的那一族
       (.frm:33 ImageCombo1 / :44 Command4) 创建期的 hParent 是那枚 UC 的宿主窗口, 而它们的
       authored 容器按 298 读④ 是那扇窗体 ⇒ 交 vb6_GeomAuthoredOwner 跳过 UC 宿主层再戳。 */
    vb6_GeomOwnerStamp(hwnd, vb6_GeomAuthoredOwner(hParent));

    /* 账 #230: 设计期那四个数一起存进 VB 侧读数，**单位记成缇**。
       .frm 的 Left/Top/Width/Height 恒按缇写，与容器自己声明的 ScaleMode 无关 ——
       实证 tests/czUI-main/frmDemo.frm：那枚窗体写 `ScaleMode = 3  'Pixel`，同时写
       `ClientWidth = 6600` 与 `ScaleWidth = 440`（同一块客户区的两种单位），而子控件
       `Width = 6240` —— 按缇是 416 像素（占满 440 宽的客户区，对），按像素就是 6240
       像素（放不下）。⇒ 上面那句 vb6_TwipToX 的换算本来就是对的，这里只是把"按缇写进去
       的那个数"留住，别让它被像素量化重算掉（写 1007 读回 1005 那一格）。
       容器真是像素档时，读侧的档位闸对不上 ⇒ 自动回落投影，交回的就是像素数。 */
    if (hwnd) {
        vb6_GeomCacheWrite(hwnd, VB6_GEOM_LEFT, x, 1);
        vb6_GeomCacheWrite(hwnd, VB6_GEOM_TOP, y, 1);
        vb6_GeomCacheWrite(hwnd, VB6_GEOM_WIDTH, width, 1);
        vb6_GeomCacheWrite(hwnd, VB6_GEOM_HEIGHT, height, 1);
    }

    // 设置默认字体: VB6 子控件的 Font **默认取 ambient** —— 也就是创建那一刻父容器
    // (窗体 / Frame / PictureBox / UC 宿主) 已经落下的那份字体。父窗口有字体就按它的
    // LOGFONT 再 CreateFontIndirect 一份; 父窗口没有 (裸 Win32 容器 / 尚未落字体) 才
    // 退到 VB6 的 MS Sans Serif 8.25pt。
    // ⚠ 必须是"复制一份"而不是共享句柄, 理由见 vb6_Vb6DefaultGuiFont 上面那段:
    // vb6_SetControlFontFromLogFont 换字体时无条件 DeleteObject(旧句柄), 共享会被
    // 某个改 Font 的兄弟控件删掉, 其余控件随即拿着已销毁/被复用的句柄。
    // 设计期自带 `BeginProperty Font` 的控件由生成码随后覆写这一张。
    if (hwnd) {
        // Fix 181: 原先直接用 GetStockObject(DEFAULT_GUI_FONT) —— 现代 Windows 上
        // 那是 Segoe UI 9pt, 比 VB6 的 MS Sans Serif 8.25pt 宽, 控件标题被截字。
        HFONT hFont = NULL;
        HFONT hParentFont = hParent ? vb6_ControlFontStored((HWND)hParent) : NULL;
        if (!hParentFont && hParent) hParentFont = vb6_ControlFont((HWND)hParent);
        if (hParentFont) {
            LOGFONTW lfParent;
            if (GetObjectW(hParentFont, sizeof(lfParent), &lfParent) > 0)
                hFont = CreateFontIndirectW(&lfParent);
        }
        if (!hFont) hFont = vb6_Vb6DefaultGuiFont();
        if (!hFont) {
            hFont = CreateFontW(
                -11, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
                DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
                DEFAULT_QUALITY, FF_DONTCARE, L"Tahoma"
            );
        }
        SendMessage(hwnd, WM_SETFONT, (WPARAM)hFont, MAKELPARAM(FALSE, 0));
        /* 账 #305 第四百廿六刀 (blade-429): VB6_CtrlFontName prop 也要跟着传下来 ——
           vb6_SetControlFontFromLogFont 那一站存了 parent 的 VB6 语义 face 名, 但这条
           native 子控件创建路径**不走**那位主人 (它直接 CreateFontIndirect + WM_SETFONT,
           不经 SetControlFontFromLogFont, 避免旧句柄 Delete 逻辑), 因此 child 的
           VB6_CtrlFontName prop 得手工从 parent 复制。否则 vb6_GetControlFontName
           会退回读物理 HFONT 的 lfFaceName = "Tahoma", 与 VB6 语义的 "MS Sans Serif"
           不一致, dcsurf FR01 断言会红。
           ⚠ 创建时序: vb6_CreateFormWindowB 在 WM_CREATE (CreateWindowExW 内同步) 里
             触发 vb6_form_create_DcForm 建子控件, 而 vb6_UC_ApplyFontToWindow 要到
             CreateWindowExW **返回之后**才在 vb6forms.c:547 那一句跑 —— 也就是子控件
             创建的那一刻, 父窗的 VB6_CtrlFontName prop **还没设**。因此当 parent 那一格
             为空 (native 子控件在 form 顶层落字前) 时, 我们退回 VB6 的默认档:
             "MS Sans Serif" (与参考机 vb6_Vb6DefaultGuiFont 那格的 VB6 语义一致)。 */
        if (hParent) {
            BSTR parentName = (BSTR)GetPropW((HWND)hParent, L"VB6_CtrlFontName");
            if (parentName) {
                BSTR oldChildName = (BSTR)RemovePropW((HWND)hwnd, L"VB6_CtrlFontName");
                if (oldChildName) SysFreeString(oldChildName);
                SetPropW((HWND)hwnd, L"VB6_CtrlFontName", (HANDLE)SysAllocString(parentName));
            } else {
                /* parent 还没落字体 (顶层 form 在 UC_ApplyFontToWindow 之前) ——
                   退回 VB6 默认档 "MS Sans Serif" 作为语义面。 */
                BSTR oldChildName = (BSTR)RemovePropW((HWND)hwnd, L"VB6_CtrlFontName");
                if (oldChildName) SysFreeString(oldChildName);
                SetPropW((HWND)hwnd, L"VB6_CtrlFontName", (HANDLE)SysAllocString(L"MS Sans Serif"));
            }
        }
        // 账 #204: 发出去还要**存下来**。STATIC / BUTTON 这一类窗口不答 `WM_GETFONT`（#200 探针钉的），
        // 只发不存 ⇒ 从没被写过字体的控件在 `vb6_ControlFont` 那一处两问皆空：`.FontName` 读空串、
        // `.FontSize` 读 0、`FontPixelHeight` 读 0、`TextHeight` 按 DC 默认字体给 16（VB6 该是 MS Sans
        // Serif 8.25pt 的那个数）。存了之后 setter 换字体时也才找得到"上一张是我们造的"那张去删。
        vb6_ControlFontStore(hwnd, hFont);

        // 账 #305 第三百五刀: 这里原本对所有 BUTTON 调 Fix 163-extlist 的
        // vb6_DisableControlTheme (SetWindowTheme(hwnd,L"",L""))。已撤, 理由见上面那段:
        // 参考 ComCtlsDemo 带 v6 清单 ⇒ 它的按钮是主题外观, 关样式反而逐像素不同。
        // 主题与否交给进程激活上下文决定 (= 与 VB6 同一口径), 控件层不替它作决定。
        // Fix 162d-extlist: groupbox 的子类化 WM_ERASEBKGND 保留 —— 主题版 groupbox
        // 内部同样要求"透出父窗底色", 这条填充与主题/经典两档都不冲突。
        if (((style & 0x0000000FL) == 0x7L) && _stricmp(win32Class, "BUTTON") == 0) {
            if (!GetPropW(hwnd, L"VB6_GBox_OrigProc")) {
                WNDPROC gOrig = (WNDPROC)SetWindowLongPtrW(hwnd, GWLP_WNDPROC,
                                                           (LONG_PTR)vb6_GroupBoxSubclassProc);
                if (gOrig) SetPropW(hwnd, L"VB6_GBox_OrigProc", (HANDLE)gOrig);
            }
        }

        /* Fix 145: ComboBox 下拉列表高度.
         * Win32 的 ComboBox 窗口高度 = 显示行 + 下拉列表高度; 而 .frm 里
         * ComboBox.Height 只是**显示区**的一行高度 (VB6 语义: 下拉部分由系统
         * 默认项数决定). 直接拿 .frm 高度当窗口高度会让下拉区 ≈ 0 —
         * 实测下拉弹出窗口只有 2px, 用户拉开只看到第一项.
         * 这里补足到 VB6 的观感: 下拉约显示 9~10 项 (VB6 ThunderRT6ComboBox
         * 实测下拉区 114px; 本机 itemH=12px → 10 项 ≈ 120px). */
        if (_stricmp(win32Class, "COMBOBOX") == 0) {
            int itemH = (int)SendMessage(hwnd, CB_GETITEMHEIGHT, 0, 0);
            if (itemH <= 0) itemH = (int)SendMessage(hwnd, CB_GETITEMHEIGHT, (WPARAM)-1, 0);
            if (itemH <= 0) itemH = 16;
            int listPx = ph - itemH;              /* .frm 高度里减去一行 = 下拉区 */
            if (listPx < itemH * 4) listPx = itemH * 10;  /* 不足则用 VB6 观感项数 */
            SetWindowPos(hwnd, NULL, 0, 0, pw, itemH + listPx,
                         SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE);
            if (GetEnvironmentVariableW(L"C3_OCX_TRACE", NULL, 0) > 0) {
                RECT rr; GetWindowRect(hwnd, &rr);
                fprintf(stderr, "[C3_FIX] ComboBox itemH=%d frmH(px)=%d setH=%d actualH=%d\n",
                        itemH, ph, itemH + listPx, (int)(rr.bottom - rr.top));
            }
        }

        // Fix 187: PictureBox/Image = STATIC+SS_BITMAP, 由 RTL 自绘接管
        // (vb6_ImageSubclassProc: 先按 VB6_BackColor 属性填背景, 再画 Picture)。
        // 此前无图 PictureBox 是裸 SS_BITMAP STATIC — 无文字 STATIC 的
        // WM_CTLCOLORSTATIC 擦背景路径可走, BackColor 写了没人消费
        // (Test.exe 颜色对话框 OK 后色块不变色的第三层根因)。
        // 生成器对 PictureBox/Image 固定发 SS_BITMAP(0x0E), 用它识别;
        // Label 是 SS_LEFT|SS_NOTIFY 不含该位, 不受影响。
        if (_stricmp(win32Class, "STATIC") == 0
            && ((style & 0x0000000FL) == 0x0000000EL)) {  // SS_BITMAP
            vb6_InstallImageSubclass(hwnd);
        }

        /* 残差 #6: VB6 的 VScrollBar/HScrollBar 是自绘的 ThunderRT6*ScrollBar（240 底 +
           左边 1px 白 + 中线 1px 白，实测 6 枚 33x31 全等）。原生 SCROLLBAR 在 33x31 时
           连箭头都放不下（@120dpi 两根竖箭头要 2x21=42px > 31px）⇒ 只擦背景、
           类背景刷 COLOR_SCROLLBAR 是纯白 ⇒ 整块 1023px 纯白。这里接管绘制。 */
        if (_stricmp(win32Class, "SCROLLBAR") == 0) {
            vb6_InstallScrollBarSubclass(hwnd);
        }

        /* 残差 #6 的真根因: VB6 的 .frm 里"先列出的控件在 z-order 最上"（实测 Picture3
           下先列 VScroll1、再 Text1 ⇒ 运行时 VScrollBar 盖住 TextBox 右侧 33px）。
           C3 以前直接 CreateWindowExW，每建一枚就插到兄弟 z-order 顶部 ⇒ 整个顺序
           反过来：Text1 的白底把 VScroll1 整块盖掉（同一像素区把 Edit 隐藏后立刻
           变成 VB6 的 960×240 + 63×255，可见控件本身画得对，是被盖住了）。
           设计期逐枚灌入时把新控件落到兄弟 z-order 底部，等价于 VB6 的顺序。 */
        if (vb6_Form_IsLoading(hwnd)) {
            SetWindowPos((HWND)hwnd, HWND_BOTTOM, 0, 0, 0, 0,
                         SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
        }
    }

    return (void*)hwnd;
}

int vb6_NextControlId(void) {
    return g_nextControlId++;
}

void vb6_ResetControlId(void) {
    g_nextControlId = 100;
}

// ============================================================
// Timer管理
// ============================================================

// winmm 按需取（同一进程只载一次）。精度那一档的关键：SetTimer 的粒度地板是系统计时
// 周期(~15.6 ms)，实测 Interval=20 只能拿到 ~34.5 ms/tick；winmm 的 timeSetEvent 配
// wResolution=1 是 ms 级。winmm 只经 LoadLibrary + GetProcAddress 取（照 GDI+ /
// comdlg32 那两条例子）=> 不新增 import lib；取不到就退回 SetTimer，功能不变、只是粗。
// WIN32_LEAN_AND_MEAN 把 mmsystem.h 挡在外面了，所以常量按本文件既有的"固定数值"写法自带
typedef UINT (WINAPI *vb6_pfnTimeSetEvent)(UINT, UINT, void (CALLBACK*)(UINT, UINT, DWORD, DWORD, DWORD), DWORD, DWORD);
typedef UINT (WINAPI *vb6_pfnTimeKillEvent)(UINT);
static vb6_pfnTimeSetEvent  vb6_pTimeSetEvent  = NULL;
static vb6_pfnTimeKillEvent vb6_pTimeKillEvent = NULL;
static int vb6_mmProbed = 0;

static void vb6_MmProbe(void) {
    if (vb6_mmProbed) return;
    vb6_mmProbed = 1;
    HMODULE h = LoadLibraryW(L"winmm.dll");
    if (!h) return;
    vb6_pTimeSetEvent  = (vb6_pfnTimeSetEvent)(void*)GetProcAddress(h, "timeSetEvent");
    vb6_pTimeKillEvent = (vb6_pfnTimeKillEvent)(void*)GetProcAddress(h, "timeKillEvent");
}

static struct vb6_TimerSlot* vb6_SlotById(int id) {
    for (int i = 0; i < g_timerCount; i++)
        if (g_timerTable[i].timerId == id) return &g_timerTable[i];
    return NULL;
}

// winmm 的回调跑在它自己的线程上，**不能**直接调 VB 的事件处理函数（生成代码里那个
// 事件体属于 UI 线程）。所以只把到期事件投回派发窗，仍走原来的
// case WM_TIMER -> vb6_DispatchTimer。
//
// ⚠ Fix <c3-menu3d-click>: 这条路现在**只是兜底**（派发窗无效时才走），正常运行走
// Win32 的 SetTimer —— 原因见 vb6_TimerStart 里的长注释：自己 PostMessage 出去的
// WM_TIMER 是一条**真实待处理消息**，会长期占住线程队列，把硬件输入（鼠标/键盘）
// 顶到后面去甚至饿死。这条路保留 posted 合并 (Win32 的"同一计时器至多一条待处理"
// 不变式) 只是为了兜底时症状不至于无限恶化：投递成功到派发之间不再重复投递。
static void CALLBACK vb6_MmThunk(UINT mmCssId, UINT msg, DWORD user, DWORD dw1, DWORD dw2) {
    (void)mmCssId; (void)msg; (void)dw1; (void)dw2;
    struct vb6_TimerSlot* e = vb6_SlotById((int)user);
    if (!e || !e->running) return;
    if (InterlockedExchange(&e->posted, 1) == 0) {
        PostMessageW(e->hwnd, WM_TIMER, (WPARAM)e->timerId, 0);
    }
}

static void vb6_TimerStop(struct vb6_TimerSlot* e) {
    if (!e->running) return;
    if (e->useMm) {
        if (vb6_pTimeKillEvent) vb6_pTimeKillEvent(e->mmId);
        e->mmId = 0; e->useMm = 0;
    } else {
        KillTimer(e->hwnd, (UINT_PTR)e->timerId);
    }
    e->running = 0;
    InterlockedExchange(&e->posted, 0);  // Fix <c3-menu3d-click>: 停了就不再持有"已投递"名额
}

static void vb6_TimerStart(struct vb6_TimerSlot* e) {
    // VB6 语义: Interval 合法 1..65535，0 = 停止
    if (e->running || e->period == 0 || e->period > 65535) return;
    InterlockedExchange(&e->posted, 0);
    // Fix <c3-menu3d-click>: **必须用 Win32 的 SetTimer**，不要自己 PostMessage 一条
    // WM_TIMER 去"顶掉 15.6 ms 的地板"。
    //
    // 为什么：SetTimer 的 WM_TIMER 是**低优先级合成消息** —— 它不占队列槽位，只在
    // "线程队列里没有别的消息"时才被合成出来，同一枚计时器任意时刻至多一条待处理。
    // 这正是 VB6 Timer 控件的实现（VB6 内部就是 SetTimer），所以计时器再密也**不会**
    // 影响真实输入。
    //
    // 一旦改成 winmm + PostMessageW 自发 WM_TIMER，这条性质就没了：投递出去的是一条
    // **真实待处理消息**，会一直占着队列。只要队列里长期有待处理的投递消息，硬件输入
    // (鼠标/键盘) 就永远轮不到 —— 实测 3DMenu: Timer_Menu.Interval=10 而一拍里要做
    // Me.Cls + 10 枚图标各一次 SetWindowPos 与透明贴图，投递速率长期 ≥ 消费速率，于是
    // 点下鼠标后 WM_LBUTTONUP 几秒都取不到（trace 里只剩 WM_TIMER，连 WM_MOUSEMOVE
    // 都没有），Form_MouseUp 不执行 ⇒ MRemote.Pressed 永远为 True ⇒
    // Timer_Menu_Timer 里的 TitoloTrasparente / Timer_Shift.Enabled=True 全被跳过
    // ⇒ 红色标题不再重画、逐帧动画停住，看上去就是"点一下标题消失、窗体卡住、不随
    // 点击变换"。而 VB6 编译的同代码一切正常（因为它走 SetTimer）。改用 SetTimer 后
    // 既不占队列，也**不需要** posted 合并（系统自带这条不变式）。
    if (e->hwnd && IsWindow(e->hwnd)) {
        UINT elapse = e->period;
        // 系统地板 (USER_TIMER_MINIMUM = 10ms)，与 VB6 一致：VB6 的 Interval<10 也是这个值
        if (elapse < USER_TIMER_MINIMUM) elapse = USER_TIMER_MINIMUM;
        if (SetTimer(e->hwnd, (UINT_PTR)e->timerId, elapse, NULL)) {
            e->running = 1; e->useMm = 0; return;
        }
    }
    // 兜底 (派发窗无效 / SetTimer 失败): 仍退回 winmm，见 vb6_MmThunk 的说明
    vb6_MmProbe();
    if (vb6_pTimeSetEvent) {
        UINT id = vb6_pTimeSetEvent(e->period, 1, vb6_MmThunk, (DWORD)e->timerId, TIME_PERIODIC);
        if (id != 0) { e->mmId = id; e->useMm = 1; e->running = 1; return; }
    }
    if (e->hwnd && IsWindow(e->hwnd) && SetTimer(e->hwnd, (UINT_PTR)e->timerId, e->period, NULL)) {
        e->running = 1;
    }
}

// 挂一枚计时器。owner = 派发窗（窗体），key = Timer 控件自己的不可见句柄 ——
// 有了 key，运行期 `Timer1.Enabled = True` / `Timer1.Interval = 100` 才找得回这一格。
void vb6_TimerAttach(void* owner, void* key, int period, void* callback, int enabled) {
    if (g_timerCount >= VB6_MAX_TIMERS) return;
    if (period < 0) period = 0;
    if (period > 65535) period = 65535;
    struct vb6_TimerSlot* e = &g_timerTable[g_timerCount];
    g_timerCount++;
    e->timerId = g_nextTimerId++;
    e->hwnd = (HWND)owner;
    e->key = (HWND)key;
    e->callback = (vb6_TimerCallback)callback;
    e->period = (UINT)period;
    e->running = 0; e->useMm = 0; e->mmId = 0; e->posted = 0;
    if (enabled) vb6_TimerStart(e);
}

// 运行期 Enabled（VB6 的 True 是 -1，别处传来的是非零值）
void vb6_TimerSetEnabled(void* key, int enabled) {
    for (int i = 0; i < g_timerCount; i++) {
        struct vb6_TimerSlot* e = &g_timerTable[i];
        if (e->key == (HWND)key) {
            
            if (enabled) vb6_TimerStart(e); else vb6_TimerStop(e);
            return;
        }
    }
    
}

// 运行期 Interval：改了立刻按新周期重排（VB6 就是这个行为，不是"下一轮才生效"）
void vb6_TimerSetPeriod(void* key, int period) {
    if (period < 0) period = 0;
    if (period > 65535) period = 65535;
    for (int i = 0; i < g_timerCount; i++) {
        struct vb6_TimerSlot* e = &g_timerTable[i];
        if (e->key == (HWND)key) {
            int was = e->running;
            vb6_TimerStop(e);
            e->period = (UINT)period;
            if (was) vb6_TimerStart(e);
            return;
        }
    }
    
}

// 兼容旧入口：没有身份窗时派发窗自己当身份，建完即启。
int vb6_SetTimer(void* hwnd, int interval, void* callback) {
    if (g_timerCount >= VB6_MAX_TIMERS) return -1;
    int id = g_nextTimerId++;
    struct vb6_TimerSlot* e = &g_timerTable[g_timerCount];
    g_timerCount++;
    e->timerId = id; e->hwnd = (HWND)hwnd; e->key = (HWND)hwnd;
    e->callback = (vb6_TimerCallback)callback;
    e->period = (UINT)(interval > 65535 ? 65535 : (interval < 0 ? 0 : interval));
    e->running = 0; e->useMm = 0; e->mmId = 0; e->posted = 0;
    vb6_TimerStart(e);
    return id;
}

void vb6_KillTimer(int timerId) {
    for (int i = 0; i < g_timerCount; i++) {
        if (g_timerTable[i].timerId == timerId) {
            vb6_TimerStop(&g_timerTable[i]);
            g_timerTable[i] = g_timerTable[g_timerCount - 1];
            g_timerCount--;
            break;
        }
    }
}

// P24-Timer: WndProc中分发WM_TIMER (替代消息循环拦截)
void vb6_DispatchTimer(int timerId) {
    // Fix <c3-menu3d>: VB6 的 Timer 事件过程**不可重入**。
    // 过程还在执行时 (哪怕它自己调了 DoEvents 让出), 同一枚 Timer 的下一拍必须排队等
    // —— VB6 不会在 Timer_Menu_Timer 还没返回时就再投一次 WM_TIMER 给它。
    // 缺这条守卫时 3DMenu 是这样坏的: Timer_Menu_Timer → RuotaMenu(True) → 画标题 →
    // WaitKeyMenu 在 `Do While KeyPress=0: DoEvents: Loop` 里等按键, DoEvents 把
    // WM_TIMER 也泵了进来 ⇒ Timer_Menu_Timer 重进, RuotaMenu 开头那句 Me.Cls 无条件
    // 清掉整张记忆位图; 而重进后 Rotazione 已偏离目标角, RuotaMenu 恒返回 False,
    // 于是 `If RuotaMenu = True` 里的 TitoloTrasparente 再也补不回来 —— 实测 4 秒里
    // Cls 跑了 182 次、标题只画了 1 次, 红色标题永远不上屏 (参考图有标题)。
    // 顺带这也是"卡"的一半: 本该等按键的空转期在做整屏 Cls + 10 枚图标重合成。
    for (int i = 0; i < g_timerCount; i++) {
        if (g_timerTable[i].timerId == timerId) {
            // Fix <c3-menu3d-click>: 这条 WM_TIMER 已经从队列里取走了, 立刻把"已投递"
            // 名额还回去, 下一拍才投得出来 (见 vb6_MmThunk 的合并说明)。
            InterlockedExchange(&g_timerTable[i].posted, 0);
            // 已 Enabled=False / 已 Detach 的计时器: 队列里那条迟到的 WM_TIMER 不再回调
            // (Win32 KillTimer 本来就会丢掉待处理的那条, VB6 同理)。
            if (!g_timerTable[i].running) return;
            if (g_timerTable[i].callback) {
                if (g_timerTable[i].inCallback) {   // 上一拍还没返回 → 丢弃这一拍
                    return;
                }
                g_timerTable[i].inCallback = 1;
                g_timerTable[i].callback();
                g_timerTable[i].inCallback = 0;
            }
            break;
        }
    }
}

// ============================================================
// Sub Main 驻留判据 (Fix 167)
// ============================================================
// VB6 语义: `Sub Main` 返回后进程**不退出**, 运行时继续泵消息, 直到所有窗体关闭
// (或显式 End)。此前 codegen 的 Sub Main 入口模板调完 Main 直接 vb6_Exit()+return,
// 于是 `Load` 出 modeless 窗体的工程一返回就干净退出 (退出码 0) —— 表现为
// "窗口闪一下就没了", VBFlexGridDemo 正是如此。
// 判据用"本线程有没有可见窗口", 而不是另建窗体注册表: 窗体是本 RTL 在
// vb6_CreateFormWindowB 里以 RegisterClass("VB6_Form_<X>") 建的普通窗口, 归本线程所有;
// 而 `App.PrevInstance` 那一支 (激活前一个实例后返回) 只操作**别的进程**的 hwnd,
// 本线程没有窗口 → 不会误驻留。纯 .bas 控制台工程同样没有可见窗口 → 不受影响。
static BOOL CALLBACK vb6_EnumAnyVisibleWindow(HWND hwnd, LPARAM lParam) {
    if (IsWindowVisible(hwnd)) { *(int*)lParam = 1; return FALSE; }
    return TRUE;
}

int vb6_AnyThreadWindowVisible(void) {
    int found = 0;
    EnumThreadWindows(GetCurrentThreadId(), vb6_EnumAnyVisibleWindow, (LPARAM)&found);
    if (GetEnvironmentVariableA("C3_COM_TRACE", NULL, 0) > 0) {
        fprintf(stderr, "[C3_FSM] AnyThreadWindowVisible=%d tid=%lu\n",
                found, (unsigned long)GetCurrentThreadId());
        fflush(stderr);
    }
    return found;
}

// ============================================================
// 消息循环
// ============================================================

// b732 (第三十一刀): 长跳转跨过了事件处理器的**收尾** ⇒ RTL 里「回调正在执行」这类
//   守卫会**留在脏状态**。
//   实测 (b732 夹具, 主泵那一层): Timer 的 inCallback 置 1 之后, 复位那一行
//   (`inCallback = 0`) 被 longjmp 跨过去了 ⇒ 之后**每一拍** Timer 都被当成
//   「上一拍还没返回」丢弃 ⇒ 计时器再也不响 (进程活着, 但什么都不发生 —— 实测
//   stdout 停在 B732-MAIN-RAISE, 泵在空转 30 秒被超时杀掉)。
//   ⇒ 宿主接住之后必须把这些守卫擦干净。单线程 ⇒ 此刻不可能真有别的回调在跑
//   ⇒ 全部清零是对的。
//   审计口径 (b732): 全 RTL 只有这一处防重入守卫 (grep inCallback 只有 Timer 这一族);
//   事件处理器自身的 On Error 帧由 vb6_err_unwind_to_depth 负责回退 (宿主接住时)。
static void vb6_ResetDispatchGuards(void) {
    for (int i = 0; i < g_timerCount; i++) g_timerTable[i].inCallback = 0;
}

int vb6_MessageLoop(void) {
    MSG msg;
    // czUI fix: 消息循环启动后设计器 Timer 才允许触发 (VB6 语义: Timer 事件
    // 排队等消息循环; 否则处理器在 Form_Load 前对未就绪实例运行 → AV)
    extern int vb6_uc_timersStarted;  // czUI fix (定义在 vb6forms_uc.c)
    vb6_uc_timersStarted = 1;
    extern void vb6_Forms_LoopDepth(int delta);   // Fix 188 (定义在 vb6rtl_system.c)
    /* C30-9: 「卸载过、且此刻一个窗体不剩」的判据。以前这一判据是 Unregister 当场
     * PostQuitMessage，而 quit 投出去就撤不回 —— `Unload Me` 紧跟 `Main.Show` 的登录
     * 转场会被判死 (退出码 0、主窗体刚建完就没了)。现在改成泵顶每轮重问。 */
    extern int vb6_Forms_QuitPending(void);
    vb6_Forms_LoopDepth(1);
    if (GetEnvironmentVariableA("C3_COM_TRACE", NULL, 0) > 0) {
        fprintf(stderr, "[C3_FSM] MessageLoop enter\n"); fflush(stderr);
    }
    // P20-44: OLE 拖放无头联测 —— 环境变量在时, **处理完第一条消息之后**给每个
    // 已注册目标发一次 DragEnter+Drop, 文本 "OLE-TEST-DROP"。
    // DoDragDrop 是模态循环, 无头环境没法真拖, 只能这样驱动目标侧的事件链。
    // **必须在消息循环内 fire**: OLEDropMode 的 Register 发生在延迟的 Form_Load
    // (PostMessage 0x7FF0) 里, 循环前 g_targetCount 还是 0, 什么都 fire 不到 (实测踩过)。
    {
        // b732 (第三十一刀): 宿主落点 —— **未处理错误不再直接打死宿主进程**。
        //   两个 raise 尾巴报完消息之后会 longjmp 回这里 (vb6_host_err_jump),
        //   由这一层决定「继续」还是「结束」(默认继续; C3_HOST_ERR_VB6=1 ⇒ 照 VB6 结束)。
        //   落点必须**在泵自己的帧里** setjmp: 辅助函数里 setjmp 再返回是不成的
        //   (那一帧早被后续调用踩掉了, longjmp 回去读到的是垃圾)。
        //   跨 longjmp 存活的局部量一律要 volatile (C 标准 7.13.2.1: setjmp 与 longjmp
        //   之间被改过的非 volatile 自动变量, longjmp 之后是不确定的)。
        extern jmp_buf* vb6_host_err_begin(void);
        extern void    vb6_host_err_end(void);
        extern int     vb6_host_err_take(int32_t errNum);
        extern int32_t vb6_ErrNumber(void);
        jmp_buf* volatile hostLanding = vb6_host_err_begin();
        wchar_t oleFlag44[8] = { 0 };
        volatile int oleFired44 = 0;
        if (GetEnvironmentVariableW(L"C3_OLEDDB_TEST", oleFlag44, 8) > 0) {
            extern void vb6_oleDD_FireTestDropAtRegistered(void);
            while (!vb6_Forms_QuitPending() && GetMessage(&msg, NULL, 0, 0)) {
                if (hostLanding && setjmp(*hostLanding) != 0) {
                    int32_t hErr = vb6_ErrNumber();
                    vb6_ResetDispatchGuards();   /* b732: 擦掉被 longjmp 跨过去的收尾状态 */
                    if (GetEnvironmentVariableA("C3_ERR_TRACE", NULL, 0) > 0) {
                        fprintf(stderr, "[C3_ERR_TRACE] pump caught err=%d\n", (int)hErr);
                        fflush(stderr);
                    }
                    if (vb6_host_err_take(hErr)) {
                        if (hostLanding) vb6_host_err_end();
                        ExitProcess((UINT)hErr);
                    }
                    ZeroMemory(&msg, sizeof(msg));   /* longjmp 后 msg 不确定 */
                    if (GetEnvironmentVariableA("C3_ERR_TRACE", NULL, 0) > 0) {
                        fprintf(stderr, "[C3_ERR_TRACE] pump loop continue\n");
                        fflush(stderr);
                    }
                    continue;   /* 落点继续在位 (下一轮重新 setjmp) */
                }
                if (GetEnvironmentVariableA("C3_MSG_TRACE", NULL, 0) > 0) {
                    fprintf(stderr, "[C3_MSG] hwnd=%p msg=0x%04X\n",
                            (void*)msg.hwnd, (unsigned)msg.message);
                    fflush(stderr);
                }
                TranslateMessage(&msg);
                DispatchMessage(&msg);
                if (!oleFired44) {
                    oleFired44 = 1;
                    vb6_oleDD_FireTestDropAtRegistered();
                }
            }
        } else {
            // 账 #83(b)：主泵也要走对话框式键盘导航，否则**普通（非模态）窗体按 Tab 不动**。
            // 模态那条循环本来就走了（`vb6_ShowForm` 里 `IsDialogMessageW`），实测在那儿
            // VK_TAB 真跳格（029 的「C29-FS-a 之后一测」），差的只有这一条泵。
            // 落点是 `GetActiveWindow()` —— Tab 是给"用户正在打字的那枚窗体"用的，
            // 拿 msg.hwnd 当对话框会把子控件句柄当容器传进去，找不着下一站。
            // 与模态那条同一个开关 `C3_OCX_NO_DLGMSG=1` 关掉：`IsDialogMessage` 会
            // **吞掉**它处理的那条按键消息，所以 `_KeyDown`/`_KeyPress` 里想看见 VK_TAB 的
            // 用法会被这一刀改变行为（存量实测：语料里 0 处这么写）。
            int useDlgMsgMain = (GetEnvironmentVariableW(L"C3_OCX_NO_DLGMSG", NULL, 0) <= 0);
            /* 账 #163/#168：VK_TAB 由自研导航器接管（关掉 = C3_OCX_NO_TABNAV=1，退回旧行为做 A/B）。 */
            int useTabNavMain = (GetEnvironmentVariableW(L"C3_OCX_NO_TABNAV", NULL, 0) <= 0);
            while (!vb6_Forms_QuitPending() && GetMessage(&msg, NULL, 0, 0)) {
                if (hostLanding && setjmp(*hostLanding) != 0) {
                    int32_t hErr = vb6_ErrNumber();
                    vb6_ResetDispatchGuards();   /* b732: 擦掉被 longjmp 跨过去的收尾状态 */
                    if (GetEnvironmentVariableA("C3_ERR_TRACE", NULL, 0) > 0) {
                        fprintf(stderr, "[C3_ERR_TRACE] pump caught err=%d\n", (int)hErr);
                        fflush(stderr);
                    }
                    if (vb6_host_err_take(hErr)) {
                        if (hostLanding) vb6_host_err_end();
                        ExitProcess((UINT)hErr);
                    }
                    ZeroMemory(&msg, sizeof(msg));   /* longjmp 后 msg 不确定 */
                    if (GetEnvironmentVariableA("C3_ERR_TRACE", NULL, 0) > 0) {
                        fprintf(stderr, "[C3_ERR_TRACE] pump loop continue\n");
                        fflush(stderr);
                    }
                    continue;   /* 落点继续在位 (下一轮重新 setjmp) */
                }
                // P24-Timer: WM_TIMER现在由WndProc分发, 消息循环不再拦截
                if (useTabNavMain && vb6_TabNavKey(&msg)) continue;
                // 账 #83(b)：主泵也接管对话框式键盘导航
                HWND act = useDlgMsgMain ? GetActiveWindow() : NULL;
                /* b915: 只在键盘消息上跑 IsDialogMessage —— 此前把线程级 WM_TIMER
                 * (hwnd=NULL, lParam=回调) 也喂进去，被返回 TRUE 吞掉，vkTimer 的
                 * 进度条定时器永远收不到 tick。 */
                int isDlgKey = (msg.message >= WM_KEYFIRST && msg.message <= WM_KEYLAST);
                if (!act || !isDlgKey || !msg.hwnd || !IsDialogMessageW(act, &msg)) {
                    TranslateMessage(&msg);
                    DispatchMessage(&msg);
                }
            }
        }
        if (hostLanding) vb6_host_err_end();
    }
    /* 泵因退出挂起而结束时 msg 没被赋值过 —— 不可把栈上垃圾当退出码交回去。 */
    if (vb6_Forms_QuitPending()) { msg.message = WM_QUIT; msg.wParam = 0; }
    vb6_Forms_LoopDepth(-1);   // Fix 188
    if (GetEnvironmentVariableW(L"C3_OCX_TRACE", NULL, 0) > 0)
        fprintf(stderr, "[C3_MODAL] 主消息循环结束: msg=0x%04X hwnd=%p\n",
                msg.message, (void*)msg.hwnd);
    return (int)msg.wParam;
}

// 259: WM_QUIT 全进程只有一份，谁把它抽出来谁就负责把它投回去。
// 最后一个窗体卸载时 vb6_Forms_Unregister 投的那条 quit，若被内层泵（DoEvents / 模态 Show）
// 抽走，外层主循环再也等不到退出信号 ⇒ 窗口一个不剩、进程驻留（实测：CI 饿机器上
// combofocus_x86 跑满 60s 不退，判据全打完、CPU 62ms；本地用“在 DoEvents 里把最后一个窗体卸掉”
// 那个形状写的确定性探针 6/6 挂。原本循环体里那行 "WM_QUIT 模态循环结束" 的 trace 是死码：
// GetMessage 取到 quit 时返回 0，循环直接结束，从来不会把它送进循环体。
//
// 账 <3DMenu-close> 2026-10-08: "投回去" 是有**隐含前提**的 —— 调用者最终一定会回到一个
// GetMessage 泵。259 只覆盖了「内层泵把 quit 抄走、随后**返回**给外层泵」这一种形状；
// 用户代码里的**忙等**不满足前提，投回去等于没投：
//     Do While MRemote.KeyPress = 0 : DoEvents : Loop      (3DMenu 的 WaitKeyMenu)
// 它没有 GetMessage。quit 被同一圈循环反复抽到 → 循环条件永远为真 → 窗早关了、进程却挂在
// 一个 ~100 Hz 的 DoEvents 空转上（实测：关窗后 4 s 内烧掉 0.33–0.66 s 单核 CPU，窗口 0 个；
// 残留进程还占着 exe，下一次构建直接 LNK1104）。
// VB6 语义是「最后一个窗体卸载 ⇒ 程序结束」，**哪怕此刻正停在 DoEvents 忙等里**（3DMenu 在
// VB6 下关窗就是立即退出）。判据：同一条 quit 被抽到**第二次** = 没有任何一个泵在等它 =
// 由 DoEvents 自己结束进程。只抽到一次就 break 的老路径原样保留：appqquit 那种「内层泵抽走
// quit 后控制权还给外层 GetMessage 泵」的形状仍然只抽到一次，不受影响。
// 回归开关：C3_NO_QUIT_IN_DOEVENTS=1 退回 259 的纯投递行为（A/B 用）。
static int g_quitReposts = 0;   // 账 <3DMenu-close>: quit 被投回去的次数

static int vb6_RePostQuitIfTaken(const MSG* m) {
    if (!m || m->message != WM_QUIT) return 0;
    PostQuitMessage((int)m->wParam);
    return ++g_quitReposts;   // 1 = 第一次还给最外层泵; >=2 = 它又回来了, 没有泵在等它
}

int vb6_DoEvents(void) {
    MSG msg;
    int count = 0;
    /* b882: 连续短突发 DoEvents（逐行渲染、逐像素进度泵等）不能每次空队列都固定睡 15.6ms；
     * CompositionNodes 渲染全部约 3000 次 DoEvents 因此耗 47s。
     * 但纯 SwitchToThread 空转时 5001 次轮询会在 ~0.5s 内烧完，XMLHTTP 等异步完成的
     * 外网请求还没回来就被 polls>5000 判超时（urlpic_net）。阈值取 4096：CompositionNodes
     * 渲染全部约 3000 次仍全走快路径，5001 次紧轮询则在后段恢复 10ms 等待等外部完成。 */
    static int idleStreak = 0;
    const int idleThreshold = 4096;
    while (PeekMessage(&msg, NULL, 0, 0, PM_REMOVE)) {
        // 259: 抽到 quit 就投回去并停泵 —— 这条 quit 是给最外层主循环的退出信号。
        if (msg.message == WM_QUIT) {
            if (vb6_RePostQuitIfTaken(&msg) >= 2) {
                // 账 <3DMenu-close>: 第二次抽到 ⇒ 调用者不回泵 (忙等) ⇒ 程序结束。
                extern void vb6_End(void);   // vb6rtl.c; 跑 vb6_Exit() 后 exit(), 不返回
                static int noQuitExit = -1;
                if (noQuitExit < 0)
                    noQuitExit = (GetEnvironmentVariableW(L"C3_NO_QUIT_IN_DOEVENTS", NULL, 0) > 0);
                if (!noQuitExit) vb6_End();
            }
            break;
        }
        // P24-Timer: WM_TIMER现在由WndProc分发, DoEvents不再拦截
        TranslateMessage(&msg);
        DispatchMessage(&msg);
        count++;
        // 安全限制: 防止无限循环 (VB6 DoEvents行为: 处理完就返回)
        if (count > 1000) break;
    }
    if (count == 0) {
        idleStreak++;
        if (idleStreak > idleThreshold) {
            // 真正空转忙等：10ms 节流（队列有消息立即醒），避免 WaitKeyMenu 等循环把核打满。
            MsgWaitForMultipleObjects(0, NULL, FALSE, 10, QS_ALLINPUT);
        } else {
            SwitchToThread();
        }
    }
    return count;
}

// ============================================================
// 窗体事件桥接
// ============================================================

void vb6_SetFormUserData(void* hwnd, void* userData) {
    SetWindowLongPtrA((HWND)hwnd, GWLP_USERDATA, (LONG_PTR)userData);
}

void* vb6_GetFormUserData(void* hwnd) {
    return (void*)GetWindowLongPtrA((HWND)hwnd, GWLP_USERDATA);
}

// ============================================================
// 窗体工具函数
// ============================================================

void* vb6_GetAppInstance(void) {
    return (void*)vb6_hInstance;
}

static void vb6_installCrashTrace(void);

void vb6_SetAppInstance(void* hInstance) {
    vb6_hInstance = (HINSTANCE)hInstance;
    /* 崩溃跟踪装在这里, 而不是等到 vb6_ShowForm —— WinMain 的顺序是
     *   vb6_Init → 各模块 init → SetAppInstance → form_show_xxx
     * 而 form_show_xxx 是「先 Form_Load, 再 vb6_ShowForm」: 装在 ShowForm 里等于
     * 把**整个 Form_Load 段**漏在保护之外。Outlook2013 那次无声 SIGSEGV 就发生在
     * frmMain 的 Form_Load (加载各 DockPane 子窗体) 里, c3_crash.txt 一片空白,
     * 只能靠二分法猜。SetAppInstance 是 Form_Load 之前最后一个稳定落点。 */
    vb6_installCrashTrace();
}

// Fix 149 诊断: C3_CRASH_TRACE=1 时安装未处理异常过滤器, 把崩溃栈各帧的
// 「模块+偏移」写进 c3_crash.txt。没有调试器也能一眼看出异常是从
// Test.exe 自己的代码抛的, 还是逃出第三方 OCX (NewTab01.ocx) 的 VB6 代码。
static LONG WINAPI vb6_crashFilter(EXCEPTION_POINTERS* ep) {
    FILE* f;
    /* 账 #181: 第三道槽位 (过滤器天然只跑一次, 这里只是把口径收全)。
     * 第三百十五刀: 故障地址照递 —— 与另外两出口同一个问法, 不在这里另答一遍。 */
    if (!vb6_CrashTraceClaim(VB6_CRASH_CLAIM_FILTER, ep->ExceptionRecord->ExceptionAddress))
        return EXCEPTION_EXECUTE_HANDLER;
    f = fopen("c3_crash.txt", "a");
    if (!f) return EXCEPTION_EXECUTE_HANDLER;
    fprintf(f, "=== EXCEPTION code=0x%08lX addr=%p ===\n",
            (unsigned long)ep->ExceptionRecord->ExceptionCode,
            ep->ExceptionRecord->ExceptionAddress);
    {   /* 触发地址所在模块 */
        HMODULE hm = NULL;
        wchar_t wp[MAX_PATH] = {0};
        char nm[80] = "?";
        if (GetModuleHandleExW(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS |
                               GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT,
                               (LPCWSTR)ep->ExceptionRecord->ExceptionAddress, &hm) && hm) {
            GetModuleFileNameW(hm, wp, MAX_PATH);
            { const wchar_t* b = wcsrchr(wp, L'\\');
              WideCharToMultiByte(CP_ACP, 0, b ? b + 1 : wp, -1, nm, sizeof(nm), NULL, NULL); }
            fprintf(f, "  FAULT %s+0x%llX\n", nm,
                    (unsigned long long)((const char*)ep->ExceptionRecord->ExceptionAddress
                                         - (const char*)hm));
        } else {
            fprintf(f, "  FAULT (unknown module) %p\n", ep->ExceptionRecord->ExceptionAddress);
        }
    }
    {   void* frames[48];
        USHORT n = RtlCaptureStackBackTrace(0, 48, frames, NULL), i;
        for (i = 0; i < n; i++) {
            HMODULE hm = NULL;
            wchar_t wp[MAX_PATH] = {0};
            char nm[80] = "?";
            if (GetModuleHandleExW(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS |
                                   GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT,
                                   (LPCWSTR)frames[i], &hm) && hm) {
                GetModuleFileNameW(hm, wp, MAX_PATH);
                { const wchar_t* b = wcsrchr(wp, L'\\');
                  WideCharToMultiByte(CP_ACP, 0, b ? b + 1 : wp, -1, nm, sizeof(nm), NULL, NULL); }
                fprintf(f, "  #%02d 0x%p  %s+0x%llX\n", i, frames[i], nm,
                        (unsigned long long)((const char*)frames[i] - (const char*)hm));
            } else {
                fprintf(f, "  #%02d 0x%p  (unknown)\n", i, frames[i]);
            }
        }
    }
    fflush(f);
    fclose(f);
    return EXCEPTION_EXECUTE_HANDLER;
}

// 堆损坏 (0xC0000374) 不经过未处理异常过滤器: ntdll 持堆锁直接终止进程。
// VEH 第一 chance 截获落栈; 此线程持堆锁, 只用无堆分配的 Win32 API
// (CreateFileA/WriteFile/wsprintfA), CRT 文件 IO 会死锁。
/* 扫描栈内存: 打印落在目标镜像代码范围内的返回地址候选 (异常派发会截断
 * EBP 链, RtlCaptureStackBackTrace 拿不到应用帧; 直接按值扫描原始栈) */
static int vb6_vehScanStackForImage(char* buf, int n, int bufsz,
                                    CONTEXT* ctx, const char* imgName,
                                    const char* imgBase, ULONG imgSize) {
    int printed = 0, i;
#ifdef _WIN64
    const ULONG_PTR* sp = (const ULONG_PTR*)ctx->Rsp;
#else
    const DWORD* sp = (const DWORD*)ctx->Esp;
#endif
    for (i = 0; i < 16384 && printed < 48 && n < bufsz - 128; i++) {
        ULONG_PTR v;
        if (IsBadReadPtr(sp + i, sizeof(ULONG_PTR))) break;
        v = sp[i];
        if (v >= (ULONG_PTR)imgBase &&
            v < (ULONG_PTR)imgBase + imgSize) {
#ifdef _WIN64
            /* 账 #182: 这里原本写 `0x%016llX` —— 用户态 wsprintfA **不认 `ll`**（它只有
             * Win16 时代的 l/h 修饰符），于是这条一直打成 "0xlX -> <一串字节>+0xlX"。
             * 这段 x64 分支以前从没被执行到（栈扫描整个被"故障地址所属模块"那一问挡住），
             * 改成扫主 exe 之后才露出来。偏移用 32 位 RVA 打，符号化只需要它。 */
            n += wsprintfA(buf + n, "  [sp+%d] rva=0x%08lX\r\n",
                           i, (unsigned long)(v - (ULONG_PTR)imgBase));
#else
            n += wsprintfA(buf + n, "  [sp+%d] 0x%08lX -> %s+0x%08lX\r\n",
                           i, (unsigned long)v, imgName,
                           (unsigned long)(v - (ULONG_PTR)imgBase));
#endif
            printed++;
        }
    }
    return n;
}

static LONG WINAPI vb6_heapCorruptVEH(EXCEPTION_POINTERS* ep) {
    DWORD code = ep->ExceptionRecord->ExceptionCode;
    int isCorrupt = (code == 0xC0000374);
    int isAV = (code == 0xC0000005);
    /* 账 §56.71: 第三档 —— **软件 raise**（0x8000xxxx）。PhotoDemon 启动冒烟里出现过
     * `code=0x80000026 addr=00000000` 逃出窗口回调（内核再包成 0xC000041D），而这一档
     * 既不是 AV 也不是堆损坏，于是旧闸整段跳过、只剩 filter 那几条回调边界帧 ——
     * 真正抛出的那一位在哪一行根本看不见（9C760C 只是 handler 自己）。
     * 三个已知噪声不让它进：断点 0x80000003 / 单步 0x80000004 / C++ EH 0xE06D7363。 */
    int isRaise = ((code & 0xF0000000u) == 0x80000000u) && code != 0x80000003u
                  && code != 0x80000004u && code != 0xE06D7363u;
    if (!isCorrupt && !isAV && !isRaise)
        return EXCEPTION_CONTINUE_SEARCH;
    /* 账 #181: 这个出口以前无闸 —— 栈溢出时它自己会再 fault (CreateFileA/栈扫描),
     * 于是同一份递归栈被写 4 遍、真正的第一现场排在最后 ⇒ 同一个故障地址只记一次。
     * 账 #305 第三百十五刀: 旧口径"每进程只记一次"让 IsBadReadPtr 那发受守卫的 first-chance
     * AV 吃掉唯一名额, 真打死进程的那一发只剩 filter 帧 (靶工程 Command2 / 账 #599)。 */
    if (!vb6_CrashTraceClaim(VB6_CRASH_CLAIM_FILE, ep->ExceptionRecord->ExceptionAddress))
        return EXCEPTION_CONTINUE_SEARCH;
    HANDLE h = CreateFileA("c3_crash.txt", FILE_APPEND_DATA,
                           FILE_SHARE_READ | FILE_SHARE_WRITE, NULL,
                           OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
    if (h == INVALID_HANDLE_VALUE) return EXCEPTION_CONTINUE_SEARCH;
    {
        char buf[16384];
        int n;
        if (isCorrupt)
            n = wsprintfA(buf, "=== HEAP CORRUPTION code=0xC0000374 addr=%p ===\r\n",
                          ep->ExceptionRecord->ExceptionAddress);
        else if (isRaise)
            n = wsprintfA(buf, "=== RAISE code=0x%08lX addr=%p nparam=%lu ===\r\n",
                          (unsigned long)code, ep->ExceptionRecord->ExceptionAddress,
                          (unsigned long)ep->ExceptionRecord->NumberParameters);
        else
            /* 账 #182: ExceptionInformation[0] 的 8 = **执行(DEP)**, 不是写。
             * 旧写法一律 `? "WRITE" : "READ"` 把跳飞(rip=0x1 这类)打成 "WRITE"，
             * 与 vb6rtl.c 里 Fix 187 已经修过的同一个误导 —— 两处现在同一口径。 */
            n = wsprintfA(buf, "=== AV code=0xC0000005 addr=%p %s %p ===\r\n",
                          ep->ExceptionRecord->ExceptionAddress,
                          ep->ExceptionRecord->ExceptionInformation[0] == 8 ? "EXECUTE(DEP)" :
                          (ep->ExceptionRecord->ExceptionInformation[0] ? "WRITE" : "READ"),
                          (void*)ep->ExceptionRecord->ExceptionInformation[1]);
        {   /* 模块名+运行时基址+偏移 (x86 ASLR 下基址随机, 符号化必须配对基址) */
            HMODULE hm = NULL;
            wchar_t wp[MAX_PATH] = {0};
            char nm[80] = "?";
            ULONG imgSize = 0;
            if (GetModuleHandleExW(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS |
                                   GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT,
                                   (LPCWSTR)ep->ExceptionRecord->ExceptionAddress, &hm) && hm) {
                GetModuleFileNameW(hm, wp, MAX_PATH);
                { const wchar_t* b = wcsrchr(wp, L'\\');
                  WideCharToMultiByte(CP_ACP, 0, b ? b + 1 : wp, -1, nm, sizeof(nm), NULL, NULL); }
                n += wsprintfA(buf + n, "  FAULT %s base=%p off=0x%08lX\r\n", nm, (void*)hm,
                               (unsigned long)((const char*)ep->ExceptionRecord->ExceptionAddress
                                               - (const char*)hm));
            } else {
                n += wsprintfA(buf + n, "  FAULT (unknown module) %p\r\n",
                               ep->ExceptionRecord->ExceptionAddress);
            }
        }
        if (isAV) {
            CONTEXT* c = ep->ContextRecord;
#ifdef _WIN64
            n += wsprintfA(buf + n,
                "  rip=%p rsp=%p rbp=%p rax=%p rbx=%p rcx=%p rdx=%p rsi=%p rdi=%p\r\n",
                (void*)c->Rip, (void*)c->Rsp, (void*)c->Rbp, (void*)c->Rax,
                (void*)c->Rbx, (void*)c->Rcx, (void*)c->Rdx,
                (void*)c->Rsi, (void*)c->Rdi);
#else
            n += wsprintfA(buf + n,
                "  eip=%p esp=%p ebp=%p eax=%p ebx=%p ecx=%p edx=%p esi=%p edi=%p\r\n",
                (void*)c->Eip, (void*)c->Esp, (void*)c->Ebp, (void*)c->Eax,
                (void*)c->Ebx, (void*)c->Ecx, (void*)c->Edx,
                (void*)c->Esi, (void*)c->Edi);
#endif
        }
        {
            void* frames[64];
            USHORT cnt = RtlCaptureStackBackTrace(0, 64, frames, NULL), i;
            for (i = 0; i < cnt && n < (int)sizeof(buf) - 200; i++) {
                HMODULE hm = NULL;
                wchar_t wp[MAX_PATH] = {0};
                char nm[80] = "?";
                if (GetModuleHandleExW(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS |
                                       GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT,
                                       (LPCWSTR)frames[i], &hm) && hm) {
                    GetModuleFileNameW(hm, wp, MAX_PATH);
                    { const wchar_t* b = wcsrchr(wp, L'\\');
                      WideCharToMultiByte(CP_ACP, 0, b ? b + 1 : wp, -1, nm, sizeof(nm), NULL, NULL); }
                    n += wsprintfA(buf + n, "  #%02d 0x%p  %s base=%p off=0x%08lX\r\n", i, frames[i],
                                   nm, (void*)hm,
                                   (unsigned long)((const char*)frames[i] - (const char*)hm));
                } else {
                    n += wsprintfA(buf + n, "  #%02d 0x%p  (unknown)\r\n", i, frames[i]);
                }
            }
        }
        if (isAV || isRaise) {
            /* 账 #182: 扫描目标改成**主 exe 镜像**，不再问"故障地址落在哪个模块"。
             * 旧写法在 `call` 跳飞（rip=0x1 这类）时拿不到模块句柄 ⇒ 整段栈扫描被跳过，
             * 而现场恰恰只有这一种形态需要它；且生成代码全在 exe 里，扫系统模块没有用处。 */
            HMODULE hm = GetModuleHandleA(NULL);
            if (hm) {
                MODULEINFO mi;
                if (K32GetModuleInformation(GetCurrentProcess(), hm, &mi, sizeof(mi))) {
                    n += wsprintfA(buf + n, "  -- stack scan (exe imgsize=0x%lX) --\r\n",
                                   (unsigned long)mi.SizeOfImage);
                    n = vb6_vehScanStackForImage(buf, n, (int)sizeof(buf) - 256,
                                                 ep->ContextRecord, "exe",
                                                 (const char*)mi.lpBaseOfDll,
                                                 mi.SizeOfImage);
                }
            }
        }
        {
            DWORD written = 0;
            WriteFile(h, buf, (DWORD)n, &written, NULL);
            FlushFileBuffers(h);
            CloseHandle(h);
        }
    }
    return EXCEPTION_CONTINUE_SEARCH;
}

static void vb6_installCrashTrace(void) {
    static int done = 0;
    if (done) return;
    done = 1;
    if (GetEnvironmentVariableW(L"C3_CRASH_TRACE", NULL, 0) > 0) {
        AddVectoredExceptionHandler(1, vb6_heapCorruptVEH);
        SetUnhandledExceptionFilter(vb6_crashFilter);
    }
    if (GetEnvironmentVariableW(L"C3_PAGEHEAP", NULL, 0) > 0) {
        /* 全堆页堆: 损坏当场变 AV(有栈), 事后 0xC0000374(无栈)。失败静默(无权限等)。 */
        static const ULONG pgAllocs = 2;  /* HEAP_PAGE_ALLOCS */
        HANDLE heaps[256];
        DWORD nHeaps = GetProcessHeaps(256, heaps);
        DWORD i;
        for (i = 0; i < nHeaps; i++)
            HeapSetInformation(heaps[i], HeapCompatibilityInformation,
                               (void*)&pgAllocs, sizeof(pgAllocs));
    }
}

// ============================================================
// 账 #163 / #168（C29-FS-e）：自研的**按 TabIndex 跳格**。
//
// 为什么自己走：`IsDialogMessage` 只沿 **z-order**（≈创建顺序）找下一枚，而 VB6 的两张表
// 都是**按父窗内的 `TabIndex`** —— 这条实测钉死：门 #234 前后同一份夹具，OS 走出来的 `TW-seq`
// 就是发码里 `vb6_CreateControl` 的先后，与 `.frm` 写的 `TabIndex` 无关。
// 容器那一半**不用自己管**：账 #165 的根因是发码把 `WS_EX_CONTROLPARENT` 抄成了
// `WS_EX_APPWINDOW`，改对之后 OS 自己就下钻（门 #234 的 `TW-in2 / TW-deep / TW-inpic` 三条一起翻 Y）。
// 但 OS 那一张表还有两处和 VB6 不一样，只能拿回自己手里：
//   ① 次序 = z-order，不是 `TabIndex`（账 #163）；
//   ② 「谁是站」看**实时**样式位，而系统会把 `WS_TABSTOP` 自己挪到单选组里勾选那枚身上
//      （账 #168：`TabStop = 0` 的 OptionButton 照样占一站，实测 `TW-orenter=Y`）。
// 口径（与建序时用的那两张表同族，不另立）：
//   A. 同一父窗内按 (`TabIndex`, z-order) 稳定排序 —— `TabIndex` 是账 #160 发到窗口属性
//      `VB6_TabIndex` 的那个数（没存过当 0）；
//   B. 能不能进站 = **创建时**立没立 `WS_TABSTOP`（`vb6_CreateControl` 里存的 `VB6_TabStop`；
//      判断本身仍是发码那一张 `controlTabStopStyleBit` 排除表，运行期只是照读，不第二处判
//      「谁拿得到焦点」）；外加 visible / enabled —— 对话框管理器本来就跳过禁用与隐藏窗口，
//      这条口径与账 #157 同族。
//   C. 容器（带 `WS_EX_CONTROLPARENT` 的那几型）自己不进站，但走到它那一格就**就地**展开它的孩子，
//      容器嵌容器同一条规则。
// 接管三种键：VK_TAB / Shift+VK_TAB 走上面那三条口径；单选组里的 VK_UP / VK_DOWN 走
// `vb6_TabNavRadioRun`（账 #168：按 `TabIndex` 走 + 到尾回绕）。其余键 —— 非单选控件的方向键、
// Alt 助记、Enter 默认按钮 —— 照旧留给 `IsDialogMessage`，爆炸半径只管这些。
// 开关：`C3_OCX_NO_TABNAV=1` 退回"完全交给 IsDialogMessage"的旧行为，做 A/B 用（与
// `C3_OCX_NO_DLGMSG` 同一个路子，否则红的时候分不出是导航器坏还是泵坏）。
// ============================================================

#define VB6_TAB_MAX 256

static int vb6_tabIsFormWindow(HWND hwnd) {
    static const wchar_t kPrefix[] = L"VB6_Form_";   /* 见 cgen_form_prelude.inc 的注册名 */
    wchar_t cls[64];
    int i;
    if (!hwnd || !GetClassNameW(hwnd, cls, 64)) return 0;
    for (i = 0; i < 9; i++) if (cls[i] != kPrefix[i]) return 0;
    return cls[9] != 0;
}

static int vb6_tabIsContainer(HWND hwnd) {
    return (GetWindowLongW(hwnd, GWL_EXSTYLE) & WS_EX_CONTROLPARENT) != 0;
}

static int vb6_tabCanTakeFocus(HWND hwnd) {
    LONG st = GetWindowLongW(hwnd, GWL_STYLE);
    HANDLE ts;
    if ((st & (WS_CHILD | WS_VISIBLE)) != (WS_CHILD | WS_VISIBLE)) return 0;
    if (!IsWindowVisible(hwnd) || !IsWindowEnabled(hwnd)) return 0;
    /* ImageCombo 容器窗只是宿主: 真正的输入焦点落在内嵌 combo 子窗上 (它有 WS_TABSTOP),
       容器自己不进站, 否则 Tab 导航会在 ImageCombo 上停两次。 */
    {
        wchar_t cls[32] = {0};
        if (GetClassNameW(hwnd, cls, 31) && wcscmp(cls, L"VB6_IMAGECOMBO") == 0) return 0;
    }
    /* 进站与否以**创建时**那一份为准（上面 VB6_TabStop 的注释）；不是走 vb6_CreateControl
       建起来的窗口没有这份属性，退回读实时样式位。 */
    ts = GetPropW(hwnd, L"VB6_TabStop");
    if (ts) return ((int)(INT_PTR)ts) == 1;
    return (st & WS_TABSTOP) != 0;
}

static int vb6_tabIndexOf(HWND hwnd) {
    HANDLE p = GetPropW(hwnd, L"VB6_TabIndex");
    return p ? (int)(INT_PTR)p : 0;
}

/* 同一父窗里按 `TabIndex` 稳定排序（同值保持 z-order）—— 采集器与单选组共用这一处。 */
static void vb6_tabSortByIndex(HWND *arr, int n) {
    /* ⚠ 基准值必须**存进局部变量**：第一版留的是下标（`moved = i`），而 j = i-1 那一步
       `arr[i] = arr[i-1]` 正好把基准值本身覆盖掉 ⇒ 排出来的表又乱又短，跳格走两站就停。
       插入排序的这一步是它的经典陷阱，别用下标代替值。 */
    int i, j;
    HWND tmp;
    for (i = 1; i < n; i++) {
        tmp = arr[i];
        j = i - 1;
        while (j >= 0 && vb6_tabIndexOf(arr[j]) > vb6_tabIndexOf(tmp)) {
            arr[j + 1] = arr[j];
            j--;
        }
        arr[j + 1] = tmp;
    }
}

/* 账 #168：单选组内的方向键（VK_UP / VK_DOWN）。
   OS 自己**会**在组内走，但两张表都不是 VB6 那一张 ——
     ① 它按 z-order 走（探针 `checkHEAD+ARROW`：链首 A 发 VK_DOWN 到 B）；
     ② 走到链尾就**跳出容器**（探针 `checkTAIL+ARROW` 读 `SEQ=B,T1,T2,A,B,...`，
        与产品 `AK-pre=optA / down=cmdTop1` 逐字对上 —— 产品里 optB 先创建、optA 是链尾）。
   VB6 的口径 = 同容器、同型单选钮按 `TabIndex` 走，到尾回绕。
   改勾选不自己动手：给目标发 `BM_CLICK`（winuser.h:11348）—— 一发同时拿到
   「单选组自动取消别人」与 `BN_CLICKED`（= VB6 里用户改选项时那声 `_Click`）。
   判据把 optA / optB 两个 Value 一起读，钉的就是这一条：两边都 Y = 没人被自动取消。
   常量只用 SDK 符号名（BS_TYPEMASK=0x0F、BS_AUTORADIOBUTTON=0x09，winuser.h:11303/11300），
   不手抄数字 —— 上一格把 WS_EX_CONTROLPARENT 抄成 WS_EX_APPWINDOW 就是这一课。 */
static int vb6_tabIsRadio(HWND hwnd) {
    return (GetWindowLongW(hwnd, GWL_STYLE) & BS_TYPEMASK) == BS_AUTORADIOBUTTON;
}

static int vb6_TabNavRadioRun(HWND cur, int down) {
    HWND parent, h, grp[VB6_TAB_MAX];
    int n = 0, i, at = -1, nxt;
    if (!cur || !vb6_tabIsRadio(cur)) return 0;
    parent = GetParent(cur);
    if (!parent) return 0;
    for (h = GetWindow(parent, GW_CHILD); h != NULL; h = GetWindow(h, GW_HWNDNEXT)) {
        if (n >= VB6_TAB_MAX) break;
        if (!vb6_tabIsRadio(h)) continue;
        if (!IsWindowVisible(h) || !IsWindowEnabled(h)) continue;
        grp[n++] = h;
    }
    vb6_tabSortByIndex(grp, n);
    for (i = 0; i < n; i++) { if (grp[i] == cur) { at = i; break; } }
    if (at < 0) return 0;
    if (n == 1) return 1;   /* 组里只有这一枚：VB6 也是原地不动，但这声不能漏给 OS（它会跳出组走下一站） */
    nxt = (at + (down ? 1 : -1) + n) % n;
    SetFocus(grp[nxt]);
    SendMessageW(grp[nxt], BM_CLICK, 0, 0);
    return 1;
}

/* 把 parent 这一层（含容器里的孩子）按上面那三条口径依次收集进 out。 */
static void vb6_tabCollect(HWND parent, HWND *out, int *n, int depth) {
    HWND kid[VB6_TAB_MAX];
    int nk = 0, i;
    HWND h;
    if (*n >= VB6_TAB_MAX || depth > 8) return;
    for (h = GetWindow(parent, GW_CHILD); h != NULL; h = GetWindow(h, GW_HWNDNEXT)) {
        if (nk >= VB6_TAB_MAX) break;
        kid[nk++] = h;
    }
    vb6_tabSortByIndex(kid, nk);   /* 同值保持 z-order */
    for (i = 0; i < nk; i++) {
        h = kid[i];
        if (GetEnvironmentVariableW(L"C3_TABNAV_TRACE", NULL, 0) > 0) {
            fprintf(stderr, "  [collect d=%d] hwnd=%p style=%lx ex=%lx focus=%d cont=%d\n", depth, (void*)h,
                    (unsigned long)GetWindowLongW(h, GWL_STYLE),
                    (unsigned long)GetWindowLongW(h, GWL_EXSTYLE),
                    vb6_tabCanTakeFocus(h), vb6_tabIsContainer(h));
        }
        if (vb6_tabCanTakeFocus(h)) {
            out[(*n)++] = h;
            if (*n >= VB6_TAB_MAX) return;
        }
        if (vb6_tabIsContainer(h)) vb6_tabCollect(h, out, n, depth + 1);
    }
}

int vb6_Form_MoveTabFocus(void* hwndForm, int forward) {
    HWND form = (HWND)hwndForm, cur, list[VB6_TAB_MAX];
    int n = 0, i, at = -1, nxt;
    if (!form || !IsWindow(form)) return 0;
    vb6_tabCollect(form, list, &n, 0);
    if (n <= 0) return 0;
    if (GetEnvironmentVariableW(L"C3_TABNAV_TRACE", NULL, 0) > 0) {   /* 排障用，不参与判定 */
        HWND dbgCur = GetFocus();
        fprintf(stderr, "[C3_TABNAV] form=%p cur=%p fwd=%d n=%d\n", (void*)form, (void*)dbgCur, forward, n);
        for (i = 0; i < n; i++)
            fprintf(stderr, "  #%d hwnd=%p idx=%d style=%lx ex=%lx\n", i, (void*)list[i],
                    vb6_tabIndexOf(list[i]),
                    (unsigned long)GetWindowLongW(list[i], GWL_STYLE),
                    (unsigned long)GetWindowLongW(list[i], GWL_EXSTYLE));
    }
    cur = GetFocus();
    for (i = 0; i < n; i++) { if (list[i] == cur) { at = i; break; } }
    if (at < 0) {                       /* 焦点在窗体身上/在没进站的容器里：VB6 也是从首末枚开始 */
        SetFocus(forward ? list[0] : list[n - 1]);
        return 1;
    }
    if (n == 1) return 1;               /* 只有这一枚可聚焦，原地不动 */
    nxt = (at + (forward ? 1 : -1) + n) % n;
    SetFocus(list[nxt]);
    return 1;
}

/* 返回 1 = 这条按键已被接管，调用方不要再把它交给 IsDialogMessage / 不要再派发。 */
static int vb6_TabNavKey(const MSG *msg) {
    HWND focus, root;
    int vk;
    if (msg->message != WM_KEYDOWN) return 0;
    vk = (int)msg->wParam;
    if (vk != VK_TAB && vk != VK_UP && vk != VK_DOWN) return 0;
    focus = GetFocus();
    root = GetAncestor(focus ? focus : msg->hwnd, GA_ROOT);
    if (!vb6_tabIsFormWindow(root)) return 0;
    if (vk == VK_UP || vk == VK_DOWN) {
        /* 只管单选组；列表框、滚动条那一族的方向键照旧交给 IsDialogMessage。 */
        return focus ? vb6_TabNavRadioRun(focus, vk == VK_DOWN) : 0;
    }
    return vb6_Form_MoveTabFocus(root, (GetKeyState(VK_SHIFT) & 0x8000) == 0);
}

// ============================================================
// 账 #157: 编译器算好的"这枚窗体显示时该把焦点交给谁"（VB6 = TabIndex 最小那枚拿得到焦点的
// 控件，不是创建顺序 —— `.frm` 里控件的书写顺序与 TabIndex 常常相反）。存在窗体句柄上，
// **应用一次就销掉**：之后再 Show 这枚窗体，焦点该回到用户停下的地方，而不是每次都被抢回首枚 tabstop。
void vb6_Form_SetInitialFocus(void* hwnd, void* target) {
    if (!hwnd || !target) return;
    SetPropW((HWND)hwnd, L"VB6_InitFocus", (HANDLE)target);
}

static void vb6_ApplyInitialFocus(HWND hwnd) {
    HWND t = (HWND)RemovePropW(hwnd, L"VB6_InitFocus");
    if (t && IsWindow(t)) SetFocus(t);
}

// Fix <vbeclipse>: VB6 的 `Load frmX` (含隐式: 把窗体默认实例当对象引用/传参)
// 建窗并触发 Form_Load, 但**不显示** —— 窗体停在隐藏态, 等调用方 SetParent/ShowWindow。
// 编译器把 Form_Load 用 PostMessageW(hwnd, 0x7FF0) 延迟到队列 (见 cgen_form_wndproc_create),
// vb6_ShowForm 在 ShowWindow 前抽干它; 这里做同样的抽干但不 ShowWindow, 让"只 Load"的
// 窗体 (如停靠视图 frmViewViews) 在交给 ucFolder 之前已完成 Form_Load 初始化。
void vb6_LoadForm(void* hwnd) {
    if (!hwnd) return;
    const UINT kDeferredFormLoad = 0x7FF0;
    MSG msg;
    int vb6_lfdrain = 0;
    while (PeekMessageW(&msg, (HWND)hwnd, kDeferredFormLoad, kDeferredFormLoad, PM_REMOVE)) {
        TranslateMessage(&msg);
        DispatchMessageW(&msg);
        vb6_lfdrain++;
    }
}

// Fix <vbeclipse> rev28: 窗体 Form_Resize 排到消息循环 (与 UC 侧 rev23 同理)。
// 详见 vb6forms_window.h 里 VB6_FORM_FR_MSG 的注释: WM_SIZE 是同步 SendMessage,
// 停靠布局那串嵌套 Move 跑完才返回, 此刻各控件才有最终尺寸。
// 去重靠窗口属性 (不碰任何结构体, 避开跨边界字段顺序那个坑)。
int32_t vb6_QueueFormResize(void* hwnd) {
    if (!hwnd || !IsWindow((HWND)hwnd)) return 0;
    HWND h = (HWND)hwnd;
    if (GetPropW(h, VB6_FORM_FR_PROP)) return 1;      // 已在队列 ⇒ 不重复排
    if (!SetPropW(h, VB6_FORM_FR_PROP, (HANDLE)1)) return 0;
    if (!PostMessageW(h, VB6_FORM_FR_MSG, 0, 0)) {
        RemovePropW(h, VB6_FORM_FR_PROP);
        return 0;
    }
    return 1;
}

// 消息循环里接住排队的那一条: 先清标志 (允许事件体再排新一轮), 再让 cgen 生成的
// case 回调 Form_Resize。**不直接调 Form_Resize** —— 它是生成代码的 static 函数,
// RTL 拿不到地址; 由 cgen 在 WndProc 里 `case VB6_FORM_FR_MSG: vb6_DrainFormResize(hwnd); break;`
// 转交。
void vb6_DrainFormResize(void* hwnd) {
    if (!hwnd) return;
    RemovePropW((HWND)hwnd, VB6_FORM_FR_PROP);
}

// Fix <vbeclipse> rev29: Form_Resize 直调通道。详见 vb6forms_window.h 的注释。
void vb6_RegisterFormResize(void* hwnd, void* fn) {
    if (!hwnd || !fn) return;
    SetPropW((HWND)hwnd, VB6_FORM_RESIZE_PROP, (HANDLE)fn);
}

// 返回 1 = 调过了 (无论有没有 Form_Resize), 0 = 该窗体没注册。
//
// ⚠ **重入防护**: Form_Resize 内部自己会 Move 子控件, 那又回到本函数。
//   用一个 thread-local 深度闸: 已经在同一个窗体的事件里就不再进第二层。
//   不用深度数值而用"同一个 hwnd"判重 —— 不同窗体嵌套是合法的
//   (A 的 Form_Resize Move 了 B, B 的 Form_Resize 又 Move 回 A 的兄弟),
//   那时仍需要各跑各的。
static __declspec(thread) void* g_formResizeIn = NULL;
int32_t vb6_InvokeFormResize(void* hwnd) {
    if (!hwnd) return 0;
    HWND h = (HWND)hwnd;
    if (g_formResizeIn == (void*)h) return 1;      // 同窗体重入 ⇒ 跳过
    vb6_ApplyChildDocks(hwnd);   /* 刀B #111: 先按 VB6_Align 重停靠, Form_Resize 看到停靠后几何 */
    HANDLE fn = GetPropW(h, VB6_FORM_RESIZE_PROP);
    if (!fn) return 0;                              // 没 Form_Resize 过程
    void* prev = g_formResizeIn;
    g_formResizeIn = (void*)h;
    ((void (*)(void))fn)();
    g_formResizeIn = prev;
    return 1;
}

/* 启动分段计时: C3_TIME_TRACE=1 时按段打 `[TM] <段> +<毫秒>` 到 stderr。
 * 用它区分「窗口出现前」与「ShowForm 内部」两段: 实测 filterList 的 15 秒白屏
 * 全部落在 showform-in **之前** (建控件/UserControl_Initialize), 而 ShowForm 自身 60ms 量级。
 * 零开销: 未设环境变量时只多一次 GetEnvironmentVariableW。 */
static void vb6_timeMark(const char* tag) {
    if (GetEnvironmentVariableW(L"C3_TIME_TRACE", NULL, 0) == 0) return;
    static LARGE_INTEGER f0, c0;
    static int init = 0;
    LARGE_INTEGER c;
    QueryPerformanceFrequency(&f0);
    QueryPerformanceCounter(&c);
    if (!init) { c0 = c; init = 1; }
    fprintf(stderr, "[TM] %-18s +%8.1fms (tick=%lu)\n", tag,
            (double)(c.QuadPart - c0.QuadPart) * 1000.0 / (double)f0.QuadPart,
            (unsigned long)GetTickCount());
    fflush(stderr);
}

static void vb6_applyStartupCenter(HWND hw) {
    HANDLE hm = GetPropW(hw, L"VB6_StartupCenterMode");
    if (!hm) return;
    int mode = (int)(INT_PTR)hm;
    RemovePropW(hw, L"VB6_StartupCenterMode");
    RECT wr;
    if (!GetWindowRect(hw, &wr)) { RemovePropW(hw, L"VB6_StartupCenterOwner"); return; }
    HANDLE hpx = GetPropW(hw, L"VB6_StartupPosX");
    HANDLE hpy = GetPropW(hw, L"VB6_StartupPosY");
    if (hpx && hpy) {
        int ox = (int)(INT_PTR)hpx - 1;
        int oy = (int)(INT_PTR)hpy - 1;
        if (wr.left != ox || wr.top != oy) {
            /* Form_Load 里显式摆过位置: 尊重代码, 不再居中。 */
            RemovePropW(hw, L"VB6_StartupCenterOwner");
            RemovePropW(hw, L"VB6_StartupPosX");
            RemovePropW(hw, L"VB6_StartupPosY");
            return;
        }
    }
    RemovePropW(hw, L"VB6_StartupPosX");
    RemovePropW(hw, L"VB6_StartupPosY");
    int ww = (int)(wr.right - wr.left);
    int wh = (int)(wr.bottom - wr.top);
    int px = 0, py = 0;
    BOOL placed = FALSE;
    if (mode == 2) {
        HWND owner = (HWND)GetPropW(hw, L"VB6_StartupCenterOwner");
        RECT orc;
        if (owner && IsWindow(owner) && GetWindowRect(owner, &orc) &&
            orc.right > orc.left && orc.bottom > orc.top) {
            px = orc.left + ((orc.right - orc.left) - ww) / 2;
            py = orc.top + ((orc.bottom - orc.top) - wh) / 2;
            placed = TRUE;
        }
    }
    RemovePropW(hw, L"VB6_StartupCenterOwner");
    if (!placed) {
        px = (GetSystemMetrics(SM_CXSCREEN) - ww) / 2;
        py = (GetSystemMetrics(SM_CYSCREEN) - wh) / 2;
    }
    SetWindowPos(hw, NULL, px, py, 0, 0, SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE);
}
void vb6_ShowForm(void* hwnd, int modal) {
    vb6_timeMark("showform-in");
    vb6_installCrashTrace();
    if (GetEnvironmentVariableW(L"C3_OCX_TRACE", NULL, 0) > 0) {
        wchar_t cap[160] = {0};
        GetWindowTextW((HWND)hwnd, cap, 159);
        fprintf(stderr, "[C3_MODAL] ShowForm hwnd=%p modal=%d cap='%ls'\n", hwnd, modal, cap);
    }
    if (!hwnd) return;


    // Fix 115: 恢复 VB6 的 "先 Form_Load, 后 Show" 顺序。
    // 编译器把 Form_Load 用 PostMessageW(hwnd, 0x7FF0, 0, 0) 延迟到消息队列
    // (见 cgen_form_wndproc_create.inc 的 WM_CREATE 处理), 而这里的
    // ShowWindow/UpdateWindow 会在队列消息派发**之前**强制首次 WM_PAINT。
    // 于是 UserControl 的 Draw 会在"Form_Load 尚未添加数据系列"的状态下执行,
    // 对空数组取 m_Serie(0) → 空指针崩溃 (Charts 2020 ucChartArea 在
    // LegendAlign=LA_TOP 时必经该分支)。先把挂起的延迟 Form_Load 派发掉。
    // Fix 190: A 版消息 API 会把 Unicode 消息降级成 ANSI (WM_CHAR/文本), 全部换 W。
    {
        const UINT kDeferredFormLoad = 0x7FF0;   // 编译器生成的"延迟 Form_Load"消息
        MSG msg;
        int vb6_sfdrain = 0;
        while (PeekMessageW(&msg, (HWND)hwnd, kDeferredFormLoad, kDeferredFormLoad, PM_REMOVE)) {
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
            vb6_sfdrain++;
        }
    }

    /* UserControl_Show 是"控件变可见"事件: 建窗阶段被挂起 (父窗还没 Show),
     * 在延迟 Form_Load 派发完(= Form_Load 已经跑过)之后、窗口可见之前补发。
     * 实测 Form4 'Drag & Drop': 不补发时 UC 的 Update 停在空树, 整窗空白。 */
    vb6_UC_FirePendingShows(hwnd);
    vb6_timeMark("after-formload");

    /* 账 §56.44: VB6 语义 —— Form_Resize 在 **Form_Load 之后、首次绘制之前** 跑一次
       (窗体从"没有尺寸"到"设计尺寸"的那一次)。C3 这一侧把"该跑 Form_Resize"完全挂在
       Windows 的 WM_SIZE 通知上, 而首条 WM_SIZE **迟到**: 本机临时埋点实测 (那一刀已撤,
       判据的诊断开关也改成默认关 —— 见 tests/guisample/segmented_px.ps1 的 -Diagnostics)
         step pre-ShowWindow → queue posted (client=939x650) → step post-ShowWindow
       ⇒ 首条 WM_SIZE 是**在 ShowWindow 里面**才到的, 于是 Form_Resize 排在窗口可见
       之后 ⇒ 外部采样能撞见"拉伸前"的布局 (ucSegmentedControl 实测: uc1 读到
       0,0 609x49, 真 VB6 参考是 0,0 751x49 —— Form_Resize 里那句
       `ucSegmentedControl1.Move 0, 0, Me.ScaleWidth` 算对了、Move 也做了, 只是晚了)。
       修法: 显示前按 VB6 语义把首个 Form_Resize 跑掉 ——
         · 排队那条**排掉** (有就排): 派发走生成代码的 `case VB6_FORM_FR_MSG`
           (vb6_DrainFormResize + Form_Resize 本体), 这是 WM_SIZE 早到那一档的走法;
         · 排不到 (WM_SIZE 还没来, 即上面那条迟到路径) ⇒ **直接调** (rev29 的直调通道
           vb6_InvokeFormResize: 存的就是生成代码的 `vb6_<Form>_Form_Resize` 地址,
           不依赖 WM_SIZE, 正是"显示前跑一次"要的那个动作)。
       ⚠ 撤出队列是必须的: 否则消息循环里那条还会再派发一次 (Form_Resize 跑两遍)。
       ⚠ 直调走 rev29 的同窗体重入闸 (thread-local), Form_Resize 内部再 Move 子控件
         回到 vb6_ControlMove 的那一发会被挡掉, 不会递归。 */
    {
        MSG msg;
        int vb6_frdrain = 0;
        while (PeekMessageW(&msg, (HWND)hwnd, VB6_FORM_FR_MSG, VB6_FORM_FR_MSG, PM_REMOVE)) {
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
            vb6_frdrain++;
        }
        if (vb6_frdrain == 0) {
            vb6_InvokeFormResize(hwnd);   /* WM_SIZE 还没到 ⇒ 按 VB6 语义补跑首个 Form_Resize */
        }
    }

    vb6_applyStartupCenter((HWND)hwnd);
    /* A Form_Load that sets Me.WindowState = 1/2 already called ShowWindow
     * (SW_SHOWMINIMIZED / SW_SHOWMAXIMIZED) through vb6_SetWindowState.  A
     * following ShowWindow(SW_SHOWDEFAULT) would reset it to SW_SHOWNORMAL
     * (CS Internet Tools: maximized=1 read in MDIForm_Load had no effect).
     * Only perform the default show when Form_Load did not show the window. */
    if (!IsWindowVisible((HWND)hwnd))
        ShowWindow((HWND)hwnd, SW_SHOWDEFAULT);
    UpdateWindow((HWND)hwnd);
    vb6_timeMark("shown");

    /* 账 (MDI 布局刀): 设计期 WindowState 在上屏**之后**落地 (MDI 子窗必须如此;
     * 晚绑定的 `c.Show` 经宿主模型直接走这里, 绕过 cgen 的 Show 尾巴)。 */
    vb6_ApplyDesignWindowState(hwnd);

    /* 账 (MDI 布局刀): MDI 父窗体上屏之后, 补放子窗在 Form_Load 里挂起的
     * 设计期 WindowState (子窗那时设 Maximized, MDICLIENT 还看不见客户区, 不认)。 */
    {
        void* hcl = (void*)GetPropW((HWND)hwnd, L"VB6_MDIClient");
        if (hcl) vb6_MDIApplyPendingChildStates(hcl);
    }

    /* 账 #xxx: VB6 的 `MDIChild.Show` 把子窗体置为**活动子窗体** (`ActiveForm`
     * 随即指向它)。Win32 侧 MDICLIENT 只在子窗被 MDI 激活流程点名时才记 active,
     * 而 MDIForm_Load 里 `frmD.Show` 发生在 MDI 框架 ShowWindow 之前 —— 实测
     * 子窗建好、标题可读, 但 WM_MDIGETACTIVE 恒答 0 (ActiveForm 静默 Empty)。
     * 这里照 VB6 语义: 父窗是 MDICLIENT 的窗体 Show 之后显式激活自己。 */
    {
        HWND hPar = GetParent((HWND)hwnd);
        wchar_t clsPar[32] = {0};
        if (hPar) GetClassNameW(hPar, clsPar, 31);
        if (hPar && _wcsicmp(clsPar, L"MDICLIENT") == 0) {
            /* WM_MDIACTIVATE 是**发给 MDICLIENT** 的: wParam = 要失活的子窗,
               lParam = 要激活的子窗 (WM_MDIACTIVATE 两份文档口径都是这么写的;
               早先发到子窗自身 / wParam 塞子窗都是错的, MDICLIENT 一律不认)。 */
            HWND hPrev = (HWND)SendMessageW(hPar, WM_MDIGETACTIVE, 0, 0);
            SendMessageW(hPar, WM_MDIACTIVATE,
                         (WPARAM)(hPrev == (HWND)hwnd ? (HWND)NULL : hPrev),
                         (LPARAM)(HWND)hwnd);
            /* 账 (frmDocument 最大化, 替代路径): 脚本调过 ShowTabWorkspace(True) 而 OCX
             * 回空指针 (见 vb6_MDI_NoteTabWorkspaceMissing) 时, 按"工作区接管"的行为把
             * 活动子窗铺满文档区。VB6 实测: 子窗 1092x625@222,134 恰好填满 MDIClient
             * 1100x655@218,108 且**没有** WS_MAXIMIZE 位 (工作区自己摆位);
             * 真 TabWorkspace 的标签接管仍需 OCX 那条链, 这里明确是替代。
             * MDICLIENT 在父窗体上屏前"看不见", WM_MDIMAXIMIZE 会被忽略 —— 所以既试一次,
             * 也用既有的 VB6_PendingWindowState 挂在父窗体 Show 之后补放。 */
            if (vb6_MDI_TabWorkspaceMissing()) {
                SendMessageW(hPar, WM_MDIMAXIMIZE, (WPARAM)(HWND)hwnd, 0);
                if (!(GetWindowLongW((HWND)hwnd, GWL_STYLE) & WS_MAXIMIZE))
                    SetPropW((HWND)hwnd, L"VB6_PendingWindowState", (HANDLE)(intptr_t)(2 + 1));
            }
        }
    }

    // 账 #305: 首次显示时窗体背景从未被擦除过 —— Charts 2020 Form2 (BackColor &H00E5E5E5&)
    // 的卡片是子控件画的白底, 卡片**之间**的空隙第一次上屏时无人填, 于是留白;
    // VB6 下这些空隙是窗体底色 229,229,229。这里在首次 Show 之后显式擦一次背景
    // (含子窗口), 让灰条出现。只做一次: 后续重绘仍由各子控件的 WM_ERASEBKGND 负责,
    // 不能每帧擦 (会与 AutoRedraw 记忆 DC 打架, 3DMenu 每 50ms 镜像一次)。
    if (!GetPropW((HWND)hwnd, L"VB6_AutoRedrawDC")) {
        if (getenv("C3_AD_TRACE")) { fprintf(stderr, "[AD-fr] step pre-RedrawWindow\n"); fflush(stderr); }
        RedrawWindow((HWND)hwnd, NULL, NULL,
                     RDW_INVALIDATE | RDW_ERASE | RDW_UPDATENOW | RDW_ALLCHILDREN);
    }
    if (getenv("C3_AD_TRACE")) { fprintf(stderr, "[AD-fr] step post-RedrawWindow\n"); fflush(stderr); }

    // Fix 137: VB6 启动的窗体会出现在最前并获得焦点; 我们只 ShowWindow 的话
    // 窗口常落在已有窗口后面 (双击 exe 时尤甚 —— 没有前台权限继承)。
    // 显式提到顶层并请求前台 (SetForegroundWindow 受系统限制时 BringWindowToTop
    // 至少保证同 Z 序应用内最前)。
    BringWindowToTop((HWND)hwnd);
    if (SetForegroundWindow((HWND)hwnd) == 0) {
        /* 前台锁: 挂到当前前台线程的输入队列再试一次 (经典 workaround) */
        HWND fg = GetForegroundWindow();
        DWORD fgTid = fg ? GetWindowThreadProcessId(fg, NULL) : 0;
        DWORD myTid = GetCurrentThreadId();
        if (fgTid && fgTid != myTid &&
            AttachThreadInput(myTid, fgTid, TRUE)) {
            BringWindowToTop((HWND)hwnd);
            SetForegroundWindow((HWND)hwnd);
            SetFocus((HWND)hwnd);
            AttachThreadInput(myTid, fgTid, FALSE);
        }
    }
    SetActiveWindow((HWND)hwnd);
    // 账 #157: VB6 在窗体激活之后把焦点交给第一枚 tabstop。这一步必须在激活之后 ——
    // 实测 (029 的 `s-0 第 2 条改口径`)：在 Form_Activate 里 SetFocus 会被随后的激活流程收回。
    vb6_ApplyInitialFocus((HWND)hwnd);

    if (modal) {
        int traceModal = (GetEnvironmentVariableW(L"C3_OCX_TRACE", NULL, 0) > 0);
        // 模态窗体: 禁用所有者, 进入本地消息循环
        HWND owner = GetWindow((HWND)hwnd, GW_OWNER);
        if (owner) {
            g_modalOwner = owner;
            EnableWindow(owner, FALSE);
        }

        // 本地消息循环 (直到窗体被销毁)
        MSG msg;
        int traceMsg = traceModal;
        volatile int msgCount = 0;
        /* Fix 144b: IsDialogMessageA 会吞掉非对话框窗口的键盘/命令消息, 可用
         * C3_OCX_NO_DLGMSG=1 关闭 (对照实验/排障). */
        int useDlgMsg = (GetEnvironmentVariableW(L"C3_OCX_NO_DLGMSG", NULL, 0) <= 0);
        /* 账 #163/#168：模态这条也一样接管 VK_TAB（与主泵同一个开关）。 */
        int useTabNav = (GetEnvironmentVariableW(L"C3_OCX_NO_TABNAV", NULL, 0) <= 0);
        /* 第二十刀 (b721): 只认「曾可见 → 变不可见」这一 transition, 不认「从来不可见」。
         * 理由: 上面 ShowWindow 用的是 SW_SHOWDEFAULT (:1883), 它遵循启动信息的 wShowWindow ——
         * 以隐藏方式启动进程时 (Start-Process -WindowStyle Hidden) 窗体压根不上屏。
         * 那种情形下今天的行为是等到 Unload 才退出, 本刀不去改它 (实测: 无守卫时隐藏启动
         * 会让 Show 立刻空返回, 对话框一次都没露过面)。仓库的 exe 跑法与 PD 冒烟都是
         * -NoNewWindow (run_tests.ps1:720 / pd_smoke_probe.ps1:46), 窗体正常上屏。 */
        // b732 (第三十一刀): 模态泵也装一枚宿主落点 —— 模态对话框里抛出来的未处理
        //   错误同样**交回宿主**, 不再直接打死进程 (口径与主泵一致)。
        //   落点必须**在泵自己的帧里** setjmp (辅助函数里 setjmp 再返回是不成的:
        //   那一帧早被后续调用踩掉了, longjmp 回去读到的是垃圾)。
        //   seenVisible721 / msgCount 跨 longjmp 存活 ⇒ 必须 volatile (C 标准 7.13.2.1)。
        extern jmp_buf* vb6_host_err_begin(void);
        extern void    vb6_host_err_end(void);
        extern int     vb6_host_err_take(int32_t errNum);
        extern int32_t vb6_ErrNumber(void);
        jmp_buf* volatile modalLanding = vb6_host_err_begin();
        volatile int seenVisible721 = IsWindowVisible((HWND)hwnd) ? 1 : 0;
        while (IsWindow((HWND)hwnd) && GetMessage(&msg, NULL, 0, 0)) {
            if (modalLanding && setjmp(*modalLanding) != 0) {
                int32_t hErr = vb6_ErrNumber();
                vb6_ResetDispatchGuards();   /* b732: 擦掉被 longjmp 跨过去的收尾状态 */
                if (GetEnvironmentVariableA("C3_ERR_TRACE", NULL, 0) > 0) {
                    fprintf(stderr, "[C3_ERR_TRACE] modal caught err=%d\n", (int)hErr);
                    fflush(stderr);
                }
                if (vb6_host_err_take(hErr)) {
                    if (modalLanding) vb6_host_err_end();
                    ExitProcess((UINT)hErr);
                }
                ZeroMemory(&msg, sizeof(msg));   /* longjmp 后 msg 不确定 */
                continue;   /* 落点继续在位 (下一轮重新 setjmp) */
            }
            if (traceMsg && msgCount < 80) {
                wchar_t cap[128] = {0};
                GetWindowTextW((HWND)hwnd, cap, 128);
                fprintf(stderr, "[C3_MODAL] msg[%d] 0x%04X hwnd=%p wp=%p lp=%p | ownerWin alive=%d cap='%ls'\n",
                        msgCount, msg.message, (void*)msg.hwnd,
                        (void*)msg.wParam, (void*)msg.lParam,
                        IsWindow((HWND)hwnd) ? 1 : 0, cap);
            }
            msgCount++;
            // 账 #163/#168：跳格自己按 TabIndex 走，别让对话框管理器按 z-order 认
            if (useTabNav && vb6_TabNavKey(&msg)) continue;
            // P24-Timer: WM_TIMER现在由WndProc分发, 模态循环不再拦截
            // 模态Tab键导航 (IsDialogMessage处理对话框键盘导航)
            /* b915: 与主泵同口径 —— 只把键盘消息交给 IsDialogMessageW。线程级
             * WM_TIMER (msg.hwnd=NULL, lParam=TimerProc) 之前也被喂进去、被返回
             * TRUE 吞掉，主窗体模态循环里 vkTimer 永不触发。 */
            int isDlgKeyM = (msg.message >= WM_KEYFIRST && msg.message <= WM_KEYLAST);
            if (!useDlgMsg || !isDlgKeyM || !msg.hwnd || !IsDialogMessageW((HWND)hwnd, &msg)) {
                TranslateMessage(&msg);
                DispatchMessage(&msg);
            }
            /* 第二十刀 (b721): VB6 的 `Show vbModal` 在窗体**被隐藏**时就返回, 不只是被销毁。
             * PhotoDemon 的 cmdBar_OKClick / cmdBar_CancelClick 都是 `Me.Hide`
             * (Dialog_UITheme.frm:267/272), 而 DialogManager.bas:617 在 ShowDialog 返回后
             * **立刻**读 DialogResult、:620 取新设置、:621 Unload —— 隐藏不退出模态循环的话,
             * 那几行永远执行不到, PD 首启就永久卡在「Theme and language」对话框上。
             * 判据必须放在 DispatchMessage **之后**: Hide 是在派发点击/Timer 消息时发生的,
             * 而 while 条件里的 GetMessage 会阻塞 —— 隐藏之后若再无消息, 条件永远没机会重算
             * (最小夹具实证: Me.Hide 版进程 12 秒不退出, stdout 停在模态中那一格)。
             * 只加这一处出口, 不动 IsWindow 那支 (Unload/销毁路径原样, b720 夹具仍走它)。 */
            if (IsWindowVisible((HWND)hwnd)) seenVisible721 = 1;
            else if (seenVisible721) break;
            if (msg.message == WM_QUIT && traceModal)
                fprintf(stderr, "[C3_MODAL] 收到 WM_QUIT, 模态循环结束 (hwnd=%p)\n", hwnd);
        }
        if (modalLanding) vb6_host_err_end();
        // 259: 模态循环也是内层泵：它的 GetMessage 若把那条 quit 抄了，Show 还回去、主循环则永久阻塞。
        vb6_RePostQuitIfTaken(&msg);
        if (traceModal)
            fprintf(stderr, "[C3_MODAL] 模态循环退出: IsWindow=%d (hwnd=%p, owner=%p)\n",
                    IsWindow((HWND)hwnd) ? 1 : 0, hwnd, owner);

        // 恢复所有者窗口
        if (g_modalOwner) {
            EnableWindow(g_modalOwner, TRUE);
            SetActiveWindow(g_modalOwner);
            g_modalOwner = NULL;
        }
    }
}

void vb6_UnloadForm(void* hwnd) {
    if (!hwnd) return;
    /* czUI fix (3DMenu 关闭卡顿): WM_CLOSE 处理入口后端已置 VB6_Unloading。
     * Form_Unload / Form_Terminate 里再调 `Unload Me` 在 VB6 里是空操作 (窗体已在
     * 卸载); 此前这里照发 WM_CLOSE ⇒ WM_CLOSE→Form_Unload→Unload Me→WM_CLOSE
     * 无限重入, 直到把嵌套 SendMessage/堆栈耗尽 —— 关窗肉眼可见地卡一拍。
     * 看到标记直接返回, 交回外层 WM_CLOSE 继续 DestroyWindow。 */
    if (GetPropW((HWND)hwnd, L"VB6_Unloading")) return;
    if (GetEnvironmentVariableW(L"C3_OCX_TRACE", NULL, 0) > 0)
        fprintf(stderr, "[C3_MODAL] UnloadForm hwnd=%p\n", hwnd);
    // P20-43: **不能直接 DestroyWindow** —— 那会跳过 WM_CLOSE, 于是 VB 代码里的
    // `Unload Me` 既不触发 Form_QueryUnload 也不触发 Form_Unload (实测 FrmEvents
    // 夹具 EV21/EV22 整个消失)。改发 WM_CLOSE: 窗体的 WM_CLOSE 分支里已有完整的
    // "QueryUnload(可取消) → Unload → DestroyWindow" 链, 语义与 VB6 一致
    // (UnloadMode=0 vbFormControlMenu 那条路径)。不会递归: WM_CLOSE 分支只会
    // DestroyWindow, 不会再发 WM_CLOSE。
    SendMessageW((HWND)hwnd, WM_CLOSE, 0, 0);
}


// ============================================================
// Form_Unload回调
// ============================================================

void vb6_SetFormUnloadCallback(void* callback) {
    g_formUnloadCb = (vb6_FormUnloadCallback)callback;
}

int vb6_QueryFormUnload(void) {
    if (g_formUnloadCb) {
        return g_formUnloadCb();
    }
    return 0;  // 无回调=允许关闭
}
